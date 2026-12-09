import asyncio
import io
import json
import os
import queue
import re
import sys
import threading
import time
from pathlib import Path

import numpy as np
import pystray
import sounddevice as sd
import webview
from PIL import Image, ImageDraw
from pynput import keyboard

try:
    from vosk import KaldiRecognizer, Model, SetLogLevel
    SetLogLevel(-1)
    VOSK_AVAILABLE = True
except Exception:
    VOSK_AVAILABLE = False

try:
    import edge_tts
    import pygame
    EDGE_TTS_AVAILABLE = True
except Exception:
    EDGE_TTS_AVAILABLE = False

try:
    import pythoncom
    import win32com.client
    SAPI_AVAILABLE = True
except Exception:
    SAPI_AVAILABLE = False


APP_NAME = "Hallmark Voice Counter"
CONFIG_DIR = Path(os.environ.get("APPDATA", Path.home())) / "HallmarkCounter"
CONFIG_FILE = CONFIG_DIR / "settings.json"


def get_base_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


DEFAULT_MODEL_DIR = str(get_base_dir() / "vosk-model-small-en-in-0.4")

DEFAULT_SETTINGS = {
    "mode": "range",
    "range_start": 1,
    "range_end": 20,
    "step": 1,
    "current_value": 0,
    "started": False,
    "completed": False,
    "f4_enabled": True,
    "voice_enabled": False,
    "voice_mode": "smart",
    "phonetic_match": True,
    "mic_threshold": 0.025,
    "vosk_model_path": DEFAULT_MODEL_DIR,
    "tts_engine": "neural",
    "neural_voice": "en-IN-NeerjaNeural",
    "sapi_voice": "",
    "speech_rate": 1.05,
    "alarm_volume": 0.90,
    "always_on_top": False,
    "mini_mode": False,
}

NEURAL_VOICES = [
    ["Indian Female — Neerja (Natural)", "en-IN-NeerjaNeural"],
    ["Indian Male — Prabhat (Natural)", "en-IN-PrabhatNeural"],
    ["Hindi Female — Swara (Natural)", "hi-IN-SwaraNeural"],
    ["Hindi Male — Madhur (Natural)", "hi-IN-MadhurNeural"],
    ["US Female — Ava (Natural)", "en-US-AvaNeural"],
]

TARGET_WORDS_STRICT = {"next"}
TARGET_WORDS_PHONETIC = {"next", "neks", "necks", "nex", "neckst"}


class SettingsStore:
    def __init__(self):
        self._lock = threading.Lock()
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        self.data = dict(DEFAULT_SETTINGS)
        self.load()

    def load(self):
        if CONFIG_FILE.exists():
            try:
                saved = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
                if isinstance(saved, dict):
                    self.data.update(saved)
            except Exception:
                pass
        # If portable folder moved, fall back to bundled Vosk model
        saved_model = self.data.get("vosk_model_path", "")
        if (not saved_model or not os.path.isdir(saved_model)) and os.path.isdir(DEFAULT_MODEL_DIR):
            self.data["vosk_model_path"] = DEFAULT_MODEL_DIR

    def save(self):
        with self._lock:
            try:
                CONFIG_DIR.mkdir(parents=True, exist_ok=True)
                CONFIG_FILE.write_text(json.dumps(self.data, indent=2), encoding="utf-8")
            except Exception:
                pass

    def get(self, key, default=None):
        with self._lock:
            return self.data.get(key, default)

    def set(self, key, value, persist=True):
        with self._lock:
            self.data[key] = value
        if persist:
            self.save()

    def snapshot(self) -> dict:
        with self._lock:
            return dict(self.data)


class AlarmPlayer:
    @staticmethod
    def play_blocking(volume: float = 0.9):
        vol = max(0.0, min(1.0, float(volume)))
        if vol <= 0.01:
            return
        sr = 44100
        pattern = [
            (0.14, 1480.0, 2960.0),
            (0.07, 0.0, 0.0),
            (0.14, 1660.0, 3320.0),
            (0.07, 0.0, 0.0),
            (0.24, 1860.0, 2790.0),
        ]
        segments = []
        for dur, f1, f2 in pattern:
            n = int(sr * dur)
            if f1 == 0.0:
                segments.append(np.zeros(n, dtype=np.float32))
            else:
                t = np.linspace(0.0, dur, n, endpoint=False, dtype=np.float32)
                wave = 0.65 * np.sin(2 * np.pi * f1 * t) + 0.35 * np.sin(2 * np.pi * f2 * t)
                fade = min(int(sr * 0.008), n // 4)
                env = np.ones(n, dtype=np.float32)
                env[:fade] = np.linspace(0.0, 1.0, fade)
                env[-fade:] = np.linspace(1.0, 0.0, fade)
                segments.append((wave * env * vol).astype(np.float32))
        audio = np.concatenate(segments)
        try:
            sd.play(audio, sr, blocking=True)
        except Exception:
            try:
                import winsound
                winsound.Beep(1500, 160)
                winsound.Beep(1750, 160)
                winsound.Beep(1950, 240)
            except Exception:
                pass


class SpeechEngine:
    def __init__(self, store: SettingsStore):
        self.store = store
        self._cache: dict[tuple[str, str, str], bytes] = {}
        self._cache_lock = threading.Lock()
        self._speak_seq = 0
        self._sapi_queue: queue.Queue = queue.Queue()
        self._sapi_voices: list[str] = []
        self._pygame_ready = False

        if EDGE_TTS_AVAILABLE:
            try:
                pygame.mixer.init(frequency=24000, size=-16, channels=1, buffer=512)
                self._pygame_ready = True
            except Exception:
                self._pygame_ready = False

        if SAPI_AVAILABLE:
            threading.Thread(target=self._sapi_worker, daemon=True).start()

    def get_sapi_voices(self) -> list[str]:
        return list(self._sapi_voices)

    def _sapi_worker(self):
        pythoncom.CoInitialize()
        try:
            speaker = win32com.client.Dispatch("SAPI.SpVoice")
            voices = speaker.GetVoices()
            self._sapi_voices = [voices.Item(i).GetDescription() for i in range(voices.Count)]
            while True:
                item = self._sapi_queue.get()
                if item is None:
                    break
                text, voice_name, rate_mult = item
                if text == "__STOP__":
                    speaker.Speak("", 3)
                    continue
                try:
                    if voice_name:
                        for i in range(voices.Count):
                            v = voices.Item(i)
                            if v.GetDescription() == voice_name:
                                speaker.Voice = v
                                break
                    speaker.Rate = max(-6, min(8, int(round((rate_mult - 1.0) * 10))))
                    speaker.Volume = 100
                    speaker.Speak(str(text), 3)
                except Exception:
                    pass
        finally:
            pythoncom.CoUninitialize()

    def _rate_str(self, rate_mult: float) -> str:
        pct = int(round((rate_mult - 1.0) * 100))
        return f"+{pct}%" if pct >= 0 else f"{pct}%"

    async def _fetch_neural(self, text: str, voice: str, rate_str: str) -> bytes:
        comm = edge_tts.Communicate(text=text, voice=voice, rate=rate_str)
        buf = bytearray()
        async for chunk in comm.stream():
            if chunk["type"] == "audio":
                buf.extend(chunk["data"])
        return bytes(buf)

    def _ensure_cached(self, text: str, voice: str, rate_str: str) -> bytes | None:
        key = (voice, rate_str, text)
        with self._cache_lock:
            if key in self._cache:
                return self._cache[key]
        try:
            data = asyncio.run(self._fetch_neural(text, voice, rate_str))
            if data:
                with self._cache_lock:
                    if len(self._cache) > 150:
                        self._cache.clear()
                    self._cache[key] = data
                return data
        except Exception:
            return None
        return None

    def precache_numbers(self, numbers: list[int]):
        if self.store.get("tts_engine") != "neural" or not EDGE_TTS_AVAILABLE:
            return
        voice = self.store.get("neural_voice", "en-IN-NeerjaNeural")
        rate_str = self._rate_str(float(self.store.get("speech_rate", 1.05)))

        def _worker():
            for num in numbers:
                key = (voice, rate_str, str(num))
                with self._cache_lock:
                    if key in self._cache:
                        continue
                self._ensure_cached(str(num), voice, rate_str)

        threading.Thread(target=_worker, daemon=True).start()

    def stop(self):
        self._speak_seq += 1
        if self._pygame_ready:
            try:
                pygame.mixer.music.stop()
            except Exception:
                pass
        if SAPI_AVAILABLE:
            self._sapi_queue.put(("__STOP__", "", 1.0))

    def speak(self, text: str):
        self._speak_seq += 1
        seq = self._speak_seq
        engine = self.store.get("tts_engine", "neural")
        rate_mult = float(self.store.get("speech_rate", 1.05))
        if engine == "neural" and EDGE_TTS_AVAILABLE and self._pygame_ready:
            voice = self.store.get("neural_voice", "en-IN-NeerjaNeural")
            rate_str = self._rate_str(rate_mult)
            threading.Thread(
                target=self._play_neural_or_fallback,
                args=(seq, str(text), voice, rate_str, rate_mult),
                daemon=True,
            ).start()
        else:
            self._speak_sapi(str(text), rate_mult)

    def _play_neural_or_fallback(self, seq: int, text: str, voice: str, rate_str: str, rate_mult: float):
        if seq != self._speak_seq:
            return
        data = self._ensure_cached(text, voice, rate_str)
        if seq != self._speak_seq:
            return
        if data:
            try:
                pygame.mixer.music.stop()
                pygame.mixer.music.load(io.BytesIO(data), "mp3")
                pygame.mixer.music.play()
                return
            except Exception:
                pass
        self._speak_sapi(text, rate_mult)

    def _speak_sapi(self, text: str, rate_mult: float):
        if SAPI_AVAILABLE:
            self._sapi_queue.put((text, self.store.get("sapi_voice", ""), rate_mult))


class VoiceCommandEngine:
    def __init__(self, store: SettingsStore, on_trigger, on_status):
        self.store = store
        self.on_trigger = on_trigger
        self.on_status = on_status
        self.running = False
        self._paused_for_alarm = False
        self._model = None
        self._loaded_model_path = ""

    def set_alarm_pause(self, paused: bool):
        self._paused_for_alarm = paused

    def start(self):
        if self.running:
            return
        if not VOSK_AVAILABLE:
            self.on_status(False, "Vosk Missing")
            return
        model_path = self.store.get("vosk_model_path", "")
        if not model_path or not os.path.isdir(model_path):
            if os.path.isdir(DEFAULT_MODEL_DIR):
                model_path = DEFAULT_MODEL_DIR
                self.store.set("vosk_model_path", model_path)
            else:
                self.on_status(False, "Model Missing")
                return
        self.running = True
        threading.Thread(target=self._run_loop, args=(model_path,), daemon=True).start()

    def stop(self):
        self.running = False
        self.on_status(False, "Voice Off")

    def _clean_words(self, text: str) -> list[str]:
        cleaned = re.sub(r"[^a-z\s]", "", text.lower()).strip()
        return [w for w in cleaned.split() if w]

    def _run_loop(self, model_path: str):
        self.on_status(True, "Loading...")
        try:
            if self._model is None or self._loaded_model_path != model_path:
                self._model = Model(model_path)
                self._loaded_model_path = model_path
        except Exception:
            self.running = False
            self.on_status(False, "Model Error")
            return

        samplerate = 16000
        audio_q: queue.Queue = queue.Queue()

        def audio_callback(indata, frames, time_info, status):
            if self.running:
                audio_q.put(bytes(indata))

        rec = KaldiRecognizer(self._model, samplerate)
        utterance_dirty = False
        pending_time: float | None = None
        last_trigger_time = 0.0
        rms_window: list[float] = []

        self.on_status(True, "Listening")

        try:
            with sd.RawInputStream(
                samplerate=samplerate,
                blocksize=1600,
                dtype="int16",
                channels=1,
                callback=audio_callback,
            ):
                while self.running:
                    try:
                        raw = audio_q.get(timeout=0.05)
                    except queue.Empty:
                        if pending_time is not None and not utterance_dirty:
                            if (time.monotonic() - pending_time) >= 0.20:
                                now = time.monotonic()
                                if (now - last_trigger_time) >= 0.35:
                                    last_trigger_time = now
                                    self.on_trigger()
                                pending_time = None
                                rec.Reset()
                        continue

                    if self._paused_for_alarm:
                        pending_time = None
                        utterance_dirty = False
                        rec.Reset()
                        continue

                    samples = np.frombuffer(raw, dtype=np.int16).astype(np.float32) / 32768.0
                    rms = float(np.sqrt(np.mean(samples * samples))) if samples.size else 0.0
                    rms_window.append(rms)
                    if len(rms_window) > 6:
                        rms_window.pop(0)
                    peak_rms = max(rms_window)

                    targets = (
                        TARGET_WORDS_PHONETIC
                        if self.store.get("phonetic_match", True)
                        else TARGET_WORDS_STRICT
                    )
                    mode = self.store.get("voice_mode", "smart")
                    threshold = float(self.store.get("mic_threshold", 0.025))
                    now = time.monotonic()

                    if rec.AcceptWaveform(raw):
                        res = json.loads(rec.Result())
                        words = self._clean_words(res.get("text", ""))
                        if (
                            not utterance_dirty
                            and len(words) == 1
                            and words[0] in targets
                            and peak_rms >= threshold
                            and (now - last_trigger_time) >= 0.35
                        ):
                            last_trigger_time = now
                            self.on_trigger()
                        utterance_dirty = False
                        pending_time = None
                        rec.Reset()
                    else:
                        partial = json.loads(rec.PartialResult()).get("partial", "")
                        words = self._clean_words(partial)
                        if not words:
                            continue
                        if len(words) > 1 or words[0] not in targets:
                            utterance_dirty = True
                            pending_time = None
                            continue
                        if not utterance_dirty and peak_rms >= threshold:
                            if mode == "turbo":
                                if (now - last_trigger_time) >= 0.35:
                                    last_trigger_time = now
                                    self.on_trigger()
                                    rec.Reset()
                                    pending_time = None
                            else:
                                if pending_time is None:
                                    pending_time = now
                                elif (now - pending_time) >= 0.20:
                                    if (now - last_trigger_time) >= 0.35:
                                        last_trigger_time = now
                                        self.on_trigger()
                                    pending_time = None
                                    rec.Reset()
        except Exception:
            self.running = False
            self.on_status(False, "Mic Error")
            return

        self.on_status(False, "Voice Off")


class GlobalHotkeyListener:
    """Non-blocking F4 listener: passes F4 straight to Gold Hallmarking software too."""

    def __init__(self, store: SettingsStore, on_f4):
        self.store = store
        self.on_f4 = on_f4
        self._f4_down = False
        self._alt_down = False
        self._listener = keyboard.Listener(
            on_press=self._on_press,
            on_release=self._on_release,
            suppress=False,
        )

    def start(self):
        self._listener.start()

    def stop(self):
        try:
            self._listener.stop()
        except Exception:
            pass

    def _on_press(self, key):
        if key in (keyboard.Key.alt, keyboard.Key.alt_l, keyboard.Key.alt_r, keyboard.Key.alt_gr):
            self._alt_down = True
            return
        if key == keyboard.Key.f4:
            if not self._f4_down and not self._alt_down and self.store.get("f4_enabled", True):
                self._f4_down = True
                self.on_f4()

    def _on_release(self, key):
        if key in (keyboard.Key.alt, keyboard.Key.alt_l, keyboard.Key.alt_r, keyboard.Key.alt_gr):
            self._alt_down = False
        elif key == keyboard.Key.f4:
            self._f4_down = False


def make_tray_image() -> Image.Image:
    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((4, 4, 60, 60), radius=14, fill=(18, 18, 22, 255), outline=(229, 193, 105, 255), width=3)
    # Crisp gold "H" drawn with rectangles (no font dependency)
    gold = (229, 193, 105, 255)
    draw.rectangle((18, 16, 25, 48), fill=gold)
    draw.rectangle((39, 16, 46, 48), fill=gold)
    draw.rectangle((25, 29, 39, 35), fill=gold)
    return img


class CounterApp:
    def __init__(self):
        self.store = SettingsStore()
        self.speech = SpeechEngine(self.store)
        self.voice_active = False
        self.voice_label = "Voice Off"
        self.alarm_busy = False
        self.quitting = False
        self._advance_lock = threading.Lock()
        self._window: webview.Window | None = None
        self._ui_ready = False
        self._tray: pystray.Icon | None = None

        self.voice = VoiceCommandEngine(
            self.store,
            on_trigger=lambda: self.advance("voice"),
            on_status=self._on_voice_status,
        )
        self.hotkey = GlobalHotkeyListener(
            self.store,
            on_f4=lambda: self.advance("f4"),
        )

    def build_state(self) -> dict:
        data = self.store.snapshot()
        data.update(
            {
                "voice_active": self.voice_active,
                "voice_label": self.voice_label,
                "alarm_busy": self.alarm_busy,
                "neural_voices": NEURAL_VOICES,
                "sapi_voices": self.speech.get_sapi_voices(),
            }
        )
        return data

    def push_state(self):
        if not self._window or not self._ui_ready:
            return
        try:
            payload = json.dumps(self.build_state())
            self._window.evaluate_js(f"window.__onBackendState && window.__onBackendState({payload})")
        except Exception:
            pass

    def _on_voice_status(self, active: bool, label: str):
        self.voice_active = active
        self.voice_label = label
        self.push_state()

    def _get_step_signed(self) -> int:
        step = max(1, abs(int(self.store.get("step", 1))))
        if self.store.get("mode") == "range":
            start = int(self.store.get("range_start", 1))
            end = int(self.store.get("range_end", 20))
            return step if end >= start else -step
        return step

    def _next_value(self) -> tuple[int, bool]:
        mode = self.store.get("mode", "range")
        started = bool(self.store.get("started", False))
        step = self._get_step_signed()
        if mode == "counter":
            if not started:
                return int(self.store.get("range_start", 1)), False
            return int(self.store.get("current_value", 0)) + step, False

        start = int(self.store.get("range_start", 1))
        end = int(self.store.get("range_end", 20))
        if not started:
            return start, (start == end)
        nxt = int(self.store.get("current_value", start)) + step
        if (step > 0 and nxt >= end) or (step < 0 and nxt <= end):
            return end, True
        return nxt, False

    def _precache_upcoming(self):
        upcoming = []
        mode = self.store.get("mode", "range")
        started = bool(self.store.get("started", False))
        step = self._get_step_signed()
        start = int(self.store.get("range_start", 1))
        end = int(self.store.get("range_end", 20))
        val = int(self.store.get("current_value", start)) if started else (start - step)
        for _ in range(5):
            val += step
            if mode == "range":
                if (step > 0 and val > end) or (step < 0 and val < end):
                    break
            upcoming.append(val)
        self.speech.precache_numbers(upcoming)

    def advance(self, source: str = ""):
        with self._advance_lock:
            if self.alarm_busy:
                return
            if self.store.get("mode") == "range" and self.store.get("completed", False):
                return
            nxt, is_last = self._next_value()

            if is_last and self.store.get("mode") == "range":
                # 1) Loud Alarm -> 2) Show Last Number -> 3) Speak Last Number
                self.alarm_busy = True
                self.voice.set_alarm_pause(True)
                self.speech.stop()
                self.push_state()
                vol = float(self.store.get("alarm_volume", 0.9))

                def _alarm_seq():
                    AlarmPlayer.play_blocking(vol)
                    self.store.set("started", True, persist=False)
                    self.store.set("completed", True, persist=False)
                    self.store.set("current_value", nxt, persist=True)
                    self.alarm_busy = False
                    self.push_state()
                    self.speech.speak(str(nxt))
                    self.voice.set_alarm_pause(False)

                threading.Thread(target=_alarm_seq, daemon=True).start()
                return

            self.store.set("started", True, persist=False)
            self.store.set("current_value", nxt, persist=True)
            self.push_state()
            self.speech.speak(str(nxt))
            self._precache_upcoming()

    def step_back(self):
        with self._advance_lock:
            if self.alarm_busy or not self.store.get("started", False):
                return
            step = self._get_step_signed()
            cur = int(self.store.get("current_value", 0))
            prev = cur - step
            if self.store.get("mode") == "range":
                start = int(self.store.get("range_start", 1))
                if (step > 0 and prev < start) or (step < 0 and prev > start):
                    self.reset()
                    return
            self.store.set("completed", False, persist=False)
            self.store.set("current_value", prev, persist=True)
            self.push_state()
            self.speech.speak(str(prev))

    def reset(self):
        if self.alarm_busy:
            return
        self.speech.stop()
        self.store.set("started", False, persist=False)
        self.store.set("completed", False, persist=False)
        self.store.set("current_value", 0, persist=True)
        self.push_state()
        self._precache_upcoming()

    def set_mode(self, mode: str):
        if mode not in ("range", "counter") or self.store.get("mode") == mode:
            return
        self.store.set("mode", mode, persist=False)
        self.store.set("started", False, persist=False)
        self.store.set("completed", False, persist=False)
        self.store.set("current_value", 0, persist=True)
        self.push_state()
        self._precache_upcoming()

    def toggle_voice(self):
        if self.voice.running:
            self.store.set("voice_enabled", False)
            self.voice.stop()
        else:
            self.store.set("voice_enabled", True)
            self.voice.start()

    def apply_window_mode(self):
        if not self._window:
            return
        mini = bool(self.store.get("mini_mode", False))
        pin = bool(self.store.get("always_on_top", False)) or mini
        try:
            self._window.on_top = pin
            if mini:
                self._window.resize(245, 165)
            else:
                self._window.resize(420, 620)
        except Exception:
            pass

    def toggle_pin(self):
        self.store.set("always_on_top", not bool(self.store.get("always_on_top", False)))
        self.apply_window_mode()
        self.push_state()

    def toggle_mini(self):
        self.store.set("mini_mode", not bool(self.store.get("mini_mode", False)))
        self.apply_window_mode()
        self.push_state()

    def save_settings(self, payload: dict):
        old_start = self.store.get("range_start")
        old_end = self.store.get("range_end")
        old_model = self.store.get("vosk_model_path")
        was_running = self.voice.running

        allowed = {
            "range_start", "range_end", "step", "f4_enabled", "voice_mode",
            "phonetic_match", "mic_threshold", "vosk_model_path", "tts_engine",
            "neural_voice", "sapi_voice", "speech_rate", "alarm_volume",
        }
        for k, v in payload.items():
            if k in allowed:
                self.store.set(k, v, persist=False)

        if old_start != self.store.get("range_start") or old_end != self.store.get("range_end"):
            self.store.set("started", False, persist=False)
            self.store.set("completed", False, persist=False)
            self.store.set("current_value", 0, persist=False)

        self.store.save()
        self.push_state()
        self._precache_upcoming()

        if was_running and old_model != self.store.get("vosk_model_path"):
            self.voice.stop()
            self.voice.start()

    def show_window(self):
        if self._window:
            try:
                self._window.show()
                self._window.restore()
            except Exception:
                pass

    def quit_app(self):
        self.quitting = True
        self.voice.stop()
        self.hotkey.stop()
        self.speech.stop()
        if self._tray:
            try:
                self._tray.stop()
            except Exception:
                pass
        if self._window:
            try:
                self._window.destroy()
            except Exception:
                pass

    def _on_closing(self):
        if self.quitting:
            return True
        if self._window:
            self._window.hide()
        return False

    def _on_loaded(self):
        self._ui_ready = True
        self.apply_window_mode()
        self.push_state()
        self._precache_upcoming()
        if self.store.get("voice_enabled", False):
            self.voice.start()

    def _start_tray(self):
        menu = pystray.Menu(
            pystray.MenuItem("Open Counter", lambda icon, item: self.show_window(), default=True),
            pystray.MenuItem("Toggle Voice ('Next')", lambda icon, item: self.toggle_voice()),
            pystray.MenuItem("Reset Count", lambda icon, item: self.reset()),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Quit Completely", lambda icon, item: self.quit_app()),
        )
        self._tray = pystray.Icon("HallmarkCounter", make_tray_image(), f"{APP_NAME} — F4 & Voice", menu)
        self._tray.run_detached()

    def run(self):
        api = JsBridge(self)
        ui_path = str(get_base_dir() / "ui" / "index.html")
        mini = bool(self.store.get("mini_mode", False))
        pin = bool(self.store.get("always_on_top", False)) or mini

        self._window = webview.create_window(
            APP_NAME,
            url=ui_path,
            js_api=api,
            width=245 if mini else 420,
            height=165 if mini else 620,
            min_size=(220, 145),
            on_top=pin,
            background_color="#0D0D0F",
        )
        self._window.events.closing += self._on_closing
        self._window.events.loaded += self._on_loaded

        self.hotkey.start()
        self._start_tray()
        webview.start(debug=False)


class JsBridge:
    """Only public methods are exposed to JavaScript."""

    def __init__(self, app: CounterApp):
        self._app = app

    def get_state(self):
        return self._app.build_state()

    def advance(self):
        self._app.advance("click")

    def step_back(self):
        self._app.step_back()

    def reset(self):
        self._app.reset()

    def set_mode(self, mode: str):
        self._app.set_mode(mode)

    def toggle_voice(self):
        self._app.toggle_voice()

    def toggle_pin(self):
        self._app.toggle_pin()

    def toggle_mini(self):
        self._app.toggle_mini()

    def save_settings(self, payload: dict):
        self._app.save_settings(payload)

    def test_alarm(self, vol: float):
        threading.Thread(target=AlarmPlayer.play_blocking, args=(vol,), daemon=True).start()

    def browse_model(self):
        if not self._app._window:
            return ""
        dlg_type = getattr(webview, "FOLDER_DIALOG", 20)
        res = self._app._window.create_file_dialog(dlg_type)
        if res and len(res) > 0:
            return res[0]
        return ""


if __name__ == "__main__":
    CounterApp().run()
