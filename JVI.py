#!/usr/bin/env python3
"""Simple desktop voice synthesizer with light humanizing controls."""

from __future__ import annotations

import shutil
import subprocess
import sys
import threading
import tkinter as tk
from dataclasses import dataclass
from tkinter import messagebox, ttk

try:
    import pyttsx3  # type: ignore
except ImportError:  # optional dependency
    pyttsx3 = None


@dataclass
class VoiceOption:
    id: str
    label: str


class SpeechEngine:
    """Thin wrapper around pyttsx3 with platform fallbacks."""

    def __init__(self) -> None:
        self.mode = "unavailable"
        self.engine = None
        self._process = None
        self.voices: list[VoiceOption] = []

        if pyttsx3 is not None:
            try:
                self.engine = pyttsx3.init()
                self.mode = "pyttsx3"
                self.voices = [
                    VoiceOption(voice.id, voice.name)
                    for voice in self.engine.getProperty("voices")
                ]
                return
            except Exception:
                self.engine = None

        if sys.platform == "darwin" and shutil.which("say"):
            self.mode = "say"
            self.voices = [VoiceOption("default", "System Default")]
        elif shutil.which("espeak"):
            self.mode = "espeak"
            self.voices = [VoiceOption("default", "eSpeak Default")]

    def available(self) -> bool:
        return self.mode != "unavailable"

    def speak(self, text: str, voice_id: str, rate: int, humanize: bool) -> None:
        if self.mode == "pyttsx3":
            self._speak_pyttsx3(text, voice_id, rate, humanize)
        elif self.mode == "say":
            self._process = subprocess.Popen(["say", text])
            self._process.wait()
        elif self.mode == "espeak":
            espeak_rate = max(120, min(220, rate + 35))
            self._process = subprocess.Popen(["espeak", "-s", str(espeak_rate), text])
            self._process.wait()
        else:
            raise RuntimeError("No speech backend is available on this system.")

    def stop(self) -> None:
        if self.engine is not None:
            self.engine.stop()
        if self._process is not None and self._process.poll() is None:
            self._process.terminate()

    def _speak_pyttsx3(self, text: str, voice_id: str, rate: int, humanize: bool) -> None:
        if self.engine is None:
            raise RuntimeError("pyttsx3 failed to initialize.")

        self.engine.stop()
        self.engine.setProperty("rate", rate)
        if voice_id:
            self.engine.setProperty("voice", voice_id)

        chunks = self._humanized_chunks(text) if humanize else [text.strip()]
        for chunk, chunk_rate in chunks:
            if chunk:
                self.engine.setProperty("rate", chunk_rate)
                self.engine.say(chunk)
        self.engine.runAndWait()

    def _humanized_chunks(self, text: str) -> list[tuple[str, int]]:
        cleaned = " ".join(text.split())
        if not cleaned:
            return []

        segments: list[tuple[str, int]] = []
        sentences = []
        current = []
        for char in cleaned:
            current.append(char)
            if char in ".!?;:":
                sentences.append("".join(current).strip())
                current = []
        tail = "".join(current).strip()
        if tail:
            sentences.append(tail)

        base_rate = self.engine.getProperty("rate") if self.engine is not None else 175
        rate_pattern = [0, -12, 8, -6]
        for index, sentence in enumerate(sentences or [cleaned]):
            sentence = sentence.strip(" ,")
            if not sentence:
                continue
            pause = "..." if sentence[-1] in ".!?" else ","
            segments.append((f"{sentence}{pause}", base_rate + rate_pattern[index % len(rate_pattern)]))
        return segments


class VoiceSynthApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Human Voice Synthesizer")
        self.root.geometry("860x620")
        self.root.minsize(720, 520)

        self.engine = SpeechEngine()
        self.speaking = False
        self.voice_map = {voice.label: voice.id for voice in self.engine.voices}

        self._setup_style()
        self._build_ui()
        self._set_status(
            "Ready to speak." if self.engine.available() else "No speech engine detected. Install pyttsx3 or espeak."
        )

    def _setup_style(self) -> None:
        style = ttk.Style()
        style.theme_use("vista" if sys.platform == "win32" else "clam")
        style.configure("Title.TLabel", font=("Segoe UI", 22, "bold"))
        style.configure("Subtitle.TLabel", font=("Segoe UI", 11))
        style.configure("Card.TFrame", padding=16)
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=(14, 8))

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=18)
        container.pack(fill=tk.BOTH, expand=True)

        header = ttk.Frame(container)
        header.pack(fill=tk.X, pady=(0, 12))
        ttk.Label(header, text="🎙 Human Voice Synthesizer", style="Title.TLabel").pack(anchor=tk.W)
        ttk.Label(
            header,
            text="Simple controls, natural pacing, and quick voice previews.",
            style="Subtitle.TLabel",
        ).pack(anchor=tk.W, pady=(4, 0))

        main = ttk.Frame(container)
        main.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(main, style="Card.TFrame")
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        ttk.Label(left, text="Script").pack(anchor=tk.W)
        self.text = tk.Text(left, wrap=tk.WORD, font=("Segoe UI", 12), height=18)
        self.text.pack(fill=tk.BOTH, expand=True, pady=(6, 12))
        self.text.insert(
            "1.0",
            "Hello there. This simple synthesizer adds small pacing changes so speech feels warmer and less robotic.",
        )

        quick = ttk.Frame(left)
        quick.pack(fill=tk.X)
        for label, script in [
            ("Narration", "Welcome in. Today we'll walk through the highlights, one idea at a time."),
            ("Podcast", "Thanks for listening. Take a breath, settle in, and enjoy the next segment."),
            ("Assistant", "Hi. I'm ready when you are. Tell me what you want to hear next."),
        ]:
            ttk.Button(quick, text=label, command=lambda s=script: self._use_preset(s)).pack(side=tk.LEFT, padx=(0, 8))

        right = ttk.Frame(main, style="Card.TFrame", width=260)
        right.pack(side=tk.RIGHT, fill=tk.Y)
        right.pack_propagate(False)

        ttk.Label(right, text="Voice").pack(anchor=tk.W)
        self.voice_var = tk.StringVar(value=next(iter(self.voice_map), "System Default"))
        voice_values = list(self.voice_map) or ["System Default"]
        self.voice_box = ttk.Combobox(right, textvariable=self.voice_var, values=voice_values, state="readonly")
        self.voice_box.pack(fill=tk.X, pady=(6, 12))

        ttk.Label(right, text="Speed").pack(anchor=tk.W)
        self.rate_var = tk.IntVar(value=178)
        ttk.Scale(right, from_=130, to=225, orient=tk.HORIZONTAL, variable=self.rate_var).pack(fill=tk.X, pady=(6, 4))
        ttk.Label(right, text="Lower is calmer, higher is more energetic.", style="Subtitle.TLabel").pack(anchor=tk.W)

        self.humanize_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            right,
            text="Humanize pacing",
            variable=self.humanize_var,
        ).pack(anchor=tk.W, pady=(18, 4))
        ttk.Label(
            right,
            text="Adds gentle sentence-to-sentence timing changes and natural pauses.",
            wraplength=220,
            style="Subtitle.TLabel",
        ).pack(anchor=tk.W)

        actions = ttk.Frame(right)
        actions.pack(fill=tk.X, pady=(22, 0))
        ttk.Button(actions, text="▶ Speak", style="Accent.TButton", command=self.start_speaking).pack(fill=tk.X)
        ttk.Button(actions, text="■ Stop", command=self.stop_speaking).pack(fill=tk.X, pady=(8, 0))
        ttk.Button(actions, text="⌫ Clear", command=lambda: self.text.delete("1.0", tk.END)).pack(fill=tk.X, pady=(8, 0))

        tips = ttk.LabelFrame(right, text="Tips")
        tips.pack(fill=tk.X, pady=(20, 0))
        ttk.Label(
            tips,
            text="• Keep sentences short.\n• Use punctuation for breath.\n• Leave humanize on for more natural delivery.",
            justify=tk.LEFT,
            wraplength=210,
        ).pack(anchor=tk.W, padx=10, pady=10)

        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W, padding=8).pack(
            side=tk.BOTTOM, fill=tk.X
        )

    def _use_preset(self, script: str) -> None:
        self.text.delete("1.0", tk.END)
        self.text.insert("1.0", script)
        self._set_status("Loaded a preset script.")

    def _set_status(self, message: str) -> None:
        self.status_var.set(message)

    def start_speaking(self) -> None:
        if self.speaking:
            return
        if not self.engine.available():
            messagebox.showerror("Speech unavailable", "No speech engine found. Install pyttsx3 or espeak.")
            return

        text = self.text.get("1.0", tk.END).strip()
        if not text:
            messagebox.showwarning("No text", "Enter something to say first.")
            return

        voice_id = self.voice_map.get(self.voice_var.get(), "")
        rate = int(self.rate_var.get())
        humanize = self.humanize_var.get()

        self.speaking = True
        self._set_status("Speaking...")
        threading.Thread(
            target=self._speak_worker,
            args=(text, voice_id, rate, humanize),
            daemon=True,
        ).start()

    def _speak_worker(self, text: str, voice_id: str, rate: int, humanize: bool) -> None:
        try:
            self.engine.speak(text, voice_id, rate, humanize)
            self.root.after(0, lambda: self._set_status("Finished speaking."))
        except Exception as exc:
            self.root.after(0, lambda: messagebox.showerror("Speech error", str(exc)))
            self.root.after(0, lambda: self._set_status("Speech failed."))
        finally:
            self.speaking = False

    def stop_speaking(self) -> None:
        self.engine.stop()
        self.speaking = False
        self._set_status("Stopped.")


def main() -> None:
    root = tk.Tk()
    VoiceSynthApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
