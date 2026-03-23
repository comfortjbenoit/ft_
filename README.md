# ft_

A simple desktop voice synthesizer with a clean Tkinter interface and light pacing changes to sound more human.

## Features

- Paste or type a script and play it back instantly.
- Humanize pacing to add short pauses and gentle sentence-by-sentence speed variation.
- Choose from any voices exposed by `pyttsx3`, with fallbacks to macOS `say` or Linux `espeak`.
- Includes quick presets for narration, podcast, and assistant-style speech.

## Run

```bash
python3 JVI.py
```

## Notes

- For the best experience, install `pyttsx3` so the app can list system voices and stop playback cleanly.
- On Linux, `espeak` is used automatically if `pyttsx3` is unavailable.
