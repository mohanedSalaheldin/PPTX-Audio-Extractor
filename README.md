# 🎤 PPTX Audio Extractor & Merger

> Extract slide-ordered audio from `.pptx` and merge into **one MP3** using FFmpeg.

## ✨ Features
- Detects the **real slide order** from `ppt/presentation.xml`.
- Finds audio via each slide’s **.rels** (not just random `/ppt/media` names).
- Concatenates tracks into **one MP3** (re-encode by default for maximum compatibility).
- Works on **Windows / macOS / Linux** with Python 3.8+ and FFmpeg.

---

## 📦 Repository Structure
```
pptx-audio-extractor/
├─ pptx_audio_to_mp3.py        # main script
├─ README.md                   # this documentation
└─ .gitignore                  # (optional) __pycache__ / OS junk
```

Suggested `.gitignore`:
```
# Python
__pycache__/
*.pyc
# OS
.DS_Store
Thumbs.db
# Outputs
*.mp3
list.txt
```

---

## ✅ Requirements
- **Python** 3.8+
- **FFmpeg** in PATH  
  Check:
  ```
  python --version
  ffmpeg -version
  ```

### Windows (recommended)
1) Download **FFmpeg essentials build** (prebuilt) from: gyan.dev/ffmpeg/builds  
2) Extract to e.g. `C:\Tools\ffmpeg\` so you have `C:\Tools\ffmpeg\bin\ffmpeg.exe`  
3) Add `C:\Tools\ffmpeg\bin` to **PATH**  
4) New CMD → `ffmpeg -version` should print the version

### macOS
```
brew install ffmpeg
```

### Linux (Debian/Ubuntu)
```
sudo apt update
sudo apt install ffmpeg
```

---

## 🚀 Quick Start

Put the script and your `.pptx` in the same folder, then:

```bash
python pptx_audio_to_mp3.py "lecture.pptx" -o "lecture.mp3"
```

**Outputs:** `lecture.mp3` (single, continuous audio you can speed up in any player).

---

## 🧠 How It Works
1. `.pptx` is a zip. The script extracts it to a temp dir.
2. Reads **true slide order** from `ppt/presentation.xml`.
3. For each slide, parses `ppt/slides/_rels/slideN.xml.rels` to resolve audio `Target` files.
4. Falls back to scanning `/ppt/media` if needed (natural sort).
5. Builds a `list.txt` and runs FFmpeg concat → outputs **one MP3**.

---

## ⚙️ CLI Usage & Options

```bash
python pptx_audio_to_mp3.py INPUT.pptx [-o OUTPUT.mp3] [--no-reencode] [--keep-temp] [--ffmpeg PATH]
```

- `-o, --output`      : Set output path (default: same name as input with `.mp3`)
- `--no-reencode`     : Fast concat (stream copy). Use **only** if all inputs share identical codec/params
- `--keep-temp`       : Keep extracted temp folder (debugging)
- `--ffmpeg PATH`     : Use a specific ffmpeg binary (default: `ffmpeg` in PATH)

**Examples**
```bash
# Standard, safe (re-encode)
python pptx_audio_to_mp3.py "Course.pptx" -o "Course.mp3"

# Faster (no re-encode) – ONLY if all tracks are uniform
python pptx_audio_to_mp3.py "Course.pptx" --no-reencode

# Specify ffmpeg path explicitly
python pptx_audio_to_mp3.py "Course.pptx" --ffmpeg "C:\Tools\ffmpeg\bin\ffmpeg.exe"
```

---

## 🔁 Batch Convert (Windows CMD)

Process **all** `.pptx` in a folder:
```cmd
for %F in (*.pptx) do python pptx_audio_to_mp3.py "%F" -o "%~nF.mp3"
```
> In a `.bat` file, escape `%` as `%%F`.

---

## 🧪 Verification Checklist
- `ffmpeg -version` prints version ✅
- `python pptx_audio_to_mp3.py INPUT.pptx -o OUT.mp3` runs without errors ✅
- OUT.mp3 plays all slide narrations **in correct order** ✅

---

## 🛟 Troubleshooting

**`ffmpeg not found`**
- Ensure FFmpeg is installed and its `bin` is in PATH. Open a **new** terminal and retry.

**`No audio media found in PPTX.`**
- Some decks embed narration in nonstandard ways. Workarounds:
  - Export from PowerPoint: `File > Export > Create a Video`, then extract audio from the video:
    ```bash
    ffmpeg -i lecture.mp4 -vn -acodec libmp3lame -b:a 160k lecture.mp3
    ```
  - Or share a small sample deck to extend the parser for your case.

**Wrong order / missing clips**
- Make sure the PPTX has per-slide audio via relationships. If the deck uses triggers/animations with unusual links, enable `--keep-temp` and inspect extracted XML under `ppt/slides/_rels` to confirm targets.

**Click sounds / long silences**
- Trim/normalize post-merge (optional):
  ```bash
  ffmpeg -i lecture.mp3 -af "silenceremove=start_periods=1:start_threshold=-40dB:start_silence=1:stop_periods=1:stop_threshold=-40dB:stop_silence=1" lecture-trimmed.mp3
  ```

---

## 🧩 Design Notes
- **Re-encode by default** → guarantees concat even with mixed codecs/sampling rates/bitrates.
- **Natural sort fallback** in `/ppt/media` if relationship parsing yields none.
- Uses only Python stdlib + external `ffmpeg`.

---

## 🗺 Roadmap
- [ ] Optional export to **WAV/FLAC**
- [ ] Per-slide timestamps index (CUE/JSON)
- [ ] Merge **video + audio** when slides have both
- [ ] GUI wrapper (Tkinter) for drag-and-drop

---

## 🤝 Contributing
PRs welcome!  
- Keep code cross-platform.
- Add sample PPTX in `tests/assets/` (no proprietary content).
- Include edge cases (multiple audios per slide, hidden slides, etc.).

---

## 📝 License
MIT — do anything, just keep the copyright.

---

## 📄 Credits
- FFmpeg — the Swiss Army knife for media
- Python — batteries included

---

## 👨‍💻 Authors

- **Mohaned Salaheldiin** — Project creator
- **ChatGPT (OpenAI Assistant)** — Technical guidance & scripting help

