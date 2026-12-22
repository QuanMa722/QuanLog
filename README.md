# QuanLog

<p align="center">
  <img src="icon-483135.png" alt="QuanLog logo" width="120">
</p>

<p align="center">
  <strong>Daily file management by date for Windows</strong>
</p>

## About

QuanLog is a Windows desktop file manager organized by date. There is no project selection: text and files go into today's date folder. It is useful for daily notes, reference files, and screenshots.

## Features

- Date-based file tree with a `📅` marker and expanded date nodes
- Type text or add files, then click `Upload` to save them in today's `year/month/day` folder
- Text is appended to today's `YYYYMMDD.txt` with a timestamp
- Duplicate filenames are renamed with `-1`, `-2`, etc.
- In-app preview for text/code, Markdown, images, and video (with sound)
- Long text and Markdown previews show at most 50,000 characters and 1,000 lines with a truncation notice; overly long lines are wrapped into shorter display lines, and log entries are capped at 2,000 characters
- Right-click images to open them in the system Photos app, HTML files to open them in the default browser, and `txt`, videos, or documents to open them with their default application. Left double-click no longer opens files externally.
- Drag files in or out, `Ctrl+C` to copy, `Delete` to remove, filename search, and `F5` to refresh
- Operation log in the left panel and in `<year>/<year>.log` on disk
- All data stays local

> The interface is in English. `QuanLog.exe` is unsigned; if SmartScreen appears, choose **More info → Run anyway**.

## Usage

1. Put `QuanLog.exe` in the folder where you want to store files.
2. Start it. No project selection is needed.
3. Type in the left editor, or use `Files` / drag files in, then click `Upload`.
4. Content is saved to today's folder. Click a file to preview; right-click to open it with the system application (the default browser for HTML files).

## Folder layout

```text
data-folder/
├─ 2026/
│  ├─ 12/
│  │  └─ 21/
│  │     ├─ 20261221.txt
│  │     └─ report.pdf
│  └─ 2026.log
└─ QuanLog.exe
```

## Run from source

Requires Python 3.15 (developed with 3.15.2) and Tkinter:

```bash
pip install charset-normalizer ttkbootstrap opencv-python pillow tkinterdnd2 markdown-it-py
python main.py
```

---

## Logo credits

Logo: [Akar Icons](https://github.com/artcoholic/akar-icons) by Artcoholic (Arturo Wibawa), MIT License.

<details>
<summary>MIT License</summary>

```text
MIT License

Copyright (c) 2020 Arturo Wibawa

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

</details>
