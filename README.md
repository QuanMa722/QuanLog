# QuanLog

<p align="center">
  <img src="icon-483135.png" alt="QuanLog logo" width="128">
</p>

<p align="center">
  <strong>Project-based daily file management for Windows</strong><br>
  Windows 项目化每日文件管理工具
</p>

[简体中文](#简体中文) | [English](#english)

---

## 简体中文

### 简介

QuanLog 是一个面向 Windows 的轻量级桌面工具，用于按项目整理每天的文字记录、文件和过程资料。它把程序运行目录下的每个普通子文件夹视为一个项目，并将上传的内容归档到该项目的“年份 / 月份 / 日期”目录中。它适合用于工作记录、资料整理、项目文档和截图归档，并提供统一的预览、搜索和打开入口。

所有数据都保存在本地；除打开 Markdown 中的外部链接时调用系统浏览器外，程序本身不需要网络连接。

### 主要功能

- **项目 / 日期 / 文件树**：自动扫描工作目录中的项目文件夹，并按项目 → 日期 → 文件组织；支持折叠、按文件名搜索和一键刷新。
- **每日文本记录**：在左侧文本框输入内容，点击 `Upload` 后，文字会带时间戳追加到当天的 `YYYYMMDD.txt`。
- **文件上传**：通过 `Files` 选择文件，或直接从资源管理器拖入；文件会复制到当前项目当天的日期目录。同名文件会自动改用 `-1`、`-2` 等后缀，避免覆盖已有文件。
- **拖放与剪贴板**：既可以把文件拖入程序，也可以把文件树中的文件拖回资源管理器；选中文件后按 `Ctrl+C` 可复制文件列表或文本。
- **多类型预览**：支持文本/代码、Markdown、图片、视频等。文本自动尝试多种编码；Markdown 支持标题、列表、表格、删除线、代码和链接；视频可在预览中播放并带音轨播放。
- **系统默认程序打开**：双击 `.txt`、图片、视频和常见文档（PDF、Office、WPS 等），会用系统默认程序打开；其他文本类文件仍在程序内预览。
- **自动刷新**：当前预览文件被外部程序修改后会自动刷新；按 `F5` 可重新扫描项目树。
- **搜索和删除**：右上角搜索框按文件名过滤，`Ctrl+F` 可快速聚焦搜索框；在文件树上按 `Delete` 可删除选中的文件。
- **操作日志**：左侧 `Log` 面板实时显示操作信息，并保存到项目的年度日志文件 `<项目>/<年份>/<年份>.log`。
- **界面适配**：支持 DPI 缩放、中英文混排字体和长文件名的省略显示。

### 使用方法

1. 将 `QuanLog.exe` 放到你希望存放项目数据的目录中。
2. 在同一个目录下新建项目文件夹，例如 `ProjectA`、`ProjectB`（名称可自行替换）。以 `.` 或 `__` 开头的文件夹以及四位年份文件夹不会显示为项目。
3. 双击 `QuanLog.exe`。在右侧文件树中点击项目名称，选中当前项目。
4. 在左侧输入文字，或选择/拖入文件，然后点击 `Upload`。内容会写入该项目当天的日期目录。
5. 单击文件可预览；双击 `txt`、图片、视频或文档可交给系统默认程序处理。

> 程序界面当前使用英文。
>
> `QuanLog.exe` 未进行代码签名，首次运行时 Windows 可能显示 SmartScreen 提示；选择“更多信息 → 仍要运行”即可。

### 项目目录结构

```text
你的根目录/
├─ ProjectA/
│  └─ 2026/
│     ├─ 12/
│     │  └─ 21/
│     │     ├─ 20261221.txt
│     │     └─ report.pdf
│     └─ 2026.log
├─ ProjectB/
└─ QuanLog.exe
```

### 从源码运行

需要 Python 3.15（本版本在 Python 3.15.2 下开发和测试）以及 Tkinter：

```bash
pip install charset-normalizer ttkbootstrap opencv-python pillow tkinterdnd2 markdown-it-py
python main.py
```

---

## English

### About

QuanLog is a lightweight Windows desktop tool for organizing daily notes, files, and project materials. It treats every normal subfolder of its working directory as a project and files uploads into a `year / month / day` structure. It is useful for work notes, reference materials, project documents, screenshots, and other everyday files, with a unified preview, search, and open workflow.

All data stays local. The application does not require a network connection; the system browser is used only when you open an external link in a Markdown preview.

### Features

- **Project / date / file tree**: Scans project folders in the working directory and displays them as project → date → file. Supports collapsing, filename search, and refresh.
- **Daily text notes**: Type in the left editor and click `Upload`; the text is appended to that day's `YYYYMMDD.txt` with a timestamp.
- **File uploads**: Pick files with `Files` or drag them in from File Explorer. Files are copied into the selected project's folder for the current date. Duplicate names get `-1`, `-2`, etc. suffixes instead of overwriting.
- **Drag, drop, and clipboard**: Files can be dropped into the app and dragged out from the file tree. Selected files can be copied with `Ctrl+C`.
- **Rich previews**: Text/code, Markdown, images, and video are previewed in-app. Text preview attempts several encodings; Markdown supports headings, lists, tables, strikethrough, code, and links; videos play with sound.
- **Open with default apps**: Double-clicking `.txt`, images, videos, and common document formats (PDF, Office, WPS, and more) opens the system default application. Other text-based files stay in the in-app preview.
- **Automatic refresh**: The current preview refreshes when the file is changed externally. `F5` rescans the project tree.
- **Search and delete**: Filter files by name from the top-right search box; `Ctrl+F` focuses it. Select a file and press `Delete` in the tree to remove it.
- **Operation log**: The left `Log` pane shows recent operations and appends them to the project's yearly log at `<project>/<year>/<year>.log`.
- **Comfortable UI**: DPI scaling, mixed English/Chinese fonts, and filename truncation are supported.

### Getting started

1. Place `QuanLog.exe` in the directory where you want project data to live.
2. Create project folders inside that directory, for example `ProjectA` or `ProjectB` (use your own names). Folders whose names start with `.` or `__`, and four-digit year folders, are ignored as projects.
3. Start `QuanLog.exe` and click a project name in the file tree on the right to select it.
4. Type in the left editor, or select/drop files, then click `Upload`. The content is written to the current date's folder for that project.
5. Click a file to preview it. Double-click `txt`, images, videos, or documents to open them in the system default application.

> The current user interface is in English.
>
> `QuanLog.exe` is not code-signed. On first launch, Windows may show a SmartScreen warning; choose **More info → Run anyway** to continue.

### Folder layout

```text
your-root/
├─ ProjectA/
│  └─ 2026/
│     ├─ 12/
│     │  └─ 21/
│     │     ├─ 20261221.txt
│     │     └─ report.pdf
│     └─ 2026.log
├─ ProjectB/
└─ QuanLog.exe
```

### Run from source

Requires Python 3.15 (developed and tested with Python 3.15.2) and Tkinter:

```bash
pip install charset-normalizer ttkbootstrap opencv-python pillow tkinterdnd2 markdown-it-py
python main.py
```

---

## Repository files / 仓库文件

| File | Description |
| --- | --- |
| `QuanLog.exe` | Ready-to-run Windows executable |
| `main.py` | Application source code |
| `icon-483135.ico` | Windows application icon |
| `icon-483135.png` | Logo preview |
| `README.md` | This documentation |

## Logo attribution / 图标来源

The QuanLog logo/icon (`icon-483135.ico` and `icon-483135.png`) comes from [Akar Icons](https://github.com/artcoholic/akar-icons), created by [Artcoholic](https://github.com/artcoholic) (Arturo Wibawa), and is used under the MIT License.

QuanLog 的 Logo/图标（`icon-483135.ico` 与 `icon-483135.png`）来源于 [Akar Icons](https://github.com/artcoholic/akar-icons)，作者为 [Artcoholic](https://github.com/artcoholic)（Arturo Wibawa），采用 MIT 许可证。

<details>
<summary>MIT License — Akar Icons</summary>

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
