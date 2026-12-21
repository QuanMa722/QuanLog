# QuanLog

<p align="center">
  <img src="icon-483135.png" alt="QuanLog logo" width="120">
</p>

<p align="center">
  <strong>Daily file management by date for Windows</strong><br>
  Windows 按日期整理文件的桌面工具
</p>

[简体中文](#简体中文) | [English](#english)

## 简体中文

### 简介

QuanLog 是一个按日期整理文件的 Windows 桌面工具。无需选择项目，输入的文字和添加的文件会保存到当天的日期目录，适合日常记录、资料收集和截图归档。

### 功能

- 文件树按日期显示，日期节点带 `📅` 图标并默认展开
- 输入文字或添加文件后点击 `Upload`，保存到当天的 `年/月/日` 目录
- 文字带时间戳追加到当天的 `YYYYMMDD.txt`
- 同名文件自动添加 `-1`、`-2` 等后缀，不覆盖原文件
- 文本/代码、Markdown、图片和视频可直接预览，视频带声音
- 双击 `txt`、图片、视频或文档，用系统默认程序打开
- 支持拖入/拖出文件、`Ctrl+C` 复制、`Delete` 删除、文件名搜索和 `F5` 刷新
- 操作日志显示在左侧，并写入 `<年份>/<年份>.log`
- 所有数据保存在本地

> 界面为英文。`QuanLog.exe` 未签名，首次运行时如出现 SmartScreen 提示，请选择“更多信息 → 仍要运行”。

### 使用方法

1. 将 `QuanLog.exe` 放入要保存数据的目录。
2. 双击启动，无需选择项目。
3. 在左侧输入文字，或点击 `Files` / 拖入文件，再点击 `Upload`。
4. 内容会写入当天日期目录。单击文件预览；双击可用系统默认程序打开。

### 目录结构

```text
档案目录/
├─ 2026/
│  ├─ 12/
│  │  └─ 21/
│  │     ├─ 20261221.txt
│  │     └─ report.pdf
│  └─ 2026.log
└─ QuanLog.exe
```

### 从源码运行

需要 Python 3.15（开发环境为 3.15.2）及 Tkinter：

```bash
pip install charset-normalizer ttkbootstrap opencv-python pillow tkinterdnd2 markdown-it-py
python main.py
```

## English

### About

QuanLog is a Windows desktop file manager organized by date. There is no project selection: text and files go into today's date folder. It is useful for daily notes, reference files, and screenshots.

### Features

- Date-based file tree with a `📅` marker and expanded date nodes
- Type text or add files, then click `Upload` to save them in today's `year/month/day` folder
- Text is appended to today's `YYYYMMDD.txt` with a timestamp
- Duplicate filenames are renamed with `-1`, `-2`, etc.
- In-app preview for text/code, Markdown, images, and video (with sound)
- Double-click `txt`, images, videos, or documents to open them with the default application
- Drag files in or out, `Ctrl+C` to copy, `Delete` to remove, filename search, and `F5` to refresh
- Operation log in the left panel and in `<year>/<year>.log` on disk
- All data stays local

> The interface is in English. `QuanLog.exe` is unsigned; if SmartScreen appears, choose **More info → Run anyway**.

### Usage

1. Put `QuanLog.exe` in the folder where you want to store files.
2. Start it. No project selection is needed.
3. Type in the left editor, or use `Files` / drag files in, then click `Upload`.
4. Content is saved to today's folder. Click a file to preview; double-click to open it with the default app.

### Folder layout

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

### Run from source

Requires Python 3.15 (developed with 3.15.2) and Tkinter:

```bash
pip install charset-normalizer ttkbootstrap opencv-python pillow tkinterdnd2 markdown-it-py
python main.py
```

---

## Logo / 图标来源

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
