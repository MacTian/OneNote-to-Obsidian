# OneNote to Obsidian Exporter

[中文说明](README.zh-CN.md)

> Current release: **v1.0.0** · [Download portable exe](https://github.com/MacTian/OneNote-to-Obsidian/releases/download/v1.0.0/OneNote-to-Obsidian.exe)

A portable Windows desktop tool that exports OneNote notebooks to Obsidian-compatible Markdown files with full hierarchy, images, attachments, and formatting preserved.

## Download

1. Download [OneNote-to-Obsidian.exe](https://github.com/MacTian/OneNote-to-Obsidian/releases/download/v1.0.0/OneNote-to-Obsidian.exe)
2. Double-click the exe. No installation is required.
3. Open desktop OneNote and load at least one notebook
4. Choose an export folder and click the one-click conversion button

The app automatically checks the OneNote desktop process, automation connection, and the number of opened notebooks. It shows clear guidance when OneNote is not open or no notebook is loaded.

v1.0.0 release page: [GitHub Release](https://github.com/MacTian/OneNote-to-Obsidian/releases/tag/v1.0.0)

SHA256:

```text
177C28675FE4D94F188CDB79CA040CBB81834B1C53A8B2B2B29D45B8554EC131
```

## Features

- **Portable exe** — one file, no .NET 8 runtime or installer required
- **Automatic connection detection** — monitors OneNote process and opened notebooks
- **Visual workflow** — folder picker, real-time progress, and activity log
- **One-click conversion** — exports every notebook currently opened in OneNote
- **Clear runtime guidance** — actionable messages for connection and export errors
- **Zero external dependencies** — no Pandoc, no third-party tools
- **Obsidian-native output** — YAML frontmatter, `![[image]]` syntax, wikilinks
- **Full content support** — bold, italic, strikethrough, underline, lists, tables, todos, headings, hyperlinks
- **Bidirectional links** — OneNote internal links converted to Obsidian `[[wikilinks]]`
- **Recursive hierarchy** — handles unlimited nesting depth of section groups
- **Comprehensive error handling** — retry on transient COM errors, graceful skip on failures
- **Progress reporting** — real-time progress bar with page count
- **Re-run safety** — overwrite prompt with optional backup
- **Dry-run mode** — preview what would be exported without writing files

## Requirements

- Windows 10/11
- PowerShell 5.1+ (built-in)
- .NET Framework 4.5+ (built-in)
- OneNote desktop (Microsoft 365, 2016, or 2021) — **not** OneNote for Windows 10 (UWP)
- OneNote must be running with notebooks open

## Quick Start

1. Download and double-click `OneNote-to-Obsidian.exe`
2. Open OneNote desktop and load the notebooks you want to export
3. Select the output folder
4. Click the one-click conversion button

The default output is `Documents\Obsidian\MyKnowledge`. Any Obsidian vault or output folder can be selected.

## Common Prompts

- **Windows reports an unknown publisher**: the exe is not commercially code-signed. Choose "More info" and continue if you downloaded it from this repository.
- **OneNote is not running**: open desktop OneNote and wait for the notebooks to finish loading.
- **No notebooks are open**: open at least one notebook in OneNote, then click the detect button again.
- **The automation interface is unavailable**: wait a few seconds and retry, or restart OneNote.
- **OneNote for Windows 10/11 is detected**: that version does not support automation export. Use Microsoft 365, 2016, or 2021 desktop OneNote.

## Build From Source

Requirements: Windows, .NET Framework 4.x compiler, and desktop OneNote installed.

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

The executable is written to `dist\OneNote-to-Obsidian.exe`.

## Usage

Desktop app:

```text
Open desktop OneNote -> choose output folder -> one-click convert
```

The original PowerShell engine remains available for advanced usage:

```powershell
# Basic usage (exports to ~/Documents/Obsidian/MyKnowledge)
.\ExportOneNoteToObsidian.ps1

# Custom output directory
.\ExportOneNoteToObsidian.ps1 -ExportDir "D:\MyVault"

# Preview without writing files
.\ExportOneNoteToObsidian.ps1 -DryRun

# Skip overwrite prompt
.\ExportOneNoteToObsidian.ps1 -Force

# Backup existing export before overwriting
.\ExportOneNoteToObsidian.ps1 -Backup

# Set large file threshold (MB)
.\ExportOneNoteToObsidian.ps1 -LargeFileMB 20

# Non-interactive mode used by the desktop app
.\ExportOneNoteToObsidian.ps1 -ExportDir "D:\MyVault" -Force -NonInteractive
```

## Output Structure

```
MyKnowledge/
├── _index.md                        (Table of contents)
├── _attachments/                    (Large files > threshold)
├── NotebookName/
│   ├── SectionGroup/
│   │   └── Section/
│   │       ├── Page.md
│   │       ├── Page_assets/         (Images & attachments)
│   │       │   ├── Page_img_1.png
│   │       │   └── Page_file.xlsx
│   │       ├── Page_SubPage.md      (Sub-pages flattened)
│   │       └── Page_SubPage_assets/
│   └── Section/
│       └── ...
```

## Markdown Format

Each exported page includes:

```markdown
---
title: "Page Title"
created: 2024-03-15T10:30:00
modified: 2024-06-01T14:22:00
notebook: "My Notebook"
section: "SectionGroup/Section"
tags:
  - important
onenote-id: "{GUID}"
source: onenote
---

# Page Title

Content with **bold**, *italic*, ~~strikethrough~~, <u>underline</u>

- [ ] Todo item
- [x] Completed item

![[Page_assets/Page_img_1.png]]

[[Page_assets/attachment.xlsx]]
```

## Content Mapping

| OneNote | Obsidian Markdown |
|---------|-------------------|
| Bold | `**text**` |
| Italic | `*text*` |
| Strikethrough | `~~text~~` |
| Underline | `<u>text</u>` |
| Highlight | `==text==` |
| Heading 1-5 | `# ` to `##### ` |
| Bullet list | `- item` |
| Numbered list | `1. item` |
| Todo unchecked | `- [ ] item` |
| Todo checked | `- [x] item` |
| Table | Markdown table |
| Image | `![[image.png]]` |
| Attachment | `[[file.xlsx]]` |
| URL link | `[text](url)` |
| Internal link | `[[PageName]]` |
| Ink/Handwriting | Callout placeholder |
| Equation | Callout placeholder |

## Known Limitations

- **OneNote UWP not supported** — requires desktop version with COM API
- **Full export each run** — no incremental/differential sync
- **Large file duplication** — same file attached to multiple pages creates copies
- **Heading detection** — named styles only; font-size fallback disabled by default
- **Internal links** — matched by page title; duplicate titles may resolve incorrectly
- **Ink/handwriting** — replaced with placeholder callout
- **Math equations** — replaced with placeholder callout

## License

MIT
