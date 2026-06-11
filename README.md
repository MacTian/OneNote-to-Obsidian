# OneNote to Obsidian Exporter

[中文说明](README.zh-CN.md)

A zero-dependency PowerShell script that exports all OneNote notebooks to Obsidian-compatible Markdown files with full hierarchy, images, attachments, and formatting preserved.

## Features

- **Zero external dependencies** — no Pandoc, no third-party tools
- **One-click execution** — double-click `.bat` to run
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
- OneNote desktop (Microsoft 365 or 2016) — **not** OneNote for Windows 10 (UWP)
- OneNote must be running with notebooks open

## Quick Start

1. Download `ExportOneNoteToObsidian.ps1` and `OneNote-to-Obsidian.bat`
2. Place both files in the same directory
3. Open OneNote desktop and ensure all notebooks are loaded
4. Double-click `OneNote-to-Obsidian.bat`

## Usage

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
