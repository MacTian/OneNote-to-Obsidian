# OneNote to Obsidian 导出工具

零依赖的 PowerShell 脚本，将 OneNote 笔记本完整导出为 Obsidian 兼容的 Markdown 文件，保留层级结构、图片、附件和格式。

## 功能特性

- **零外部依赖** — 无需 Pandoc 或任何第三方工具
- **一键执行** — 双击 `.bat` 文件即可运行
- **Obsidian 原生格式** — YAML 前置元数据、`![[image]]` 图片语法、双向链接
- **完整内容支持** — 粗体、斜体、删除线、下划线、列表、表格、待办、标题、超链接
- **双向链接** — OneNote 内部链接自动转换为 Obsidian `[[wikilinks]]`
- **递归层级遍历** — 支持无限深度的分区组嵌套
- **完善的错误处理** — 瞬态 COM 错误自动重试，失败时优雅跳过
- **进度显示** — 实时进度条和页面计数
- **重复运行安全** — 覆盖前提示，支持可选备份
- **试运行模式** — 预览导出内容而不实际写入文件

## 系统要求

- Windows 10/11
- PowerShell 5.1+（系统自带）
- .NET Framework 4.5+（系统自带）
- OneNote 桌面版（Microsoft 365 或 2016）— **不支持** OneNote for Windows 10 (UWP)
- OneNote 必须正在运行且笔记已打开

## 快速开始

1. 下载 `ExportOneNoteToObsidian.ps1` 和 `OneNote-to-Obsidian.bat`
2. 将两个文件放在同一目录下
3. 打开 OneNote 桌面版，确保所有笔记本已加载
4. 双击 `OneNote-to-Obsidian.bat`

## 使用方法

```powershell
# 基本用法（导出到 ~/Documents/Obsidian/MyKnowledge）
.\ExportOneNoteToObsidian.ps1

# 自定义输出目录
.\ExportOneNoteToObsidian.ps1 -ExportDir "D:\MyVault"

# 预览模式（不写入文件）
.\ExportOneNoteToObsidian.ps1 -DryRun

# 跳过覆盖提示
.\ExportOneNoteToObsidian.ps1 -Force

# 覆盖前备份已有导出
.\ExportOneNoteToObsidian.ps1 -Backup

# 设置大文件阈值（MB）
.\ExportOneNoteToObsidian.ps1 -LargeFileMB 20
```

## 输出结构

```
MyKnowledge/
├── _index.md                        （目录索引）
├── _attachments/                    （超过阈值的大文件）
├── 笔记本名称/
│   ├── 分区组/
│   │   └── 分区/
│   │       ├── 页面.md
│   │       ├── 页面_assets/         （图片和附件）
│   │       │   ├── 页面_img_1.png
│   │       │   └── 页面_附件.xlsx
│   │       ├── 页面_子页面.md        （子页面扁平化命名）
│   │       └── 页面_子页面_assets/
│   └── 分区/
│       └── ...
```

## Markdown 格式

每个导出的页面包含：

```markdown
---
title: "页面标题"
created: 2024-03-15T10:30:00
modified: 2024-06-01T14:22:00
notebook: "我的笔记本"
section: "分区组/分区"
tags:
  - important
onenote-id: "{GUID}"
source: onenote
---

# 页面标题

正文内容，**粗体**、*斜体*、~~删除线~~、<u>下划线</u>

- [ ] 待办事项
- [x] 已完成

![[页面_assets/页面_img_1.png]]

[[页面_assets/附件.xlsx]]
```

## 内容映射

| OneNote | Obsidian Markdown |
|---------|-------------------|
| 粗体 | `**文字**` |
| 斜体 | `*文字*` |
| 删除线 | `~~文字~~` |
| 下划线 | `<u>文字</u>` |
| 高亮 | `==文字==` |
| 标题 1-5 | `# ` 到 `##### ` |
| 无序列表 | `- 项目` |
| 有序列表 | `1. 项目` |
| 待办未完成 | `- [ ] 项目` |
| 待办已完成 | `- [x] 项目` |
| 表格 | Markdown 表格 |
| 图片 | `![[图片.png]]` |
| 附件 | `[[文件.xlsx]]` |
| 超链接 | `[文字](url)` |
| 内部链接 | `[[页面标题]]` |
| 手写墨迹 | 占位提示 |
| 数学公式 | 占位提示 |

## 已知限制

- **不支持 OneNote UWP** — 需要带 COM API 的桌面版
- **每次完整导出** — 不支持增量/差异同步
- **大文件重复** — 同一文件附加到多个页面时会创建副本
- **标题检测** — 仅支持命名样式；字号检测默认禁用
- **内部链接** — 按页面标题匹配；重名标题可能解析错误
- **手写墨迹** — 替换为占位提示
- **数学公式** — 替换为占位提示

## 许可证

MIT
