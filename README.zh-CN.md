# OneNote to Obsidian 导出工具

> 当前版本：**v1.0.0** · [直接下载免安装版](https://github.com/MacTian/OneNote-to-Obsidian/releases/download/v1.0.0/OneNote-to-Obsidian.exe)

免安装 Windows 小工具，将 OneNote 桌面版笔记本完整导出为 Obsidian 兼容的 Markdown 文件，保留层级结构、图片、附件和格式。

## 下载运行

1. 下载 [OneNote-to-Obsidian.exe](https://github.com/MacTian/OneNote-to-Obsidian/releases/download/v1.0.0/OneNote-to-Obsidian.exe)
2. 直接双击运行，无需安装
3. 打开 OneNote 桌面版，并至少打开一个笔记本
4. 在工具中选择导出路径，点击“一键转换为 Obsidian”

程序会自动检测 OneNote 桌面版进程、自动化接口和已打开的笔记本。连接正常后，“一键转换”按钮才会启用。

v1.0.0 发布页：[GitHub Release](https://github.com/MacTian/OneNote-to-Obsidian/releases/tag/v1.0.0)

SHA256：

```text
177C28675FE4D94F188CDB79CA040CBB81834B1C53A8B2B2B29D45B8554EC131
```

## 功能特性

- **免安装 exe** — 单文件运行，不依赖 .NET 8 运行时
- **自动连接检测** — 实时检查 OneNote 是否启动、笔记本是否已打开
- **可视化导出** — 图形界面选择路径，显示实时进度和运行日志
- **一键转换** — 一次导出 OneNote 中当前打开的全部笔记本
- **运行提示** — 连接异常、路径错误和导出失败都会给出明确提示
- **零外部依赖** — 无需 Pandoc 或任何第三方工具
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
- PowerShell 5.1+（Windows 自带）
- .NET Framework 4.5+（Windows 自带）
- OneNote 桌面版（Microsoft 365、2016 或 2021）— **不支持** OneNote for Windows 10 (UWP)
- OneNote 必须正在运行且笔记已打开

## 快速开始

1. 下载并双击 `OneNote-to-Obsidian.exe`
2. 打开 OneNote 桌面版，确保需要导出的笔记本已加载
3. 选择导出路径
4. 点击“一键转换为 Obsidian”

程序默认保存到 `文档\Obsidian\MyKnowledge`，也可以在界面中改选 Obsidian 仓库或任意目录。

## 常见提示

- **Windows 提示“未知发布者”**：当前 exe 未做商业代码签名，可选择“更多信息”后继续运行。
- **OneNote 尚未启动**：打开桌面版 OneNote，并等待笔记本加载完成。
- **没有打开的笔记本**：在 OneNote 中至少打开一个笔记本，然后再点击“立即检测”。
- **自动化接口不可用**：等待几秒后重试；如果仍然失败，重启 OneNote。
- **检测到应用商店版 OneNote**：该版本不支持自动化导出，请使用 Microsoft 365、2016 或 2021 桌面版。

## 从源码构建

需要 Windows、.NET Framework 4.x 编译器和已安装的 OneNote 桌面版：

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

构建结果位于 `dist\OneNote-to-Obsidian.exe`。

## 使用方法

图形界面：

```text
打开 OneNote 桌面版 -> 选择导出路径 -> 一键转换为 Obsidian
```

PowerShell 脚本仍然保留，适合高级用法：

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

# 无交互模式（供图形界面或其他程序调用）
.\ExportOneNoteToObsidian.ps1 -ExportDir "D:\MyVault" -Force -NonInteractive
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
