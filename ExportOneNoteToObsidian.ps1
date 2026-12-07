<#
.SYNOPSIS
    Exports OneNote notebooks to Obsidian-compatible Markdown files.
.DESCRIPTION
    Connects to OneNote COM API, reads all notebooks, and exports pages
    as Markdown files with YAML frontmatter, images, attachments, and formatting.
.PARAMETER ExportDir
    Output directory for exported files. Default: $env:USERPROFILE\Documents\Obsidian\MyKnowledge
.PARAMETER LargeFileMB
    Files larger than this (MB) go to _attachments/ at vault root. Default: 10
.PARAMETER Force
    Skip overwrite prompt. Default: false
.PARAMETER Backup
    Backup existing export before overwriting. Default: false
.PARAMETER DryRun
    Walk hierarchy and report counts without writing files. Default: false
.PARAMETER NonInteractive
    Suppress console prompts and emit machine-readable progress events.
#>
param(
    [string]$ExportDir,
    [int]$LargeFileMB,
    [switch]$Force,
    [switch]$Backup,
    [switch]$DryRun,
    [switch]$NonInteractive
)

$ErrorActionPreference = "Continue"

try {
    [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
} catch {
    # Console encoding is not available in every host.
}

# ============================================================
# CONFIGURATION
# ============================================================

$Config = @{
    ExportDir             = if ($ExportDir) { $ExportDir } else { "$env:USERPROFILE\Documents\Obsidian\MyKnowledge" }
    LargeFileMB           = if ($LargeFileMB) { $LargeFileMB } else { 10 }
    EnableHeadingFallback = $false
    HeadingThresholds     = @{ H2 = 18; H3 = 16; H4 = 14 }
    Overwrite             = $null
    Backup                = $Backup.IsPresent
    Force                 = $Force.IsPresent
    DryRun                = $DryRun.IsPresent
    NonInteractive        = $NonInteractive.IsPresent
}

# Stats tracking
$Script:Stats = @{
    Notebooks     = 0
    SectionGroups = 0
    Sections      = 0
    Pages         = 0
    SubPages      = 0
    Success       = 0
    Failed        = 0
    Skipped       = 0
    Images        = 0
    Attachments   = 0
    TotalBytes    = 0
    FailedPages   = [System.Collections.ArrayList]::new()
    StartTime     = Get-Date
}

# Ctrl+C flag
$Script:CancelRequested = $false

# Page title → relative .md path mapping (for bidirectional links)
$Script:PageMapping = @{}
# Page ID → relative .md path mapping (for precise link resolution)
$Script:PageIdMapping = @{}
# Track exported page IDs to prevent duplicates
$Script:ExportedPageIds = [System.Collections.Generic.HashSet[string]]::new()

# XML namespace (will be detected at runtime)
$Script:XmlNamespace = "http://schemas.microsoft.com/office/onenote/2013/onenote"

# ============================================================
# UTILITY FUNCTIONS
# ============================================================

function Safe-FileName {
    param([string]$Name, [int]$MaxLength = 50)
    $safe = $Name -replace '[\\/:*?"<>|]', '_'
    $safe = $safe.Trim(' .')
    if ($safe.Length -gt $MaxLength) { $safe = $safe.Substring(0, $MaxLength) }
    if ($safe -eq "") { $safe = "_unnamed_" }
    return $safe
}

function Ensure-Dir {
    param([string]$Path)
    if (!(Test-Path -LiteralPath $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
    return $Path
}

function Unique-Path {
    param([string]$Path)
    if (!(Test-Path -LiteralPath $Path)) { return $Path }
    $dir = Split-Path $Path -Parent
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $ext = [System.IO.Path]::GetExtension($Path)
    $counter = 2
    do {
        $newPath = Join-Path $dir "$base`_$counter$ext"
        $counter++
    } while (Test-Path -LiteralPath $newPath)
    return $newPath
}

function Decode-XmlEntities {
    param([string]$Text)
    if (!$Text) { return "" }
    return [System.Net.WebUtility]::HtmlDecode($Text)
}

function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $color = switch ($Level) {
        "ERROR"   { "Red" }
        "WARN"    { "Yellow" }
        "SUCCESS" { "Green" }
        default   { "White" }
    }
    Write-Host "  [$Level] $Message" -ForegroundColor $color
}

function Write-GuiEvent {
    param([string]$Name, [string]$Value = "")
    if ($Config.NonInteractive) {
        [Console]::Out.WriteLine("@@OTO|$Name|$Value")
        [Console]::Out.Flush()
    }
}

function Pause-IfInteractive {
    if (!$Config.NonInteractive) {
        Read-Host "Press Enter to exit" | Out-Null
    }
}

# ============================================================
# COM CONNECTION
# ============================================================

function Connect-OneNote {
    $transientErrors = @(
        0x80010001,  # RPC_E_CALL_REJECTED
        0x8001010A   # RPC_E_SERVERCALL_RETRYLATER
    )
    $permanentErrors = @(
        0x80040154,  # CLASS_NOT_REGISTERED
        0x800401E3   # MK_E_UNAVAILABLE
    )

    $maxRetries = 3
    for ($attempt = 1; $attempt -le $maxRetries; $attempt++) {
        try {
            $app = New-Object -ComObject OneNote.Application
            Write-Log "Connected to OneNote (attempt $attempt)" "SUCCESS"
            return $app
        } catch {
            $hr = $_.Exception.InnerException.HResult
            if ($hr -eq 0) { $hr = $_.Exception.HResult }

            if ($permanentErrors -contains $hr) {
                Write-Log "Permanent COM error (0x$($hr.ToString('X'))). Is OneNote desktop installed?" "ERROR"
                return $null
            }
            if ($transientErrors -contains $hr -and $attempt -lt $maxRetries) {
                Write-Log "Transient COM error, retrying in 2s..." "WARN"
                Start-Sleep -Seconds 2
                continue
            }
            Write-Log "COM connection failed: $($_.Exception.Message)" "ERROR"
            return $null
        }
    }
    return $null
}

function Test-Environment {
    $process = Get-Process ONENOTE -ErrorAction SilentlyContinue
    if (!$process) {
        $uwp = Get-Process OneNote -ErrorAction SilentlyContinue
        if ($uwp) {
            Write-Log "Detected OneNote for Windows 10 (UWP). COM API not available." "ERROR"
            Write-Log "Please install OneNote desktop (Microsoft 365 or 2016)." "ERROR"
        } else {
            Write-Log "OneNote is not running. Please open OneNote desktop first." "ERROR"
        }
        return $false
    }
    return $true
}

# Register Ctrl+C handler (may not be available in all hosts)
try {
    [Console]::CancelKeyPress.Add({
        param($sender, $e)
        $e.Cancel = $true
        $Script:CancelRequested = $true
        Write-Host ""
        Write-Log "Cancellation requested. Finishing current page..." "WARN"
    })
} catch {
    # Handler not available in this host - normal Ctrl+C still works
}

# ============================================================
# HIERARCHY TRAVERSAL
# ============================================================

function Read-Hierarchy {
    param($OneNoteApp)

    [xml]$xml = ""
    try {
        $OneNoteApp.GetHierarchy("", 4, [ref]$xml)  # 4 = hsPages (includes pages)
    } catch {
        # Try 2010 namespace
        $Script:XmlNamespace = "http://schemas.microsoft.com/office/onenote/2010/onenote"
        try {
            $OneNoteApp.GetHierarchy("", 4, [ref]$xml)
        } catch {
            Write-Log "Failed to read hierarchy: $($_.Exception.Message)" "ERROR"
            return $null
        }
    }

    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $ns.AddNamespace("one", $Script:XmlNamespace)
    return @{ Xml = $xml; Ns = $ns }
}

function Get-SafePageName {
    param($PageNode, $Ns, $ParentPrefix = "")

    $rawName = Decode-XmlEntities $PageNode.Name
    $safeName = Safe-FileName $rawName

    if ($ParentPrefix) {
        $fullName = "${ParentPrefix}_${safeName}"
        if ($fullName.Length -gt 100) {
            $fullName = $fullName.Substring(0, 100)
        }
        return $fullName
    }
    return $safeName
}

function Enumerate-Pages {
    param($SectionNode, $Ns, $ParentPrefix = "")

    $pages = [System.Collections.ArrayList]::new()

    foreach ($child in $SectionNode.ChildNodes) {
        if ($child.LocalName -ne "Page") { continue }

        # Skip deleted/recycled pages
        $isDeleted = $child.GetAttribute("isInRecycleBin")
        if ($isDeleted -eq "true") {
            $Script:Stats.Skipped++
            continue
        }

        $pageName = Get-SafePageName $child $Ns $ParentPrefix
        $pages.Add(@{
            Node = $child
            Name = $pageName
            Id   = $child.ID
        }) | Out-Null

        # Recurse into sub-pages
        $subPages = Enumerate-Pages $child $Ns $pageName
        foreach ($sp in $subPages) {
            $pages.Add($sp) | Out-Null
        }
    }

    return $pages
}

function Export-Section {
    param($SectionNode, $Ns, $NotebookDir, $SectionPath = "")

    $secName = Safe-FileName (Decode-XmlEntities $SectionNode.Name)
    $secDir = Ensure-Dir (Join-Path $NotebookDir $secName)

    if (!$SectionPath) {
        $SectionPath = Decode-XmlEntities $SectionNode.Name
    }

    $pages = Enumerate-Pages $SectionNode $Ns
    $Script:Stats.Sections++

    return @{
        Dir      = $secDir
        Path     = $SectionPath
        Pages    = $pages
        SecName  = Decode-XmlEntities $SectionNode.Name
    }
}

function Export-SectionGroup {
    param($GroupNode, $Ns, $NotebookDir, $ParentPath = "")

    $groupName = Safe-FileName (Decode-XmlEntities $GroupNode.Name)
    $groupDir = Ensure-Dir (Join-Path $NotebookDir $groupName)
    $groupPath = if ($ParentPath) { "$ParentPath/$(Decode-XmlEntities $GroupNode.Name)" } else { Decode-XmlEntities $GroupNode.Name }

    $Script:Stats.SectionGroups++

    $results = [System.Collections.ArrayList]::new()

    foreach ($child in $GroupNode.ChildNodes) {
        if ($child.LocalName -eq "Section") {
            $secPath = "$groupPath/$(Decode-XmlEntities $child.Name)"
            $result = Export-Section $child $Ns $groupDir $secPath
            $results.Add($result) | Out-Null
        }
        elseif ($child.LocalName -eq "SectionGroup") {
            $subResults = Export-SectionGroup $child $Ns $groupDir $groupPath
            foreach ($r in $subResults) {
                $results.Add($r) | Out-Null
            }
        }
    }

    return $results
}

function Show-DryRunNode {
    param($Node, $Ns, [int]$Depth = 0, [ref]$TotalPages)

    $indent = "  " * $Depth

    if ($Node.LocalName -eq "Section") {
        $pages = Enumerate-Pages $Node $Ns
        Write-Host "${indent}Section: $(Decode-XmlEntities $Node.Name) ($($pages.Count) pages)" -ForegroundColor White
        $TotalPages.Value += $pages.Count
    }
    elseif ($Node.LocalName -eq "SectionGroup") {
        Write-Host "${indent}SectionGroup: $(Decode-XmlEntities $Node.Name)" -ForegroundColor Yellow
        foreach ($child in $Node.ChildNodes) {
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                Show-DryRunNode $child $Ns ($Depth + 1) $TotalPages
            }
        }
    }
}

function Show-DryRunReport {
    param($Hierarchy)

    $ns = $Hierarchy.Ns
    $notebooks = $Hierarchy.Xml.SelectNodes("//one:Notebook", $ns)

    Write-Host ""
    Write-Host "=== DRY RUN REPORT ===" -ForegroundColor Yellow
    Write-Host ""

    $totalPages = 0

    foreach ($nb in $notebooks) {
        $nbName = Decode-XmlEntities $nb.Name
        Write-Host "Notebook: $nbName" -ForegroundColor Cyan

        foreach ($child in $nb.ChildNodes) {
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                Show-DryRunNode $child $ns 1 ([ref]$totalPages)
            }
        }
    }

    Write-Host ""
    Write-Host "Total: $($notebooks.Count) notebooks, $totalPages pages" -ForegroundColor Green
    Write-Host "Output: $($Config.ExportDir)" -ForegroundColor Cyan
}

function Build-PageMappingRecursive {
    param($Node, $Ns, $PathPrefix)

    if ($Node.LocalName -eq "Section") {
        $secName = Safe-FileName (Decode-XmlEntities $Node.Name)
        $pages = Enumerate-Pages $Node $Ns
        foreach ($page in $pages) {
            $relPath = "$PathPrefix/$secName/$($page.Name).md"
            $title = Decode-XmlEntities $page.Node.Name
            $Script:PageMapping[$title] = $relPath
            $Script:PageIdMapping[$page.Id] = $relPath
        }
    }
    elseif ($Node.LocalName -eq "SectionGroup") {
        $groupName = Safe-FileName (Decode-XmlEntities $Node.Name)
        $newPrefix = "$PathPrefix/$groupName"
        foreach ($child in $Node.ChildNodes) {
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                Build-PageMappingRecursive $child $Ns $newPrefix
            }
        }
    }
}

function Build-PageMapping {
    param($Hierarchy)

    $ns = $Hierarchy.Ns
    $notebooks = $Hierarchy.Xml.SelectNodes("//one:Notebook", $ns)

    foreach ($nb in $notebooks) {
        $nbName = Safe-FileName (Decode-XmlEntities $nb.Name)
        foreach ($child in $nb.ChildNodes) {
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                Build-PageMappingRecursive $child $ns $nbName
            }
        }
    }

    Write-Log "Built page mapping: $($Script:PageMapping.Count) pages" "SUCCESS"
}

# ============================================================
# CONTENT EXTRACTION
# ============================================================

function Extract-Metadata {
    param($PageNode, $PageXml, $Ns, $SectionPath, $NotebookName)

    $pageName = Decode-XmlEntities $PageNode.Name

    $created = $PageNode.GetAttribute("dateTime")
    $modified = $PageNode.GetAttribute("lastModifiedTime")
    $pageId = $PageNode.ID

    # Extract tags from OE elements
    $tags = [System.Collections.ArrayList]::new()
    $tagElements = $PageXml.SelectNodes("//one:Tag", $Ns)
    foreach ($tag in $tagElements) {
        $tagType = $tag.GetAttribute("index")
        if ($tagType -and $tagType -ne "0") {
            $tagName = switch ($tagType) {
                "1" { "important" }
                "2" { "question" }
                "3" { "todo" }
                default { "tag-$tagType" }
            }
            if ($tags -notcontains $tagName) {
                $tags.Add($tagName) | Out-Null
            }
        }
    }

    # Build YAML frontmatter
    $yaml = "---`n"
    $yaml += "title: `"$pageName`"`n"
    if ($created) { $yaml += "created: $created`n" }
    if ($modified) { $yaml += "modified: $modified`n" }
    $yaml += "notebook: `"$NotebookName`"`n"
    $yaml += "section: `"$SectionPath`"`n"
    if ($tags.Count -gt 0) {
        $yaml += "tags:`n"
        foreach ($t in $tags) {
            $yaml += "  - $t`n"
        }
    }
    $yaml += "onenote-id: `"$pageId`"`n"
    $yaml += "source: onenote`n"
    $yaml += "---`n`n"

    return $yaml
}

function Format-TextElement {
    param($TextNode, $Ns)

    $text = $TextNode.InnerText
    if (!$text -or $text.Trim() -eq "") { return "" }

    $text = Decode-XmlEntities $text

    # Check CDATA formatting (OneNote embeds HTML tags in CDATA)
    $cdata = $TextNode.InnerXml

    $isBold = $cdata -match '<b>' -or $cdata -match 'font-weight:\s*bold'
    $isItalic = $cdata -match '<i>' -or $cdata -match 'font-style:\s*italic'
    $isStrike = $cdata -match '<strike>' -or $cdata -match 'text-decoration:\s*line-through'
    $isUnderline = $cdata -match '<u>' -or $cdata -match 'text-decoration:\s*underline'
    $isSuperscript = $cdata -match '<sup>'
    $isSubscript = $cdata -match '<sub>'

    if ($isBold) { $text = "**$text**" }
    if ($isItalic) { $text = "*$text*" }
    if ($isStrike) { $text = "~~$text~~" }
    if ($isUnderline) { $text = "<u>$text</u>" }
    if ($isSuperscript) { $text = "<sup>$text</sup>" }
    if ($isSubscript) { $text = "<sub>$text</sub>" }

    return $text
}

function Detect-Heading {
    param($OeNode, $Ns)

    $style = $OeNode.GetAttribute("style")
    if ($style) {
        if ($style -match 'Heading\s*1') { return "# " }
        if ($style -match 'Heading\s*2') { return "## " }
        if ($style -match 'Heading\s*3') { return "### " }
        if ($style -match 'Heading\s*4') { return "#### " }
        if ($style -match 'Heading\s*5') { return "##### " }
    }

    # Font-size fallback (disabled by default)
    if ($Config.EnableHeadingFallback) {
        $textNode = $OeNode.SelectSingleNode("./one:T", $Ns)
        if ($textNode) {
            $nodeStyle = $textNode.GetAttribute("style")
            if ($nodeStyle -and $nodeStyle -match 'font-size:\s*(\d+(?:\.\d+)?)\s*pt') {
                $pt = [double]$Matches[1]
                $thresholds = $Config.HeadingThresholds
                if ($pt -ge $thresholds.H2) { return "## " }
                if ($pt -ge $thresholds.H3) { return "### " }
                if ($pt -ge $thresholds.H4) { return "#### " }
            }
        }
    }

    return $null
}

function Convert-List {
    param($ListNode, $Ns, $Indent = 0)

    $lines = [System.Collections.ArrayList]::new()
    $prefix = "  " * $Indent
    $isNumbered = $ListNode.GetAttribute("number") -ne ""

    $itemIndex = 0
    foreach ($child in $ListNode.ChildNodes) {
        if ($child.LocalName -ne "OE") { continue }
        $itemIndex++

        $text = ""
        foreach ($tn in $child.SelectNodes("./one:T", $Ns)) {
            $text += Format-TextElement $tn $Ns
        }

        # Check for todo tag
        $tag = $child.SelectSingleNode("./one:Tag", $Ns)
        if ($tag) {
            $tagIndex = $tag.GetAttribute("index")
            if ($tagIndex -eq "0") {
                $lines.Add("$prefix- [ ] $text") | Out-Null
                continue
            } elseif ($tag.GetAttribute("completed") -eq "true") {
                $lines.Add("$prefix- [x] $text") | Out-Null
                continue
            }
        }

        if ($isNumbered) {
            $lines.Add("$prefix$itemIndex. $text") | Out-Null
        } else {
            $lines.Add("$prefix- $text") | Out-Null
        }

        # Check for nested lists
        foreach ($subChild in $child.ChildNodes) {
            if ($subChild.LocalName -eq "List") {
                $nested = Convert-List $subChild $Ns ($Indent + 1)
                foreach ($nl in $nested) {
                    $lines.Add($nl) | Out-Null
                }
            }
        }
    }

    return $lines
}

function Convert-Table {
    param($TableNode, $Ns)

    $rows = [System.Collections.ArrayList]::new()

    foreach ($tr in $TableNode.SelectNodes(".//one:Tr", $Ns)) {
        $cells = [System.Collections.ArrayList]::new()
        foreach ($td in $tr.SelectNodes("./one:Cell", $Ns)) {
            $cellText = ""
            foreach ($oe in $td.SelectNodes("./one:OE", $Ns)) {
                foreach ($tn in $oe.SelectNodes("./one:T", $Ns)) {
                    $cellText += Format-TextElement $tn $Ns
                }
            }
            $cells.Add($cellText.Trim()) | Out-Null
        }
        $rows.Add($cells) | Out-Null
    }

    if ($rows.Count -eq 0) { return @() }

    $lines = [System.Collections.ArrayList]::new()

    # Header row
    $header = "| " + ($rows[0] -join " | ") + " |"
    $lines.Add($header) | Out-Null

    # Separator
    $sepCells = $rows[0] | ForEach-Object { "---" }
    $separator = "| " + ($sepCells -join " | ") + " |"
    $lines.Add($separator) | Out-Null

    # Data rows
    for ($i = 1; $i -lt $rows.Count; $i++) {
        $row = "| " + ($rows[$i] -join " | ") + " |"
        $lines.Add($row) | Out-Null
    }

    return $lines
}

function Extract-Tags {
    param($OeNode, $Ns)

    $tag = $OeNode.SelectSingleNode("./one:Tag", $Ns)
    if (!$tag) { return $null }

    $tagIndex = $tag.GetAttribute("index")
    $completed = $tag.GetAttribute("completed")

    if ($tagIndex -eq "0") {
        if ($completed -eq "true") {
            return @{ Type = "todo"; Checked = $true }
        } else {
            return @{ Type = "todo"; Checked = $false }
        }
    }

    $tagName = switch ($tagIndex) {
        "1" { "important" }
        "2" { "question" }
        default { "tag-$tagIndex" }
    }

    return @{ Type = "tag"; Name = $tagName }
}

function Save-MediaFile {
    param(
        [string]$Base64Data,
        [string]$FileName,
        [string]$AssetsDir,
        [string]$PageName,
        [string]$MediaType
    )

    if (!$Base64Data -or $Base64Data.Trim() -eq "") { return $null }

    try {
        $bytes = [System.Convert]::FromBase64String($Base64Data)
        $Script:Stats.TotalBytes += $bytes.Length

        $sizeMB = $bytes.Length / 1MB
        $isLarge = $sizeMB -ge $Config.LargeFileMB

        if ($isLarge) {
            $attachDir = Ensure-Dir (Join-Path $Config.ExportDir "_attachments")
            $safeName = Safe-FileName "${PageName}_${FileName}"
            $filePath = Unique-Path (Join-Path $attachDir $safeName)
            [System.IO.File]::WriteAllBytes($filePath, $bytes)
            $Script:Stats.Attachments++
            $relPath = "_attachments/$(Split-Path $filePath -Leaf)"
            return $relPath
        }

        $safeName = Safe-FileName "${PageName}_${FileName}"
        $filePath = Unique-Path (Join-Path $AssetsDir $safeName)
        [System.IO.File]::WriteAllBytes($filePath, $bytes)

        if ($MediaType -eq "img") {
            $Script:Stats.Images++
        } else {
            $Script:Stats.Attachments++
        }

        $relPath = "$(Split-Path $AssetsDir -Leaf)/$(Split-Path $filePath -Leaf)"
        return $relPath
    } catch {
        Write-Log "Failed to save $FileName : $($_.Exception.Message)" "WARN"
        return $null
    }
}

function Extract-Images {
    param($OeNode, $Ns, $AssetsDir, $PageName, [ref]$ImageCount)

    $lines = [System.Collections.ArrayList]::new()

    foreach ($img in $OeNode.SelectNodes("./one:Image", $Ns)) {
        $data = $img.SelectSingleNode("./one:Data", $Ns)
        if (!$data -or !$data.InnerText) { continue }

        $ImageCount.Value++
        $imgNum = $ImageCount.Value

        $format = $img.GetAttribute("format")
        $ext = switch -Regex ($format) {
            "jpeg|jpg" { ".jpg" }
            "png"      { ".png" }
            "gif"      { ".gif" }
            "bmp"      { ".bmp" }
            default    { ".png" }
        }

        $fileName = "img_$imgNum$ext"
        $savedPath = Save-MediaFile $data.InnerText $fileName $AssetsDir $PageName "img"

        if ($savedPath) {
            $lines.Add("![$fileName]($savedPath)") | Out-Null
        } else {
            $lines.Add("> [!warning] 图片提取失败") | Out-Null
        }
    }

    return $lines
}

function Extract-Attachments {
    param($OeNode, $Ns, $AssetsDir, $PageName)

    $lines = [System.Collections.ArrayList]::new()

    # File attachments
    foreach ($file in $OeNode.SelectNodes("./one:File", $Ns)) {
        $fileName = $file.GetAttribute("preferredName")
        if (!$fileName) { $fileName = "attachment" }
        $data = $file.SelectSingleNode("./one:Data", $Ns)

        if ($data -and $data.InnerText) {
            $savedPath = Save-MediaFile $data.InnerText $fileName $AssetsDir $PageName "file"
            if ($savedPath) {
                $lines.Add("[[$savedPath|$fileName]]") | Out-Null
            } else {
                $lines.Add("> [!warning] 附件提取失败: $fileName") | Out-Null
            }
        }
    }

    # Media files (video/audio)
    foreach ($media in $OeNode.SelectNodes("./one:MediaFile", $Ns)) {
        $mediaName = $media.GetAttribute("preferredName")
        if (!$mediaName) { $mediaName = "media" }
        $data = $media.SelectSingleNode("./one:Data", $Ns)

        if ($data -and $data.InnerText) {
            $savedPath = Save-MediaFile $data.InnerText $mediaName $AssetsDir $PageName "media"
            if ($savedPath) {
                $lines.Add("[[$savedPath|$mediaName]]") | Out-Null
            } else {
                $lines.Add("> [!warning] 媒体提取失败: $mediaName") | Out-Null
            }
        }
    }

    # Ink/handwriting placeholder
    if ($OeNode.SelectNodes("./one:Ink", $Ns).Count -gt 0) {
        $lines.Add("> [!note] 手写墨迹 - 请在 OneNote 中查看") | Out-Null
    }

    # Equation placeholder
    if ($OeNode.SelectNodes("./one:Equation", $Ns).Count -gt 0) {
        $lines.Add("> [!note] 数学公式 - 请在 OneNote 中查看") | Out-Null
    }

    return $lines
}

function Extract-Hyperlinks {
    param($OeNode, $Ns, $TextContent, $CurrentPagePath)

    foreach ($link in $OeNode.SelectNodes(".//one:Hyperlink", $Ns)) {
        $url = $link.GetAttribute("href")
        $displayText = $link.InnerText

        if (!$displayText) { $displayText = $url }

        if ($url -and $url.StartsWith("http")) {
            $displayText = Decode-XmlEntities $displayText
            $TextContent = $TextContent.Replace($displayText, "[$displayText]($url)")
        }
        elseif ($url -and $url -match 'onenote:#(.+)') {
            $pageTitle = Decode-XmlEntities $Matches[1]

            # Try to extract page-id from URL for precise matching
            $targetPath = $null
            if ($url -match 'page-id=([^&]+)') {
                $pageId = [System.Web.HttpUtility]::UrlDecode($Matches[1])
                if ($Script:PageIdMapping.ContainsKey($pageId)) {
                    $targetPath = $Script:PageIdMapping[$pageId]
                }
            }

            # Fall back to title-based matching
            if (!$targetPath -and $Script:PageMapping.ContainsKey($pageTitle)) {
                $targetPath = $Script:PageMapping[$pageTitle]
            }

            if ($targetPath) {
                # Compute relative path from current page to target
                $currentDir = Split-Path $CurrentPagePath -Parent
                $relPath = Get-RelativePath $currentDir $targetPath
                # Remove .md extension for Obsidian wikilink
                $relPathNoExt = [System.IO.Path]::ChangeExtension($relPath, $null)
                $TextContent = $TextContent.Replace($displayText, "[[$relPathNoExt|$displayText]]")
            } else {
                # Target not found - use simple wikilink by title
                $TextContent = $TextContent.Replace($displayText, "[[$pageTitle]]")
            }
        }
    }

    return $TextContent
}

function Get-RelativePath {
    param([string]$From, [string]$To)

    # Simple relative path computation
    $fromParts = $From -split '[/\\]'
    $toParts = $To -split '[/\\]'

    # Find common prefix length
    $commonLen = 0
    $maxLen = [math]::Min($fromParts.Length, $toParts.Length)
    for ($i = 0; $i -lt $maxLen; $i++) {
        if ($fromParts[$i] -eq $toParts[$i]) {
            $commonLen++
        } else {
            break
        }
    }

    # Build relative path
    $result = ""
    $upCount = $fromParts.Length - $commonLen
    for ($i = 0; $i -lt $upCount; $i++) {
        $result += "../"
    }
    for ($i = $commonLen; $i -lt $toParts.Length; $i++) {
        if ($result) { $result += "/" }
        $result += $toParts[$i]
    }

    if (!$result) { $result = Split-Path $To -Leaf }
    return $result
}

# ============================================================
# PAGE EXPORT
# ============================================================

function Export-Page {
    param(
        $PageNode,
        [string]$SectionDir,
        [string]$SectionPath,
        [string]$NotebookName,
        [string]$PageName,
        $Ns
    )

    $pageId = $PageNode.ID

    # Skip if already exported (prevents duplicates from hierarchy traversal)
    if (!$Script:ExportedPageIds.Add($pageId)) {
        return
    }

    # Create assets directory
    $assetsName = "${PageName}_assets"
    $assetsDir = Ensure-Dir (Join-Path $SectionDir $assetsName)

    # Get page content
    try {
        [xml]$pageXml = ""
        $OneNote.GetPageContent($pageId, [ref]$pageXml, 7)  # 7 = piBasic + piBinaryData
    } catch {
        $Script:Stats.Failed++
        $Script:Stats.FailedPages.Add(@{
            Page = $PageName
            Error = $_.Exception.Message
        }) | Out-Null
        Write-Log "Failed: $PageName - $($_.Exception.Message)" "ERROR"
        return
    }

    $pageNs = New-Object System.Xml.XmlNamespaceManager($pageXml.NameTable)
    $pageNs.AddNamespace("one", $Script:XmlNamespace)

    # Extract metadata
    $frontmatter = Extract-Metadata $PageNode $pageXml $pageNs $SectionPath $NotebookName

    # Process content
    $contentLines = [System.Collections.ArrayList]::new()
    $imageCount = 0

    # Add page title as H1
    $title = Decode-XmlEntities $PageNode.Name
    $contentLines.Add("# $title") | Out-Null
    $contentLines.Add("") | Out-Null

    # Walk OE elements
    $oeElements = $pageXml.SelectNodes("//one:OE", $pageNs)
    foreach ($oe in $oeElements) {
        # Check for table first
        $table = $oe.SelectSingleNode("./one:Table", $pageNs)
        if ($table) {
            $tableLines = Convert-Table $table $pageNs
            foreach ($line in $tableLines) {
                $contentLines.Add($line) | Out-Null
            }
            $contentLines.Add("") | Out-Null
            continue
        }

        # Check for list
        $list = $oe.SelectSingleNode("./one:List", $pageNs)
        if ($list) {
            $listLines = Convert-List $list $pageNs
            foreach ($line in $listLines) {
                $contentLines.Add($line) | Out-Null
            }
            $contentLines.Add("") | Out-Null
            continue
        }

        # Check for tag (todo)
        $tagResult = Extract-Tags $oe $pageNs
        if ($tagResult -and $tagResult.Type -eq "todo") {
            $text = ""
            foreach ($tn in $oe.SelectNodes("./one:T", $pageNs)) {
                $text += Format-TextElement $tn $pageNs
            }
            if ($tagResult.Checked) {
                $contentLines.Add("- [x] $text") | Out-Null
            } else {
                $contentLines.Add("- [ ] $text") | Out-Null
            }
            continue
        }

        # Check for images
        $imgLines = Extract-Images $oe $pageNs $assetsDir $PageName ([ref]$imageCount)
        if ($imgLines.Count -gt 0) {
            foreach ($line in $imgLines) {
                $contentLines.Add($line) | Out-Null
            }
            $contentLines.Add("") | Out-Null
            continue
        }

        # Check for attachments/media
        $attachLines = Extract-Attachments $oe $pageNs $assetsDir $PageName
        if ($attachLines.Count -gt 0) {
            foreach ($line in $attachLines) {
                $contentLines.Add($line) | Out-Null
            }
            $contentLines.Add("") | Out-Null
            continue
        }

        # Check for heading
        $headingPrefix = Detect-Heading $oe $pageNs

        # Extract text
        $text = ""
        foreach ($tn in $oe.SelectNodes("./one:T", $pageNs)) {
            $text += Format-TextElement $tn $pageNs
        }

        if ($text.Trim() -ne "") {
            # Compute current page path relative to export dir for link resolution
            $currentPageRelPath = $SectionDir.Replace($Config.ExportDir, "").TrimStart('\', '/') + "/$PageName.md"
            $text = Extract-Hyperlinks $oe $pageNs $text $currentPageRelPath
            if ($headingPrefix) {
                $contentLines.Add("$headingPrefix$text") | Out-Null
            } else {
                $contentLines.Add($text) | Out-Null
            }
        }
    }

    # Build final markdown
    $markdown = $frontmatter
    foreach ($line in $contentLines) {
        $markdown += "$line`n"
    }

    # Write file
    if (!$Config.DryRun) {
        $mdFile = Join-Path $SectionDir "$PageName.md"
        $mdFile = Unique-Path $mdFile
        [System.IO.File]::WriteAllText($mdFile, $markdown, [System.Text.UTF8Encoding]::new($false))
    }

    $Script:Stats.Success++
}

# ============================================================
# FULL EXPORT LOOP
# ============================================================

function Count-PagesRecursive {
    param($Node, $Ns)

    if ($Node.LocalName -eq "Section") {
        return (Enumerate-Pages $Node $Ns).Count
    }
    elseif ($Node.LocalName -eq "SectionGroup") {
        $count = 0
        foreach ($child in $Node.ChildNodes) {
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                $count += Count-PagesRecursive $child $Ns
            }
        }
        return $count
    }
    return 0
}

function Export-NodeRecursive {
    param($Node, $Ns, $ParentDir, $NotebookName, $SectionPath = "")

    if ($Node.LocalName -eq "Section") {
        $secResult = Export-Section $Node $Ns $ParentDir $SectionPath
        Write-Host "    Section: $($secResult.SecName) ($($secResult.Pages.Count) pages)" -ForegroundColor White

        foreach ($page in $secResult.Pages) {
            if ($Script:CancelRequested) { break }
            $Script:ExportCurrent++
            $totalPages = $Script:ExportTotal
            Write-GuiEvent "PAGE" "$($Script:ExportCurrent)|$totalPages|$(Decode-XmlEntities $page.Node.Name)"
            if ($totalPages -gt 0) {
                $pct = [math]::Min([math]::Round(($Script:ExportCurrent / $totalPages) * 100), 100)
                Write-Progress -Activity "Exporting pages" -Status "$($Script:ExportCurrent) / $totalPages ($pct%)" -PercentComplete $pct
            }
            Export-Page $page.Node $secResult.Dir $secResult.Path $NotebookName $page.Name $Ns
        }
    }
    elseif ($Node.LocalName -eq "SectionGroup") {
        $groupName = Decode-XmlEntities $Node.Name
        $groupDir = Ensure-Dir (Join-Path $ParentDir (Safe-FileName $groupName))
        $groupPath = if ($SectionPath) { "$SectionPath/$groupName" } else { $groupName }

        Write-Host "  SectionGroup: $groupName" -ForegroundColor Yellow
        $Script:Stats.SectionGroups++

        foreach ($child in $Node.ChildNodes) {
            if ($Script:CancelRequested) { break }
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                Export-NodeRecursive $child $Ns $groupDir $NotebookName $groupPath
            }
        }
    }
}

function Export-AllNotebooks {
    param($OneNoteApp, $Hierarchy)

    $ns = $Hierarchy.Ns
    $notebooks = $Hierarchy.Xml.SelectNodes("//one:Notebook", $ns)

    $exportDir = Ensure-Dir $Config.ExportDir

    # Count total pages recursively
    $totalPages = 0
    foreach ($nb in $notebooks) {
        foreach ($child in $nb.ChildNodes) {
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                $totalPages += Count-PagesRecursive $child $ns
            }
        }
    }

    $Script:ExportTotal = $totalPages
    $Script:ExportCurrent = 0

    Write-Log "Starting export of $totalPages pages..." "INFO"
    Write-GuiEvent "TOTAL" "$totalPages"

    foreach ($nb in $notebooks) {
        if ($Script:CancelRequested) { break }

        $nbName = Decode-XmlEntities $nb.Name
        $nbDir = Ensure-Dir (Join-Path $exportDir (Safe-FileName $nbName))

        $Script:Stats.Notebooks++
        Write-Host ""
        Write-Host "Notebook: $nbName" -ForegroundColor Cyan

        foreach ($child in $nb.ChildNodes) {
            if ($Script:CancelRequested) { break }
            if ($child.LocalName -in @("Section", "SectionGroup")) {
                Export-NodeRecursive $child $ns $nbDir $nbName
            }
        }
    }

    Write-Progress -Activity "Exporting pages" -Completed
}

# ============================================================
# INDEX GENERATION
# ============================================================

function Generate-Index {
    param($Hierarchy)

    $ns = $Hierarchy.Ns
    $notebooks = $Hierarchy.Xml.SelectNodes("//one:Notebook", $ns)
    $exportDir = $Config.ExportDir

    $index = "---`ntitle: `"OneNote Export Index`"`ngenerated: $(Get-Date -Format 'yyyy-MM-ddTHH:mm:ss')`nsource: onenote`n---`n`n"
    $index += "# OneNote Export Index`n`n"

    foreach ($nb in $notebooks) {
        $nbName = Decode-XmlEntities $nb.Name
        $nbSafe = Safe-FileName $nbName
        $index += "## $nbName`n`n"

        foreach ($child in $nb.ChildNodes) {
            if ($child.LocalName -eq "Section") {
                $secName = Decode-XmlEntities $child.Name
                $secSafe = Safe-FileName $secName
                $index += "### $secName`n`n"

                $pages = Enumerate-Pages $child $ns
                foreach ($page in $pages) {
                    $pageName = $page.Name
                    $relPath = "$nbSafe/$secSafe/$pageName.md"
                    $index += "- [$pageName]($relPath)`n"
                }
                $index += "`n"
            }
            elseif ($child.LocalName -eq "SectionGroup") {
                $groupName = Decode-XmlEntities $child.Name
                $groupSafe = Safe-FileName $groupName

                foreach ($subChild in $child.ChildNodes) {
                    if ($subChild.LocalName -eq "Section") {
                        $secName = Decode-XmlEntities $subChild.Name
                        $secSafe = Safe-FileName $secName
                        $index += "### $groupName/$secName`n`n"

                        $pages = Enumerate-Pages $subChild $ns
                        foreach ($page in $pages) {
                            $pageName = $page.Name
                            $relPath = "$nbSafe/$groupSafe/$secSafe/$pageName.md"
                            $index += "- [$pageName]($relPath)`n"
                        }
                        $index += "`n"
                    }
                }
            }
        }
    }

    if (!$Config.DryRun) {
        $indexFile = Join-Path $exportDir "_index.md"
        [System.IO.File]::WriteAllText($indexFile, $index, [System.Text.UTF8Encoding]::new($false))
        Write-Log "Generated _index.md" "SUCCESS"
    }
}

# ============================================================
# RE-RUN SAFETY
# ============================================================

function Confirm-Overwrite {
    if ($Config.NonInteractive) { return $true }
    if ($Config.Force) { return $true }
    if ($Config.Overwrite -ne $null) { return $Config.Overwrite }

    if (!(Test-Path -LiteralPath $Config.ExportDir)) { return $true }

    $children = Get-ChildItem -LiteralPath $Config.ExportDir -ErrorAction SilentlyContinue
    if (!$children -or $children.Count -eq 0) { return $true }

    Write-Host ""
    Write-Host "  Existing export found at: $($Config.ExportDir)" -ForegroundColor Yellow
    Write-Host "  Contents: $($children.Count) items" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "  [O] Overwrite (destroys Obsidian edits)" -ForegroundColor Red
    Write-Host "  [S] Skip (exit without changes)" -ForegroundColor Green
    Write-Host ""

    $choice = Read-Host "  Choose (O/S, default: O)"
    if ($choice -eq "S" -or $choice -eq "s") {
        return $false
    }
    return $true
}

function Backup-Existing {
    if (!$Config.Backup) { return }
    if (!(Test-Path -LiteralPath $Config.ExportDir)) { return }

    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $backupDir = "$($Config.ExportDir)_backup_$timestamp"

    Write-Log "Backing up existing export to: $backupDir" "INFO"
    try {
        Copy-Item -LiteralPath $Config.ExportDir -Destination $backupDir -Recurse -Force
        Write-Log "Backup complete" "SUCCESS"
    } catch {
        Write-Log "Backup failed: $($_.Exception.Message)" "WARN"
    }
}

# ============================================================
# REPORT & CLEANUP
# ============================================================

function Show-FinalReport {
    $elapsed = (Get-Date) - $Script:Stats.StartTime

    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    if ($Script:CancelRequested) {
        Write-Host "  EXPORT CANCELLED (partial)" -ForegroundColor Yellow
    } else {
        Write-Host "  EXPORT COMPLETE" -ForegroundColor Green
    }
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "  Notebooks:       $($Script:Stats.Notebooks)" -ForegroundColor White
    Write-Host "  Section Groups:  $($Script:Stats.SectionGroups)" -ForegroundColor White
    Write-Host "  Sections:        $($Script:Stats.Sections)" -ForegroundColor White
    Write-Host "  Pages:           $($Script:Stats.Success) success, $($Script:Stats.Failed) failed, $($Script:Stats.Skipped) skipped" -ForegroundColor White
    Write-Host "  Images:          $($Script:Stats.Images)" -ForegroundColor White
    Write-Host "  Attachments:     $($Script:Stats.Attachments)" -ForegroundColor White
    Write-Host "  Total size:      $([math]::Round($Script:Stats.TotalBytes / 1MB, 2)) MB" -ForegroundColor White
    Write-Host "  Time elapsed:    $($elapsed.Minutes)m $($elapsed.Seconds)s" -ForegroundColor White
    Write-Host "  Output:          $($Config.ExportDir)" -ForegroundColor Cyan

    if ($Script:Stats.FailedPages.Count -gt 0) {
        Write-Host ""
        Write-Host "  Failed pages:" -ForegroundColor Yellow
        foreach ($fp in $Script:Stats.FailedPages) {
            Write-Host "    - $($fp.Page): $($fp.Error)" -ForegroundColor Yellow
        }
    }

    Write-Host ""
}

function Cleanup-COM {
    param($OneNoteApp)
    if ($OneNoteApp) {
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($OneNoteApp) | Out-Null
        $OneNoteApp = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# ============================================================
# MAIN
# ============================================================

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  OneNote to Obsidian Exporter" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

if (!(Test-Environment)) {
    Write-GuiEvent "STATE" "NO_ONENOTE"
    Pause-IfInteractive
    exit 1
}

$OneNote = Connect-OneNote
if (!$OneNote) {
    Write-GuiEvent "STATE" "COM_FAILED"
    Pause-IfInteractive
    exit 1
}

# Check overwrite
if (!(Confirm-Overwrite)) {
    Write-Log "Export skipped by user" "INFO"
    Cleanup-COM $OneNote
    Pause-IfInteractive
    exit 0
}

# Backup if requested
Backup-Existing

# Main execution
try {
    $hierarchy = Read-Hierarchy $OneNote
    if (!$hierarchy) {
        Write-Log "Failed to read hierarchy" "ERROR"
        Write-GuiEvent "ERROR" "无法读取 OneNote 笔记本层级"
        Pause-IfInteractive
        exit 1
    }

    $notebookCount = $hierarchy.Xml.SelectNodes("//one:Notebook", $hierarchy.Ns).Count
    Write-GuiEvent "NOTEBOOKS" "$notebookCount"
    if ($notebookCount -eq 0) {
        Write-Log "No notebooks are open in OneNote." "ERROR"
        Write-GuiEvent "ERROR" "OneNote 已连接，但没有打开的笔记本"
        Pause-IfInteractive
        exit 1
    }

    if ($Config.DryRun) {
        Show-DryRunReport $hierarchy
        Write-GuiEvent "DRYRUN_COMPLETE" "$notebookCount"
        Pause-IfInteractive
        exit 0
    }

    # Build page mapping for bidirectional links
    Build-PageMapping $hierarchy

    Export-AllNotebooks $OneNote $hierarchy
    Generate-Index $hierarchy
} catch {
    Write-Log "Export failed: $($_.Exception.Message)" "ERROR"
    Write-GuiEvent "ERROR" $_.Exception.Message
    Pause-IfInteractive
    exit 1
} finally {
    Cleanup-COM $OneNote
}

Show-FinalReport
$elapsed = (Get-Date) - $Script:Stats.StartTime
$completeValue = "$($Script:Stats.Success)|$($Script:Stats.Failed)|$($Script:Stats.Images)|$($Script:Stats.Attachments)|$([math]::Round($elapsed.TotalSeconds, 0))|$($Config.ExportDir)"
Write-GuiEvent "COMPLETE" $completeValue
Pause-IfInteractive
