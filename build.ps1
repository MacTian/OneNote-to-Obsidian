param(
    [string]$Root = $PSScriptRoot
)

$ErrorActionPreference = "Stop"

$Root = [System.IO.Path]::GetFullPath($Root)
$sourcePath = Join-Path $Root "src\Program.cs"
$manifestPath = Join-Path $Root "src\app.manifest"
$scriptPath = Join-Path $Root "ExportOneNoteToObsidian.ps1"
$distPath = Join-Path $Root "dist"
$outputPath = Join-Path $distPath "OneNote-to-Obsidian.exe"
$cscPath = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$stagePath = Join-Path $env:TEMP ("OneNoteToObsidian-build-" + [Guid]::NewGuid().ToString("N"))

if (!(Test-Path -LiteralPath $cscPath)) {
    throw ".NET Framework C# compiler not found: $cscPath"
}

foreach ($required in @($sourcePath, $manifestPath, $scriptPath)) {
    if (!(Test-Path -LiteralPath $required)) {
        throw "Build file not found: $required"
    }
}

try {
    $oneNoteInteropPath = [Reflection.Assembly]::Load(
        "Microsoft.Office.Interop.OneNote, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
    ).Location
}
catch {
    throw "Microsoft.Office.Interop.OneNote was not found. Install desktop OneNote first."
}

New-Item -ItemType Directory -Path $stagePath -Force | Out-Null
New-Item -ItemType Directory -Path $distPath -Force | Out-Null

function New-AppIcon {
    param([string]$Path)

    Add-Type -AssemblyName System.Drawing
    $bitmap = New-Object System.Drawing.Bitmap 256, 256
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $graphics.Clear([System.Drawing.Color]::Transparent)

    $background = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(24, 49, 69))
    $graphics.FillRectangle($background, 0, 0, 256, 256)

    $pageBrush = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
    $graphics.FillRectangle($pageBrush, 54, 38, 118, 176)

    $linePen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(173, 193, 205), 8)
    $linePen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $linePen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $graphics.DrawLine($linePen, 80, 82, 146, 82)
    $graphics.DrawLine($linePen, 80, 118, 146, 118)
    $graphics.DrawLine($linePen, 80, 154, 128, 154)

    $accentPen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(46, 166, 135), 18)
    $accentPen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
    $accentPen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
    $graphics.DrawLine($accentPen, 160, 170, 210, 120)
    $graphics.DrawLine($accentPen, 188, 98, 210, 120)
    $graphics.DrawLine($accentPen, 210, 120, 216, 94)

    $iconHandle = $bitmap.GetHicon()
    $icon = [System.Drawing.Icon]::FromHandle($iconHandle)
    $stream = [System.IO.File]::Create($Path)
    try {
        $icon.Save($stream)
    }
    finally {
        $stream.Dispose()
        $icon.Dispose()
        $accentPen.Dispose()
        $linePen.Dispose()
        $pageBrush.Dispose()
        $background.Dispose()
        $graphics.Dispose()
        $bitmap.Dispose()
    }
}

try {
    $stageSource = Join-Path $stagePath "Program.cs"
    $stageManifest = Join-Path $stagePath "app.manifest"
    $stageScript = Join-Path $stagePath "ExportOneNoteToObsidian.ps1"
    $stageIcon = Join-Path $stagePath "app.ico"
    $stageOutput = Join-Path $stagePath "OneNote-to-Obsidian.exe"

    Copy-Item -LiteralPath $sourcePath -Destination $stageSource -Force
    Copy-Item -LiteralPath $manifestPath -Destination $stageManifest -Force
    Copy-Item -LiteralPath $scriptPath -Destination $stageScript -Force
    New-AppIcon -Path $stageIcon

    $compilerArgs = @(
        "/nologo",
        "/target:winexe",
        "/platform:anycpu",
        "/optimize+",
        "/debug-",
        "/codepage:65001",
        "/utf8output",
        "/warn:4",
        "/out:$stageOutput",
        "/win32manifest:$stageManifest",
        "/win32icon:$stageIcon",
        "/resource:$stageScript,OneNoteToObsidian.Exporter.ps1",
        "/resource:$oneNoteInteropPath,OneNoteToObsidian.Microsoft.Office.Interop.OneNote.dll",
        "/reference:System.dll",
        "/reference:System.Core.dll",
        "/reference:System.Drawing.dll",
        "/reference:System.Windows.Forms.dll",
        "/reference:System.Xml.dll",
        "/reference:Microsoft.CSharp.dll",
        "/reference:$oneNoteInteropPath",
        $stageSource
    )

    & $cscPath @compilerArgs
    if ($LASTEXITCODE -ne 0) {
        throw "C# compilation failed with exit code: $LASTEXITCODE"
    }

    Copy-Item -LiteralPath $stageOutput -Destination $outputPath -Force

    $reportPath = Join-Path $stagePath "selftest.txt"
    & $outputPath "--self-test" $reportPath | Out-Null
    if ($LASTEXITCODE -ne 0) {
        if (Test-Path -LiteralPath $reportPath) {
            Get-Content -LiteralPath $reportPath -Encoding UTF8 | Write-Host
        }
        throw "Self-test failed with exit code: $LASTEXITCODE"
    }

    $info = Get-Item -LiteralPath $outputPath
    $hash = Get-FileHash -LiteralPath $outputPath -Algorithm SHA256
    Write-Host ""
    Write-Host "Build complete" -ForegroundColor Green
    Write-Host "  File: $outputPath"
    Write-Host "  Size: $([math]::Round($info.Length / 1KB, 1)) KB"
    Write-Host "  SHA256: $($hash.Hash)"
    Write-Host ""
    Get-Content -LiteralPath $reportPath -Encoding UTF8 | Write-Host
}
finally {
    try {
        Remove-Item -LiteralPath $stagePath -Recurse -Force -ErrorAction SilentlyContinue
    } catch {
    }
}
