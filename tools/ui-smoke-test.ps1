param(
    [Parameter(Mandatory = $true)]
    [string]$ExePath,
    [Parameter(Mandatory = $true)]
    [string]$OutputPath
)

$ErrorActionPreference = "Stop"

Add-Type @"
using System;
using System.Text;
using System.Runtime.InteropServices;

public static class UiSmokeNative
{
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc callback, IntPtr lParam);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowText(IntPtr hWnd, StringBuilder text, int maxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetClassName(IntPtr hWnd, StringBuilder text, int maxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint message, IntPtr wParam, string lParam);

    [DllImport("user32.dll")]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint message, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool IsWindowEnabled(IntPtr hWnd);
}
"@

function Get-WindowTextValue {
    param([IntPtr]$Handle)
    $buffer = New-Object System.Text.StringBuilder 512
    [void][UiSmokeNative]::GetWindowText($Handle, $buffer, $buffer.Capacity)
    return $buffer.ToString()
}

function Get-WindowClassName {
    param([IntPtr]$Handle)
    $buffer = New-Object System.Text.StringBuilder 256
    [void][UiSmokeNative]::GetClassName($Handle, $buffer, $buffer.Capacity)
    return $buffer.ToString()
}

function Get-ChildWindows {
    param([IntPtr]$Parent)
    $script:childWindows = New-Object System.Collections.ArrayList
    $callback = [UiSmokeNative+EnumWindowsProc]{
        param([IntPtr]$handle, [IntPtr]$state)
        [void]$script:childWindows.Add($handle)
        return $true
    }
    [void][UiSmokeNative]::EnumChildWindows($Parent, $callback, [IntPtr]::Zero)
    return $script:childWindows
}

Get-Process "OneNote-to-Obsidian-ui-test" -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 500

$testExe = Join-Path $env:TEMP "OneNote-to-Obsidian-ui-test.exe"
Copy-Item -LiteralPath $ExePath -Destination $testExe -Force
$app = Start-Process -FilePath $testExe -PassThru
for ($attempt = 0; $attempt -lt 20; $attempt++) {
    Start-Sleep -Milliseconds 500
    $app.Refresh()
    if ($app.MainWindowHandle -ne [IntPtr]::Zero) {
        break
    }
}

$children = Get-ChildWindows -Parent $app.MainWindowHandle
$pathEdit = $null
$convertButton = $null
foreach ($handle in $children) {
    $className = Get-WindowClassName -Handle $handle
    $text = Get-WindowTextValue -Handle $handle
    if ($null -eq $pathEdit -and $className -like "*EDIT*") {
        $pathEdit = $handle
    }
    if ($null -eq $convertButton -and $className -like "*BUTTON*" -and $text -like "*Obsidian*") {
        $convertButton = $handle
    }
}

if ($null -eq $pathEdit) {
    throw "Could not find the export path edit control."
}
if ($null -eq $convertButton) {
    throw "Could not find the convert button."
}

[void][UiSmokeNative]::SendMessage($pathEdit, 0x000C, [IntPtr]::Zero, $OutputPath)
Start-Sleep -Seconds 2
if (![UiSmokeNative]::IsWindowEnabled($convertButton)) {
    throw "The convert button is still disabled."
}

[void][UiSmokeNative]::SendMessage($convertButton, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
Start-Sleep -Seconds 15

$children = Get-ChildWindows -Parent $app.MainWindowHandle
Write-Output "window_title=$($app.MainWindowTitle)"
Write-Output "output_path=$OutputPath"
Write-Output "output_created=$(Test-Path -LiteralPath $OutputPath)"
foreach ($handle in $children) {
    $className = Get-WindowClassName -Handle $handle
    $text = Get-WindowTextValue -Handle $handle
    if ($text.Length -gt 0) {
        Write-Output "control=$className text=$text"
    }
}

$children = Get-CimInstance Win32_Process | Where-Object { $_.ParentProcessId -eq $app.Id }
Write-Output "child_processes=$($children.Count)"
foreach ($child in $children) {
    Write-Output "child=$($child.Name) $($child.ProcessId)"
    Stop-Process -Id $child.ProcessId -Force -ErrorAction SilentlyContinue
}
Stop-Process -Id $app.Id -Force -ErrorAction SilentlyContinue
