# i3T4AN (Ethan Blair)
# Project: SCCM-font-install-no-restart
# File: Install-Font.ps1
# First tracked: 2025-08-26

# Install-Font.ps1
# PowerShell 5.1

[CmdletBinding()]
param(
    [string]$FontFilePath
)

$ErrorActionPreference = 'Stop'

function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $p  = New-Object Security.Principal.WindowsPrincipal($id)
    return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

# Validate the explicit source before touching Windows font state.
try {
    if ([string]::IsNullOrWhiteSpace($FontFilePath)) {
        throw 'Specify -FontFilePath with an existing .ttf or .otf file.'
    }
    $fontSource = Get-Item -LiteralPath $FontFilePath -ErrorAction Stop
    if ($fontSource -isnot [System.IO.FileInfo]) {
        throw 'The font source must be a file.'
    }
    $fontFilePath = $fontSource.FullName
    $fontFileName = $fontSource.Name
    $fontNameCore = [System.IO.Path]::GetFileNameWithoutExtension($fontFileName)
    $ext          = $fontSource.Extension.ToLowerInvariant()
    if ($ext -notin @('.ttf', '.otf')) {
        throw 'Only .ttf and .otf font files are supported.'
    }
} catch {
    Write-Error ("Invalid font source: {0}" -f $_.Exception.Message) -ErrorAction Continue
    exit 2
}

if (-not (Test-Admin)) { exit 3 }
$fontsDir = Join-Path $env:WINDIR 'Fonts'

function Set-FontRegistryValue {
    param($DisplayName,$FileName)
    $base  = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine,[Microsoft.Win32.RegistryView]::Registry64)
    $key   = $base.CreateSubKey('SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts')
    $key.SetValue($DisplayName,$FileName,[Microsoft.Win32.RegistryValueKind]::String)
    $key.Close(); $base.Close()
}

Add-Type @"
using System;
using System.Runtime.InteropServices;
public class FontRefresher {
    public const int HWND_BROADCAST = 0xffff;
    public const int WM_FONTCHANGE  = 0x001D;
    public const int SMTO_ABORTIFHUNG = 0x0002;
    [DllImport("user32.dll", SetLastError=true, CharSet=CharSet.Auto)]
    public static extern IntPtr SendMessageTimeout(
        IntPtr hWnd, uint Msg, UIntPtr wParam, IntPtr lParam,
        uint fuFlags, uint uTimeout, out UIntPtr lpdwResult);
}
"@

function Invoke-FontChangeBroadcast {
    $out = [UIntPtr]::Zero
    [void][FontRefresher]::SendMessageTimeout([IntPtr][FontRefresher]::HWND_BROADCAST,
        [uint32][FontRefresher]::WM_FONTCHANGE,[UIntPtr]::Zero,[IntPtr]::Zero,
        [uint32][FontRefresher]::SMTO_ABORTIFHUNG,2000,[ref]$out)
}

$suffix = switch ($ext) {
    '.otf' { '(OpenType)' }
    '.ttf' { '(TrueType)' }
    default { throw 'Unsupported font extension.' }
}
$displayName = "$fontNameCore $suffix"

$destPath = Join-Path $fontsDir $fontFileName

try {
    $alreadyInstalled = Test-Path -LiteralPath $destPath
    if ($alreadyInstalled) {
        # Do not register a different existing font under the requested name.
        $sourceHash = (Get-FileHash -LiteralPath $fontFilePath -Algorithm SHA256).Hash
        $installedHash = (Get-FileHash -LiteralPath $destPath -Algorithm SHA256).Hash
        if ($sourceHash -ne $installedHash) {
            throw "A different font file already exists at '$destPath'. Remove or replace it through the approved font update process."
        }
    }
    else {
        Copy-Item -LiteralPath $fontFilePath -Destination $destPath
    }
    Set-FontRegistryValue -DisplayName $displayName -FileName $fontFileName
    Invoke-FontChangeBroadcast
    if ($alreadyInstalled) {
        Write-Output "Font already installed (identical content): $fontFileName"
    }
    else {
        Write-Output "Font installed: $fontFileName"
    }
    exit 0
}
catch {
    Write-Error ("Font install failed: {0}" -f $_.Exception.Message) -ErrorAction Continue
    exit 1
}
