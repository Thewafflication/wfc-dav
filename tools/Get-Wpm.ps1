<#
.SYNOPSIS
Gets the wpm.exe of a fixed WPM release, checks it, and returns its path.

.DESCRIPTION
It is not installed: give it a data folder of its own with WPM_DATA_DIR.
#>
[CmdletBinding()]
param([ValidateSet('x86', 'x64', 'arm64')][string]$Arch = 'x64', [string]$Work = "$PSScriptRoot/../out/wpm")

$ErrorActionPreference = 'Stop'
$version = '1.7.0'
$digests = @{
    x86 = '23043714520c1666d62ac9b83294e283b6dbf09cc03a09e5f64e97faa65d8793'
    x64 = 'cea0735dd500425531378a8a9c82fc6f261cee4ca127acd32786992242796e63'
    arm64 = '2fb6cfe00d72c173e955d896e03146239ddda741f810a3d1d84ea12b8804fb71'
}
$folder = "$Work/$version-$Arch"
$null = New-Item -ItemType Directory -Force $folder
$zip = "$folder.zip"
Invoke-WebRequest "https://github.com/Thewafflication/wpm/releases/download/$version/wpm-$Arch-$version.zip" -OutFile $zip
if ((Get-FileHash $zip -Algorithm SHA256).Hash -ne $digests[$Arch]) { throw "$zip is not the WPM that was expected." }
Expand-Archive $zip $folder -Force
(Get-ChildItem $folder -Recurse -Filter wpm.exe | Select-Object -First 1).FullName
