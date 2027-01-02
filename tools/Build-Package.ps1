<#
.SYNOPSIS
Puts the source files into a WPM package: wfc-dav-any-<version>.zip.

.DESCRIPTION
The package is for every processor, because WFC compiles the files with the
program that uses them. It installs to lib\wfcdav\<version> of WFC, beside other
versions, so that a project keeps the one it was written for.

.PARAMETER SigningKey
File with the private key of the releases. Without it the package is unsigned.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Wpm, [string]$SigningKey, [string]$Output = "$PSScriptRoot/../out/packages")

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$version = (Get-Content "$root/VERSION" -TotalCount 1).Trim()
$work = "$root/out/package-files"
if (Test-Path $work) { Remove-Item -Recurse -Force $work }
$null = New-Item -ItemType Directory -Force "$work/.wpm", "$work/payload/docs", "$work/payload/tests/units", $Output
Copy-Item "$root/WfcDav*.cls", "$root/WfcDav*.bas", "$root/README.md", "$root/LICENSE", "$root/VERSION" "$work/payload"
Copy-Item "$root/docs/design.md" "$work/payload/docs"
# (The README names it as an example.)
Copy-Item "$root/tests/units/MemoryStore.cls" "$work/payload/tests/units"

# Where WFC is: WFC_HOME, or the folder its own package takes. Somebody who may
# not write there gets a folder of their own.
$place = @"
@echo off
setlocal
set "MINE=%LOCALAPPDATA%\Programs\WFC\lib\wfcdav\$version"
set "ALL=%ProgramW6432%"
if not defined ALL set "ALL=%ProgramFiles%"
set "ALL=%ALL%\WFC"
if defined WFC_HOME set "ALL=%WFC_HOME%"
set "ALL=%ALL%\lib\wfcdav\$version"
"@
$install = @"
$place
set "TO=%ALL%"
mkdir "%TO%" 2>nul
copy /y "%~dp0..\payload\VERSION" "%TO%\" >nul 2>&1 || set "TO=%MINE%"
if not exist "%TO%\" mkdir "%TO%" || exit /b 1
xcopy "%~dp0..\payload\*" "%TO%\" /E /I /Q /Y || exit /b 1
echo WFC DAV $version is in %TO%
exit /b 0
"@
$remove = @"
$place
for %%F in ("%ALL%" "%MINE%") do if exist "%%~F\WfcDavClient.cls" (
  rmdir /s /q "%%~F"
  if exist "%%~F\" exit /b 1
  echo Removed %%~F
)
exit /b 0
"@
$package = @"
name=wfc-dav
version=$version
arch=any
debug=false
description=WebDAV, CardDAV and CalDAV for Visual Basic 6 programs: source files for WFC
tags=webdav,carddav,caldav,wfc,vb6
license=GPL-3.0-only
maintainer=Jordan Waughtal
homepage=https://github.com/Thewafflication/wfc-dav
repo=https://github.com/Thewafflication/wfc-dav
source-revision=$(git -C $root rev-parse HEAD)
"@
foreach ($file in @{ 'install.cmd' = $install; 'remove.cmd' = $remove; 'package.txt' = $package; 'wpmignore.txt' = '.wpm/' }.GetEnumerator()) {
    [IO.File]::WriteAllText("$work/.wpm/$($file.Key)", ($file.Value -replace "`r?`n", "`r`n") + "`r`n", [Text.Encoding]::ASCII)
}
$arguments = 'build', (Resolve-Path $work).ProviderPath, (Resolve-Path $Output).ProviderPath
if ($SigningKey) { $arguments += '--sign', (Resolve-Path $SigningKey).ProviderPath }
& $Wpm @arguments | Out-Host
if ($LASTEXITCODE) { throw 'WPM did not build the package.' }
Get-Item "$Output/wfc-dav-any-$version.zip"
