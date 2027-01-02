<#
.SYNOPSIS
Installs WFC DAV with WPM for real, compiles and runs the checks of the library
with the installed files, and removes it.

.DESCRIPTION
For a Windows that is thrown away afterwards: the machine of a build service or
Windows Sandbox. It refuses to run elsewhere. WPM gets a data folder of its own.

.PARAMETER Package
The package to install ...

.PARAMETER Repository
... or the address of a repository, from which WPM takes the newest one.

.PARAMETER Key
The public key to trust. Without it the package is taken unsigned.
#>
param([string]$Package, [string]$Repository, [string]$Key, [Parameter(Mandatory)][string]$Version,
    [Parameter(Mandatory)][string]$Wpm, [string]$Wfc = 'wfc', [string]$Work = "$PSScriptRoot/../out/tests/package")

$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_ACTIONS -and -not (Test-Path 'C:\Users\WDAGUtilityAccount')) { throw 'Only for GitHub Actions or Windows Sandbox.' }
if (Test-Path $Work) { Remove-Item -Recurse -Force $Work }
$Work = (New-Item -ItemType Directory -Force $Work).FullName
$env:WPM_DATA_DIR = "$Work\wpm"
$env:WFC_HOME = "$Work\WFC of a test"
$folder = "$env:WFC_HOME\lib\wfcdav\$Version"
$null = New-Item -ItemType Directory "$env:WFC_HOME\lib\wfcdav\0.0.1"
$script:passed = $script:wrong = 0

function Check([string]$Name, $Got, $Wanted) {
    if ("$Got" -ceq "$Wanted") { $script:passed++; "pass  $Name"; return }
    $script:wrong++
    "FAIL  $Name`n  got    [$Got]`n  wanted [$Wanted]"
}
function Invoke-Wpm {
    $script:text = & $Wpm @args 2>&1 | Out-String
    $script:code = $LASTEXITCODE
    Write-Host "> wpm $args`n$text"
}

if ($Repository) { $install = 'install', 'wfc-dav' } else { $install = 'install', (Resolve-Path $Package).ProviderPath }
if ($Key) {
    if (-not $Repository) {
        Invoke-Wpm verify (Resolve-Path $Package).ProviderPath
        Check 'not accepted before the key is trusted' ($code -ne 0) 'True'
    }
    Invoke-Wpm trust add (Resolve-Path $Key).ProviderPath
    Check 'trust' $code 0
} else { $install += '--allow-unsigned' }
if ($Repository) {
    Invoke-Wpm repo add $Repository
    Check 'repo add' $code 0
    Invoke-Wpm update
    Check 'update' $code 0
}
Invoke-Wpm @install
Check 'install' $code 0
Check 'says where' $text.Contains("is in $folder") 'True'
Check 'version' (Get-Content "$folder\VERSION" -TotalCount 1) $Version
if (-not $Repository) {
    $here = Get-ChildItem "$PSScriptRoot/.." -File | Where-Object Name -Match '^WfcDav.*\.(cls|bas)$'
    $same = @($here | Where-Object { (Get-FileHash $_).Hash -eq (Get-FileHash "$folder\$($_.Name)" -ErrorAction SilentlyContinue).Hash }).Count
    Check 'all source files, unchanged' $same $here.Count
}

# A project somewhere else that uses the installed files.
Copy-Item "$PSScriptRoot/units" "$Work\project" -Recurse
$project = "$Work\project\Library.vbp"
[IO.File]::WriteAllText($project, [IO.File]::ReadAllText($project).Replace('..\..\', "$folder\"))
$text = & $Wfc --native $project 2>&1 | Out-String
Write-Host $text
Check 'a program with the installed files' "$LASTEXITCODE $($text -match '(?m)^\s*[1-9]\d* passed, 0 failed')" '0 True'

Invoke-Wpm remove "wfc-dav-any-$Version"
Check 'remove' $code 0
Check 'its folder is gone' (Test-Path $folder) 'False'
Check 'another version stays' (Test-Path "$env:WFC_HOME\lib\wfcdav\0.0.1") 'True'

# For somebody who may not write to the folder of WFC.
$null = New-Item -ItemType File "$Work\closed"
$env:WFC_HOME = "$Work\closed"
$own = "$env:LOCALAPPDATA\Programs\WFC\lib\wfcdav\$Version"
Invoke-Wpm @install
Check 'a folder of the user instead' "$code $(Test-Path "$own\WfcDavClient.cls")" '0 True'
Invoke-Wpm remove "wfc-dav-any-$Version"
Check 'removed there too' "$code $(Test-Path $own)" '0 False'
"$script:passed passed, $script:wrong failed ($([Runtime.InteropServices.RuntimeInformation]::OSArchitecture) Windows, $(if ($Key) { 'signed' } else { 'unsigned' }))"
exit $script:wrong
