<#
.SYNOPSIS
Tests the library: its parts, and the synchronization with a server.

.DESCRIPTION
The server is tests/server.py, on 127.0.0.1 only. Python 3.9 or later and
openssl (it comes with Git) must be there. -Real runs the same exchange against
another server, for example Radicale with an empty user.

.EXAMPLE
./tests/Run-Tests.ps1

.EXAMPLE
./tests/Run-Tests.ps1 -Real http://127.0.0.1:5232/ -User eva -Password example
#>
[CmdletBinding()]
param(
    [string]$Wfc = 'wfc',
    [string]$Python = 'python',
    [string]$Real = '',
    [string]$User = 'eva',
    [string]$Password = 'example'
)

$ErrorActionPreference = 'Stop'
$work = Join-Path $PSScriptRoot '../out/tests'
$null = New-Item -ItemType Directory -Force $work
$script:failed = 0

function Invoke-Unit([string]$Name, [string[]]$Arguments) {
    # (--native: without it WFC would fall back to its interpreter and hide faults.)
    $text = & $Wfc --native "$PSScriptRoot/units/$Name.vbp" -- @Arguments 2>&1 | Out-String
    $good = $LASTEXITCODE -eq 0 -and $text -match '(?m)^\s*[1-9]\d* passed, 0 failed'
    if (-not $good) { $script:failed++ }
    "$(if ($good) { 'pass' } else { 'FAIL' })  $Name  $(if ($good) { $Matches[0].Trim() } else { "exit code $LASTEXITCODE`n$text" })"
}

if ($Real) {
    Invoke-Unit 'Server' '--real', $Real, $User, $Password
    exit $script:failed
}

Invoke-Unit 'Library' @()

$openssl = Split-Path (Get-Command git).Source | Split-Path | Join-Path -ChildPath 'usr/bin'
if (-not (Get-Command openssl -ErrorAction SilentlyContinue)) { $env:PATH += ";$openssl" }
$ports = Join-Path $work "ports-$PID"
$server = Start-Process $Python -ArgumentList "`"$PSScriptRoot/server.py`"", "`"$ports`"" -PassThru -WindowStyle Hidden
try {
    for ($i = 0; $i -lt 100 -and -not (Test-Path $ports); $i++) { Start-Sleep -Milliseconds 100 }
    if (-not (Test-Path $ports)) { throw 'The test server did not start.' }
    $http, $https = (Get-Content $ports) -split ' '
    Invoke-Unit 'Server' "http://127.0.0.1:$http/", "https://127.0.0.1:$https/"
}
finally {
    Stop-Process $server -ErrorAction SilentlyContinue
    Remove-Item $ports -ErrorAction SilentlyContinue
}
exit $script:failed
