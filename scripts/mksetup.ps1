# Purpose: Build officeUIsetup.cmd, the double-click installer of all add-ins, for a release
# Usage:   ./scripts/mksetup.ps1 -Out rel/officeUIsetup.cmd
# Note:    The .cmd is scripts/setup.cmd (launcher) followed by scripts/setup.ps1 (the installer)
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$stub = [IO.File]::ReadAllText((Join-Path $here "setup.cmd"))
$body = [IO.File]::ReadAllText((Join-Path $here "setup.ps1"))
$text = (($stub.TrimEnd() + "`n" + $body) -split "`r`n|`n|`r") -join "`r`n"
if ($text -match '[^\x00-\x7F]') { throw "The installer must be ASCII only." }
$Out = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
[IO.File]::WriteAllText($Out, $text, [Text.Encoding]::ASCII)
Write-Host "Built $Out"
