<#
.SYNOPSIS
Runs the tests on the source files in a folder, with the WFC on the PATH.

.PARAMETER Root
The folder; it has the tests too.

.PARAMETER Arch
The processor that WFC is for.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root, [string]$Arch = 'x64')

$ErrorActionPreference = 'Stop'
$wfc = (Get-Command wfc).Source
$test = "$Root/tests/run_git_test.cmake"
cmake "-DWFC=$wfc" "-DSCRATCH=$Root/out/git-class" -P $test
if ($LASTEXITCODE) { exit 1 }
& $wfc check "$Root/wfcgit.vbp"
if ($LASTEXITCODE) { exit 1 }
"The class and the project of the DLL are right ($Arch)."
exit 0
