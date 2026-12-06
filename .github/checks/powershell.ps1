param([string]$AnalyzerPath)

$ErrorActionPreference = 'Stop'
if ($AnalyzerPath) {
    Import-Module $AnalyzerPath
} else {
    Import-Module PSScriptAnalyzer
}

$files = @(git ls-files -- '*.ps1')
if ($LASTEXITCODE -ne 0 -or $files.Count -eq 0) { throw 'No tracked PowerShell files were found.' }

$scratch = Join-Path ([System.IO.Path]::GetTempPath()) "gridgrind-lint-$([guid]::NewGuid())"
$control = "$scratch.ps1"
try {
    Set-Content -LiteralPath $control -Value 'function Frobnicate-Example {}'
    $result = @(Invoke-ScriptAnalyzer -Path $control)
    if ('PSUseApprovedVerbs' -notin $result.RuleName) { throw 'PSScriptAnalyzer did not flag the unapproved verb.' }
    $result | Format-Table ScriptName, Line, RuleName, Message -AutoSize
} finally {
    Remove-Item -LiteralPath $control
}
$findings = @($files | ForEach-Object { Invoke-ScriptAnalyzer -Path $_ })
if ($findings.Count -ne 0) {
    $findings | Format-Table ScriptName, Line, RuleName, Message -AutoSize -Wrap
    throw 'PowerShell analysis found diagnostics.'
}
