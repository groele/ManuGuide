# Run with a compiled Release test project. Word suites share the desktop
# and are intentionally serialized. Each invocation owns a fresh output folder.
[CmdletBinding()]
param(
    [ValidateSet('Core', 'Word', 'Versions', 'All', 'Workflow', 'EditingWord', 'RecoveryWord', 'InsightsWord', 'ManuscriptWord', 'SubmissionWord', 'BatchWord', 'ScopeWord', 'Full')]
    [string]$Group = 'Core',
    [string]$TestExecutable = '',
    [switch]$Render
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($TestExecutable)) {
    $TestExecutable = Join-Path $PSScriptRoot 'ManuscriptGuide.RegressionTests\bin\Release\ManuscriptGuide.RegressionTests.exe'
}
$binary = Get-Item -LiteralPath $TestExecutable
if ($binary.Name -ne 'ManuscriptGuide.RegressionTests.exe' -or $binary.PSIsContainer) {
    throw 'Expected the compiled ManuscriptGuide regression test executable.'
}
$output = Join-Path (Split-Path $PSScriptRoot -Parent) ('obj\qa' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$null = New-Item -ItemType Directory -Path $output
$null = New-Item -ItemType Directory -Path (Join-Path $output 'work')
$tempDirectory = New-Item -ItemType Directory -Path (Join-Path $output 'temp')
$suites = @()
if ($Group -in 'Core', 'All') { $suites += 'backup' }
if ($Group -eq 'Core') { $suites += 'workspace' }
if ($Group -in 'Word', 'All') {
    $suites += 'manuscript-word', 'paragraph-word', 'timeline-word', 'backup-word', 'workspace --word'
}
if ($Group -eq 'Versions') { $suites += 'versions' }
if ($Group -eq 'All') { $suites += 'versions --word' }
if ($Group -eq 'InsightsWord') { $suites += 'insights-word' }
if ($Group -eq 'ManuscriptWord') { $suites += 'manuscript-word' }
if ($Group -eq 'SubmissionWord') { $suites += 'submission --word' }
if ($Group -eq 'BatchWord') { $suites += 'titles-word' }
if ($Group -eq 'ScopeWord') { $suites += 'scope-word' }
if ($Group -eq 'RecoveryWord') { $suites += 'paragraph-word', 'timeline-word' }
# The broad suites already contain the review, version, manuscript and backup
# checks. Keep the additional stand-alone Word cases in separate STA processes.
if ($Group -in 'Workflow', 'Full') { $suites += 'workflow' }
if ($Group -in 'EditingWord', 'Full') {
    $suites += 'paragraph-word', 'timeline-word', 'backup-word', 'marker-ownership', 'editing --word'
}

$previousTemp, $previousTmp, $previousRender = $env:TEMP, $env:TMP, $env:MANUCHECK_RENDER_TEST
$csvOptions = @{ Encoding = 'UTF8' }
if ($PSVersionTable.PSVersion.Major -lt 6) { $csvOptions.NoTypeInformation = $true }
Write-Output "Results: $output"
Push-Location -LiteralPath $output
try {
    $env:TEMP = $env:TMP = $tempDirectory.FullName
    $env:MANUCHECK_RENDER_TEST = if ($Render) { '1' } else { '0' }
    $results = @()
    $cases = @()
    foreach ($suite in $suites) {
        $arguments = ('--' + $suite).Split(' ')
        $log = Join-Path $output ($suite.Replace(' --', '-') + '.log')
        $watch = [Diagnostics.Stopwatch]::StartNew()
        & $binary.FullName @arguments *> $log
        $code = $LASTEXITCODE
        $watch.Stop()
        $checks = @(Select-String -LiteralPath $log -Pattern '^(PASS|FAIL)\s+(.+)' | ForEach-Object {
            [PSCustomObject]@{
                Suite = $suite
                Status = $_.Matches[0].Groups[1].Value
                Test = $_.Matches[0].Groups[2].Value.Trim()
            }
        })
        $cases += $checks
        $passed = @($checks | Where-Object { $_.Status -eq 'PASS' }).Count
        $failed = $checks.Count - $passed
        $ok = $code -eq 0 -and $failed -eq 0 -and $passed -gt 0
        $results += [PSCustomObject]@{
            Suite = $suite
            Passed = $passed
            Failed = $failed
            OK = $ok
            Seconds = [Math]::Round($watch.Elapsed.TotalSeconds, 2)
            ExitCode = $code
        }
        Write-Output "$suite  passed=$passed  failed=$failed  exit=$code"
        Select-String -LiteralPath $log -Pattern '^(FAIL |WORKSPACE |BATCH )' | ForEach-Object { Write-Output $_.Line }
        $results | Export-Csv -LiteralPath (Join-Path $output 'results.csv') @csvOptions
        $cases | Export-Csv -LiteralPath (Join-Path $output 'cases.csv') @csvOptions
    }
    if ($results | Where-Object { !$_.OK }) { throw "One or more suites failed. Inspect $output" }
}
finally {
    Pop-Location
    $env:TEMP, $env:TMP, $env:MANUCHECK_RENDER_TEST = $previousTemp, $previousTmp, $previousRender
}
