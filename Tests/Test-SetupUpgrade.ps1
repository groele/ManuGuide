# Windows PowerShell 5.1+ with the .NET Framework compiler.
# Without -TargetInstaller, exercise the pinned previous release and simulate
# migration of registrations only. No new installer or certificate is produced.
[CmdletBinding()]
param(
    [string]$BaselineInstaller = (Join-Path $PSScriptRoot '..\Manuscript guide\dist\ManuscriptGuide_Setup_v3.10.0.exe'),
    [string]$TargetInstaller,
    [string]$TargetSha256,
    [switch]$VerifyOnly
)

$ErrorActionPreference = 'Stop'
$repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$scratch = Join-Path $repo 'obj\Setup4pre'
foreach ($folder in @((Join-Path $repo 'obj'), $scratch)) {
    [void][IO.Directory]::CreateDirectory($folder)
    if ((Get-Item -LiteralPath $folder).Attributes -band [IO.FileAttributes]::ReparsePoint) {
        throw "Refusing redirected scratch folder: $folder"
    }
}
$run = Join-Path $scratch ('run-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $run | Out-Null
$log = Join-Path $run 'results.log'
Write-Host "Setup regression log: $log"
function Write-SetupResult([string]$Message) {
    Add-Content -LiteralPath $log -Encoding UTF8 -Value $Message
    Write-Host $Message
}

function Test-SetupArtifact([string]$File, [string]$Expected, [bool]$Baseline) {
    $hash = (Get-FileHash -LiteralPath $File -Algorithm SHA256).Hash
    if ($Expected -notmatch '^[0-9A-Fa-f]{64}$' -or $hash -ne $Expected) { throw "Unexpected SHA256: $File" }
    $version = [Reflection.AssemblyName]::GetAssemblyName($File).Version
    $signature = Get-AuthenticodeSignature -LiteralPath $File
    if (!$signature.SignerCertificate -or $signature.SignatureType -ne 'Authenticode') { throw "No embedded Authenticode signature: $File" }
    $thumbprint = $signature.SignerCertificate.Thumbprint
    Write-SetupResult "INFO  $File version=$version SHA256=$hash signer=$thumbprint Authenticode=$($signature.Status)"
    # Get-AuthenticodeSignature reports UnknownError for an untrusted root on
    # some Windows builds. The harness must additionally verify the exact native
    # trust result *before* loading either installer or touching the registry.
    $releaseSigner = '8010A97506A6992D01525878C4FDC77BBA755FA8'
    if ($signature.Status -ne 'Valid') {
        if ($signature.Status -notin @('UnknownError', 'NotTrusted') -or $thumbprint -ne $releaseSigner -or
            $signature.SignerCertificate.Subject -ne $signature.SignerCertificate.Issuer) {
            throw 'The installer has no valid trusted signature or known self-signed release identity.'
        }
        Write-SetupResult 'INFO  Windows does not trust this signer. Native verification must confirm an untrusted root only.'
    }
    if ($Baseline) {
        # This exact fixture is self-signed. Pin both its published bytes and
        # signer for isolated testing, without adding anything to a trust store.
        $sums = Join-Path ([IO.Path]::GetDirectoryName($File)) 'SHA256SUMS.txt'
        $lines = @(Get-Content -LiteralPath $sums | Where-Object { $_ -match '^[a-f0-9]{64}\s+\*?ManuscriptGuide_Setup_v3\.10\.0\.exe$' })
        if ($lines.Count -ne 1 -or $lines[0].Substring(0, 64) -ne $hash -or $version -ne [Version]'3.10.0.0' -or
            $thumbprint -ne $releaseSigner) {
            throw 'Baseline checksum list, version or signer did not match the known 3.10.0 fixture.'
        }
    } elseif ($version -le [Version]'3.10.0.0' -or
        [Diagnostics.FileVersionInfo]::GetVersionInfo($File).ProductName -ne 'ManuGuide') {
        throw 'Target must be a newer signed ManuGuide release with an independently supplied SHA256.'
    }
}

$previousTemp = $env:TEMP
$previousTmp = $env:TMP
$baselineHandle = $null
$targetHandle = $null
try {
    # The original installer's RequireClosed guard determines whether to run
    # integrated transactions or only inspect isolated components.
    $baseline = (Get-Item -LiteralPath $BaselineInstaller).FullName
    $baselineHandle = [IO.File]::OpenRead($baseline)
    Test-SetupArtifact $baseline '909FAC8EB71BA9C6667A98B18BB41824C4C7C45835B596FB6BF6858DDE5064A6' $true
    $parameters = @($baseline, $run, $(if ($VerifyOnly) { 'verify' } else { 'exercise' }))
    if ($TargetInstaller) {
        $target = (Get-Item -LiteralPath $TargetInstaller).FullName
        $targetHandle = [IO.File]::OpenRead($target)
        Test-SetupArtifact $target $TargetSha256 $false
        $parameters += @($target, $TargetSha256)
    } elseif ($TargetSha256) {
        throw 'Specify -TargetInstaller together with -TargetSha256.'
    } elseif (!$VerifyOnly) {
        Write-SetupResult 'SKIP  Cross-version installation needs a newer signed installer and its independent SHA256.'
    }
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    if (!(Test-Path -LiteralPath $compiler)) { $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
    $env:TEMP = $run
    $env:TMP = $run
    $harness = Join-Path $run 'SetupTests.exe'
    $source = Join-Path $repo 'Tools\SetupTests.cs'
    & $compiler /nologo /target:exe /warnaserror+ /r:System.IO.Compression.dll /r:System.Xml.Linq.dll "/out:$harness" $source |
        ForEach-Object { Write-SetupResult $_ }
    if ($LASTEXITCODE -ne 0) { throw 'Could not compile the isolated harness.' }
    & $harness @parameters | ForEach-Object { Write-SetupResult $_ }
    if ($LASTEXITCODE -ne 0) { throw 'Setup tests failed.' }
    Write-SetupResult 'PASS  Isolated setup tests complete. No installer entry point was launched.'
} catch {
    Write-SetupResult "FAIL  $($_.Exception.Message)"
    throw
} finally {
    if ($targetHandle) { $targetHandle.Dispose() }
    if ($baselineHandle) { $baselineHandle.Dispose() }
    $env:TEMP = $previousTemp
    $env:TMP = $previousTmp
}
