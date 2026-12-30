# Windows PowerShell 5.1+ with the .NET Framework compiler.
# Exercise a single current installer with a separately checked SHA256.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$TargetInstaller,
    [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$TargetSha256,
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

function Test-SetupArtifact([string]$File, [string]$Expected) {
    $hash = (Get-FileHash -LiteralPath $File -Algorithm SHA256).Hash
    if ($Expected -notmatch '^[0-9A-Fa-f]{64}$' -or $hash -ne $Expected) { throw "Unexpected SHA256: $File" }
    $version = [Reflection.AssemblyName]::GetAssemblyName($File).Version
    $signature = Get-AuthenticodeSignature -LiteralPath $File
    if (!$signature.SignerCertificate -or $signature.SignatureType -ne 'Authenticode') { throw "No embedded Authenticode signature: $File" }
    $thumbprint = $signature.SignerCertificate.Thumbprint
    Write-SetupResult "INFO  $File version=$version SHA256=$hash signer=$thumbprint Authenticode=$($signature.Status)"
    # Get-AuthenticodeSignature reports UnknownError for an untrusted root on
    # some Windows builds. The harness must additionally verify the exact native
    # trust result *before* loading the installer or touching the registry.
    $releaseSigner = '8010A97506A6992D01525878C4FDC77BBA755FA8'
    if ($signature.Status -ne 'Valid') {
        if ($signature.Status -notin @('UnknownError', 'NotTrusted') -or $thumbprint -ne $releaseSigner -or
            $signature.SignerCertificate.Subject -ne $signature.SignerCertificate.Issuer) {
            throw 'The installer has no valid trusted signature or known self-signed release identity.'
        }
        Write-SetupResult 'INFO  Windows does not trust this signer. Native verification must confirm an untrusted root only.'
    }
    if ([Diagnostics.FileVersionInfo]::GetVersionInfo($File).ProductName -ne 'ManuGuide') {
        throw 'Expected a signed ManuGuide installer.'
    }
}

$previousTemp = $env:TEMP
$previousTmp = $env:TMP
$targetHandle = $null
try {
    $target = (Get-Item -LiteralPath $TargetInstaller).FullName
    $targetHandle = [IO.File]::OpenRead($target)
    Test-SetupArtifact $target $TargetSha256
    $parameters = @($target, $run, $(if ($VerifyOnly) { 'verify' } else { 'exercise' }), $TargetSha256)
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
    $env:TEMP = $previousTemp
    $env:TMP = $previousTmp
}
