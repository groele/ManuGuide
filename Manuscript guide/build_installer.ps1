# PowerShell Script to Build VSTO Release & Package into EXE Installer

param([string]$SigningThumbprint = $env:MANUGUIDE_SIGNING_THUMBPRINT)

$ErrorActionPreference = "Stop"
$SigningThumbprint = ($SigningThumbprint -replace '\s','').ToUpperInvariant()
if ($SigningThumbprint -notmatch '^[A-F0-9]{40}$') {
    throw 'Set MANUGUIDE_SIGNING_THUMBPRINT or supply -SigningThumbprint for a local code-signing certificate.'
}
$signer = Get-Item -LiteralPath "Cert:/CurrentUser/My/$SigningThumbprint"
if (-not $signer.HasPrivateKey -or $signer.NotBefore -gt (Get-Date) -or $signer.NotAfter -le (Get-Date)) {
    throw 'The selected signing certificate is outside its validity period or lacks a private key.'
}

Write-Host "==================================================" -ForegroundColor Cyan
Write-Host "  Manuscript Guide Word VSTO Add-In Installer Builder" -ForegroundColor Cyan
Write-Host "==================================================" -ForegroundColor Cyan

# Step 1: Locate MSBuild
Write-Host "[1/3] Locating MSBuild..." -ForegroundColor Yellow
$msBuildPaths = @(
    "C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files\Microsoft Visual Studio\2022\Professional\MSBuild\Current\Bin\MSBuild.exe",
    "C:\Program Files\Microsoft Visual Studio\2022\Enterprise\MSBuild\Current\Bin\MSBuild.exe"
)

$vswhere = Join-Path ([Environment]::GetFolderPath('ProgramFilesX86')) 'Microsoft Visual Studio\Installer\vswhere.exe'
if (Test-Path $vswhere) {
    $msBuildPaths = @(& $vswhere -products '*' -find 'MSBuild\Current\Bin\MSBuild.exe') + $msBuildPaths
}
$msBuildExe = $null
foreach ($path in $msBuildPaths) {
    if (-not (Test-Path -LiteralPath $path)) { continue }
    $root = Split-Path (Split-Path (Split-Path $path))
    if (Test-Path "$root/Microsoft/VisualStudio/*/OfficeTools/Microsoft.VisualStudio.Tools.Office.targets") {
        $msBuildExe = $path
        break
    }
}

# Step 2: Compile Release Build
Write-Host "[2/3] Checking Release binaries and MSBuild..." -ForegroundColor Yellow
$projectPath = Join-Path $PSScriptRoot "Manuscript guide.csproj"
$releaseBinDir = Join-Path $PSScriptRoot "bin\Release"
$targetDll = Join-Path $releaseBinDir "Manuscript guide.dll"

if (-not $msBuildExe) { throw 'MSBuild with Office Tools is required.' }
& $msBuildExe $projectPath /p:Configuration=Release /p:Platform=AnyCPU /p:ManuGuidePackageOnly=true /p:UseSharedCompilation=false /p:SignManifests=true "/p:ManifestCertificateThumbprint=$SigningThumbprint" /v:m
if ($LASTEXITCODE -ne 0) { throw 'Release build failed. Refusing to package old binaries.' }
$payload = @('Manuscript guide.dll','Manuscript guide.vsto','Manuscript guide.dll.manifest','Microsoft.Office.Tools.Common.v4.0.Utilities.dll')
foreach ($file in $payload) {
    if (-not (Test-Path -LiteralPath (Join-Path $releaseBinDir $file))) { throw "Missing $file" }
}

foreach ($name in @('Manuscript guide.vsto','Manuscript guide.dll.manifest')) {
    [xml]$manifest = Get-Content -LiteralPath (Join-Path $releaseBinDir $name) -Raw -Encoding UTF8
    if ($name.EndsWith('.vsto') -and $manifest.assembly.description.publisher -ne 'ManuGuide') {
        throw 'Unexpected VSTO publisher.'
    }
    $nodes = $manifest.SelectNodes("//*[local-name()='X509Certificate']")
    $matchesSigner = $false
    foreach ($node in $nodes) {
        $leaf = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new([Convert]::FromBase64String($node.InnerText))
        if ($leaf.Thumbprint -eq $SigningThumbprint) { $matchesSigner = $true }
        $leaf.Dispose()
    }
    if (-not $matchesSigner) { throw "Unexpected or missing manifest signer in $name" }
}

# Ensure dist output folder exists
$distDir = Join-Path $PSScriptRoot "dist"
if (-not (Test-Path $distDir)) {
    New-Item -ItemType Directory -Path $distDir | Out-Null
}

$version = [Reflection.AssemblyName]::GetAssemblyName($targetDll).Version
$releaseVersion = $version.ToString(3)
foreach ($file in @('Manuscript guide.dll.manifest','Manuscript guide.vsto')) {
    [xml]$descriptor = Get-Content -LiteralPath (Join-Path $releaseBinDir $file) -Raw -Encoding UTF8
    $identity = $descriptor.SelectSingleNode("/*[local-name()='assembly']/*[local-name()='assemblyIdentity']")
    if ($identity.GetAttribute('version') -ne $version.ToString()) { throw "Stale manifest: $file" }
    if ($file.EndsWith('.manifest')) {
        $app = $descriptor.SelectSingleNode("//*[local-name()='appAddIn' and @application='Word']")
        if ($app.GetAttribute('keyName') -cne 'Manuscript guide') { throw 'Unexpected Word registration name.' }
    }
}
$outputExe = Join-Path $distDir ("ManuscriptGuide_Setup_v" + $releaseVersion + ".exe")
Write-Host "[3/3] Building the per-user installer for Word $releaseVersion..." -ForegroundColor Yellow
$installerSource = Join-Path $PSScriptRoot '../Tools/ManuGuideSetup.cs'
$cscExe = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $cscExe)) {
    $cscExe = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
}

if (-not (Test-Path $cscExe)) {
    Write-Error "csc.exe compiler not found on Windows System!"
    exit 1
}

# Zip release binaries into a temporary payload zip
$scratch = Join-Path $PSScriptRoot ("obj/installer-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $scratch | Out-Null
$tempZip = Join-Path $scratch "payload.zip"
$csSourcePath = Join-Path $scratch "installer.cs"
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$archive = [System.IO.Compression.ZipFile]::Open($tempZip, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($file in $payload) {
        [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, (Join-Path $releaseBinDir $file), $file) | Out-Null
    }
} finally { $archive.Dispose() }
$csCode = @"
[assembly: System.Reflection.AssemblyTitle("ManuGuide Installer")]
[assembly: System.Reflection.AssemblyProduct("ManuGuide")]
[assembly: System.Reflection.AssemblyVersion("$version")]
[assembly: System.Reflection.AssemblyFileVersion("$version")]
"@
[System.IO.File]::WriteAllText($csSourcePath, $csCode, [System.Text.Encoding]::UTF8)
& "$cscExe" /nologo /target:winexe /out:"$outputExe" "/res:$tempZip,payload.zip" /r:System.Windows.Forms.dll /r:System.dll /r:System.Core.dll /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll "$csSourcePath" "$installerSource"
if ($LASTEXITCODE -ne 0) { throw "Installer compilation failed." }
Remove-Item $tempZip -Force -ErrorAction SilentlyContinue
Remove-Item $csSourcePath -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $scratch

if (Test-Path $outputExe) {
    $signature = Set-AuthenticodeSignature -LiteralPath $outputExe -Certificate $signer -HashAlgorithm SHA256
    if ($null -eq $signature.SignerCertificate -or $signature.SignerCertificate.Thumbprint -ne $SigningThumbprint -or
        $signature.Status -in @('HashMismatch','NotSigned','NotSupportedFileFormat','Incompatible')) {
        throw "Installer signature check failed: $($signature.Status)"
    }
    if ($signature.Status -ne 'Valid' -and $signer.Issuer -ne $signer.Subject) {
        throw "Installer publisher verification failed: $($signature.StatusMessage)"
    }
    Write-Host "Installer signature status on this computer: $($signature.Status) $($signature.StatusMessage)"
    Write-Host ""
    Write-Host "==================================================" -ForegroundColor Green
    Write-Host "  SUCCESS! EXE Installer built successfully:" -ForegroundColor Green
    Write-Host "  $outputExe" -ForegroundColor Cyan
    Write-Host "==================================================" -ForegroundColor Green
} else {
    Write-Error "Failed to generate installer EXE file!"
    exit 1
}
