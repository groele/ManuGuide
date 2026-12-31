# PowerShell Script to Build VSTO Release & Package into EXE Installer

param(
    [string]$SigningThumbprint = $env:MANUGUIDE_SIGNING_THUMBPRINT,
    [switch]$UsePrivateTools,
    [switch]$BuildTests,
    [ValidatePattern('^https?://[^\s]+$')]
    [string]$TimestampUrl
)

$ErrorActionPreference = "Stop"
$SigningThumbprint = ($SigningThumbprint -replace '\s','').ToUpperInvariant()
if ($SigningThumbprint -notmatch '^[A-F0-9]{40}$') {
    throw 'Set MANUGUIDE_SIGNING_THUMBPRINT or supply -SigningThumbprint for a local code-signing certificate.'
}
$signer = Get-Item -LiteralPath "Cert:/CurrentUser/My/$SigningThumbprint"
if (-not $signer.HasPrivateKey -or $signer.NotBefore -gt (Get-Date) -or $signer.NotAfter -le (Get-Date)) {
    throw 'The selected signing certificate is outside its validity period or lacks a private key.'
}
if (-not (Get-ChildItem Cert:/CurrentUser/My -CodeSigningCert | Where-Object Thumbprint -eq $SigningThumbprint)) {
    throw 'The selected certificate is not available for code signing.'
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

$options = @('/nologo', '/nr:false', '/v:minimal', '/p:Configuration=Release', '/p:Platform=AnyCPU',
    '/p:ManuGuidePackageOnly=true', '/p:UseSharedCompilation=false', '/p:SignManifests=true',
    "/p:ManifestCertificateThumbprint=$SigningThumbprint")
if ($TimestampUrl) {
    $options += "/p:ManifestTimestampUrl=$TimestampUrl"
}
$oldPath, $oldReferencePath, $oldFrameworkRoot = $env:PATH, $env:ReferencePath, $env:TargetFrameworkRootPath
try {
    if ($UsePrivateTools) {
        $tools = Join-Path (Split-Path -Parent $PSScriptRoot) 'obj\OfficeBuild'
        $msBuildExe = Join-Path $tools 'MSBuild\Current\Bin\MSBuild.exe'
        $refs = Join-Path $tools 'Common7\IDE\ReferenceAssemblies\v4.0'
        $vsTools = Join-Path $tools 'MSBuild\Microsoft\VisualStudio\v17.0'
        $roslyn = Join-Path $tools 'Roslyn\tasks\net472'
        $framework = Join-Path $tools 'Framework\build'
        foreach ($required in @($msBuildExe, "$vsTools\OfficeTools\Microsoft.VisualStudio.Tools.Office.targets",
            "$refs\Microsoft.Office.Tools.Word.dll", "$roslyn\csc.exe", "$framework\.NETFramework\v4.7.2\mscorlib.dll",
            "$tools\SignTool\signtool.exe")) {
            if (-not (Test-Path -LiteralPath $required -PathType Leaf)) {
                throw "Missing $required. Run Tools\Prepare-OfficeBuild.ps1 in Windows PowerShell first."
            }
        }
        $env:ReferencePath = "$refs;$refs\Office15"
        $env:TargetFrameworkRootPath = $framework + '\'
        $env:PATH = "$tools\SignTool;" + $oldPath
        $options += @("/p:VSToolsPath=$vsTools", "/p:RoslynTargetsPath=$roslyn", "/p:CscToolPath=$roslyn",
            '/p:LangVersion=latest', "/p:FrameworkPathOverride=$framework\.NETFramework\v4.7.2", '/p:VisualStudioVersion=17.0')
    }
    if (-not $msBuildExe) { throw 'Install Visual Studio with Office Tools or prepare the private tools and use -UsePrivateTools.' }
    & $msBuildExe $projectPath @options
    if ($LASTEXITCODE -ne 0) { throw 'Release build failed. Refusing to package old binaries.' }
    if ($BuildTests) {
        $tests = Join-Path (Split-Path -Parent $PSScriptRoot) 'Tests\ManuscriptGuide.RegressionTests'
        & $msBuildExe "$tests\ManuscriptGuide.RegressionTests.csproj" @options /p:BuildProjectReferences=false
        if ($LASTEXITCODE -ne 0) { throw 'Regression build failed.' }
        foreach ($name in 'Manuscript guide.dll', 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll') {
            $source = Join-Path $releaseBinDir $name
            $tested = Join-Path "$tests\bin\Release" $name
            Copy-Item -LiteralPath $source -Destination $tested -Force
            if ((Get-FileHash -LiteralPath $source).Hash -ne (Get-FileHash -LiteralPath $tested).Hash) {
                throw "Regression payload mismatch: $name"
            }
        }
    }
} finally {
    $env:PATH, $env:ReferencePath, $env:TargetFrameworkRootPath = $oldPath, $oldReferencePath, $oldFrameworkRoot
}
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
try {
$tempZip = Join-Path $scratch "payload.zip"
$csSourcePath = Join-Path $scratch "installer.cs"
$candidate = Join-Path $scratch ([IO.Path]::GetFileName($outputExe))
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
& "$cscExe" /nologo /target:winexe /out:"$candidate" "/res:$tempZip,payload.zip" /r:System.Windows.Forms.dll /r:System.dll /r:System.Core.dll /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll "$csSourcePath" "$installerSource"
if ($LASTEXITCODE -ne 0) { throw "Installer compilation failed." }
Remove-Item $tempZip -Force -ErrorAction SilentlyContinue
Remove-Item $csSourcePath -Force -ErrorAction SilentlyContinue
if (Test-Path -LiteralPath $candidate) {
    $signature = Set-AuthenticodeSignature -LiteralPath $candidate -Certificate $signer -HashAlgorithm SHA256
    if ($TimestampUrl) {
        # RFC 3161 covers the embedded signature. A timestamp doesn't grant
        # trust to a self-signed publisher. Verify signer and TSA separately.
        if (!$signature.SignerCertificate -or $signature.SignerCertificate.Thumbprint -ne $SigningThumbprint) {
            throw 'Refusing to timestamp an unexpected installer signer.'
        }
        $signTool = if ($UsePrivateTools) { Join-Path $tools 'SignTool\signtool.exe' }
            else { (Get-Command signtool.exe -CommandType Application -ErrorAction Stop).Source }
        & $signTool timestamp /tr $TimestampUrl /td SHA256 $candidate
        if ($LASTEXITCODE -ne 0) { throw 'RFC 3161 timestamp failed. Existing package retained.' }
        $signature = Get-AuthenticodeSignature -LiteralPath $candidate
        if (!$signature.TimeStamperCertificate) { throw 'Missing installer timestamp.' }
        Write-Host "Installer timestamp authority: $($signature.TimeStamperCertificate.Subject)"
    }
    if ($null -eq $signature.SignerCertificate -or $signature.SignerCertificate.Thumbprint -ne $SigningThumbprint -or
        $signature.Status -in @('HashMismatch','NotSigned','NotSupportedFileFormat','Incompatible')) {
        throw "Installer signature check failed: $($signature.Status)"
    }
    if ($signature.Status -ne 'Valid' -and $signer.Issuer -ne $signer.Subject) {
        throw "Installer publisher verification failed: $($signature.StatusMessage)"
    }
    Write-Host "Installer signature status on this computer: $($signature.Status) $($signature.StatusMessage)"
    $digest = (Get-FileHash -Algorithm SHA256 -LiteralPath $candidate).Hash.ToLowerInvariant()
    [IO.File]::WriteAllText("$candidate.sha256", "$digest  $([IO.Path]::GetFileName($outputExe))" + [Environment]::NewLine, [Text.Encoding]::ASCII)
    # A real backup path also avoids Windows PowerShell 5.1 coercing null to an empty string.
    $previousExe = Join-Path $scratch 'previous.exe'
    $previousSum = Join-Path $scratch 'previous.sha256'
    if ([IO.File]::Exists($outputExe)) { [IO.File]::Replace($candidate, $outputExe, $previousExe) }
    else { [IO.File]::Move($candidate, $outputExe) }
    try {
        if ([IO.File]::Exists("$outputExe.sha256")) {
            [IO.File]::Replace("$candidate.sha256", "$outputExe.sha256", $previousSum)
        } else {
            [IO.File]::Move("$candidate.sha256", "$outputExe.sha256")
        }
    } catch {
        if ([IO.File]::Exists($previousExe)) { [IO.File]::Replace($previousExe, $outputExe, $candidate) }
        else { [IO.File]::Move($outputExe, $candidate) }
        throw
    }
    foreach ($backup in $previousExe, $previousSum) {
        if ([IO.File]::Exists($backup)) { [IO.File]::Delete($backup) }
    }
    Write-Host "SHA-256: $digest"
    Write-Host ""
    Write-Host "==================================================" -ForegroundColor Green
    Write-Host "  SUCCESS! EXE Installer built successfully:" -ForegroundColor Green
    Write-Host "  $outputExe" -ForegroundColor Cyan
    Write-Host "==================================================" -ForegroundColor Green
} else {
    Write-Error "Failed to generate installer EXE file!"
    exit 1
}
} finally {
    if (Test-Path -LiteralPath $scratch) {
        Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
    }
}
