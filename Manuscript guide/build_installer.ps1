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

$outputExe = Join-Path $distDir "ManuscriptGuide_Setup_v1.2.0.exe"

# Step 3: Locate Inno Setup Compiler (ISCC.exe)
Write-Host "[3/3] Locating Packaging Compiler..." -ForegroundColor Yellow
$isccPaths = @(
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe",
    "$env:LocalAppData\Programs\Inno Setup 6\ISCC.exe"
)

$isccExe = $null
foreach ($path in $isccPaths) {
    if (Test-Path $path) {
        $isccExe = $path
        break
    }
}

if (-not $isccExe) {
    $cmdLookup = Get-Command iscc -ErrorAction SilentlyContinue
    if ($cmdLookup) {
        $isccExe = $cmdLookup.Path
    }
}

if ($isccExe) {
    Write-Host "Using Inno Setup Compiler at: $isccExe" -ForegroundColor Green
    $issScript = Join-Path $PSScriptRoot "installer.iss"
    Write-Host "Building EXE installer with Inno Setup..." -ForegroundColor Yellow
    & "$isccExe" "$issScript"
    if ($LASTEXITCODE -ne 0) { throw 'Inno Setup failed.' }
} else {
    Write-Host "Inno Setup not detected. Building standalone C# self-extracting installer using csc.exe..." -ForegroundColor Yellow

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
    $csCode = @'
using System;
using System.IO;
using System.IO.Compression;
using System.Diagnostics;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: System.Reflection.AssemblyTitle("ManuGuide Installer")]
[assembly: System.Reflection.AssemblyProduct("ManuGuide")]
[assembly: System.Reflection.AssemblyVersion("1.2.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.2.0.0")]

namespace ManuscriptGuideInstaller
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            bool isUninstall = (args.Length > 0 && args[0].Equals("/uninstall", StringComparison.OrdinalIgnoreCase));
            if (isUninstall)
            {
                DoUninstall();
                return;
            }

            DialogResult dr = MessageBox.Show(
                "Welcome to Manuscript guide Word Add-In Installer.\n\nDo you want to install the plugin now?",
                "Manuscript guide Installer",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (dr == DialogResult.Yes)
            {
                DoInstall();
            }
        }

        static void DoInstall()
        {
            try
            {
                Process[] processes = Process.GetProcessesByName("WINWORD");
                if (processes.Length > 0)
                {
                    MessageBox.Show(
                        "Microsoft Word is currently running. Please close Word before continuing.",
                        "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                string installDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ManuscriptGuide");
                if (!Directory.Exists(installDir))
                {
                    Directory.CreateDirectory(installDir);
                }

                var assembly = System.Reflection.Assembly.GetExecutingAssembly();
                string zipPath = Path.Combine(installDir, "payload.zip");

                using (Stream stream = assembly.GetManifestResourceStream("payload.zip"))
                {
                    if (stream == null)
                    {
                        MessageBox.Show("Embedded payload.zip resource not found!", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    using (FileStream fs = new FileStream(zipPath, FileMode.Create))
                    {
                        stream.CopyTo(fs);
                    }
                }

                using (ZipArchive archive = ZipFile.OpenRead(zipPath))
                {
                    foreach (ZipArchiveEntry entry in archive.Entries)
                    {
                        string destinationPath = Path.Combine(installDir, entry.FullName);
                        string dir = Path.GetDirectoryName(destinationPath);
                        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                        {
                            Directory.CreateDirectory(dir);
                        }
                        if (!string.IsNullOrEmpty(entry.Name))
                        {
                            entry.ExtractToFile(destinationPath, true);
                        }
                    }
                }
                if (File.Exists(zipPath)) File.Delete(zipPath);

                string addinRegPath = @"Software\Microsoft\Office\Word\Addins\Manuscript_guide";
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(addinRegPath))
                {
                    if (key != null)
                    {
                        key.SetValue("FriendlyName", "Manuscript guide", RegistryValueKind.String);
                        key.SetValue("Description", "Word 论文写作辅助插件", RegistryValueKind.String);
                        string vstoFile = Path.Combine(installDir, "Manuscript guide.vsto");
                        string manifestPath = "file:///" + vstoFile.Replace('\\', '/') + "|vstolocal";
                        key.SetValue("Manifest", manifestPath, RegistryValueKind.String);
                        key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                    }
                }

                string uninstallRegPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ManuscriptGuide";
                using (RegistryKey uninstKey = Registry.CurrentUser.CreateSubKey(uninstallRegPath))
                {
                    if (uninstKey != null)
                    {
                        uninstKey.SetValue("DisplayName", "Manuscript guide (Word AddIn)", RegistryValueKind.String);
                        uninstKey.SetValue("DisplayVersion", "1.2.0", RegistryValueKind.String);
                        uninstKey.SetValue("Publisher", "ManuGuide", RegistryValueKind.String);
                        uninstKey.SetValue("UninstallString", "\"" + assembly.Location + "\" /uninstall", RegistryValueKind.String);
                    }
                }

                MessageBox.Show("Installation successful!\n\nThe plugin has been registered to Microsoft Word. Please launch Word to use it.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error during installation:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        static void DoUninstall()
        {
            try
            {
                Process[] processes = Process.GetProcessesByName("WINWORD");
                if (processes.Length > 0)
                {
                    MessageBox.Show(
                        "Microsoft Word is currently running. Please close Word before uninstalling.",
                        "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DialogResult dr = MessageBox.Show(
                    "Are you sure you want to uninstall Manuscript guide?",
                    "Confirm Uninstall",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);

                if (dr != DialogResult.Yes) return;

                Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Office\Word\Addins\Manuscript_guide", false);
                Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\ManuscriptGuide", false);

                string installDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ManuscriptGuide");
                if (Directory.Exists(installDir))
                {
                    foreach (string file in new [] { "Manuscript guide.dll", "Manuscript guide.dll.manifest",
                        "Manuscript guide.vsto", "Microsoft.Office.Tools.Common.v4.0.Utilities.dll" })
                    {
                        File.Delete(Path.Combine(installDir, file));
                    }
                    if (Directory.GetFileSystemEntries(installDir).Length == 0)
                        Directory.Delete(installDir, false);
                }

                MessageBox.Show("Uninstall completed successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error during uninstallation:\n" + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
'@
    [System.IO.File]::WriteAllText($csSourcePath, $csCode, [System.Text.Encoding]::UTF8)

    Write-Host "Compiling standalone EXE with csc.exe..." -ForegroundColor Gray
    & "$cscExe" /target:winexe /out:"$outputExe" "/res:$tempZip,payload.zip" /r:System.Windows.Forms.dll /r:System.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll "$csSourcePath"

    if ($LASTEXITCODE -ne 0) { throw "Installer compilation failed." }
    Remove-Item $tempZip -Force -ErrorAction SilentlyContinue
    Remove-Item $csSourcePath -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $scratch
}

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
