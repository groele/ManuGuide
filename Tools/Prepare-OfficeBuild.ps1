#requires -Version 5.1
<#
.SYNOPSIS
Prepare a private Visual Studio 2022 Office build toolset under obj\OfficeBuild.
.DESCRIPTION
Run with Windows PowerShell 5.1 on Windows with .NET Framework 4.8.
This only prepares files. It does not run MSBuild, install software, register
an Office add-in, import certificates or change the machine's PATH.
Run the release build separately with /p:ManuGuidePackageOnly=true.
.PARAMETER Offline
Use existing packages only. Copy obj\OfficeBuild\Packages to another checkout
to prepare the same toolset there without downloading anything.
.PARAMETER CacheDirectory
Optional read-only directories containing previously downloaded packages.
.EXAMPLE
powershell.exe -NoProfile -File .\Tools\Prepare-OfficeBuild.ps1
.EXAMPLE
.\Tools\Prepare-OfficeBuild.ps1 -Offline -CacheDirectory D:\OfficePackages
#>
[CmdletBinding()]
param([switch]$Offline, [string[]]$CacheDirectory = @())

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression

$repo = Split-Path -Parent $PSScriptRoot
$obj = Join-Path $repo 'obj'
$root = Join-Path $obj 'OfficeBuild'
$cache = Join-Path $root 'Packages'
$stage = Join-Path $root ('.prepare-' + [Guid]::NewGuid().ToString('N'))
$office = 'MSBuild\Microsoft\VisualStudio\v17.0\OfficeTools'
$vs = 'https://download.visualstudio.microsoft.com/download/pr'
$nuget = 'https://api.nuget.org/v3-flatcontainer'

function Assert-LocalItem([string]$Path) {
    if (([IO.File]::GetAttributes($Path) -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
        throw "Refusing to follow a reparse point in the build area: $Path"
    }
}

function Assert-Checksum([string]$Path, [string]$Expected) {
    $actual = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    if ($actual -ne $Expected) { throw "SHA-256 mismatch for $Path. Expected $Expected, got $actual." }
}

function Get-OfficePackage([string]$Name, [string]$Uri, [string]$Hash) {
    $file = Join-Path $cache $Name
    if (Test-Path -LiteralPath $file) {
        Assert-LocalItem $file
        Assert-Checksum $file $Hash
        return $file
    }
    $source = $null
    foreach ($directory in $CacheDirectory) {
        $item = Join-Path $directory $Name
        if (Test-Path -LiteralPath $item -PathType Leaf) { $source = $item; break }
        if ($Name.EndsWith('.nupkg') -and (Test-Path -LiteralPath "$item.zip" -PathType Leaf)) {
            $source = "$item.zip"
            break
        }
    }
    $part = Join-Path $stage "$Name.part"
    if ($source) {
        [IO.File]::Copy((Get-Item -LiteralPath $source).FullName, $part)
    } elseif ($Offline) {
        throw "Offline package missing: $file"
    } else {
        Write-Host "Downloading $Name"
        Invoke-WebRequest -UseBasicParsing -Uri $Uri -OutFile $part -TimeoutSec 180 -MaximumRedirection 0
    }
    Assert-Checksum $part $Hash
    [IO.File]::Move($part, $file)
    return $file
}

function Assert-MicrosoftVsix([string]$Path) {
    $package = [IO.Packaging.Package]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try {
        $manager = [IO.Packaging.PackageDigitalSignatureManager]::new($package)
        if ($manager.VerifySignatures($false) -ne 'Success' -or
            $manager.Signatures[0].Signer.Subject -notmatch '(^|, )O=Microsoft Corporation(,|$)') {
            throw "Invalid Microsoft VSIX package signature: $Path"
        }
    } finally { $package.Close() }
}

function Expand-OfficePackage([string]$Path, [string]$Prefix, [string]$Destination) {
    if ($Path.EndsWith('.vsix')) { Assert-MicrosoftVsix $Path }
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($entry in $archive.Entries) {
            if (!$entry.Name -or !$entry.FullName.StartsWith($Prefix, [StringComparison]::Ordinal)) { continue }
            $relative = [Uri]::UnescapeDataString($entry.FullName.Substring($Prefix.Length))
            if ($relative -match '(^|[\\/])\.\.?([\\/]|$)|:|^[\\/]') { throw "Unexpected archive path: $relative" }
            $file = [IO.Path]::GetFullPath([IO.Path]::Combine($Destination, $relative))
            if (!$file.StartsWith($Destination + '\', [StringComparison]::OrdinalIgnoreCase)) {
                throw "Archive member outside destination: $file"
            }
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($file))
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $file, $false)
        }
    } finally { $archive.Dispose() }
}

function Protect-OfficeRegistration([string]$Path) {
    # Patch only the extracted copy. Keep manifest creation and signing intact.
    $xml = [Xml.XmlDocument]::new()
    $xml.PreserveWhitespace = $true
    $xml.XmlResolver = $null
    $xml.Load($Path)
    foreach ($task in 'SetInclusionListEntry', 'SetOffice2007AddInRegistration') {
        $calls = $xml.SelectNodes("//*[local-name()='Target']/*[local-name()='$task']")
        $expected = if ($task -eq 'SetInclusionListEntry') { 2 } else { 4 }
        if ($calls.Count -ne $expected) { throw "Unexpected number of $task calls in $Path" }
        foreach ($call in $calls) {
            if ($call.HasAttribute('Condition')) { throw "Unexpected condition on $task in $Path" }
            $call.SetAttribute('Condition', '''$(ManuGuidePackageOnly)'' != ''true''')
        }
    }
    $xml.Save($Path)
}

# Reuse an identical toolset without overwriting files in use. Reject stale
# additions or changes, including unexpected MSBuild imports and executables.
function Publish-OfficeDirectory([string]$Source, [string]$Target) {
    if (!(Test-Path -LiteralPath $Target)) {
        [IO.Directory]::Move($Source, $Target)
        return
    }
    Assert-LocalItem $Target
    $children = [IO.Directory]::GetFileSystemEntries($Target)
    if ($children.Length -ne [IO.Directory]::GetFileSystemEntries($Source).Length) {
        throw "Existing tool directory differs from the pinned toolset. Move it aside and retry: $Target"
    }
    foreach ($item in $children) {
        Assert-LocalItem $item
        $candidate = Join-Path $Source ([IO.Path]::GetFileName($item))
        if ([IO.Directory]::Exists($item)) {
            Publish-OfficeDirectory $candidate $item
        } else {
            Assert-Checksum $item (Get-FileHash -LiteralPath $candidate -Algorithm SHA256).Hash
        }
    }
}

foreach ($directory in $obj, $root, $cache) {
    [void][IO.Directory]::CreateDirectory($directory)
    Assert-LocalItem $directory
}
[void][IO.Directory]::CreateDirectory($stage)
$protocol = [Net.ServicePointManager]::SecurityProtocol
try {
    if (!$Offline) { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 }
    # VS 2022 17.14.47 release catalog. Pin the expected digests in this script,
    # independent of download responses or the mutable Visual Studio channel.
    $build = Get-OfficePackage 'Microsoft.Build.vsix' "$vs/bd279649-2725-4d57-b2ca-20240e3fd7fa/dd60a169e94ae9a682ac1a83c2785588392114ac65164eb5605acd89ee7f2426/Microsoft.Build.vsix" 'DD60A169E94AE9A682AC1A83C2785588392114AC65164EB5605ACD89EE7F2426'
    $deps = Get-OfficePackage 'deps.vsix' "$vs/58af20f6-56e8-48a0-86d3-115fb110097b/02cf79e4335684c439d5cb5d587aec12bccb53037869c5aea93aca62a6f42a31/payload.vsix" '02CF79E4335684C439D5CB5D587AEC12BCCB53037869C5AEA93ACA62A6F42A31'
    $vsto = Get-OfficePackage 'Microsoft.VisualStudio.Vsto.BuildTools.vsix' "$vs/a598ff6d-373f-45b1-bee0-d0518ea3b9d3/e30855fc503450c77316be751071721093e9f760e016077cb2c66f819dec5dbf/Microsoft.VisualStudio.Vsto.BuildTools.vsix" 'E30855FC503450C77316BE751071721093E9F760E016077CB2C66F819DEC5DBF'
    $sign = Get-OfficePackage 'ClickOnceSignTool.cab' "$vs/58af20f6-56e8-48a0-86d3-115fb110097b/749d7b51e68c04c169eb1c106a7ad50f5f527346e493cd02413ceb934adfc19b/cab1.cab" '749D7B51E68C04C169EB1C106A7AD50F5F527346E493CD02413CEB934ADFC19B'
    $interop = Get-OfficePackage 'Microsoft.VisualStudio.Interop.17.14.40260.nupkg' "$nuget/microsoft.visualstudio.interop/17.14.40260/microsoft.visualstudio.interop.17.14.40260.nupkg" 'C449BE36A408CED4F27551CCCD0EF49790E7DA092CDE194AEC3F8CD5DD11E14A'
    $roslyn = Get-OfficePackage 'microsoft.net.compilers.toolset.4.8.0.nupkg' "$nuget/microsoft.net.compilers.toolset/4.8.0/microsoft.net.compilers.toolset.4.8.0.nupkg" '37333F4F1E2CE55E621355D6DA651DC23D4CB5F94A8F76B9478816E87F110AD9'
    $framework = Get-OfficePackage 'microsoft.netframework.referenceassemblies.net472.1.0.3.nupkg' "$nuget/microsoft.netframework.referenceassemblies.net472/1.0.3/microsoft.netframework.referenceassemblies.net472.1.0.3.nupkg" 'FFA0A5570A39F911399164D0581FFDDEF99B5E3DFBAA5F220E5CE22969BCF57C'

    Expand-OfficePackage $build 'Contents/MSBuild/' "$stage\MSBuild"
    Expand-OfficePackage $deps 'Contents/MSBuild/' "$stage\MSBuild"
    Expand-OfficePackage $vsto 'Contents/' $stage
    Expand-OfficePackage $interop 'lib/net472/' "$stage\$office"
    Expand-OfficePackage $roslyn 'tasks/net472/' "$stage\Roslyn\tasks\net472"
    Expand-OfficePackage $framework 'build/.NETFramework/v4.7.2/' "$stage\Framework\build\.NETFramework\v4.7.2"
    [void][IO.Directory]::CreateDirectory("$stage\SignTool")
    & "$env:SystemRoot\System32\expand.exe" $sign "$stage\SignTool\signtool.exe" | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'ClickOnce SignTool extraction failed.' }
    Assert-Checksum "$stage\SignTool\signtool.exe" '7065B5A7B6E66A2D66AFE6C1CEF38F1221B787B9470574262C9B89BB32154F11'
    foreach ($entry in 'MSBuild\Current\Bin\MSBuild.exe', 'Roslyn\tasks\net472\csc.exe',
        "$office\Microsoft.VisualStudio.Tools.Applications.BuildTasks.dll",
        "$office\Microsoft.VisualStudio.Tools.Office.BuildTasks.dll", "$office\Microsoft.VisualStudio.Interop.dll",
        'Common7\IDE\ReferenceAssemblies\v4.0\Microsoft.Office.Tools.Common.v4.0.Utilities.dll', 'SignTool\signtool.exe') {
        $signature = Get-AuthenticodeSignature -LiteralPath (Join-Path $stage $entry)
        if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch '(^|, )O=Microsoft Corporation(,|$)') {
            throw "Invalid Microsoft signature for $entry ($($signature.Status))."
        }
    }
    Protect-OfficeRegistration "$stage\$office\Microsoft.VisualStudio.Tools.Office.targets"
    foreach ($folder in 'MSBuild', 'Common7', 'Roslyn', 'Framework', 'SignTool') {
        Publish-OfficeDirectory "$stage\$folder" "$root\$folder"
    }
    Write-Host "Prepared Microsoft Office build tools at $root"
} finally {
    [Net.ServicePointManager]::SecurityProtocol = $protocol
    # This directory has a per-run name and contains only extracted copies.
    $full = [IO.Path]::GetFullPath($stage)
    if ([IO.Path]::GetDirectoryName($full) -eq $root -and [IO.Path]::GetFileName($full) -match '^\.prepare-[0-9a-f]{32}$') {
        Assert-LocalItem $full
        [IO.Directory]::Delete($full, $true)
    }
}
