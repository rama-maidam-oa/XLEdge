# post_build.ps1 - XLEdge.Addin.Core
#
# Publishes the freshly built core as a release: SetupFiles\<Configuration>\Manifest\ gets
#   v<version>_<releaseDate>.zip  - every file of the build output except *.pdb / *.xml
#   manifest.json                 - a one-entry array the XLEdge loader reads (version, releaseDate,
#                                   folderName, fileName, checksum = SHA-256 of the zip, contractVersion, ...)
# The shell's own post-build copies this folder into its bin\<Configuration>\AddinCore\Manifest\ so the next
# Excel start (or Reload Add-in) installs it.
param(
    [Parameter(Mandatory)][string]$TargetDir,
    [Parameter(Mandatory)][string]$Configuration,
    # Tests pass a stand-in sign_file.cmd; empty = the twin root's (XLEdge.Build\sign.ps1 decides).
    [string]$SignScript
)
$ErrorActionPreference = 'Stop'
try {
    # MSBuild passes "$(TargetDir) " (a trailing space keeps the closing quote from being escaped by the trailing '\').
    $TargetDir = $TargetDir.Trim().TrimEnd('\', '"').Trim()
    $projectDir = $PSScriptRoot
    $outDir = Join-Path $projectDir "SetupFiles\$Configuration\Manifest"
    $coreDll = Join-Path $TargetDir 'XLEdge.Addin.Core.dll'

    # Assembly version without loading (no file lock). Three parts (11.1.3), as GLSense's manifest writes it.
    $asmVersion = [Reflection.AssemblyName]::GetAssemblyName($coreDll).Version
    $version = '{0}.{1}.{2}' -f $asmVersion.Major, $asmVersion.Minor, $asmVersion.Build

    # ContractInfo.Version is read as text from its source file. Loading the DLL via [Reflection.Assembly] in a child
    # powershell got this script quarantined by Bitdefender (CMD:Heur.BZC.PZQ.Boxter.985, 30-Oct/06-Nov/13-Nov-2026).
    $contractInfo = Join-Path (Split-Path -Parent $projectDir) 'XLEdge.Contracts\ContractInfo.cs'
    $match = Select-String -LiteralPath $contractInfo -Pattern 'const\s+int\s+Version\s*=\s*(\d+)\s*;' | Select-Object -First 1
    $contractVersion = if ($match) { [int]$match.Matches[0].Groups[1].Value } else { 0 }
    if ($contractVersion -lt 1) { throw "Could not read XLEdge.Contracts.ContractInfo.Version from $contractInfo" }

    # OISR-23149: the MSI this core belongs to, read as text from XLEdgeSharedVersion.cs (same reason as above). A shell whose
    # own InstallerRelease is earlier tells the user to install the new MSI instead of reloading. Missing = no requirement.
    $sharedVersion = Join-Path (Split-Path -Parent $projectDir) 'XLEdgeSharedVersion.cs'
    $installerMatch = Select-String -LiteralPath $sharedVersion -Pattern 'AssemblyMetadata\("InstallerRelease",\s*"(\d{4}-\d{2}-\d{2})"\)' | Select-Object -First 1
    $installerRelease = if ($installerMatch) { $installerMatch.Matches[0].Groups[1].Value } else { $null }
    if (-not $installerRelease) { Write-Warning "InstallerRelease not found in $sharedVersion - manifest gets no requiresInstaller." }

    $releaseDate = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
    # Same rule as ReleaseHistoryStore.BuildFolderName: characters invalid in file names become '-'.
    $invalid = [IO.Path]::GetInvalidFileNameChars()
    $safeDate = -join ($releaseDate.ToCharArray() | ForEach-Object { if ($invalid -contains $_) { '-' } else { $_ } })
    $folderName = "v${version}_$safeDate"
    $fileName = "$folderName.zip"

    $notesFile = Join-Path $projectDir 'ReleaseNotes.txt'
    $notes = 'Published by the XLEdge build process'
    if (Test-Path -LiteralPath $notesFile) {
        $first = Get-Content -LiteralPath $notesFile -TotalCount 1
        if ($first -and $first.Trim()) { $notes = $first.Trim() }
    }

    New-Item -ItemType Directory -Force -Path $outDir | Out-Null
    Get-ChildItem -LiteralPath $outDir -File | Where-Object { $_.Extension -eq '.zip' -or $_.Name -eq 'manifest.json' } | ForEach-Object { Remove-Item -LiteralPath $_.FullName -Force }

    # Release: the core DLL is signed before it is zipped (the zip's checksum covers the signed bytes; GLSense's order).
    $signArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path (Split-Path -Parent $projectDir) 'XLEdge.Build\sign.ps1'),
                  '-File', $coreDll, '-Configuration', $Configuration)
    if ($SignScript) { $signArgs += @('-SignScript', $SignScript) }
    & powershell @signArgs
    if ($LASTEXITCODE -ne 0) { throw "signing $coreDll failed" }

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zipPath = Join-Path $outDir $fileName
    $archive = [IO.Compression.ZipFile]::Open($zipPath, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $root = (Get-Item -LiteralPath $TargetDir).FullName.TrimEnd('\') + '\'
        Get-ChildItem -LiteralPath $TargetDir -Recurse -File |
            Where-Object { $_.Extension -notin '.pdb', '.xml', '.zip' -and $_.FullName -notlike "$($root)AddinCore\*" } |
            ForEach-Object {
                $entry = $_.FullName.Substring($root.Length).Replace('\', '/')
                [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $_.FullName, $entry, [IO.Compression.CompressionLevel]::Optimal) | Out-Null
            }
    }
    finally {
        $archive.Dispose()
    }

    $sha = [Security.Cryptography.SHA256]::Create()
    try { $checksum = ([BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($zipPath)))).Replace('-', '') }
    finally { $sha.Dispose() }

    # Same fields, order and layout as GLSense's manifest.json (GLSense.Addin.Core\post_build.cmd), plus XLEdge's
    # contractVersion, which the loader needs to refuse a core built against a newer contract. "release" is written
    # true; Online Reload lists only server releases whose "release" is true (any case) or missing
    # (XLEdge\Online\OnlineReleaseFilter.cs), so earlier fix builds can be set to false on the server.
    $quote = { param($s) '"' + (($s -replace '\\', '\\') -replace '"', '\"' -replace "`r", '\r' -replace "`n", '\n' -replace "`t", '\t') + '"' }
    $json = @(
        '[',
        '  {',
        "    ""version"": $(& $quote $version),",
        "    ""releaseDate"": $(& $quote $releaseDate),",
        '    "release": true,',
        $(if ($installerRelease) { "    ""requiresInstaller"": $(& $quote $installerRelease)," }),
        "    ""folderName"": $(& $quote $folderName),",
        "    ""fileName"": $(& $quote $fileName),",
        "    ""checksum"": $(& $quote $checksum),",
        "    ""notes"": $(& $quote $notes),",
        '    "mandatory": false,',
        "    ""contractVersion"": $contractVersion",
        '  }',
        ']'
    ) | Where-Object { $null -ne $_ }
    $json = $json -join "`r`n"
    [IO.File]::WriteAllText((Join-Path $outDir 'manifest.json'), $json, (New-Object Text.UTF8Encoding $false))

    # Release: the MSI's first core - a byte copy of the published zip under a fixed name, so the setup project never changes
    # per release (GLSense CLAUDE.md 63); the setup project pairs it with this build's manifest.json.
    if ($Configuration -eq 'Release') {
        $payloadDir = Join-Path $projectDir 'SetupFiles\Release\InstallerPayload'
        New-Item -ItemType Directory -Force -Path $payloadDir | Out-Null
        Get-ChildItem -LiteralPath $payloadDir -File | ForEach-Object { Remove-Item -LiteralPath $_.FullName -Force }
        $payloadPath = Join-Path $payloadDir 'OrbitXLEdge.zip'
        Copy-Item -LiteralPath $zipPath -Destination $payloadPath -Force
    }

    Write-Output "XLEdge.Addin.Core post-build: published $fileName (contract $contractVersion) to $outDir"
    exit 0
}
catch {
    Write-Output "error XLEDGE0001: XLEdge.Addin.Core post-build failed: $($_.Exception.Message)"
    # A half-written zip or manifest must not be staged by the shell's post-build as a release.
    if ($outDir) {
        foreach ($partial in @($zipPath, (Join-Path $outDir 'manifest.json'), $payloadPath)) {
            if ($partial -and (Test-Path -LiteralPath $partial)) { Remove-Item -LiteralPath $partial -Force -ErrorAction SilentlyContinue }
        }
    }
    exit 1
}
