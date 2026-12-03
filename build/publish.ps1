<#
.SYNOPSIS
    Builds the release folder (and optionally its .zip) for one architecture.

.DESCRIPTION
    Produces:

        publish\win-x64\SharePointTermStoreManager\
            SharePointTermStoreManager.exe     the launcher: run this
            app\                               the app and all its runtime files
                SharePointTermStoreManager.exe

    and, with -Zip, publish\SharePointTermStoreManager-win-x64.zip holding the contents of that folder. The .zip is
    what a GitHub release carries and what the in-app updater downloads; keep its name (the updater picks the asset
    ending in the architecture, e.g. "-win-x64.zip").

.EXAMPLE
    ./build/publish.ps1
.EXAMPLE
    ./build/publish.ps1 -Runtime win-arm64 -Zip
#>
[CmdletBinding()]
param(
    [ValidateSet('win-x64', 'win-x86', 'win-arm64')]
    [string] $Runtime = 'win-x64',

    [ValidateSet('Release', 'Debug')]
    [string] $Configuration = 'Release',

    # Also write publish\SharePointTermStoreManager-<runtime>.zip.
    [switch] $Zip
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$name = 'SharePointTermStoreManager'
$publish = Join-Path $root 'publish'
$folder = Join-Path $publish "$Runtime\$name"
$zipFile = Join-Path $publish "$name-$Runtime.zip"

function Invoke-DotNet {
    & dotnet @args
    if ($LASTEXITCODE -ne 0) { throw "dotnet $($args[0]) failed (exit code $LASTEXITCODE)." }
}

# Start clean, so files from an older build never end up in the release.
if (Test-Path $folder) { Remove-Item $folder -Recurse -Force }

Write-Host "Publishing the app ($Runtime, $Configuration) to $folder\app"
Invoke-DotNet publish (Join-Path $root "$name\$name.csproj") `
    -c $Configuration -r $Runtime --self-contained true `
    -o (Join-Path $folder 'app') -nologo

Write-Host "Publishing the launcher to $folder"
Invoke-DotNet publish (Join-Path $root "$name.Launcher\$name.Launcher.csproj") `
    -c $Configuration -o $folder -nologo

if ($Zip) {
    if (Test-Path $zipFile) { Remove-Item $zipFile -Force }
    Write-Host "Zipping to $zipFile"
    Compress-Archive -Path (Join-Path $folder '*') -DestinationPath $zipFile -CompressionLevel Optimal
}

Write-Host ''
Write-Host "Done. Run $folder\$name.exe"
