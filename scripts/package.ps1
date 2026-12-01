[CmdletBinding()]
param(
    [string]$Version = "1.0.0",
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"

$root      = Split-Path -Parent $PSScriptRoot
$date      = Get-Date -Format "yyyy-MM-dd"
$name      = "D365.OnPrem.McpServer"
$stage     = Join-Path $env:TEMP "$name-$Version"
$artifacts = Join-Path $root "artifacts"

if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Path $stage | Out-Null
New-Item -ItemType Directory -Path $artifacts -Force | Out-Null

$items = @(
    "Crm", "Json", "Sdk", "Tools", "scripts",
    "Program.cs",
    "D365.OnPrem.McpServer.csproj",
    "D365.OnPrem.McpServer.sln",
    "README.md",
    "mcp-config.sample.json",
    "nuget.config",
    ".gitignore"
)

foreach ($item in $items) {
    $src = Join-Path $root $item
    if (Test-Path $src) { Copy-Item $src -Destination $stage -Recurse -Force }
}

$bin = Join-Path $root "bin\$Configuration\net48"
if (Test-Path $bin) {
    $destBin = Join-Path $stage "bin\$Configuration\net48"
    New-Item -ItemType Directory -Path $destBin -Force | Out-Null
    Copy-Item (Join-Path $bin "*") -Destination $destBin -Recurse -Force
}

$packageInfo = @"
$name package
Version : $Version
Built   : $date
Target  : .NET Framework 4.8
Tools   : 64
Entry   : bin\$Configuration\net48\$name.exe
Source  : full source tree included
"@
Set-Content -Path (Join-Path $stage "PACKAGE.txt") -Value $packageInfo -Encoding UTF8

$zip = Join-Path $artifacts "$name-v$Version-$date.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path (Join-Path $stage "*") -DestinationPath $zip -CompressionLevel Optimal

$hash = Get-FileHash $zip -Algorithm SHA256
$size = (Get-Item $zip).Length

Write-Host "Created : $zip"
Write-Host ("Size    : {0:N0} bytes" -f $size)
Write-Host "SHA256  : $($hash.Hash)"
