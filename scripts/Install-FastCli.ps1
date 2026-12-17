[CmdletBinding()]
param([switch]$NoRestore)

$ErrorActionPreference = 'Stop'
$managed = (Get-Command pptcli.exe -CommandType Application -ErrorAction Stop).Source
$runtime = if ([Runtime.InteropServices.RuntimeInformation]::OSArchitecture -eq 'Arm64') { 'win-arm64' } else { 'win-x64' }
$project = Join-Path $PSScriptRoot '..\src\PptMcp.CLI.Native'
$options = @()
if ($NoRestore) { $options += '--no-restore' }
# Select the native project's .NET 10 SDK rather than the managed solution's .NET 9 SDK.
Push-Location $project
try {
    dotnet publish -c Release -r $runtime -nr:false -p:PptMcpSkipCleanup=true @options
    if ($LASTEXITCODE) { throw "NativeAOT publish failed ($LASTEXITCODE)." }
    Copy-Item -LiteralPath ".\bin\Release\net10.0-windows\$runtime\publish\pptcli-fast.exe" `
        -Destination (Split-Path -Parent $managed) -Force -PassThru
}
finally { Pop-Location }
