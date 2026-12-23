# Tests, publishes and packs the installer into dist\.
param([string]$Version = '1.0.0', [string]$Iscc, [switch]$SkipTests)
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

function Invoke-Checked([scriptblock]$Command) {
    & $Command
    if ($LASTEXITCODE -ne 0) { throw "Falhou com código $LASTEXITCODE`: $Command" }
}

if (-not $SkipTests) { Invoke-Checked { dotnet test tests/PstMbox.Tests -c Release } }

if (Test-Path dist/app) { Remove-Item dist/app -Recurse -Force }
$common = '-c', 'Release', '-r', 'win-x64', '--self-contained', 'true', "-p:Version=$Version", '-p:DebugType=none', '-o', 'dist/app'
# Both programs share one copy of the runtime. The app goes last: its runtime includes WPF.
Invoke-Checked { dotnet publish src/PstMbox.Cli @common }
Invoke-Checked { dotnet publish src/PstMbox.App @common }

if (-not $Iscc) {
    $Iscc = @("${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe", "$env:ProgramFiles\Inno Setup 6\ISCC.exe", "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe") |
        Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (-not $Iscc) { throw 'Inno Setup 6 não encontrado. Instale-o ou informe -Iscc <caminho do ISCC.exe>.' }
Invoke-Checked { & $Iscc /Qp "/DAppVersion=$Version" installer/setup.iss }

$setup = Get-Item "dist/PST-MBOX-Converter-Setup-$Version.exe"
"$((Get-FileHash $setup -Algorithm SHA256).Hash.ToLower())  $($setup.Name)`n" | Set-Content "$($setup.FullName).sha256" -Encoding ascii -NoNewline
Write-Host "Pronto: $($setup.FullName)"
