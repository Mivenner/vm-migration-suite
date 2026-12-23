#Requires -Version 5.1
<#
.SYNOPSIS
    Compila VMMigrationSuite.exe (PS2EXE) e, se presente Inno Setup 6, crea l'installer.
.NOTES
    Eseguire in Windows PowerShell 5.1 come amministratore (PS2EXE compila per .NET Framework = funziona ovunque c'e' Windows).
    Output: .\dist\VMMigrationSuite.exe + file di supporto, .\dist\VMMigrationSuite_Setup_<versione>.exe
    La versione vive in un solo punto: $script:MigVersion in VMMigration.Engine.psm1.
#>
[CmdletBinding()]
param([switch]$SkipInstaller, [string]$Version = '')

$ErrorActionPreference = 'Stop'
$src  = $PSScriptRoot
$dist = Join-Path $src 'dist'
if (-not $Version) {
    $m = Select-String -LiteralPath (Join-Path $src 'VMMigration.Engine.psm1') -Pattern "MigVersion\s*=\s*'([0-9.]+)'" | Select-Object -First 1
    if (-not $m) { throw 'Versione non trovata in VMMigration.Engine.psm1' }
    $Version = $m.Matches[0].Groups[1].Value
}
$stage = Join-Path $dist 'stage'
if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
New-Item -ItemType Directory -Path $stage -Force | Out-Null
New-Item -ItemType Directory -Path $dist -Force | Out-Null

# 1. Verifica sintassi di tutti gli script prima di compilare
& (Join-Path $src 'Tests\Test-Syntax.ps1')

# 2. PS2EXE
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
if (-not (Get-Module -ListAvailable -Name ps2exe)) {
    Write-Host '[*] Installo il modulo ps2exe (CurrentUser)...'
    Install-Module -Name ps2exe -Scope CurrentUser -Force -AllowClobber
}
Import-Module ps2exe -Force

$exe = Join-Path $stage 'VMMigrationSuite.exe'
Write-Host "[*] Compilo $exe ..."
Invoke-PS2EXE -InputFile (Join-Path $src 'VMMigration.GUI.ps1') -OutputFile $exe -IconFile (Join-Path $src 'app.ico') `
    -NoConsole -RequireAdmin -STA -x64 -Title 'VM Migration Suite' -Description 'Migrazione profili utente Windows' `
    -Company 'vm technology' -Product 'VM Migration Suite' -Copyright "(c) $(Get-Date -Format yyyy) vm technology" -Version "$Version.0"

# File di supporto accanto all'exe (il motore e la GUI vengono letti a runtime)
foreach ($f in 'VMMigration.Engine.psm1','VMMigration.CLI.ps1','GUI.xaml','logo.png','app.ico','README.md','LICENSE','RELEASE-NOTES.md','Avvia-CLI.cmd','Avvia-GUI.cmd') { Copy-Item (Join-Path $src $f) $stage -Force }
Copy-Item $exe $dist -Force
Write-Host "[+] Compilazione completata: $dist"
# Zip portable (exe + file di supporto): basta copiarlo ed eseguirlo, nessuna installazione
$zip = Join-Path $dist "VMMigrationSuite_Portable_$Version.zip"
if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
Compress-Archive -Path (Join-Path $stage '*') -DestinationPath $zip -Force
$hash = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
[IO.File]::WriteAllText($zip + '.sha256', ($hash + '  ' + (Split-Path -Leaf $zip) + "`n"), [Text.Encoding]::ASCII)
Write-Host "[+] Zip portable: $dist\VMMigrationSuite_Portable_$Version.zip"

# 3. Inno Setup
if ($SkipInstaller) { return }
$iscc = @("${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe", "$env:ProgramFiles\Inno Setup 6\ISCC.exe", "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) { Write-Warning 'Inno Setup 6 non trovato (winget install JRSoftware.InnoSetup). Salto la creazione dell''installer.'; return }
Write-Host "[*] Creo l'installer con $iscc ..."
& $iscc "/DMyAppVersion=$Version" "/DSourceDir=$stage" "/O$dist" (Join-Path $src 'installer.iss')
if ($LASTEXITCODE -ne 0) { throw "ISCC ha restituito $LASTEXITCODE" }
$setup = Join-Path $dist "VMMigrationSuite_Setup_$Version.exe"
if (Test-Path -LiteralPath $setup) { $hash = (Get-FileHash -LiteralPath $setup -Algorithm SHA256).Hash.ToLowerInvariant(); [IO.File]::WriteAllText($setup + '.sha256', ($hash + '  ' + (Split-Path -Leaf $setup) + "`n"), [Text.Encoding]::ASCII) }
Write-Host "[+] Installer creato in $dist"
