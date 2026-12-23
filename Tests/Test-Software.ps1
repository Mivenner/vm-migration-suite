# Test del controllo software: parsing inventario da fixture simulate, confronto
# versioni, decisioni di importazione, abbinamento winget, rapporti.
# Eseguibile su Linux pwsh: nessuna lettura del registro vero.
# Uscita: 0 = tutti superati, 1 = fallimenti.
$ErrorActionPreference = 'Stop'
$t = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\VMMigration.Engine.psm1'), [System.Text.Encoding]::UTF8)
Import-Module (New-Module -Name 'VMMigration.Engine' -ScriptBlock ([scriptblock]::Create($t))) -Force
Initialize-MigLogging

$script:Ok = 0; $script:Ko = 0
function Assert-Eq($Nome, $Atteso, $Ottenuto) {
    if ("$Atteso" -eq "$Ottenuto") { $script:Ok++; Write-Host "  ok  $Nome" }
    else { $script:Ko++; Write-Host "  KO  $Nome (atteso '$Atteso', ottenuto '$Ottenuto')" }
}

Write-Host 'Inventario da fixture di registro'
$entries = @(
    [pscustomobject]@{ DisplayName = 'Google Chrome'; DisplayVersion = '120.0.6099.130'; Publisher = 'Google LLC'; InstallDate = '20260115'; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = ''; Chiave = 'Google Chrome'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = 'Google Chrome'; DisplayVersion = '120.0.6099.130'; Publisher = 'Google LLC'; InstallDate = '20260115'; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = ''; Chiave = 'ChromeHKCU'; Ambito = 'HKCU'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = 'Microsoft Visual C++ 2015-2022 Redistributable (x64)'; DisplayVersion = '14.38.33135'; Publisher = 'Microsoft Corporation'; InstallDate = ''; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = ''; Chiave = '{vc}'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = 'NVIDIA Graphics Driver 546.33'; DisplayVersion = '546.33'; Publisher = 'NVIDIA Corporation'; InstallDate = ''; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = ''; Chiave = 'NV'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = 'Componente nascosto'; DisplayVersion = '1.0'; Publisher = 'X'; InstallDate = ''; UninstallString = 'x'; SystemComponent = 1; ParentKeyName = ''; ReleaseType = ''; Chiave = 'H1'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = 'Sotto-componente'; DisplayVersion = '1.0'; Publisher = 'X'; InstallDate = ''; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = 'Padre'; ReleaseType = ''; Chiave = 'H2'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = 'Aggiornamento KB5034441'; DisplayVersion = '1.0'; Publisher = 'Microsoft'; InstallDate = ''; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = 'Update'; Chiave = 'H3'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = '7-Zip 24.09 (x64)'; DisplayVersion = '24.09'; Publisher = 'Igor Pavlov'; InstallDate = '20251201'; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = ''; Chiave = '7-Zip'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = ''; DisplayVersion = '1.0'; Publisher = 'X'; InstallDate = ''; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = ''; Chiave = 'H4'; Ambito = 'HKLM'; Architettura = '64' },
    [pscustomobject]@{ DisplayName = 'App utente'; DisplayVersion = '2.0'; Publisher = 'Y'; InstallDate = ''; UninstallString = 'x'; SystemComponent = 0; ParentKeyName = ''; ReleaseType = ''; Chiave = 'AppUtente'; Ambito = 'HKCU'; Architettura = '64' }
)
$apps = @(ConvertFrom-MigUninstallEntries -Entries $entries)
Assert-Eq 'filtrate nascoste/aggiornamenti/vuote' '5' $apps.Count
Assert-Eq 'duplicato HKLM/HKCU deduplicato' '1' @($apps | Where-Object Nome -eq 'Google Chrome').Count
Assert-Eq 'data normalizzata' '2026-01-15' (@($apps | Where-Object Nome -eq 'Google Chrome')[0].Data)
Assert-Eq 'runtime VC++ escluso' 'False' (@($apps | Where-Object Nome -like '*Visual C++*')[0].Trasferibile)
Assert-Eq 'runtime VC++ non selezionato' 'False' (@($apps | Where-Object Nome -like '*Visual C++*')[0].Selezionato)
Assert-Eq 'driver escluso' 'False' (@($apps | Where-Object Nome -like '*Graphics Driver*')[0].Trasferibile)
Assert-Eq 'app normale selezionata' 'True' (@($apps | Where-Object Nome -eq 'Google Chrome')[0].Selezionato)
Assert-Eq 'app HKCU inclusa' 'True' (@($apps | Where-Object Nome -eq 'App utente').Count -eq 1)
Assert-Eq 'inventario vuoto' '0' @(ConvertFrom-MigUninstallEntries -Entries @()).Count

Write-Host 'Classificazione'
Assert-Eq 'Edge di sistema escluso' 'False' (Get-MigAppClassification -Nome 'Microsoft Edge' -Produttore 'Microsoft').Trasferibile
Assert-Eq 'VS Code trasferibile' 'True' (Get-MigAppClassification -Nome 'Microsoft Visual Studio Code' -Produttore 'Microsoft').Trasferibile
Assert-Eq '.NET Desktop Runtime escluso' 'False' (Get-MigAppClassification -Nome 'Microsoft .NET Desktop Runtime 8.0.0' -Produttore 'Microsoft').Trasferibile
Assert-Eq 'JDK trasferibile' 'True' (Get-MigAppClassification -Nome 'Java SE Development Kit 21' -Produttore 'Oracle').Trasferibile

Write-Host 'Confronto versioni'
Assert-Eq 'uguali' '0' (Compare-MigVersion '1.2.3' '1.2.3')
Assert-Eq 'segmenti mancanti = 0' '0' (Compare-MigVersion '1.0' '1.0.0.0')
Assert-Eq 'piu vecchia' '-1' (Compare-MigVersion '1.2.3' '1.2.4')
Assert-Eq 'piu nuova (segmento lungo)' '1' (Compare-MigVersion '120.0.6099.130' '99.0.1')
Assert-Eq 'numerico non lessicografico' '1' (Compare-MigVersion '1.10' '1.9')
Assert-Eq 'prefisso v' '0' (Compare-MigVersion 'v2.0' '2.0')
Assert-Eq 'prerelease < release' '-1' (Compare-MigVersion '1.0-beta' '1.0')
Assert-Eq 'prerelease numerica' '-1' (Compare-MigVersion '1.0-beta.2' '1.0-beta.10')
Assert-Eq 'build metadata ignorata' '0' (Compare-MigVersion '1.2+build5' '1.2')
Assert-Eq 'virgola come separatore' '1' (Compare-MigVersion '1,5' '1,4')
Assert-Eq 'testo prima del numero' '1' (Compare-MigVersion 'Versione 3.2' '3.1')
Assert-Eq 'segmento sporco dopo decisione' '1' (Compare-MigVersion '2.43.0.windows.1' '2.42.0')
Assert-Eq 'segmento sporco a pari: non confrontabile' '' (Compare-MigVersion '2.43.0.windows.1' '2.43.0')
Assert-Eq 'nessun numero: non confrontabile' '' (Compare-MigVersion 'finale' '1.0')
Assert-Eq 'vuota: non confrontabile' '' (Compare-MigVersion '' '1.0')
Assert-Eq 'entrambe vuote: non confrontabile' '' (Compare-MigVersion '' '')

Write-Host 'Abbinamento winget'
$ids = @('Google.Chrome', '7zip.7zip', 'Microsoft.VisualStudioCode', 'VideoLAN.VLC', 'Mozilla.Firefox')
Assert-Eq 'Chrome' 'Google.Chrome' (Resolve-MigWingetId -Nome 'Google Chrome' -WingetIds $ids)
Assert-Eq '7-Zip con architettura' '7zip.7zip' (Resolve-MigWingetId -Nome '7-Zip 24.09 (x64)' -WingetIds $ids)
Assert-Eq 'VS Code' 'Microsoft.VisualStudioCode' (Resolve-MigWingetId -Nome 'Microsoft Visual Studio Code' -WingetIds $ids)
Assert-Eq 'VLC' 'VideoLAN.VLC' (Resolve-MigWingetId -Nome 'VLC media player' -WingetIds $ids)
Assert-Eq 'sconosciuto' '' (Resolve-MigWingetId -Nome 'Programma Ignoto XYZ' -WingetIds $ids)
Assert-Eq 'nessun id' '' (Resolve-MigWingetId -Nome 'Google Chrome' -WingetIds @())

Write-Host 'Controllo sorgente/destinazione'
function New-App($Nome, $Ver, $Wid) { [pscustomobject]@{ Nome = $Nome; Versione = $Ver; Produttore = 'P'; WingetId = $Wid } }
$src = @(
    (New-App 'Google Chrome' '120.0' 'Google.Chrome'),
    (New-App 'VLC media player' '3.0.20' 'VideoLAN.VLC'),
    (New-App 'Mozilla Firefox' '121.0' 'Mozilla.Firefox'),
    (New-App 'App Solo Sorgente' '1.0' ''),
    (New-App 'App Winget Assente' '5.0' 'Contoso.App'),
    (New-App 'App Versioni Strane' 'finale' '')
)
$dst = @(
    (New-App 'Google Chrome' '120.0' 'Google.Chrome'),
    (New-App 'VLC media player' '3.0.18' ''),
    (New-App 'Mozilla Firefox' '122.0' ''),
    (New-App 'App Versioni Strane' '2.0' '')
)
$check = @(Get-MigSoftwareCheck -SourceApps $src -DestApps $dst)
$byName = @{}; foreach ($r in $check) { $byName[$r.Nome] = $r }
Assert-Eq 'stessa versione' 'StessaVersione' $byName['Google Chrome'].Stato
Assert-Eq 'destinazione piu vecchia' 'DestinazionePiuVecchia' $byName['VLC media player'].Relazione
Assert-Eq 'destinazione piu nuova' 'DestinazionePiuNuova' $byName['Mozilla Firefox'].Relazione
Assert-Eq 'assente senza winget' 'Assente' $byName['App Solo Sorgente'].Stato
Assert-Eq 'assente con winget' 'Contoso.App' $byName['App Winget Assente'].WingetId
Assert-Eq 'non confrontabile' 'NonConfrontabile' $byName['App Versioni Strane'].Stato
Assert-Eq 'azione consigliata aggiorna' 'Aggiorna' $byName['VLC media player'].AzioneConsigliata
Assert-Eq 'azione consigliata lascia se piu nuova' 'Lascia' $byName['Mozilla Firefox'].AzioneConsigliata

Write-Host 'Decisioni di importazione'
$plan = @(Resolve-MigSoftwarePlan -CheckRows $check)
$bp = @{}; foreach ($r in $plan) { $bp[$r.Nome] = $r }
Assert-Eq 'stessa versione: gia presente' 'GiaPresente' $bp['Google Chrome'].Esito
Assert-Eq 'assente winget senza conferma' 'DaInstallareWinget' $bp['App Winget Assente'].Esito
Assert-Eq 'assente manuale' 'DaReinstallareManuale' $bp['App Solo Sorgente'].Esito
Assert-Eq 'piu vecchia default lascia' 'VersioneDiversaLasciata' $bp['VLC media player'].Esito
Assert-Eq 'piu nuova lasciata' 'VersioneDiversaLasciata' $bp['Mozilla Firefox'].Esito
Assert-Eq 'non confrontabile da verificare' 'DaVerificareManuale' $bp['App Versioni Strane'].Esito

$plan2 = @(Resolve-MigSoftwarePlan -CheckRows $check -Choices @{ 'VLC media player' = 'Aggiorna'; 'Mozilla Firefox' = 'Aggiorna'; 'App Solo Sorgente' = 'Salta' } -InstallConfirmed $true)
$bp2 = @{}; foreach ($r in $plan2) { $bp2[$r.Nome] = $r }
Assert-Eq 'scelta aggiorna con winget+conferma' 'AggiornaWinget' $bp2['VLC media player'].Esito
Assert-Eq 'mai downgrade anche se richiesto' 'VersioneDiversaLasciata' $bp2['Mozilla Firefox'].Esito
Assert-Eq 'scelta salta' 'Saltato' $bp2['App Solo Sorgente'].Esito
Assert-Eq 'assente winget con conferma' 'InstallaWinget' $bp2['App Winget Assente'].Esito

$plan3 = @(Resolve-MigSoftwarePlan -CheckRows $check -DefaultDifferent 'Aggiorna')
$bp3 = @{}; foreach ($r in $plan3) { $bp3[$r.Nome] = $r }
Assert-Eq 'default aggiorna senza conferma: da aggiornare' 'DaAggiornareWinget' $bp3['VLC media player'].Esito
Assert-Eq 'default aggiorna non fa downgrade' 'VersioneDiversaLasciata' $bp3['Mozilla Firefox'].Esito

$planExec = @(Invoke-MigSoftwarePlan -Plan $plan2 -Execute $false)
Assert-Eq 'senza esecuzione niente installazioni' 'DaInstallareWinget' (@($planExec | Where-Object Nome -eq 'App Winget Assente')[0].Esito)

Write-Host 'Pacchetto: software.json, fallback apps.json, rapporti'
$base = Join-Path ([System.IO.Path]::GetTempPath()) ('migsw_' + [guid]::NewGuid().ToString('N'))
$pkg = Join-Path $base 'VMIG_test'; New-Item -ItemType Directory -Path (Join-Path $pkg 'Settings') -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $pkg 'Logs') -Force | Out-Null
try {
    $sw = [ordered]@{ VersioneFormato = 1; Generato = (Get-Date).ToString('o'); Applicazioni = @(
        [pscustomobject]@{ Chiave = 'Chrome'; Nome = 'Google Chrome'; Versione = '120.0'; Produttore = 'Google LLC'; Data = '2026-01-15'; Ambito = 'HKLM'; Architettura = '64'; Disinstalla = 'x'; Categoria = 'Applicazione'; Trasferibile = $true; MotivoEsclusione = ''; WingetId = 'Google.Chrome'; Selezionato = $true },
        [pscustomobject]@{ Chiave = 'VC'; Nome = 'Microsoft Visual C++ 2015-2022 Redistributable (x64)'; Versione = '14.38'; Produttore = 'Microsoft'; Data = ''; Ambito = 'HKLM'; Architettura = '64'; Disinstalla = 'x'; Categoria = 'Runtime'; Trasferibile = $false; MotivoEsclusione = 'runtime'; WingetId = ''; Selezionato = $false }
    ) }
    $sw | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $pkg 'Settings\software.json') -Encoding UTF8
    $fromPkg = @(Get-MigPackageSoftware -PackagePath $pkg)
    Assert-Eq 'software.json letto' '2' $fromPkg.Count
    $rows = @(Invoke-MigSoftwareCheck -PackagePath $pkg -DestApps $dst)
    Assert-Eq 'controllo solo selezionati' '1' $rows.Count
    Assert-Eq 'esito dal pacchetto' 'GiaPresente' $rows[0].Esito
    Assert-Eq 'rapporto JSON scritto' 'True' (Test-Path -LiteralPath (Join-Path $pkg 'Logs\software-report.json'))
    Assert-Eq 'rapporto HTML scritto' 'True' (Test-Path -LiteralPath (Join-Path $pkg 'Logs\software-report.html'))
    $html = Get-Content -LiteralPath (Join-Path $pkg 'Logs\software-report.html') -Raw
    Assert-Eq 'HTML contiene il programma' 'True' ($html -match 'Google Chrome')

    Remove-Item -LiteralPath (Join-Path $pkg 'Settings\software.json')
    @([pscustomobject]@{ Nome = 'VLC media player'; Versione = '3.0.20'; Produttore = 'VideoLAN'; Data = ''; Disinstalla = 'x' }) | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $pkg 'Settings\apps.json') -Encoding UTF8
    $legacy = @(Get-MigPackageSoftware -PackagePath $pkg)
    Assert-Eq 'fallback apps.json (pacchetti vecchi)' '1' $legacy.Count
    Assert-Eq 'fallback: selezionato di default' 'True' $legacy[0].Selezionato
} finally { Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host ("Risultato: {0} superati, {1} falliti" -f $script:Ok, $script:Ko)
if ($script:Ko -gt 0) { exit 1 } else { exit 0 }
