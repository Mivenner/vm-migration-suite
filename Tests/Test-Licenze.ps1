# Test del sistema di licenze: Ed25519 (vettore RFC 8032), verifica .lic,
# livelli Gratis/Casa/Tecnico, bundle, consumo Migration Casa.
# Eseguibile su Linux pwsh. Uscita: 0 = tutti superati, 1 = fallimenti.
$ErrorActionPreference = 'Stop'
$t = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\VMMigration.Engine.psm1'), [System.Text.Encoding]::UTF8)
Import-Module (New-Module -Name 'VMMigration.Engine' -ScriptBlock ([scriptblock]::Create($t))) -Force
Initialize-MigLogging
Initialize-MigEd25519

$script:Ok = 0; $script:Ko = 0
function Assert-Eq($Nome, $Atteso, $Ottenuto) {
    if ("$Atteso" -eq "$Ottenuto") { $script:Ok++; Write-Host "  ok  $Nome" }
    else { $script:Ko++; Write-Host "  KO  $Nome (atteso '$Atteso', ottenuto '$Ottenuto')" }
}
function Assert-Throws($Nome, [scriptblock]$Body, [string]$Match) {
    try { & $Body | Out-Null; $script:Ko++; Write-Host "  KO  $Nome (nessun errore)" }
    catch {
        if ($_.Exception.Message -match $Match) { $script:Ok++; Write-Host "  ok  $Nome" }
        else { $script:Ko++; Write-Host "  KO  $Nome (messaggio: $($_.Exception.Message))" }
    }
}
function FromHex([string]$h) { $b = New-Object byte[] ($h.Length / 2); for ($i = 0; $i -lt $b.Length; $i++) { $b[$i] = [Convert]::ToByte($h.Substring($i * 2, 2), 16) }; return $b }
function ToHex([byte[]]$b) { return ([BitConverter]::ToString($b) -replace '-', '').ToLowerInvariant() }

Write-Host 'Ed25519 (RFC 8032, vettore 1)'
$seed1 = FromHex '9d61b19deffd5a60ba844af492ec2cc44449c5697b326919703bac031cae7f60'
$pub1 = [VMig.Ed25519]::PublicKeyFromSeed($seed1)
Assert-Eq 'chiave pubblica dal seme' 'd75a980182b10ab7d54bfed3c964073a0ee172f3daa62325af021a68f707511a' (ToHex $pub1)
$sig1 = [VMig.Ed25519]::Sign($seed1, @())
Assert-Eq 'firma messaggio vuoto' 'e5564300c360ac729086e2cc806e828a84877f1eb8e5d974d873e065224901555fb8821590a33bacc61e39701cf9b46bd25bf5f0595bbe24655141438e7a100b' (ToHex $sig1)
Assert-Eq 'verifica valida' 'True' (Test-MigEd25519Signature -PublicKey $pub1 -Message @() -Signature $sig1)
$tampered = [byte[]]$sig1.Clone(); $tampered[10] = $tampered[10] -bxor 1
Assert-Eq 'firma manomessa rifiutata' 'False' (Test-MigEd25519Signature -PublicKey $pub1 -Message @() -Signature $tampered)
Assert-Eq 'messaggio diverso rifiutato' 'False' (Test-MigEd25519Signature -PublicKey $pub1 -Message ([byte[]]@(1)) -Signature $sig1)
$seed2 = FromHex '4ccd089b28ff96da9db6c346ec114e0f5b8a319f35aba624da8cf6ed4fb8a6fb'
Assert-Eq 'chiave pubblica vettore 2' '3d4017c3e843895a92b70aa74d1b7ebc9c982ccf2ec4968cc0cd55f12af4660c' (ToHex ([VMig.Ed25519]::PublicKeyFromSeed($seed2)))

Write-Host 'Licenze .lic: emissione e verifica'
$testSeed = New-Object byte[] 32; for ($i = 0; $i -lt 32; $i++) { $testSeed[$i] = 7 }
$testPub = [VMig.Ed25519]::PublicKeyFromSeed($testSeed)
$oggi = [datetime]'2026-12-08'

$casaText = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Mario Rossi' -Id 'VM-TEST-CASA' -Prodotti @('migration') -Livelli @{ migration = 'casa' } -Emessa '2026-12-01'
$d = Test-MigLicenseText -Text $casaText -PublicKey $testPub -Today $oggi
Assert-Eq 'Casa: prodotto migration' 'migration' (@($d.prodotti) -join ',')
Assert-Eq 'Casa: scadenza null' '' ([string]$d.scadenza)
Assert-Eq 'Casa: migrazioni 1' '1' $d.MigrazioniConsentite
Assert-Eq 'Casa: finestra 30' '30' $d.FinestraGiorni
Assert-Eq 'Casa: permessi vuoti (ClearCheck la rifiuta)' '0' @($d.permessi).Count

$tecText = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Studio Tecnico' -Id 'VM-TEST-TEC' -Prodotti @('migration') -Livelli @{ migration = 'tecnico' } -Emessa '2026-12-01' -Scadenza '2027-12-01'
$d = Test-MigLicenseText -Text $tecText -PublicKey $testPub -Today $oggi
Assert-Eq 'Tecnico: livello' 'tecnico' $d.livelli.migration

$bundleText = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Mario Rossi' -Id 'VM-TEST-BUNDLE' -Prodotti @('clearcheck', 'migration') -Livelli @{ clearcheck = 'tecnico'; migration = 'casa' } -Emessa '2026-12-01' -Scadenza '2027-12-01'
$d = Test-MigLicenseText -Text $bundleText -PublicKey $testPub -Today $oggi
Assert-Eq 'Bundle: entrambi i prodotti' 'clearcheck,migration' (@($d.prodotti) -join ',')
Assert-Eq 'Bundle: permessi ClearCheck = tecnico' 'tecnico' (@($d.permessi) -join ',')
Assert-Eq 'Bundle: livello migration casa' 'casa' $d.livelli.migration

$d = Test-MigLicenseText -Text $bundleText -PublicKey $testPub -Today ([datetime]'2028-01-01')
Assert-Eq 'Bundle legacy: Casa Migration non scade con Tecnico ClearCheck' 'casa' $d.livelli.migration
Assert-Eq 'Bundle legacy: scadenza migration nulla' '' ([string]$d.ScadenzaMigration)
Write-Host 'Licenze .lic: rifiuti'
$f = $casaText | ConvertFrom-Json
$f.licenza = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes('{"nome":"Falsario","id":"X","emessa":"2026-01-01","scadenza":null,"prodotti":["migration"],"livelli":{"migration":"tecnico"}}'))
Assert-Throws 'payload manomesso: firma non valida' { Test-MigLicenseText -Text ($f | ConvertTo-Json) -PublicKey $testPub -Today $oggi } 'Firma della licenza non valida'
$wrongPub = [VMig.Ed25519]::PublicKeyFromSeed($seed2)
Assert-Throws 'chiave sbagliata: firma non valida' { Test-MigLicenseText -Text $casaText -PublicKey $wrongPub -Today $oggi } 'Firma della licenza non valida'
$scaduta = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Vecchia' -Prodotti @('migration') -Livelli @{ migration = 'tecnico' } -Emessa '2024-01-01' -Scadenza '2025-01-01'
Assert-Throws 'licenza scaduta' { Test-MigLicenseText -Text $scaduta -PublicKey $testPub -Today $oggi } 'Licenza scaduta il 01/01/2025'
$futura = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Futura' -Prodotti @('migration') -Livelli @{ migration = 'casa' } -Emessa '2026-12-20'
Assert-Throws 'licenza non ancora valida' { Test-MigLicenseText -Text $futura -PublicKey $testPub -Today $oggi } 'non ancora valida'
$livIgnoto = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Ignoto' -Prodotti @('migration') -Livelli @{ migration = 'premium' } -Emessa '2026-12-01'
Assert-Throws 'livello sconosciuto rifiutato' { Test-MigLicenseText -Text $livIgnoto -PublicKey $testPub -Today $oggi } 'livello non riconosciuto'
$prodIgnoto = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Ignoto' -Prodotti @('altro') -Livelli @{ altro = 'casa' } -Emessa '2026-12-01'
Assert-Throws 'prodotto sconosciuto rifiutato' { Test-MigLicenseText -Text $prodIgnoto -PublicKey $testPub -Today $oggi } 'prodotto non riconosciuto'
Assert-Throws 'testo non licenza' { Test-MigLicenseText -Text 'non json' -PublicKey $testPub -Today $oggi } 'non e'' una licenza'
Assert-Throws 'file troppo grande' { Test-MigLicenseText -Text (' ' * 17000) -PublicKey $testPub -Today $oggi } 'troppo grande'

Write-Host 'Livelli e gating'
$base = Join-Path ([System.IO.Path]::GetTempPath()) ('miglic_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $base -Force | Out-Null
try {
    $casaPath = Join-Path $base 'migration-casa.lic'; [IO.File]::WriteAllText($casaPath, $casaText)
    $tecPath = Join-Path $base 'migration-tecnico.lic'; [IO.File]::WriteAllText($tecPath, $tecText)
    $bundlePath = Join-Path $base 'bundle.lic'; [IO.File]::WriteAllText($bundlePath, $bundleText)
    $ccOnlyText = New-MigLicenseText -PrivateSeed $testSeed -Nome 'Solo ClearCheck' -Prodotti @('clearcheck') -Livelli @{ clearcheck = 'tecnico' } -Emessa '2026-12-01' -Scadenza '2027-12-01'
    $ccPath = Join-Path $base 'clearcheck.lic'; [IO.File]::WriteAllText($ccPath, $ccOnlyText)

    $st = Get-MigLicenseState -LicensePaths @() -PublicKey $testPub -Today $oggi
    Assert-Eq 'senza licenza: Gratis' 'gratis' $st.Livello
    Assert-Throws 'Gratis bloccato sul trasferimento' { Assert-MigTransferLicense -Azione 'Importazione' -LicensePaths @() -PublicKey $testPub } 'richiede una licenza Casa o Tecnico'
    $st = Get-MigLicenseState -LicensePaths @($casaPath) -PublicKey $testPub -Today $oggi
    Assert-Eq 'Casa riconosciuta' 'casa' $st.Livello
    $st = Get-MigLicenseState -LicensePaths @($casaPath, $tecPath) -PublicKey $testPub -Today $oggi
    Assert-Eq 'Tecnico preferita a Casa' 'tecnico' $st.Livello
    $st = Get-MigLicenseState -LicensePaths @($bundlePath) -PublicKey $testPub -Today $oggi
    Assert-Eq 'Bundle accettato per migration (casa)' 'casa' $st.Livello
    $st = Get-MigLicenseState -LicensePaths @($ccPath) -PublicKey $testPub -Today $oggi
    Assert-Eq 'licenza solo ClearCheck: Gratis per migration' 'gratis' $st.Livello
    Assert-Eq 'motivo chiaro per prodotto diverso' 'True' ($st.Motivo -match 'non include VM Migration Suite')
    $stateOk = Assert-MigTransferLicense -Azione 'Importazione' -LicensePaths @($tecPath) -PublicKey $testPub
    Assert-Eq 'Tecnico sblocca il trasferimento' 'tecnico' $stateOk.Livello

    Write-Host 'Consumo Migration Casa'
    $dataFolder = Join-Path $base 'dati'; New-Item -ItemType Directory -Path $dataFolder -Force | Out-Null
    $casaState = Get-MigLicenseState -LicensePaths @($casaPath) -PublicKey $testPub -Today $oggi
    $c = Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-1' -Today $oggi
    Assert-Eq 'primo import consentito' 'True' $c.Consentito
    $null = Register-MigMigrationConsumption -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-1' -Today $oggi
    Assert-Eq 'record di consumo scritto' 'True' (Test-Path -LiteralPath (Join-Path $dataFolder 'consumo.json'))
    $c = Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-1' -Today $oggi.AddDays(10)
    Assert-Eq 'stesso PC entro finestra: consentito' 'True' $c.Consentito
    $c = Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-1' -Today $oggi.AddDays(30)
    Assert-Eq 'stesso PC a 30 giorni: consentito' 'True' $c.Consentito
    $c = Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-2' -Today $oggi.AddDays(5)
    Assert-Eq 'PC diverso: bloccato' 'False' $c.Consentito
    Assert-Eq 'messaggio PC diverso chiaro' 'True' ($c.Motivo -match 'altro PC di destinazione')
    $c = Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-1' -Today $oggi.AddDays(31)
    Assert-Eq 'finestra scaduta: bloccato' 'False' $c.Consentito
    Assert-Eq 'messaggio finestra chiara' 'True' ($c.Motivo -match 'finestra di re-import')
    $c = Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-1' -Today $oggi.AddDays(-1)
    Assert-Eq 'orologio indietro: bloccato' 'False' $c.Consentito
    $tecState = Get-MigLicenseState -LicensePaths @($tecPath) -PublicKey $testPub -Today $oggi
    $c = Test-MigConsumptionAllowed -LicenseState $tecState -DataFolder $dataFolder -Fingerprint 'PC-QUALSIASI' -Today $oggi.AddDays(90)
    Assert-Eq 'Tecnico: sempre consentito' 'True' $c.Consentito

    # Record manomesso: firma HMAC non valida. Esistono due copie (legacy
    # consumo.json + per-licenza consumo-<hash>.json): manometterne una
    # qualsiasi deve essere rilevato.
    $recPath = Join-Path $dataFolder 'consumo.json'
    $perLicPath = (Get-ChildItem -LiteralPath $dataFolder -Filter 'consumo-*.json' | Select-Object -First 1).FullName
    Assert-Eq 'record consumo per-licenza scritto' 'True' ([bool]$perLicPath)
    $rec = Get-Content -LiteralPath $recPath -Raw | ConvertFrom-Json
    $rec.impronta_pc = 'PC-DESTINAZIONE-2'
    $rec | ConvertTo-Json | Set-Content -LiteralPath $recPath -Encoding UTF8
    Assert-Throws 'record legacy manomesso rilevato' { Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-2' -Today $oggi } 'non autentico'
    Copy-Item -LiteralPath $perLicPath -Destination $recPath -Force
    $rec = Get-Content -LiteralPath $perLicPath -Raw | ConvertFrom-Json
    $rec.impronta_pc = 'PC-DESTINAZIONE-2'
    $rec | ConvertTo-Json | Set-Content -LiteralPath $perLicPath -Encoding UTF8
    Assert-Throws 'record per-licenza manomesso rilevato' { Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-2' -Today $oggi } 'non autentico'
    Copy-Item -LiteralPath $recPath -Destination $perLicPath -Force
    $c = Test-MigConsumptionAllowed -LicenseState $casaState -DataFolder $dataFolder -Fingerprint 'PC-DESTINAZIONE-1' -Today $oggi
    Assert-Eq 'record ripristinato: stesso PC consentito' 'True' $c.Consentito
    Write-Host 'Importazione licenza'
    $imp = Import-MigLicense -Path $tecPath -DataFolder $dataFolder -PublicKey $testPub
    Assert-Eq 'licenza copiata in licenze/' 'True' (Test-Path -LiteralPath $imp.Percorso)
    $st = Get-MigLicenseState -DataFolder $dataFolder -PublicKey $testPub -Today $oggi
    Assert-Eq 'stato da cartella dati' 'tecnico' $st.Livello
} finally { Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host ("Risultato: {0} superati, {1} falliti" -f $script:Ok, $script:Ko)
if ($script:Ko -gt 0) { exit 1 } else { exit 0 }
