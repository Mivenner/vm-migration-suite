#Requires -Version 5.1
<#
.SYNOPSIS
    Strumento di emissione licenze VM Migration Suite (.lic firmati Ed25519).
    La chiave privata (seme Ed25519, 32 byte, base64 o esadecimale) resta FUORI
    dal repository: lo script rifiuta chiavi dentro una cartella Git.
    La suite contiene solo la chiave pubblica (stessa coppia di VM ClearCheck).

.EXAMPLE
    # Licenza Migration Casa (39,90 euro, 1 migrazione, finestra 30 giorni)
    .\tools\New-MigLicense.ps1 -PrivateKeyPath C:\Chiavi\vmcc-privata.key -Nome "Mario Rossi" -Livello casa -OutFile migration-casa.lic

.EXAMPLE
    # Licenza Migration Tecnico (99 euro/anno)
    .\tools\New-MigLicense.ps1 -PrivateKeyPath C:\Chiavi\vmcc-privata.key -Nome "Studio Tecnico" -Livello tecnico -Mesi 12 -OutFile migration-tecnico.lic

.EXAMPLE
    # Bundle Casa (59,90 euro): ClearCheck Casa + Migration Casa in un solo .lic
    .\tools\New-MigLicense.ps1 -PrivateKeyPath C:\Chiavi\vmcc-privata.key -Nome "Mario Rossi" -Livello casa -Bundle -OutFile bundle-casa.lic

.EXAMPLE
    # Bundle Tecnico (129 euro/anno)
    .\tools\New-MigLicense.ps1 -PrivateKeyPath C:\Chiavi\vmcc-privata.key -Nome "Studio Tecnico" -Livello tecnico -Bundle -Mesi 12 -OutFile bundle-tecnico.lic

.EXAMPLE
    # Mostra la chiave pubblica corrispondente al seme (deve coincidere con quella incorporata)
    .\tools\New-MigLicense.ps1 -PrivateKeyPath C:\Chiavi\vmcc-privata.key -ShowPublicKey
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$PrivateKeyPath,
    [string]$Nome,
    [string]$Id,
    [ValidateSet('casa', 'tecnico')][string]$Livello,
    [switch]$Bundle,                 # include anche VM ClearCheck allo stesso livello
    [int]$Mesi = 12,                 # durata Tecnico in mesi (Casa: nessuna scadenza)
    [int]$Migrazioni = 1,            # solo Casa
    [int]$FinestraGiorni = 30,       # solo Casa
    [string]$OutFile,
    [switch]$ShowPublicKey
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (-not (Test-Path -LiteralPath (Join-Path $root 'VMMigration.Engine.psm1'))) { $root = $PSScriptRoot }
$EngineText = [System.IO.File]::ReadAllText((Join-Path $root 'VMMigration.Engine.psm1'), [System.Text.Encoding]::UTF8)
Import-Module (New-Module -Name 'VMMigration.Engine' -ScriptBlock ([scriptblock]::Create($EngineText))) -Force
Initialize-MigLogging
Initialize-MigEd25519

function Test-InGitRepo([string]$Path) {
    $p = [System.IO.Path]::GetFullPath($Path)
    while ($p -and -not (Test-Path -LiteralPath $p)) { $p = Split-Path -Parent $p }
    while ($p) {
        if (Test-Path -LiteralPath (Join-Path $p '.git')) { return $true }
        $parent = Split-Path -Parent $p
        if ($parent -eq $p) { break }
        $p = $parent
    }
    return $false
}

if (Test-InGitRepo $PrivateKeyPath) { throw "La chiave privata si trova dentro un repository Git ($PrivateKeyPath): spostala fuori dal repo prima di usarla." }
if (-not (Test-Path -LiteralPath $PrivateKeyPath)) { throw "Chiave privata non trovata: $PrivateKeyPath" }

$raw = [System.IO.File]::ReadAllText($PrivateKeyPath).Trim()
$seed = $null
if ($raw -match '^[0-9a-fA-F]{64}$') {
    $seed = New-Object byte[] 32
    for ($i = 0; $i -lt 32; $i++) { $seed[$i] = [Convert]::ToByte($raw.Substring($i * 2, 2), 16) }
} else {
    try { $seed = [Convert]::FromBase64String($raw) } catch { throw 'Chiave privata non valida: atteso seme Ed25519 di 32 byte in base64 o esadecimale.' }
}
if ($seed.Length -ne 32) { throw "Chiave privata non valida: servono 32 byte, trovati $($seed.Length)." }

$pub = [VMig.Ed25519]::PublicKeyFromSeed($seed)
$pubB64 = [Convert]::ToBase64String($pub)
if ($ShowPublicKey) {
    Write-Host "Chiave pubblica (base64): $pubB64"
    $embedded = Get-MigLicensePublicKey
    if ($embedded -and [Convert]::ToBase64String($embedded) -eq $pubB64) { Write-Host 'Coincide con la chiave pubblica incorporata nella suite.' -ForegroundColor Green }
    else { Write-Host 'ATTENZIONE: NON coincide con la chiave pubblica incorporata nella suite: le licenze emesse non verranno accettate.' -ForegroundColor Red }
    exit 0
}

if (-not $Nome) { throw 'Serve -Nome (intestatario della licenza).' }
if (-not $Livello) { throw 'Serve -Livello casa oppure tecnico.' }
if (-not $OutFile) { throw 'Serve -OutFile (percorso del file .lic da creare).' }
if (Test-Path -LiteralPath $OutFile) { throw "$OutFile esiste gia': non lo sovrascrivo." }

$prodotti = @('migration')
$livelli = @{ migration = $Livello }
if ($Bundle) { $prodotti = @('clearcheck', 'migration'); $livelli['clearcheck'] = $Livello }
$scadenza = $null
if ($Livello -eq 'tecnico') { $scadenza = (Get-Date).AddMonths($Mesi).ToString('yyyy-MM-dd') }

$text = New-MigLicenseText -PrivateSeed $seed -Nome $Nome -Id $Id -Prodotti $prodotti -Livelli $livelli -Scadenza $scadenza -Migrazioni $Migrazioni -FinestraGiorni $FinestraGiorni
# Autoverifica prima di scrivere: la licenza deve verificare con la chiave pubblica del seme.
$null = Test-MigLicenseText -Text $text -PublicKey $pub
[System.IO.File]::WriteAllText($OutFile, $text, (New-Object System.Text.UTF8Encoding($false)))
$d = Test-MigLicenseText -Text $text -PublicKey $pub
Write-Host "Licenza emessa: $OutFile" -ForegroundColor Green
Write-Host "  Intestatario: $($d.nome)  Id: $($d.id)"
Write-Host "  Prodotti: $(@($d.prodotti) -join ', ')  Livelli: $(($prodotti | ForEach-Object { "$_=$($livelli[$_])" }) -join ', ')"
Write-Host "  Emessa: $($d.emessa)  Scadenza: $(if ($d.scadenza) { $d.scadenza } else { 'nessuna' })"
if ($Livello -eq 'casa') { Write-Host "  Migrazioni incluse: $Migrazioni (re-import sullo stesso PC entro $FinestraGiorni giorni)" }
exit 0
