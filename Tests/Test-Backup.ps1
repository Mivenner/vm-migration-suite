# Test del backup pre-importazione (parte file) e del codice di accoppiamento.
# Eseguibili anche fuori da Windows. Uscita: 0 = tutti superati, 1 = fallimenti.
$ErrorActionPreference = 'Stop'
$t = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\VMMigration.Engine.psm1'), [System.Text.Encoding]::UTF8)
Import-Module (New-Module -Name 'VMMigration.Engine' -ScriptBlock ([scriptblock]::Create($t))) -Force
Initialize-MigLogging

$script:Ok = 0; $script:Ko = 0
function Assert-Eq($Nome, $Atteso, $Ottenuto) {
    if ("$Atteso" -eq "$Ottenuto") { $script:Ok++; Write-Host "  ok  $Nome" }
    else { $script:Ko++; Write-Host "  KO  $Nome (atteso '$Atteso', ottenuto '$Ottenuto')" }
}

Write-Host 'New-MigPairingCode (RNG crittografico)'
$codici = 1..50 | ForEach-Object { New-MigPairingCode }
Assert-Eq 'tutti formato XXXX-XXXX-XXXX' '50' (@($codici | Where-Object { $_ -match '^[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}-[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}-[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}$' }).Count)
Assert-Eq 'non tutti uguali' 'True' (@($codici | Select-Object -Unique).Count -gt 40)

$base = Join-Path ([System.IO.Path]::GetTempPath()) ('migtest_' + [guid]::NewGuid().ToString('N'))
$pkg = Join-Path $base 'pacchetto'
$profilo = Join-Path $base 'profilo'
try {
    # Pacchetto: Documents/a.txt (nuova versione), Documents/b.txt (nuovo file)
    New-Item -ItemType Directory -Path (Join-Path $pkg 'Data\Documents') -Force | Out-Null
    Set-Content -LiteralPath (Join-Path $pkg 'Data\Documents\a.txt') -Value 'nuova' -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $pkg 'Data\Documents\b.txt') -Value 'creato dall''import' -Encoding UTF8
    # Profilo di destinazione: a.txt esiste gia' con contenuto vecchio
    New-Item -ItemType Directory -Path (Join-Path $profilo 'Documents') -Force | Out-Null
    Set-Content -LiteralPath (Join-Path $profilo 'Documents\a.txt') -Value 'vecchia' -Encoding UTF8

    Write-Host 'New-MigImportBackup + Restore-MigImportBackup'
    $copies = @([pscustomobject]@{ DataSet = 'Documents'; Relativo = 'Documents' })
    $backup = New-MigImportBackup -TargetProfilePath $profilo -TargetSID 'S-1-5-21-0-0-0-1001' -TargetUserName 'mario' -Copies $copies -PackagePath $pkg
    Assert-Eq 'backup creato' 'True' (Test-Path -LiteralPath (Join-Path $backup 'backup.json'))
    $bm = Get-Content -LiteralPath (Join-Path $backup 'backup.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Eq 'voci nel manifest' '2' (@($bm.File).Count)
    Assert-Eq 'a.txt esisteva' 'True' ([bool](@($bm.File | Where-Object { $_.Relativo -match 'a\.txt$' })[0].EsistevaPrima))
    Assert-Eq 'b.txt non esisteva' 'False' ([bool](@($bm.File | Where-Object { $_.Relativo -match 'b\.txt$' })[0].EsistevaPrima))

    # Simula l'importazione: sovrascrive a.txt e crea b.txt
    Copy-Item -LiteralPath (Join-Path $pkg 'Data\Documents\a.txt') -Destination (Join-Path $profilo 'Documents\a.txt') -Force
    Copy-Item -LiteralPath (Join-Path $pkg 'Data\Documents\b.txt') -Destination (Join-Path $profilo 'Documents\b.txt') -Force

    $r = Restore-MigImportBackup -BackupPath $backup
    Assert-Eq 'a.txt ripristinato' 'vecchia' ((Get-Content -LiteralPath (Join-Path $profilo 'Documents\a.txt') -Raw).Trim())
    Assert-Eq 'b.txt rimosso' 'False' (Test-Path -LiteralPath (Join-Path $profilo 'Documents\b.txt'))
    Assert-Eq 'conteggio ripristinati' '1' $r.FileRipristinati
    Assert-Eq 'conteggio rimossi' '1' $r.FileRimossi
}
finally { Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host ("Risultato: {0} superati, {1} falliti" -f $script:Ok, $script:Ko)
if ($script:Ko -gt 0) { exit 1 } else { exit 0 }
