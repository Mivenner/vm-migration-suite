# Test sanificazione pacchetti Migration. Uscita 0/1.
$ErrorActionPreference = 'Stop'
$t = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\VMMigration.Engine.psm1'), [System.Text.Encoding]::UTF8)
Import-Module (New-Module -Name 'VMMigration.Engine' -ScriptBlock ([scriptblock]::Create($t))) -Force
Initialize-MigLogging
$script:Ok = 0; $script:Ko = 0
function Assert-Eq($Nome, $Atteso, $Ottenuto) { if ("$Atteso" -eq "$Ottenuto") { $script:Ok++; Write-Host "  ok  $Nome" } else { $script:Ko++; Write-Host "  KO  $Nome (atteso '$Atteso', ottenuto '$Ottenuto')" } }
function Assert-Throws($Nome, [scriptblock]$Body, [string]$Match) { try { & $Body | Out-Null; $script:Ko++; Write-Host "  KO  $Nome (nessun errore)" } catch { if ($_.Exception.Message -match $Match) { $script:Ok++; Write-Host "  ok  $Nome" } else { $script:Ko++; Write-Host "  KO  $Nome ($($_.Exception.Message))" } } }

Assert-Eq 'percorso relativo valido' 'Documents\a.txt' (Assert-MigSafeRelativePath 'Documents/a.txt')
Assert-Throws 'traversal rifiutato' { Assert-MigSafeRelativePath '..\evil.txt' } 'non sicuro'
Assert-Throws 'UNC rifiutato' { Assert-MigSafeRelativePath '\\server\share\evil' } 'non sicuro'
Assert-Throws 'ADS rifiutato' { Assert-MigSafeRelativePath 'Documents\a.txt:evil' } 'non sicuro'
$base = Join-Path ([IO.Path]::GetTempPath()) ('migsec_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path (Join-Path $base 'Data\Documents'), (Join-Path $base 'Registry'), (Join-Path $base 'Settings') -Force | Out-Null
try {
    $manifest = [ordered]@{ Magic='VMIG'; Sorgente=[ordered]@{ Utente='mario'; SID='S-1-5-21-1-2-3-1001'; HiveRoot='HKEY_USERS\S-1-5-21-1-2-3-1001'; Percorso='C:\Users\mario' }; Copie=@([pscustomobject]@{ DataSet='Documents'; Relativo='Documents'; File=1; Byte=1 }); Registro=@() }
    $manifest | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $base 'manifest.json') -Encoding UTF8
    Assert-Eq 'manifest valido' 'VMIG' (Read-MigManifest -PackagePath $base).Magic
    $manifest.Copie = @([pscustomobject]@{ DataSet='Documents'; Relativo='..\evil'; File=1; Byte=1 })
    $manifest | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $base 'manifest.json') -Encoding UTF8
    Assert-Throws 'manifest traversal rifiutato' { Read-MigManifest -PackagePath $base } 'non sicuro'
    $manifest.Copie = @([pscustomobject]@{ DataSet='Documents'; Relativo='Desktop'; File=1; Byte=1 })
    $manifest | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $base 'manifest.json') -Encoding UTF8
    Assert-Throws 'manifest fuori dataset rifiutato' { Read-MigManifest -PackagePath $base } 'fuori dal dataset'
    $manifest.Copie = @(); $manifest.Registro = @([pscustomobject]@{ Set='Apps'; Chiave='Software\Microsoft\Windows\CurrentVersion\Run'; File='Apps_01.reg' })
    $manifest | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $base 'manifest.json') -Encoding UTF8
    Assert-Eq 'manifest chiave Run dichiarata ma contenuto controllato dopo' 'VMIG' (Read-MigManifest -PackagePath $base).Magic
    @{ Locali=@(); DiRete=@('\\server\Stampante" & calc'); Predefinita=$null } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $base 'Settings\printers.json') -Encoding UTF8
    Assert-Throws 'injection stampante rifiutata' { Assert-MigPackageSettings -PackagePath $base } 'Stampante condivisa non valida'
    Remove-Item -LiteralPath (Join-Path $base 'Settings\printers.json') -Force
    @([pscustomobject]@{ Lettera='Z'; Percorso='\\server\share" & calc'; Utente=''; Provider='' }) | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $base 'Settings\drives.json') -Encoding UTF8
    Assert-Throws 'injection unita rifiutata' { Assert-MigPackageSettings -PackagePath $base } 'Percorso unita'
} finally { Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction SilentlyContinue }

$root = 'HKEY_USERS\S-1-5-21-1-2-3-1001'; $allowed = 'Control Panel\Desktop'
Assert-Eq 'reg consentito' '' (Assert-MigRegistryTextSafe -Text "Windows Registry Editor Version 5.00`n`n[$root\$allowed]`n`"Wallpaper`"=`"x`"" -OldRoot $root -AllowedKey $allowed)
Assert-Throws 'reg HKLM rifiutato' { Assert-MigRegistryTextSafe -Text "Windows Registry Editor Version 5.00`n`n[HKEY_LOCAL_MACHINE\SOFTWARE\Evil]" -OldRoot $root -AllowedKey $allowed } 'fuori'
Assert-Throws 'reg cancellazione rifiutata' { Assert-MigRegistryTextSafe -Text "Windows Registry Editor Version 5.00`n`n[-$root\$allowed]" -OldRoot $root -AllowedKey $allowed } 'cancellazioni'
Assert-Throws 'reg Run rifiutato' { Assert-MigRegistryTextSafe -Text "Windows Registry Editor Version 5.00`n`n[$root\Software\Microsoft\Windows\CurrentVersion\Run]`n`"Evil`"=`"calc`"" -OldRoot $root -AllowedKey 'Software\Microsoft\Windows\CurrentVersion\Run' } 'persistenza'
Assert-Eq 'PBKDF2 SHA256 presente, fallback SHA1 assente' 'False' ($t -match 'costruttore classico \(SHA1\)')
Assert-Eq 'codice accoppiamento non loggato in ricezione' 'False' ($t -match 'In ascolto.*codice:')
Write-Host ("Risultato: {0} superati, {1} falliti" -f $script:Ok, $script:Ko)
if ($script:Ko -gt 0) { exit 1 } else { exit 0 }
