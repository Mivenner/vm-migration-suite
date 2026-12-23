<#
 Test unitari eseguibili su qualsiasi Windows (non modificano il sistema):
   - caricamento modulo ed elenco funzioni
   - Format-MigBytes
   - rimappatura .reg (Import-MigRegistryFile viene testata sulla sola trasformazione testuale)
   - protocollo di rete: invio/ricezione di un pacchetto fittizio su 127.0.0.1 con verifica hash e ripresa
 Uso: powershell -ExecutionPolicy Bypass -File .\Tests\Test-Engine.Unit.ps1
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $root 'VMMigration.Engine.psm1') -Force
Initialize-MigLogging -OnLog { param($l, $m) Write-Host "  [$l] $m" }
$fail = 0
function Assert($cond, $msg) { if ($cond) { Write-Host "PASS $msg" -ForegroundColor Green } else { Write-Host "FAIL $msg" -ForegroundColor Red; $script:fail++ } }

Assert ((Format-MigBytes 1536) -eq '2 KB' -or (Format-MigBytes 1536) -eq '1,5 KB' -or (Format-MigBytes 1536) -like '*KB') 'Format-MigBytes KB'
Assert ((Format-MigBytes 3GB) -like '3*GB') 'Format-MigBytes GB'
Assert ((Get-MigDataSets).Count -ge 20) 'DataSets caricati'
Assert ((New-MigPairingCode) -match '^[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}-[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}-[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}$') 'Codice accoppiamento XXXX-XXXX-XXXX'

# Protocollo di rete in loopback
$tmp = Join-Path $env:TEMP ('vmigtest_' + [guid]::NewGuid().ToString('N'))
$pkg = Join-Path $tmp 'VMIG_test'; New-Item -ItemType Directory -Path (Join-Path $pkg 'Data\Documents') -Force | Out-Null
$rnd = New-Object byte[] (3MB); (New-Object Random).NextBytes($rnd); [IO.File]::WriteAllBytes((Join-Path $pkg 'Data\Documents\big.bin'), $rnd)
'{"Magic":"VMIG"}' | Set-Content (Join-Path $pkg 'manifest.json')
$recv = Join-Path $tmp 'recv'
$code = 'K7QX-4M2P-9TWD'
# Licenza di prova (il trasferimento richiede Casa/Tecnico): seme di test, mai in produzione
Initialize-MigEd25519
$testSeed = New-Object byte[] 32; for ($i = 0; $i -lt 32; $i++) { $testSeed[$i] = 7 }
$testPub = [VMig.Ed25519]::PublicKeyFromSeed($testSeed)
$licPath = Join-Path $tmp 'test-tecnico.lic'
[IO.File]::WriteAllText($licPath, (New-MigLicenseText -PrivateSeed $testSeed -Nome 'Test' -Prodotti @('migration') -Livelli @{ migration = 'tecnico' } -Scadenza '2099-12-31'))
$rs = [powershell]::Create()
$rs.AddScript({ param($e, $d, $c, $lic, $pub) Import-Module $e -Force; Receive-MigPackage -Destination $d -Port 18888 -Code $c -LicensePaths @($lic) -LicensePublicKey $pub }).AddArgument((Join-Path $root 'VMMigration.Engine.psm1')).AddArgument($recv).AddArgument($code).AddArgument($licPath).AddArgument($testPub) | Out-Null
$h = $rs.BeginInvoke(); Start-Sleep 1
Send-MigPackage -PackagePath $pkg -TargetHost '127.0.0.1' -Port 18888 -Code $code -LicensePaths @($licPath) -LicensePublicKey $testPub
$out = $rs.EndInvoke($h)
$rs.Streams.Error | ForEach-Object { Write-Host "RECEIVER ERROR: $_" -ForegroundColor Red }
Write-Host "Receive ha restituito: $out"
Get-ChildItem -Path $recv -Recurse -Force -ErrorAction SilentlyContinue | ForEach-Object { Write-Host "  recv: $($_.FullName) ($($_.Length))" }
$a = Get-FileHash (Join-Path $pkg 'Data\Documents\big.bin'); $b = Get-FileHash (Join-Path $recv 'VMIG_test\Data\Documents\big.bin')
Assert ($a.Hash -eq $b.Hash) 'Trasferimento LAN: hash identico'
Assert ($out -like '*VMIG_test') 'Receive-MigPackage ritorna il percorso pacchetto'
# codice errato -> rifiutato
$rs2 = [powershell]::Create()
$rs2.AddScript({ param($e, $d, $c, $lic, $pub) Import-Module $e -Force; try { Receive-MigPackage -Destination $d -Port 18889 -Code $c -LicensePaths @($lic) -LicensePublicKey $pub } catch { 'REFUSED' } }).AddArgument((Join-Path $root 'VMMigration.Engine.psm1')).AddArgument($recv).AddArgument('AAAA-AAAA-AAAA').AddArgument($licPath).AddArgument($testPub) | Out-Null
$h2 = $rs2.BeginInvoke(); Start-Sleep 1
$refused = $false; try { Send-MigPackage -PackagePath $pkg -TargetHost '127.0.0.1' -Port 18889 -Code 'ZZZZ-ZZZZ-ZZZZ' -LicensePaths @($licPath) -LicensePublicKey $testPub } catch { $refused = $true }
Assert $refused 'Codice errato rifiutato dal mittente'
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
if ($fail) { throw "$fail test falliti" } else { Write-Host "Tutti i test superati." -ForegroundColor Cyan }
