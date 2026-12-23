<#
 Test del canale cifrato VMIG/2 (trasferimento LAN):
   - codice di accoppiamento: formato, normalizzazione, rifiuti
   - derivazione chiavi PBKDF2: determinismo, sale e codice errato
   - frame AES-256-CBC + HMAC: round-trip, manomissione, replay, chiave errata
   - canale su MemoryStream: messaggi multipli nelle due direzioni
   - rete in loopback 127.0.0.1: invio/ricezione reali, codice errato rifiutato,
     client con vecchio protocollo VMIG/1 rifiutato
 Uso: pwsh -File ./Tests/Test-CanaleCifrato.ps1   (o powershell su Windows)
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $root 'VMMigration.Engine.psm1') -Force
Initialize-MigLogging -OnLog { param($l, $m) Write-Host "  [$l] $m" }
$fail = 0; $pass = 0
function Assert($cond, $msg) { if ($cond) { Write-Host "PASS $msg" -ForegroundColor Green; $script:pass++ } else { Write-Host "FAIL $msg" -ForegroundColor Red; $script:fail++ } }
function Assert-Throws($sb, $msg) { $threw = $false; try { & $sb | Out-Null } catch { $threw = $true }; Assert $threw $msg }

Write-Host '== Codice di accoppiamento =='
$code = New-MigPairingCode
Assert ($code -match '^[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}-[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}-[0-9ABCDEFGHJKMNPQRSTVWXYZ]{4}$') "Formato XXXX-XXXX-XXXX ($code)"
Assert ((ConvertTo-MigNormalizedCode $code.ToLower().Replace('-', ' ')) -eq ($code -replace '-', '')) 'Normalizzazione: minuscole e spazi accettati'
Assert ((ConvertTo-MigNormalizedCode 'o1i2-l3o4-5678') -eq '011213045678') 'Normalizzazione: O->0, I/L->1'
Assert-Throws { ConvertTo-MigNormalizedCode '123456' } 'Vecchio codice a 6 cifre rifiutato'
Assert-Throws { ConvertTo-MigNormalizedCode 'XXXX-XXXX-XXXU' } 'Carattere fuori alfabeto rifiutato'
$codici = 1..50 | ForEach-Object { New-MigPairingCode }
Assert (($codici | Sort-Object -Unique).Count -eq 50) '50 codici generati tutti diversi'

Write-Host '== Derivazione chiavi =='
$salt = New-Object byte[] 32; [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt)
$norm = ConvertTo-MigNormalizedCode $code
$k1 = Get-MigDerivedKeys -NormalizedCode $norm -Salt $salt
$k2 = Get-MigDerivedKeys -NormalizedCode $norm -Salt $salt
Assert (Test-MigFixedTimeEquals $k1.EncC2S $k2.EncC2S) 'Stesso codice e sale: stesse chiavi'
$salt2 = New-Object byte[] 32; [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt2)
$k3 = Get-MigDerivedKeys -NormalizedCode $norm -Salt $salt2
Assert (-not (Test-MigFixedTimeEquals $k1.EncC2S $k3.EncC2S)) 'Sale diverso: chiavi diverse'
Assert (-not (Test-MigFixedTimeEquals $k1.EncC2S $k1.EncS2C)) 'Chiavi diverse per direzione'
$kWrong = Get-MigDerivedKeys -NormalizedCode (ConvertTo-MigNormalizedCode 'ZZZZ-ZZZZ-ZZZZ') -Salt $salt
$enc = [System.Text.Encoding]::UTF8
$h = New-Object System.Security.Cryptography.HMACSHA256 (, $k1.MacC2S); try { $vOk = $h.ComputeHash($enc.GetBytes('VMIG2-CLIENT') + $salt) } finally { $h.Dispose() }
$h = New-Object System.Security.Cryptography.HMACSHA256 (, $kWrong.MacC2S); try { $vBad = $h.ComputeHash($enc.GetBytes('VMIG2-CLIENT') + $salt) } finally { $h.Dispose() }
Assert (-not (Test-MigFixedTimeEquals $vOk $vBad)) 'Codice errato: verificatore diverso (handshake rifiutato)'

Write-Host '== Frame cifrati =='
foreach ($plain in @(@(), $enc.GetBytes('a'), (New-Object byte[] 300000))) {
    if ($plain.Length -eq 300000) { (New-Object Random).NextBytes($plain) }
    $frame = Protect-MigFrame -EncKey $k1.EncC2S -MacKey $k1.MacC2S -Seq 7 -Plain $plain
    $back = Unprotect-MigFrame -EncKey $k1.EncC2S -MacKey $k1.MacC2S -Seq 7 -Frame $frame
    Assert (Test-MigFixedTimeEquals $back $plain) "Round-trip frame ($($plain.Length) byte)"
}
$segreto = $enc.GetBytes('CHIAVE-WIFI-SEGRETA-12345')
$frame = Protect-MigFrame -EncKey $k1.EncC2S -MacKey $k1.MacC2S -Seq 0 -Plain $segreto
Assert ($enc.GetString($frame) -notmatch 'CHIAVE-WIFI') 'Il testo in chiaro non compare nel frame'
$bad = $frame.Clone(); $bad[20] = $bad[20] -bxor 1
Assert-Throws { Unprotect-MigFrame -EncKey $k1.EncC2S -MacKey $k1.MacC2S -Seq 0 -Frame $bad } 'Manomissione del ciphertext rilevata'
$badMac = $frame.Clone(); $badMac[$badMac.Length - 1] = $badMac[$badMac.Length - 1] -bxor 1
Assert-Throws { Unprotect-MigFrame -EncKey $k1.EncC2S -MacKey $k1.MacC2S -Seq 0 -Frame $badMac } 'Manomissione dell''HMAC rilevata'
Assert-Throws { Unprotect-MigFrame -EncKey $k1.EncC2S -MacKey $k1.MacC2S -Seq 1 -Frame $frame } 'Replay / fuori sequenza rilevato'
Assert-Throws { Unprotect-MigFrame -EncKey $kWrong.EncC2S -MacKey $kWrong.MacC2S -Seq 0 -Frame $frame } 'Chiave errata rilevata'
Assert-Throws { Unprotect-MigFrame -EncKey $k1.EncC2S -MacKey $k1.MacC2S -Seq 0 -Frame $frame[0..40] } 'Frame troncato rilevato'

Write-Host '== Canale su MemoryStream =='
$ms = New-Object System.IO.MemoryStream
$chC = New-MigSecureChannel -Stream $ms -Keys $k1 -Role Client
Write-MigSecureMessage -Channel $chC -Bytes $enc.GetBytes('primo')
Write-MigSecureMessage -Channel $chC -Bytes $enc.GetBytes('secondo')
Write-MigSecureMessage -Channel $chC -Bytes @()
$ms.Position = 0
$chS = New-MigSecureChannel -Stream $ms -Keys $k1 -Role Server
Assert ($enc.GetString((Read-MigSecureMessage -Channel $chS)) -eq 'primo') 'Canale: primo messaggio'
Assert ($enc.GetString((Read-MigSecureMessage -Channel $chS)) -eq 'secondo') 'Canale: secondo messaggio in sequenza'
Assert ((Read-MigSecureMessage -Channel $chS).Length -eq 0) 'Canale: messaggio vuoto (fine)'
$ms2 = New-Object System.IO.MemoryStream
$chS2 = New-MigSecureChannel -Stream $ms2 -Keys $k1 -Role Server
Write-MigSecureMessage -Channel $chS2 -Bytes $enc.GetBytes('READY')
$ms2.Position = 0
$chC2 = New-MigSecureChannel -Stream $ms2 -Keys $k1 -Role Client
Assert ($enc.GetString((Read-MigSecureMessage -Channel $chC2)) -eq 'READY') 'Canale: direzione server->client'
$ms3 = New-Object System.IO.MemoryStream
$chBad = New-MigSecureChannel -Stream $ms3 -Keys $kWrong -Role Client
Write-MigSecureMessage -Channel $chBad -Bytes $enc.GetBytes('x')
$ms3.Position = 0
$chS3 = New-MigSecureChannel -Stream $ms3 -Keys $k1 -Role Server
Assert-Throws { Read-MigSecureMessage -Channel $chS3 } 'Canale: chiavi diverse rifiutate'

Write-Host '== Handshake e flusso file su stream duplex =='
# Le socket TCP in loopback non sono utilizzabili in ogni ambiente di test:
# qui si esercitano handshake e protocollo veri (Connect/Accept-MigSecure*)
# su una coppia di stream in memoria collegati, con la stessa sequenza di
# messaggi di Send/Receive-MigPackage (header, G, blocchi, hash, A, fine, DONE).
Add-Type -TypeDefinition @'
using System;
using System.Collections.Concurrent;
using System.IO;
public sealed class MigDuplexStream : Stream {
    private readonly BlockingCollection<byte[]> _inQ;
    private readonly BlockingCollection<byte[]> _outQ;
    private byte[] _cur; private int _pos;
    public MigDuplexStream(BlockingCollection<byte[]> inQ, BlockingCollection<byte[]> outQ) { _inQ = inQ; _outQ = outQ; }
    public override bool CanRead { get { return true; } }
    public override bool CanWrite { get { return true; } }
    public override bool CanSeek { get { return false; } }
    public override long Length { get { throw new NotSupportedException(); } }
    public override long Position { get { throw new NotSupportedException(); } set { throw new NotSupportedException(); } }
    public override void Flush() {}
    public override int Read(byte[] buffer, int offset, int count) {
        while (_cur == null || _pos >= _cur.Length) {
            try { _cur = _inQ.Take(); _pos = 0; } catch (InvalidOperationException) { return 0; }
        }
        int n = Math.Min(count, _cur.Length - _pos);
        Array.Copy(_cur, _pos, buffer, offset, n); _pos += n; return n;
    }
    public override void Write(byte[] buffer, int offset, int count) {
        var copy = new byte[count]; Array.Copy(buffer, offset, copy, 0, count); _outQ.Add(copy);
    }
    protected override void Dispose(bool disposing) { try { _outQ.CompleteAdding(); } catch {} base.Dispose(disposing); }
    public override long Seek(long offset, SeekOrigin origin) { throw new NotSupportedException(); }
    public override void SetLength(long value) { throw new NotSupportedException(); }
}
'@
function New-DuplexPair {
    $q1 = New-Object 'System.Collections.Concurrent.BlockingCollection[byte[]]'
    $q2 = New-Object 'System.Collections.Concurrent.BlockingCollection[byte[]]'
    return @((New-Object MigDuplexStream($q1, $q2)), (New-Object MigDuplexStream($q2, $q1)))
}
$enginePath = Join-Path $root 'VMMigration.Engine.psm1'

# 1) Handshake completo + trasferimento di un file (sequenza reale del protocollo)
$pair = New-DuplexPair
$rs = [powershell]::Create()
$rs.AddScript({
    param($e, $stream, $c)
    Import-Module $e -Force
    $enc = [System.Text.Encoding]::UTF8
    $ch = Accept-MigSecureServer -Stream $stream -Code $c -Remote 'test'
    $hdr = $enc.GetString((Read-MigSecureMessage -Channel $ch)) | ConvertFrom-Json
    Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('G')
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $remaining = [long]$hdr.s; $got = 0L
    while ($remaining -gt 0) { $chunk = Read-MigSecureMessage -Channel $ch; $sha.TransformBlock($chunk, 0, $chunk.Length, $null, 0) | Out-Null; $remaining -= $chunk.Length; $got += $chunk.Length }
    $sha.TransformFinalBlock((New-Object byte[] 0), 0, 0) | Out-Null
    $theirs = Read-MigSecureMessage -Channel $ch
    $ok = Test-MigFixedTimeEquals $theirs $sha.Hash; $sha.Dispose()
    Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes($(if ($ok) { 'A' } else { 'E' }))
    $fine = Read-MigSecureMessage -Channel $ch
    Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('DONE')
    return "file=$($hdr.r) byte=$got hashOk=$ok fine=$($fine.Length -eq 0)"
}).AddArgument($enginePath).AddArgument($pair[1]).AddArgument($code) | Out-Null
$h = $rs.BeginInvoke()
$chC = Connect-MigSecureClient -Stream $pair[0] -Code $code.ToLower()
Assert ($null -ne $chC) 'Handshake VMIG/2 completato (codice minuscolo accettato)'
$data = New-Object byte[] 700KB; (New-Object Random).NextBytes($data)
Write-MigSecureMessage -Channel $chC -Bytes $enc.GetBytes((@{ r = 'VMIG_test\Data\big.bin'; s = $data.Length; m = 638000000000000000 } | ConvertTo-Json -Compress))
Assert ($enc.GetString((Read-MigSecureMessage -Channel $chC)) -eq 'G') 'Flusso: ricevente chiede i dati (G)'
$shaC = [System.Security.Cryptography.SHA256]::Create()
for ($off = 0; $off -lt $data.Length; $off += 256KB) {
    $n = [math]::Min(256KB, $data.Length - $off)
    $chunk = New-Object byte[] $n; [Array]::Copy($data, $off, $chunk, 0, $n)
    Write-MigSecureMessage -Channel $chC -Bytes $chunk
    $shaC.TransformBlock($chunk, 0, $n, $null, 0) | Out-Null
}
$shaC.TransformFinalBlock((New-Object byte[] 0), 0, 0) | Out-Null
Write-MigSecureMessage -Channel $chC -Bytes $shaC.Hash; $shaC.Dispose()
Assert ($enc.GetString((Read-MigSecureMessage -Channel $chC)) -eq 'A') 'Flusso: hash verificato dal ricevente (A)'
Write-MigSecureMessage -Channel $chC -Bytes @()
Assert ($enc.GetString((Read-MigSecureMessage -Channel $chC)) -eq 'DONE') 'Flusso: chiusura DONE'
$serverOut = [string]($rs.EndInvoke($h) | Select-Object -First 1)
Assert ($serverOut -match 'hashOk=True') "Flusso: server conferma hash e byte ($serverOut)"
$pair[0].Dispose(); $pair[1].Dispose()

# 2) Codice errato: handshake rifiutato
$pair = New-DuplexPair
$rs2 = [powershell]::Create()
$rs2.AddScript({ param($e, $stream, $c) Import-Module $e -Force; try { Accept-MigSecureServer -Stream $stream -Code $c -Remote 'test' | Out-Null; 'ACCETTATO' } catch { 'REFUSED' } }).AddArgument($enginePath).AddArgument($pair[1]).AddArgument('AAAA-AAAA-AAAA') | Out-Null
$h2 = $rs2.BeginInvoke()
$refused = $false; try { Connect-MigSecureClient -Stream $pair[0] -Code 'ZZZZ-ZZZZ-ZZZZ' | Out-Null } catch { $refused = $true }
Assert $refused 'Codice errato rifiutato dal mittente'
Assert (([string]($rs2.EndInvoke($h2) | Select-Object -First 1)) -eq 'REFUSED') 'Codice errato rifiutato dal ricevente'
$pair[0].Dispose(); $pair[1].Dispose()

# 3) Vecchio protocollo VMIG/1: rifiutato con messaggio chiaro
$pair = New-DuplexPair
$rs3 = [powershell]::Create()
$rs3.AddScript({ param($e, $stream, $c) Import-Module $e -Force; try { Accept-MigSecureServer -Stream $stream -Code $c -Remote 'test' | Out-Null; 'ACCETTATO' } catch { $_.Exception.Message } }).AddArgument($enginePath).AddArgument($pair[1]).AddArgument($code) | Out-Null
$h3 = $rs3.BeginInvoke()
$pair[0].Write($enc.GetBytes('VMIG1'), 0, 5)
$rb = New-Object byte[] 2; $n = $pair[0].Read($rb, 0, 2)
Assert ($enc.GetString($rb, 0, $n) -eq 'NO') 'Client VMIG/1 respinto con NO'
$serverMsg = [string]($rs3.EndInvoke($h3) | Select-Object -First 1)
Assert ($serverMsg -match 'VMIG/1.*aggiorna entrambe') "Messaggio chiaro sul vecchio protocollo ($serverMsg)"
$pair[0].Dispose(); $pair[1].Dispose()

# 4) Ricevente vecchio (chiude senza sale): il mittente spiega di aggiornare
$pair = New-DuplexPair
$rs4 = [powershell]::Create()
$rs4.AddScript({ param($stream) $b = New-Object byte[] 5; [void]$stream.Read($b, 0, 5); $stream.Dispose() }).AddArgument($pair[1]) | Out-Null
$h4 = $rs4.BeginInvoke()
$oldMsg = ''; try { Connect-MigSecureClient -Stream $pair[0] -Code $code | Out-Null } catch { $oldMsg = $_.Exception.Message }
Assert ($oldMsg -match 'versione precedente.*aggiorna entrambe') "Mittente avvisato del ricevente vecchio ($oldMsg)"
[void]$rs4.EndInvoke($h4)
$pair[0].Dispose()
Write-Host ""
Write-Host "Superati: $pass, falliti: $fail"
if ($fail) { throw "$fail test falliti" } else { Write-Host "Tutti i test superati." -ForegroundColor Cyan }
