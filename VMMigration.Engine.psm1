#Requires -Version 5.1
<#
.SYNOPSIS
    VM Migration Suite - Motore (Engine) v3.2.0
.DESCRIPTION
    Funzioni core per la migrazione di profili utente Windows:
      - Inventario profili (da registro ProfileList, non da cartelle)
      - Esportazione dati con robocopy (progresso reale, codici di uscita gestiti)
      - Esportazione impostazioni: hive utente (chiavi selezionate), Wi-Fi, stampanti,
        unita' di rete, sfondo, elenco applicazioni, product key
      - IMPORTAZIONE completa su utente esistente o nuovo (creazione profilo via API)
        con rimappatura SID / percorso profilo nelle chiavi di registro
      - Trasferimento LAN: canale cifrato AES-256 (protocollo VMIG/2) con
        autenticazione tramite codice di accoppiamento, integrita' SHA-256 per
        file, ripresa, regole firewall automatiche
      - Controllo software: inventario programmi (registro Uninstall + winget),
        selezione nel pacchetto, confronto versioni in importazione, rapporto
      - Licenze .lic Ed25519 offline (Gratis/Casa/Tecnico, bundle con ClearCheck):
        il trasferimento richiede Casa o Tecnico; Casa = 1 migrazione con
        re-import sullo stesso PC per 30 giorni
    Compatibile Windows PowerShell 5.1 e PowerShell 7 (Windows 10/11).
    Nessun Write-Host: tutto passa da callback -> utilizzabile da GUI, CLI e runspace.
.NOTES
    (c) vm technology - licenza MIT (vedi file LICENSE). Richiede privilegi di amministratore.
#>

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

# ------------------------------------------------------------------------------
#  COSTANTI
# ------------------------------------------------------------------------------
$script:MigVersion      = '3.2.0'
$script:PackageMagic    = 'VMIG'
$script:ManifestName    = 'manifest.json'
$script:DefaultTcpPort  = 8888
$script:DefaultUdpPort  = 8889
$script:FirewallPrefix  = 'VM Migration Suite'
$script:MigRoot         = $PSScriptRoot   # cartella dello script (ricerca licenze .lic)

# Cartelle del profilo esportabili. Weight = usato solo per ordinare in GUI.
$script:DataSets = @(
    [pscustomobject]@{ Id='Desktop';    Nome='Desktop';                      Percorsi=@('Desktop');                                   Default=$true;  Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='Documents';  Nome='Documenti';                    Percorsi=@('Documents');                                 Default=$true;  Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='Downloads';  Nome='Download';                     Percorsi=@('Downloads');                                 Default=$true;  Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='Pictures';   Nome='Immagini';                     Percorsi=@('Pictures');                                  Default=$true;  Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='Videos';     Nome='Video';                        Percorsi=@('Videos');                                    Default=$true;  Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='Music';      Nome='Musica';                       Percorsi=@('Music');                                     Default=$true;  Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='Favorites';  Nome='Preferiti / Collegamenti';     Percorsi=@('Favorites','Links','Contacts','Searches');   Default=$true;  Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='SavedGames'; Nome='Giochi salvati';               Percorsi=@('Saved Games');                               Default=$false; Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='OneDrive';   Nome='OneDrive (solo file locali)';  Percorsi=@('OneDrive*');                                 Default=$false; Gruppo='Cartelle personali' }
    [pscustomobject]@{ Id='Chrome';     Nome='Google Chrome (profili, segnalibri, estensioni)'; Percorsi=@('AppData\Local\Google\Chrome\User Data'); Default=$true; Gruppo='Browser' }
    [pscustomobject]@{ Id='Edge';       Nome='Microsoft Edge';               Percorsi=@('AppData\Local\Microsoft\Edge\User Data');   Default=$true;  Gruppo='Browser' }
    [pscustomobject]@{ Id='Firefox';    Nome='Mozilla Firefox';              Percorsi=@('AppData\Roaming\Mozilla\Firefox','AppData\Local\Mozilla\Firefox'); Default=$true; Gruppo='Browser' }
    [pscustomobject]@{ Id='Brave';      Nome='Brave';                        Percorsi=@('AppData\Local\BraveSoftware\Brave-Browser\User Data'); Default=$false; Gruppo='Browser' }
    [pscustomobject]@{ Id='Opera';      Nome='Opera';                        Percorsi=@('AppData\Roaming\Opera Software');            Default=$false; Gruppo='Browser' }
    [pscustomobject]@{ Id='OutlookPst'; Nome='Outlook - archivi PST (no OST)'; Percorsi=@('Documents\Outlook Files','AppData\Local\Microsoft\Outlook','Documenti\File di Outlook'); Default=$true; Gruppo='Office / Posta'; Filtri=@('*.pst','*.nk2','*.srs','*.xml','*.dat') }
    [pscustomobject]@{ Id='OfficeUser'; Nome='Office - firme, modelli, dizionari, QuickParts'; Percorsi=@('AppData\Roaming\Microsoft\Signatures','AppData\Roaming\Microsoft\Templates','AppData\Roaming\Microsoft\UProof','AppData\Roaming\Microsoft\Document Building Blocks','AppData\Roaming\Microsoft\Stationery','AppData\Roaming\Microsoft\Proof','AppData\Roaming\Microsoft\Excel\XLSTART','AppData\Roaming\Microsoft\AddIns','AppData\Roaming\Microsoft\Office'); Default=$true; Gruppo='Office / Posta' }
    [pscustomobject]@{ Id='Thunderbird';Nome='Mozilla Thunderbird';          Percorsi=@('AppData\Roaming\Thunderbird');               Default=$false; Gruppo='Office / Posta' }
    [pscustomobject]@{ Id='StickyNotes';Nome='Sticky Notes';                 Percorsi=@('AppData\Local\Packages\Microsoft.MicrosoftStickyNotes_8wekyb3d8bbwe\LocalState'); Default=$true; Gruppo='App di Windows' }
    [pscustomobject]@{ Id='UserFonts';  Nome='Caratteri installati dall''utente'; Percorsi=@('AppData\Local\Microsoft\Windows\Fonts'); Default=$true; Gruppo='App di Windows' }
    [pscustomobject]@{ Id='Themes';     Nome='Temi e sfondo (file)';         Percorsi=@('AppData\Roaming\Microsoft\Windows\Themes','AppData\Local\Microsoft\Windows\Themes'); Default=$true; Gruppo='App di Windows' }
    [pscustomobject]@{ Id='Taskbar';    Nome='Barra applicazioni e Start (pin)'; Percorsi=@('AppData\Roaming\Microsoft\Internet Explorer\Quick Launch','AppData\Roaming\Microsoft\Windows\Start Menu'); Default=$true; Gruppo='App di Windows' }
    [pscustomobject]@{ Id='WinTerminal';Nome='Windows Terminal / PowerShell profilo'; Percorsi=@('AppData\Local\Packages\Microsoft.WindowsTerminal_8wekyb3d8bbwe\LocalState','Documents\WindowsPowerShell','Documents\PowerShell'); Default=$false; Gruppo='App di Windows' }
    [pscustomobject]@{ Id='AppDataRoaming'; Nome='AppData\Roaming completo (avanzato)'; Percorsi=@('AppData\Roaming'); Default=$false; Gruppo='Avanzato' }
    [pscustomobject]@{ Id='AppDataLocal';   Nome='AppData\Local completo (avanzato, grande)'; Percorsi=@('AppData\Local'); Default=$false; Gruppo='Avanzato' }
)

# Esclusioni globali robocopy (cartelle / file che NON vanno mai migrati)
$script:ExcludeDirs = @(
    'AppData\Local\Temp','AppData\Local\Microsoft\Windows\INetCache','AppData\Local\Microsoft\Windows\WebCache',
    'AppData\Local\Microsoft\Windows\Explorer','AppData\Local\Microsoft\Windows\Caches','AppData\Local\Microsoft\Windows\Notifications',
    'AppData\Local\Packages\Microsoft.Windows.Search_cw5n1h2txyewy','AppData\Local\Microsoft\Teams\Cache','AppData\Local\Microsoft\OneDrive\logs',
    'AppData\Local\CrashDumps','AppData\Local\D3DSCache','AppData\Local\NVIDIA','AppData\Local\AMD','AppData\Local\Microsoft\Windows\WER',
    'Cache','Code Cache','GPUCache','ShaderCache','GrShaderCache','Service Worker\CacheStorage','Media Cache','DawnCache','DawnGraphiteCache','DawnWebGPUCache',
    'cache2','startupCache','thumbnails','crashes','minidumps','$RECYCLE.BIN','System Volume Information',
    'node_modules','.cache','__pycache__'
)
$script:ExcludeFiles = @(
    'NTUSER.DAT','NTUSER.DAT.LOG*','ntuser.ini','UsrClass.dat*','*.ost','*.tmp','*.temp','~$*','Thumbs.db','desktop.ini',
    'IconCache.db','*.blf','*.regtrans-ms','*.lock','lockfile','parent.lock','SingletonLock','SingletonCookie','SingletonSocket','hiberfil.sys','pagefile.sys'
)

# Chiavi HKCU da esportare (relative alla radice dell'hive utente)
$script:RegistryKeys = @(
    @{ Id='Desktop';   Nome='Desktop, schermo, mouse, tastiera, lingua';   Chiavi=@('Control Panel\Desktop','Control Panel\Mouse','Control Panel\Keyboard','Control Panel\International','Control Panel\Accessibility','Control Panel\Colors','Control Panel\Cursors','Control Panel\Sound') }
    @{ Id='Explorer';  Nome='Esplora file (viste, opzioni cartelle, Start)'; Chiavi=@('Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced','Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders','Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders','Software\Microsoft\Windows\CurrentVersion\Explorer\Taskband','Software\Microsoft\Windows\CurrentVersion\Explorer\StartPage','Software\Microsoft\Windows\CurrentVersion\Explorer\Streams','Software\Microsoft\Windows\CurrentVersion\Explorer\StuckRects3','Software\Microsoft\Windows\CurrentVersion\Explorer\RecentDocs','Software\Microsoft\Windows\CurrentVersion\Explorer\TypedPaths','Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts','Software\Microsoft\Windows\CurrentVersion\Themes','Software\Microsoft\Windows\CurrentVersion\Themes\Personalize','Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\Bags','Software\Classes\Local Settings\Software\Microsoft\Windows\Shell\BagMRU') }
    @{ Id='Network';   Nome='Unita'' di rete mappate';                     Chiavi=@('Network','Software\Microsoft\Windows\CurrentVersion\Explorer\Map Network Drive MRU','Software\Microsoft\Windows\CurrentVersion\Explorer\MountPoints2') }
    @{ Id='Printers';  Nome='Stampanti di rete e predefinita';              Chiavi=@('Printers\Connections','Printers\Settings','Printers\DevModePerUser','Printers\DevModes2','Software\Microsoft\Windows NT\CurrentVersion\Windows','Software\Microsoft\Windows NT\CurrentVersion\Devices','Software\Microsoft\Windows NT\CurrentVersion\PrinterPorts') }
    @{ Id='Office';    Nome='Microsoft Office (opzioni, account, MRU)';     Chiavi=@('Software\Microsoft\Office','Software\Microsoft\Shared Tools','Software\Microsoft\VBA') }
    @{ Id='Apps';      Nome='Impostazioni applicazioni comuni';             Chiavi=@('Software\7-Zip','Software\WinRAR','Software\Notepad++','Software\Adobe','Software\TeamViewer','Software\Google','Software\Microsoft\Edge','Software\Mozilla','Software\VideoLAN','Software\Microsoft\Notepad','Software\Microsoft\Windows\CurrentVersion\Run','Software\Microsoft\Windows\CurrentVersion\Internet Settings','Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders','Software\Microsoft\Windows\CurrentVersion\Search','Software\Microsoft\Windows\CurrentVersion\CloudStore','Software\Microsoft\Windows\CurrentVersion\Notifications\Settings','Software\Microsoft\Windows\CurrentVersion\Explorer\Accent','Software\Microsoft\Windows\CurrentVersion\Lock Screen','Software\Microsoft\Windows\DWM','Software\Microsoft\InputPersonalization','Software\Microsoft\TabletTip','Keyboard Layout','Environment','AppEvents\Schemes','Console') }
)

# ------------------------------------------------------------------------------
#  LOG / PROGRESSO
# ------------------------------------------------------------------------------
$script:LogFile      = $null
$script:LogCallback  = $null
$script:ProgCallback = $null
$script:CancelRef    = $null

function Initialize-MigLogging {
    <# Imposta file di log e callback. $Cancel e' un [ref] a bool controllato periodicamente. #>
    param([string]$LogPath, [scriptblock]$OnLog, [scriptblock]$OnProgress, [ref]$Cancel)
    $script:LogFile = $LogPath
    $script:LogCallback = $OnLog
    $script:ProgCallback = $OnProgress
    $script:CancelRef = $Cancel
    if ($LogPath) {
        $dir = Split-Path -Parent $LogPath
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    }
}

function Write-MigLog {
    param([Parameter(Mandatory)][string]$Message, [ValidateSet('INFO','OK','WARN','ERROR','STEP')][string]$Level = 'INFO')
    $line = "{0} [{1,-5}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    if ($script:LogFile) { try { Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 } catch {} }
    if ($script:LogCallback) { try { & $script:LogCallback $Level $Message } catch {} }
}

function Write-MigProgress {
    <# Percent: 0-100 complessivo. Status: testo breve. BytesDone/BytesTotal/Speed: opzionali. #>
    param([double]$Percent, [string]$Status, [long]$BytesDone = -1, [long]$BytesTotal = -1, [double]$SpeedMBs = -1)
    if ($script:ProgCallback) { try { & $script:ProgCallback ([math]::Min(100, [math]::Max(0, $Percent))) $Status $BytesDone $BytesTotal $SpeedMBs } catch {} }
}

function Test-MigCancelled {
    if ($script:CancelRef -and $script:CancelRef.Value) { throw [System.OperationCanceledException]::new('Operazione annullata dall''utente.') }
}

function Test-MigAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Format-MigBytes {
    param([double]$Bytes)
    if ($Bytes -ge 1TB) { return ('{0:N2} TB' -f ($Bytes / 1TB)) }
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N0} KB' -f ($Bytes / 1KB)) }
    return ('{0} B' -f [long]$Bytes)
}


# ------------------------------------------------------------------------------
#  VALIDAZIONE PACCHETTI / PERCORSI (input non fidato)
# ------------------------------------------------------------------------------
function Assert-MigSafeRelativePath {
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Path, [string]$What = 'Percorso')
    if (-not $Path -or $Path.Length -gt 1024) { throw "$What non valido." }
    if ($Path -match '[\x00-\x1f<>:"|?*]' -or $Path -match '^[\\/]' -or $Path -match '^[A-Za-z]:') { throw "$What non sicuro rifiutato: $Path" }
    $parts = @($Path -replace '/', '\' -split '\\')
    foreach ($part in $parts) {
        if (-not $part -or $part -in '.', '..' -or $part.EndsWith('.') -or $part.EndsWith(' ') -or $part -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') { throw "$What non sicuro rifiutato: $Path" }
    }
    return ($parts -join '\')
}
function Resolve-MigContainedPath {
    param([Parameter(Mandatory)][string]$Root, [Parameter(Mandatory)][string]$Relative, [string]$What = 'Percorso')
    $rel = Assert-MigSafeRelativePath -Path $Relative -What $What
    $rootFull = [IO.Path]::GetFullPath($Root).TrimEnd('\','/')
    $full = [IO.Path]::GetFullPath((Join-Path $rootFull $rel))
    if (-not $full.StartsWith($rootFull + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "$What fuori dalla cartella consentita: $Relative" }
    return $full
}
function Assert-MigNoReparsePath {
    param([Parameter(Mandatory)][string]$Root, [Parameter(Mandatory)][string]$Path, [string]$What = 'Percorso')
    $rootFull = [IO.Path]::GetFullPath($Root).TrimEnd('\','/')
    $full = [IO.Path]::GetFullPath($Path)
    if ($full -ne $rootFull -and -not $full.StartsWith($rootFull + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "$What fuori dalla cartella consentita: $Path" }
    $cur = $rootFull
    $items = @($cur)
    if ($full.Length -gt $rootFull.Length) { foreach ($part in @($full.Substring($rootFull.Length).TrimStart('\') -split '\\')) { $cur = Join-Path $cur $part; $items += $cur } }
    foreach ($item in $items) {
        if (Test-Path -LiteralPath $item) {
            $fi = Get-Item -LiteralPath $item -Force
            if (($fi.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) { throw "$What contiene un collegamento/reparse point rifiutato: $item" }
        }
    }
}
function Assert-MigSafeText {
    param([AllowNull()][object]$Value, [string]$What, [int]$Max = 512, [switch]$AllowEmpty)
    $v = [string]$Value
    if ((-not $AllowEmpty -and -not $v) -or $v.Length -gt $Max -or $v -match '[\x00-\x1f\x7f]') { throw "$What non valido nel pacchetto." }
    return $v
}
function Assert-MigPackageSettings {
    param([Parameter(Mandatory)][string]$PackagePath)
    $set = Join-Path $PackagePath 'Settings'
    if (-not (Test-Path -LiteralPath $set)) { return }
    Assert-MigNoReparsePath -Root $PackagePath -Path $set -What 'Settings'
    $printersPath = Join-Path $set 'printers.json'
    if (Test-Path -LiteralPath $printersPath) {
        try { $pr = Get-Content -LiteralPath $printersPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { throw 'Settings\printers.json non valido.' }
        foreach ($lp in @($pr.Locali | Where-Object { $null -ne $_ })) {
            foreach ($f in 'Nome','Driver','Porta') { $null = Assert-MigSafeText $lp.$f "Stampante.$f" 255 }
            if ([string]$lp.Nome -match '["%&|<>^]' -or [string]$lp.Driver -match '["%&|<>^]' -or [string]$lp.Porta -match '["%&|<>^]') { throw 'Nome/driver/porta stampante con caratteri non consentiti.' }
            if ($lp.PSObject.Properties['TipoPorta'] -and [string]$lp.TipoPorta -notin 'IP','USB','WSD','Altro') { throw 'TipoPorta stampante non valido.' }
            if ($lp.PSObject.Properties['IndirizzoIP'] -and $lp.IndirizzoIP) {
                $ip = [string]$lp.IndirizzoIP
                if ($ip -notmatch '^[A-Za-z0-9._-]{1,253}$') { throw 'Indirizzo stampante non valido.' }
            }
            if ($lp.PSObject.Properties['PacchettoDriver'] -and $lp.PacchettoDriver) {
                $pkg = [string]$lp.PacchettoDriver
                if ($pkg -ne (Split-Path -Leaf $pkg)) { throw 'PacchettoDriver deve essere un nome cartella semplice.' }
                $null = Assert-MigSafeRelativePath $pkg 'PacchettoDriver'
            }
        }
        foreach ($np in @($pr.DiRete)) {
            $v = Assert-MigSafeText $np 'Stampante di rete' 512
            if ($v -notmatch '^\\\\[A-Za-z0-9._$-]+\\[^\\/:*?"<>|%&^]+$') { throw "Stampante condivisa non valida: $v" }
        }
        if ($pr.PSObject.Properties['Predefinita'] -and $pr.Predefinita) {
            $v = Assert-MigSafeText $pr.Predefinita 'Stampante predefinita' 512
            if ($v -match '["%&|<>^]') { throw 'Stampante predefinita con caratteri non consentiti.' }
        }
    }
    $drivesPath = Join-Path $set 'drives.json'
    if (Test-Path -LiteralPath $drivesPath) {
        try { $drives = @(Get-Content -LiteralPath $drivesPath -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { throw 'Settings\drives.json non valido.' }
        foreach ($d in $drives) {
            if ([string]$d.Lettera -notmatch '^[A-Za-z]:?$') { throw 'Lettera unita non valida.' }
            $v = Assert-MigSafeText $d.Percorso 'Percorso unita di rete' 512
            if ($v -notmatch '^\\\\[A-Za-z0-9._$-]+\\[^\\/:*?"<>|%&^]+(\\[^\\/:*?"<>|%&^]+)*$') { throw "Percorso unita di rete non valido: $v" }
            if ($d.PSObject.Properties['Utente']) { $null = Assert-MigSafeText $d.Utente 'Utente unita' 255 -AllowEmpty }
            if ($d.PSObject.Properties['Provider']) { $null = Assert-MigSafeText $d.Provider 'Provider unita' 255 -AllowEmpty }
        }
    }
    $wifi = Join-Path $set 'WiFi'
    if (Test-Path -LiteralPath $wifi) {
        foreach ($x in @(Get-ChildItem -LiteralPath $wifi -File -Force)) {
            if ($x.Extension -ne '.xml') { throw "File Wi-Fi non consentito: $($x.Name)" }
            Assert-MigNoReparsePath -Root $PackagePath -Path $x.FullName -What 'Profilo Wi-Fi'
            try { $null = [xml](Get-Content -LiteralPath $x.FullName -Raw -Encoding UTF8) } catch { throw "Profilo Wi-Fi XML non valido: $($x.Name)" }
        }
    }
    foreach ($name in 'software.json','apps.json','winget.json','system.json','outlook-accounts.json','wallpaper.json') {
        $f = Join-Path $set $name
        if (Test-Path -LiteralPath $f) { Assert-MigNoReparsePath -Root $PackagePath -Path $f -What $name; try { $null = Get-Content -LiteralPath $f -Raw -Encoding UTF8 | ConvertFrom-Json } catch { throw "Settings\$name non valido." } }
    }
}
function Assert-MigRegistryTextSafe {
    param([Parameter(Mandatory)][string]$Text, [Parameter(Mandatory)][string]$OldRoot, [Parameter(Mandatory)][string]$AllowedKey)
    if ($Text -notmatch 'Windows Registry Editor Version 5\.00') { throw 'File .reg: intestazione non valida.' }
    $allowed = "$OldRoot\$AllowedKey"
    foreach ($m in [regex]::Matches($Text, '(?m)^\[(-?)([^\]]+)\]')) {
        if ($m.Groups[1].Value -eq '-') { throw 'File .reg: cancellazioni di chiavi rifiutate.' }
        $key = $m.Groups[2].Value
        if ($key -ne $allowed -and -not $key.StartsWith($allowed + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "File .reg: chiave fuori dall'elenco consentito rifiutata: $key" }
        if ($key -match '\\(Run|RunOnce|RunOnceEx|Winlogon|Image File Execution Options|AppInit_DLLs|Policies)(\\|$)') { throw "File .reg: chiave di persistenza rifiutata: $key" }
    }
    if ($Text -match '(?im)^"[^"]*(Run|RunOnce|AppInit_DLLs|Shell|Userinit)"\s*=') { throw 'File .reg: valore di persistenza rifiutato.' }
}

# ------------------------------------------------------------------------------
#  PROFILI UTENTE
# ------------------------------------------------------------------------------
function Get-MigUserProfiles {
    <#
    .SYNOPSIS  Elenca i profili utente reali leggendo HKLM\...\ProfileList (SID -> percorso).
               Include profili su altre unita' (es. D:\Users) e rileva se l'hive e' caricato (utente connesso).
    .PARAMETER IncludeSystem  Include account di sistema / servizio.
    .PARAMETER OfflineRoot    Radice Windows di un disco secondario (es. "E:\") per leggere il SOFTWARE hive offline.
    #>
    [CmdletBinding()]
    param([switch]$IncludeSystem, [string]$OfflineRoot)

    $result = New-Object System.Collections.Generic.List[object]
    $listKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
    $mounted = $null
    try {
        if ($OfflineRoot) {
            $hive = Join-Path $OfflineRoot 'Windows\System32\config\SOFTWARE'
            if (-not (Test-Path -LiteralPath $hive)) { throw "SOFTWARE hive non trovato in $hive" }
            $mounted = 'HKLM\VMIG_OFFLINE_SW'
            $p = Start-Process reg.exe -ArgumentList @('load', $mounted, "`"$hive`"") -Wait -PassThru -WindowStyle Hidden
            if ($p.ExitCode -ne 0) { throw "Impossibile montare l'hive SOFTWARE offline (codice $($p.ExitCode))." }
            $listKey = 'HKLM:\VMIG_OFFLINE_SW\Microsoft\Windows NT\CurrentVersion\ProfileList'
        }
        foreach ($k in Get-ChildItem -Path $listKey -ErrorAction SilentlyContinue) {
            $sid = $k.PSChildName
            $isUser = $sid -like 'S-1-5-21-*' -or $sid -like 'S-1-12-1-*'   # locali/dominio + Entra ID
            if (-not $isUser -and -not $IncludeSystem) { continue }
            $props = Get-ItemProperty -Path $k.PSPath -ErrorAction SilentlyContinue
            $path = [string]$props.ProfileImagePath
            if (-not $path) { continue }
            $path = [Environment]::ExpandEnvironmentVariables($path)
            if ($OfflineRoot) { $path = ($path -replace '^[A-Za-z]:', $OfflineRoot.TrimEnd('\')) }
            $name = Split-Path -Leaf $path
            $account = $null
            try { $account = (New-Object System.Security.Principal.SecurityIdentifier($sid)).Translate([System.Security.Principal.NTAccount]).Value } catch {}
            $loaded = Test-Path -LiteralPath "Registry::HKEY_USERS\$sid"
            $ntuser = Join-Path $path 'NTUSER.DAT'
            $lastUse = $null
            if (Test-Path -LiteralPath $ntuser) { try { $lastUse = (Get-Item -LiteralPath $ntuser -Force).LastWriteTime } catch {} }
            $kind = if ($sid -like 'S-1-12-1-*') { 'Entra ID' } elseif ($account -and $account -like "$env:COMPUTERNAME\*") { 'Locale' } elseif ($account) { 'Dominio' } else { 'Sconosciuto' }
            $result.Add([pscustomobject]@{
                Nome        = $name
                Account     = if ($account) { $account } else { $name }
                SID         = $sid
                Percorso    = $path
                Tipo        = $kind
                Connesso    = $loaded
                UltimoUso   = $lastUse
                Esiste      = (Test-Path -LiteralPath $path)
                Temporaneo  = ($path -like '*TEMP*' -or $path -like '*.bak')
            })
        }
    } finally {
        if ($mounted) { [gc]::Collect(); Start-Process reg.exe -ArgumentList @('unload', $mounted) -Wait -WindowStyle Hidden | Out-Null }
    }
    return $result | Where-Object { $_.Esiste } | Sort-Object -Property @{Expression='Connesso';Descending=$true}, @{Expression='UltimoUso';Descending=$true}
}

function Get-MigFolderSize {
    <# Dimensione veloce via robocopy /L (molto piu' rapido di Get-ChildItem -Recurse). Ritorna [pscustomobject] Bytes, Files. #>
    param([Parameter(Mandatory)][string]$Path, [string[]]$Filtri)
    if (-not (Test-Path -LiteralPath $Path)) { return [pscustomobject]@{ Bytes = 0L; Files = 0L } }
    $null = New-Item -ItemType Directory -Path "$env:TEMP\vmig_null" -Force
    $rcArgs = @("`"$Path`"", "`"$env:TEMP\vmig_null`"") + $(if ($Filtri) { $Filtri } else { @() }) + @('/L','/E','/BYTES','/NFL','/NDL','/NJH','/NP','/R:0','/W:0','/XJ')
    foreach ($d in $script:ExcludeDirs) { $rcArgs += '/XD'; $rcArgs += "`"$d`"" }
    $rcArgs += '/XF'; $rcArgs += ($script:ExcludeFiles | ForEach-Object { "`"$_`"" })
    $out = & robocopy.exe @rcArgs 2>$null
    $bytes = 0L; $files = 0L
    foreach ($line in $out) {
        if ($line -match '^\s*(Files|File)\s*:\s*(\d+)') { $files = [long]$Matches[2] }
        if ($line -match '^\s*(Bytes|Byte)\s*:\s*([\d\.]+)') { $bytes = [long]($Matches[2] -replace '\.','') }
    }
    return [pscustomobject]@{ Bytes = $bytes; Files = $files }
}

function Get-MigDataSets { return $script:DataSets }
function Get-MigRegistrySets { return $script:RegistryKeys | ForEach-Object { [pscustomobject]$_ } }

function Resolve-MigDataSetPaths {
    <# Ritorna i percorsi assoluti esistenti per un dataset nel profilo dato (gestisce wildcard tipo OneDrive*). #>
    param([Parameter(Mandatory)]$DataSet, [Parameter(Mandatory)][string]$ProfilePath)
    $paths = @()
    foreach ($rel in $DataSet.Percorsi) {
        if ($rel -like '*`**') {
            $parent = Join-Path $ProfilePath (Split-Path -Parent $rel)
            $leaf = Split-Path -Leaf $rel
            if (Test-Path -LiteralPath $parent) { Get-ChildItem -LiteralPath $parent -Directory -Filter $leaf -Force -ErrorAction SilentlyContinue | ForEach-Object { $paths += $_.FullName } }
        } else {
            $full = Join-Path $ProfilePath $rel
            if (Test-Path -LiteralPath $full) { $paths += $full }
        }
    }
    return $paths
}

function Get-MigExportEstimate {
    <# Stima dimensione/numero file per i dataset selezionati. #>
    param([Parameter(Mandatory)][string]$ProfilePath, [string[]]$DataSetIds)
    $total = 0L; $files = 0L; $detail = @()
    foreach ($ds in $script:DataSets) {
        if ($DataSetIds -and $DataSetIds -notcontains $ds.Id) { continue }
        $b = 0L; $f = 0L
        foreach ($p in (Resolve-MigDataSetPaths -DataSet $ds -ProfilePath $ProfilePath)) {
            $filtri = $null; if ($ds.PSObject.Properties['Filtri']) { $filtri = $ds.Filtri }
            $s = Get-MigFolderSize -Path $p -Filtri $filtri
            $b += $s.Bytes; $f += $s.Files
        }
        $detail += [pscustomobject]@{ Id = $ds.Id; Nome = $ds.Nome; Bytes = $b; Files = $f }
        $total += $b; $files += $f
    }
    return [pscustomobject]@{ Bytes = $total; Files = $files; Dettaglio = $detail }
}

# ------------------------------------------------------------------------------
#  ROBOCOPY CON PROGRESSO REALE
# ------------------------------------------------------------------------------
function Invoke-MigRobocopy {
    <#
    .SYNOPSIS  Esegue robocopy leggendo l'output in streaming per calcolare il progresso in byte.
    .OUTPUTS   [pscustomobject] ExitCode, Success, BytesCopied, FilesCopied, Failed
    .NOTES     Codici robocopy: 0-7 = OK (bit 1 copiato, 2 extra, 4 mismatch), >=8 = errori.
    #>
    param(
        [Parameter(Mandatory)][string]$Source,
        [Parameter(Mandatory)][string]$Destination,
        [string[]]$FileFilters,
        [string]$LogFile,
        [long]$ExpectedBytes = 0,
        [long]$BaseBytes = 0,        # byte gia' copiati prima di questa chiamata (per il % complessivo)
        [long]$GrandTotal = 0,       # totale complessivo per il % globale
        [string]$Label = '',
        [switch]$SkipNewerAtDest,    # /XO: non sovrascrivere file piu' recenti a destinazione
        [int]$Threads = 16
    )
    if (-not (Test-Path -LiteralPath $Destination)) { New-Item -ItemType Directory -Path $Destination -Force | Out-Null }
    $a = New-Object System.Collections.Generic.List[string]
    $a.Add("`"$Source`""); $a.Add("`"$Destination`"")
    if ($FileFilters) { foreach ($f in $FileFilters) { $a.Add($f) } }
    $a.Add('/E')
    $a.AddRange([string[]]@('/COPY:DAT','/DCOPY:DAT','/B','/XJ','/R:2','/W:2',"/MT:$Threads",'/NP','/NDL','/NJH','/NJS','/NC','/BYTES','/FFT','/256'))
    if ($SkipNewerAtDest) { $a.Add('/XO') }
    foreach ($d in $script:ExcludeDirs) { $a.Add('/XD'); $a.Add("`"$d`"") }
    $a.Add('/XF'); foreach ($x in $script:ExcludeFiles) { $a.Add("`"$x`"") }
    if ($LogFile) { $a.Add("/UNILOG+:`"$LogFile`""); $a.Add('/TEE') }

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'robocopy.exe'
    $psi.Arguments = ($a -join ' ')
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    try { $psi.StandardOutputEncoding = [System.Console]::OutputEncoding } catch {}

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi
    $bytes = 0L; $files = 0L; $failed = 0L
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $lastReport = 0
    [void]$proc.Start()
    $proc.PriorityClass = 'BelowNormal'
    $reader = $proc.StandardOutput
    while (-not $reader.EndOfStream) {
        $line = $reader.ReadLine()
        if ($null -eq $line) { break }
        # Formato con /NC /BYTES /NDL: "<spazi><dimensione>\t<percorso>"  (file copiato/nuovo) ; righe errore contengono "ERROR"
        if ($line -match '^\s*(\d+)\s+(.+)$') {
            $bytes += [long]$Matches[1]; $files++
        } elseif ($line -match 'ERROR\s+\d+\s+\(0x') {
            $failed++
            Write-MigLog -Level WARN -Message ("robocopy: " + $line.Trim())
        }
        if ($sw.ElapsedMilliseconds - $lastReport -gt 400) {
            $lastReport = $sw.ElapsedMilliseconds
            $pct = if ($GrandTotal -gt 0) { (($BaseBytes + $bytes) / $GrandTotal) * 100 } else { 0 }
            $speed = if ($sw.Elapsed.TotalSeconds -gt 0) { ($bytes / 1MB) / $sw.Elapsed.TotalSeconds } else { 0 }
            Write-MigProgress -Percent $pct -Status ("{0}: {1} file, {2}" -f $Label, $files, (Format-MigBytes $bytes)) -BytesDone ($BaseBytes + $bytes) -BytesTotal $GrandTotal -SpeedMBs $speed
            if ($script:CancelRef -and $script:CancelRef.Value) { try { $proc.Kill() } catch {}; throw [System.OperationCanceledException]::new('Copia annullata dall''utente.') }
        }
    }
    $proc.WaitForExit()
    $code = $proc.ExitCode
    $ok = $code -lt 8
    if ($ok) { Write-MigLog -Level OK -Message ("{0}: completato ({1} file, {2}, codice {3})" -f $Label, $files, (Format-MigBytes $bytes), $code) }
    else { Write-MigLog -Level ERROR -Message ("{0}: robocopy ha restituito codice {1} (errori). Vedi log: {2}" -f $Label, $code, $LogFile) }
    return [pscustomobject]@{ ExitCode = $code; Success = $ok; BytesCopied = $bytes; FilesCopied = $files; Failed = $failed }
}

# ------------------------------------------------------------------------------
#  HIVE DI REGISTRO UTENTE (NTUSER.DAT)
# ------------------------------------------------------------------------------
function Mount-MigUserHive {
    <#
    .SYNOPSIS  Restituisce la radice HKU dell'utente. Se l'utente e' connesso usa HKU\<SID>,
               altrimenti monta NTUSER.DAT con un nome univoco. Smontare SEMPRE con Dismount-MigUserHive.
    #>
    param([Parameter(Mandatory)][string]$SID, [Parameter(Mandatory)][string]$ProfilePath)
    if (Test-Path -LiteralPath "Registry::HKEY_USERS\$SID") {
        return [pscustomobject]@{ Root = "HKEY_USERS\$SID"; Mounted = $false; MountName = $null }
    }
    $dat = Join-Path $ProfilePath 'NTUSER.DAT'
    if (-not (Test-Path -LiteralPath $dat)) { throw "NTUSER.DAT non trovato in $ProfilePath" }
    $name = 'VMIG_' + ([guid]::NewGuid().ToString('N').Substring(0, 8))
    $p = Start-Process reg.exe -ArgumentList @('load', "HKU\$name", "`"$dat`"") -Wait -PassThru -WindowStyle Hidden
    if ($p.ExitCode -ne 0) { throw "Impossibile caricare l'hive $dat (codice $($p.ExitCode)). L'utente potrebbe avere processi attivi: disconnetterlo e riprovare." }
    Write-MigLog "Hive utente montato come HKU\$name"
    return [pscustomobject]@{ Root = "HKEY_USERS\$name"; Mounted = $true; MountName = $name }
}

function Dismount-MigUserHive {
    param([Parameter(Mandatory)]$Hive)
    if (-not $Hive.Mounted) { return }
    [gc]::Collect(); [gc]::WaitForPendingFinalizers()
    for ($i = 1; $i -le 5; $i++) {
        $p = Start-Process reg.exe -ArgumentList @('unload', "HKU\$($Hive.MountName)") -Wait -PassThru -WindowStyle Hidden
        if ($p.ExitCode -eq 0) { Write-MigLog "Hive HKU\$($Hive.MountName) smontato."; return }
        Start-Sleep -Milliseconds (500 * $i)
        [gc]::Collect()
    }
    Write-MigLog -Level WARN -Message "Impossibile smontare HKU\$($Hive.MountName): verra' rilasciato al riavvio."
}

function Export-MigRegistry {
    <# Esporta le chiavi selezionate in file .reg (uno per set). Ritorna elenco file creati. #>
    param([Parameter(Mandatory)]$Hive, [Parameter(Mandatory)][string]$OutFolder, [string[]]$SetIds)
    if (-not (Test-Path -LiteralPath $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder -Force | Out-Null }
    $created = @()
    foreach ($set in $script:RegistryKeys) {
        if ($SetIds -and $SetIds -notcontains $set.Id) { continue }
        $i = 0
        foreach ($key in $set.Chiavi) {
            $full = "$($Hive.Root)\$key"
            if (-not (Test-Path -LiteralPath "Registry::$full")) { continue }
            $i++
            $file = Join-Path $OutFolder ("{0}_{1:D2}.reg" -f $set.Id, $i)
            $p = Start-Process reg.exe -ArgumentList @('export', "`"$full`"", "`"$file`"", '/y') -Wait -PassThru -WindowStyle Hidden
            if ($p.ExitCode -eq 0 -and (Test-Path -LiteralPath $file)) { $created += [pscustomobject]@{ Set = $set.Id; Chiave = $key; File = (Split-Path -Leaf $file) } }
            else { Write-MigLog -Level WARN -Message "Export registro fallito: $key" }
        }
    }
    Write-MigLog -Level OK -Message ("Registro: esportate {0} chiavi." -f $created.Count)
    return $created
}

function Import-MigRegistryFile {
    <#
    .SYNOPSIS  Importa un .reg esportato da un altro utente/PC riscrivendo:
               radice HKEY_USERS\<vecchia> -> HKEY_USERS\<nuova>, vecchio SID -> nuovo SID,
               vecchio percorso profilo -> nuovo (sia "C:\Users\x" che la forma escaped "C:\\Users\\x").
    #>
    param(
        [Parameter(Mandatory)][string]$RegFile,
        [Parameter(Mandatory)][string]$OldRoot,   # es. HKEY_USERS\S-1-5-21-... o HKEY_USERS\VMIG_xxxx
        [Parameter(Mandatory)][string]$NewRoot,
        [string]$OldSID, [string]$NewSID,
        [string]$OldProfilePath, [string]$NewProfilePath,
        [string]$OldUserName, [string]$NewUserName,
        [string[]]$ExcludeKeyPatterns,     # regex sui percorsi chiave da NON importare (es. '\\Outlook\\Profiles')
        [string]$AllowedKey
    )
    if (-not $AllowedKey) { throw 'Import registro rifiutato: chiave consentita non dichiarata.' }
    $text = Get-Content -LiteralPath $RegFile -Raw -Encoding Unicode
    Assert-MigRegistryTextSafe -Text $text -OldRoot $OldRoot -AllowedKey $AllowedKey
    if ($ExcludeKeyPatterns) {
        # Un file .reg e' una sequenza di sezioni "[chiave]" + valori: rimuovo le sezioni che corrispondono ai pattern
        $parts = [regex]::Split($text, '(?m)^(?=\[)')
        $keep = New-Object System.Collections.Generic.List[string]
        foreach ($sec in $parts) {
            $m = [regex]::Match($sec, '^\[(-?)([^\]]+)\]')
            if ($m.Success -and ($ExcludeKeyPatterns | Where-Object { $m.Groups[2].Value -match $_ })) { continue }
            $keep.Add($sec)
        }
        $text = ($keep -join '')
    }
    $text = $text -replace [regex]::Escape("[$OldRoot"), "[$NewRoot"
    $text = $text -replace [regex]::Escape("[-$OldRoot"), "[-$NewRoot"
    if ($OldSID -and $NewSID -and $OldSID -ne $NewSID) { $text = $text -replace [regex]::Escape($OldSID), $NewSID }
    if ($OldProfilePath -and $NewProfilePath -and $OldProfilePath -ne $NewProfilePath) {
        $text = $text -replace [regex]::Escape($OldProfilePath.Replace('\', '\\')), $NewProfilePath.Replace('\', '\\')
        $text = $text -replace [regex]::Escape($OldProfilePath), $NewProfilePath
        # forma hex(2) (REG_EXPAND_SZ) non viene riscritta: contiene %USERPROFILE% nella maggior parte dei casi.
    }
    $tmp = Join-Path $env:TEMP ('vmig_' + [guid]::NewGuid().ToString('N') + '.reg')
    [System.IO.File]::WriteAllText($tmp, $text, [System.Text.Encoding]::Unicode)
    try {
        $p = Start-Process reg.exe -ArgumentList @('import', "`"$tmp`"") -Wait -PassThru -WindowStyle Hidden
        return ($p.ExitCode -eq 0)
    } finally { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
}

# ------------------------------------------------------------------------------
#  IMPOSTAZIONI DI SISTEMA / UTENTE
# ------------------------------------------------------------------------------
$script:OfflineSwMount = $null
function Mount-MigOfflineSoftwareHive {
    <# Monta <OfflineRoot>\Windows\System32\config\SOFTWARE come HKLM\VMIG_SW e ritorna la radice (es. HKEY_LOCAL_MACHINE\VMIG_SW). #>
    param([Parameter(Mandatory)][string]$OfflineRoot)
    if ($script:OfflineSwMount) { return $script:OfflineSwMount }
    $hive = Join-Path $OfflineRoot 'Windows\System32\config\SOFTWARE'
    if (-not (Test-Path -LiteralPath $hive)) { throw "SOFTWARE hive non trovato: $hive" }
    $p = Start-Process reg.exe -ArgumentList @('load', 'HKLM\VMIG_SW', "`"$hive`"") -Wait -PassThru -WindowStyle Hidden
    if ($p.ExitCode -ne 0) { throw "Impossibile montare l'hive SOFTWARE offline (codice $($p.ExitCode))." }
    $script:OfflineSwMount = 'HKEY_LOCAL_MACHINE\VMIG_SW'
    return $script:OfflineSwMount
}
function Dismount-MigOfflineSoftwareHive {
    if (-not $script:OfflineSwMount) { return }
    [gc]::Collect(); [gc]::WaitForPendingFinalizers()
    for ($i = 1; $i -le 5; $i++) { $p = Start-Process reg.exe -ArgumentList @('unload', 'HKLM\VMIG_SW') -Wait -PassThru -WindowStyle Hidden; if ($p.ExitCode -eq 0) { break }; Start-Sleep -Milliseconds (400 * $i) }
    $script:OfflineSwMount = $null
}

function Get-MigWindowsProductKey {
    param([string]$OfflineRoot)
    $key = $null
    if (-not $OfflineRoot) { try { $key = (Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop).OA3xOriginalProductKey } catch {} }
    else { try { $key = (Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop).OA3xOriginalProductKey; if ($key) { return [pscustomobject]@{ Origine = 'UEFI/OEM (firmware di questa macchina)'; Chiave = $key } } } catch {} }
    if ($key) { return [pscustomobject]@{ Origine = 'UEFI/OEM'; Chiave = $key } }
    try {
        $cvKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
        if ($OfflineRoot) { $cvKey = 'Registry::' + (Mount-MigOfflineSoftwareHive -OfflineRoot $OfflineRoot) + '\Microsoft\Windows NT\CurrentVersion' }
        $dpid = (Get-ItemProperty -LiteralPath $cvKey -Name DigitalProductId -ErrorAction Stop).DigitalProductId
        $map = 'BCDFGHJKMPQRTVWXY2346789'; $id = $dpid[52..66]; $isN = ([math]::Truncate($id[14] / 6)) -band 1
        $id[14] = ($id[14] -band 0xF7) -bor (($isN -band 2) * 4)
        $out = ''
        for ($i = 24; $i -ge 0; $i--) { $cur = 0; for ($j = 14; $j -ge 0; $j--) { $cur = $cur * 256 -bxor $id[$j]; $id[$j] = [math]::Truncate($cur / 24); $cur = $cur % 24 }; $out = $map[$cur] + $out }
        if ($isN) { $out = $out.Substring(1).Insert($cur, 'N') }
        $out = ($out -replace '(.{5})(?=.)', '$1-')
        return [pscustomobject]@{ Origine = 'Registro (potrebbe essere chiave generica se licenza digitale)'; Chiave = $out }
    } catch { return [pscustomobject]@{ Origine = 'n/d'; Chiave = 'Licenza digitale: nessuna chiave leggibile' } }
}

# ------------------------------------------------------------------------------
#  SOFTWARE: INVENTARIO, CONFRONTO VERSIONI, CONTROLLO IN IMPORTAZIONE
# ------------------------------------------------------------------------------
function Export-MigSoftwareInventory {
    <# Livello Gratis: esporta l'inventario software di questo PC (software.json
       versionato + apps.csv) senza trasferire dati utente. Serve per il controllo
       versioni sul PC di destinazione prima dell'acquisto. #>
    param([Parameter(Mandatory)][string]$OutFolder, [string]$OfflineRoot, [string]$UserHiveRoot, [string[]]$SoftwareSelection)
    if (-not (Test-Path -LiteralPath $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder -Force | Out-Null }
    $apps = @(Get-MigInstalledApps -OfflineRoot $OfflineRoot -UserHiveRoot $UserHiveRoot)
    if (-not $OfflineRoot -and (Get-Command winget.exe -ErrorAction SilentlyContinue)) {
        $wgPath = Join-Path $OutFolder 'winget.json'
        $null = & winget.exe export -o $wgPath --accept-source-agreements 2>&1
        if (Test-Path -LiteralPath $wgPath) { $apps = @(Set-MigWingetIds -Apps $apps -WingetIds (Get-MigWingetIdsFromExport -Path $wgPath)) }
    }
    if ($SoftwareSelection) { foreach ($a in $apps) { $a.Selezionato = ($SoftwareSelection -contains $a.Chiave) -or ($SoftwareSelection -contains $a.Nome) } }
    $software = [ordered]@{
        VersioneFormato = 1; Generato = (Get-Date).ToString('o'); Motore = $script:MigVersion
        Computer = $(if ($OfflineRoot) { "(offline: $OfflineRoot)" } else { $env:COMPUTERNAME })
        Applicazioni = $apps
    }
    $swPath = Join-Path $OutFolder 'software.json'
    $software | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $swPath -Encoding UTF8
    $apps | Export-Csv -LiteralPath (Join-Path $OutFolder 'apps.csv') -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    Write-MigLog -Level OK -Message "Inventario software: $($apps.Count) programmi, $(@($apps | Where-Object Selezionato).Count) selezionati per il trasferimento."
    return [pscustomobject]@{ SoftwareJson = $swPath; Applicazioni = $apps }
}

function New-MigMigrationReport {
    <# Livello Gratis: rapporto di migrazione (cosa si trasferirebbe, quanto spazio,
       e - se indicato un inventario/pacchetto sorgente - il controllo versioni sul
       PC di destinazione). Non trasferisce nulla. Scrive HTML + JSON. #>
    param(
        [Parameter(Mandatory)][string]$ProfilePath,
        [string[]]$DataSetIds,
        [string]$PackagePath,
        [string]$SourceSoftwarePath,
        [Parameter(Mandatory)][string]$OutFolder,
        $DestApps
    )
    if (-not (Test-Path -LiteralPath $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder -Force | Out-Null }
    $est = Get-MigExportEstimate -ProfilePath $ProfilePath -DataSetIds $DataSetIds
    $rows = @()
    if ($PackagePath -or $SourceSoftwarePath) {
        $rows = @(Invoke-MigSoftwareCheck -PackagePath $PackagePath -SourceSoftwarePath $SourceSoftwarePath -DestApps $DestApps -WriteReports $false)
    }
    $counts = @{}; foreach ($r in $rows) { $counts[$r.Esito] = 1 + [int]$counts[$r.Esito] }
    $report = [ordered]@{
        Generato = (Get-Date).ToString('o'); Motore = $script:MigVersion; Tipo = 'Rapporto di migrazione (simulazione, nessun trasferimento)'
        Profilo = $ProfilePath; ByteTotali = $est.Bytes; FileTotali = $est.Files
        Dettaglio = @($est.Dettaglio | Where-Object Bytes -gt 0)
        Software = [ordered]@{ Riepilogo = $counts; Programmi = $rows }
        Note = @(
            'Questo rapporto e'' una simulazione gratuita: nessun file e'' stato copiato.',
            'Per eseguire la migrazione completa servono una licenza Casa (39,90 euro, 1 migrazione con re-import sullo stesso PC per 30 giorni) o Tecnico (99 euro/anno, migrazioni illimitate).',
            'Alcuni programmi possono richiedere la riattivazione del produttore sul nuovo PC (licenze legate alla macchina).'
        )
    }
    $jsonPath = Join-Path $OutFolder 'rapporto-migrazione.json'
    $htmlPath = Join-Path $OutFolder 'rapporto-migrazione.html'
    $report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $jsonPath -Encoding UTF8
    $esc = { param($t) [System.Net.WebUtility]::HtmlEncode([string]$t) }
    $detRows = foreach ($d in $report.Dettaglio) { '<tr><td>{0}</td><td>{1}</td><td>{2}</td></tr>' -f (& $esc $d.Nome), (& $esc (Format-MigBytes $d.Bytes)), (& $esc $d.Files) }
    $swRows = foreach ($r in $rows) { '<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}</td></tr>' -f (& $esc $r.Nome), (& $esc $r.VersioneSorgente), (& $esc $r.VersioneDestinazione), (& $esc $r.Stato), (& $esc $r.Esito) }
    $html = @"
<!DOCTYPE html>
<html lang="it"><head><meta charset="utf-8"><title>Rapporto di migrazione - VM Migration Suite</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#12233f}table{border-collapse:collapse;width:100%;margin-bottom:20px}th,td{border:1px solid #c9d6ea;padding:6px 8px;text-align:left;font-size:14px}th{background:#0f1d38;color:#e6f1ff}tr:nth-child(even){background:#f2f6fc}</style></head>
<body><h1>Rapporto di migrazione (simulazione)</h1>
<p>Generato il $(Get-Date -Format 'dd/MM/yyyy HH:mm') da VM Migration Suite v$script:MigVersion. Nessun file e' stato copiato: per la migrazione completa servono Casa (39,90 euro) o Tecnico (99 euro/anno).</p>
<h2>Dati che verrebbero trasferiti</h2><p>Totale: $(Format-MigBytes $est.Bytes) in $($est.Files) file.</p>
<table><tr><th>Gruppo</th><th>Dimensione</th><th>File</th></tr>
$($detRows -join "`n")
</table>
<h2>Controllo software sul PC di destinazione</h2>
<table><tr><th>Programma</th><th>Versione sorgente</th><th>Versione destinazione</th><th>Stato</th><th>Esito previsto</th></tr>
$($swRows -join "`n")
</table>
<p>Alcuni programmi possono richiedere la riattivazione del produttore sul nuovo PC.</p>
</body></html>
"@
    [System.IO.File]::WriteAllText($htmlPath, $html, (New-Object System.Text.UTF8Encoding($true)))
    Write-MigLog -Level OK -Message "Rapporto di migrazione scritto: $htmlPath"
    return [pscustomobject]@{ Html = $htmlPath; Json = $jsonPath; Stima = $est; Software = $rows }
}

function Get-MigAppClassification {
    <# Decide se un programma va proposto per il trasferimento: runtime, driver e
       componenti di sistema vengono esclusi (si reinstallano con Windows o con le app). #>
    param([Parameter(Mandatory)][string]$Nome, [string]$Produttore)
    $n = $Nome
    $rules = @(
        @{ P = 'Microsoft Visual C\+\+.*(Redistributable|Runtime)'; C = 'Runtime'; M = 'Runtime di sistema: viene reinstallato dalle applicazioni che lo richiedono.' },
        @{ P = '^(Microsoft )?\.NET (Runtime|Desktop Runtime|Core|Framework)|^Microsoft \.NET$'; C = 'Runtime'; M = 'Runtime .NET di sistema.' },
        @{ P = 'WebView2 Runtime'; C = 'Runtime'; M = 'Runtime WebView2 di sistema.' },
        @{ P = 'DirectX.*(Runtime|End-User)|^Microsoft DirectX'; C = 'Runtime'; M = 'Runtime DirectX di sistema.' },
        @{ P = 'Visual Studio Tools for Office|VSTO.*Runtime'; C = 'Runtime'; M = 'Runtime VSTO di sistema.' },
        @{ P = '^Java \d+ Update|Java Runtime Environment|^JRE\b'; C = 'Runtime'; M = 'Runtime Java: reinstallare la versione richiesta dalle applicazioni.' },
        @{ P = '^Microsoft Edge$|^Microsoft Edge Update'; C = 'Sistema'; M = 'Browser di sistema, gia'' presente in Windows.' },
        @{ P = '(Graphics|Display|Audio|Network|Chipset|MEI|Management Engine).*Driver|Driver Package'; C = 'Driver'; M = 'Driver hardware: installare i driver del nuovo PC.' }
    )
    foreach ($r in $rules) { if ($n -match $r.P) { return [pscustomobject]@{ Trasferibile = $false; Categoria = $r.C; MotivoEsclusione = $r.M } } }
    if ($n -match '\bDriver\b' -and $Produttore -match '^(Microsoft|Intel|NVIDIA|AMD|Realtek|HP|Dell|Lenovo|Canon|Epson|Brother|ASUS|MSI)') {
        return [pscustomobject]@{ Trasferibile = $false; Categoria = 'Driver'; MotivoEsclusione = 'Driver hardware: installare i driver del nuovo PC.' }
    }
    return [pscustomobject]@{ Trasferibile = $true; Categoria = 'Applicazione'; MotivoEsclusione = '' }
}

function Get-MigAppNameKey {
    <# Chiave di confronto per i nomi: minuscolo, senza punteggiatura ne' suffissi di architettura. #>
    param([Parameter(Mandatory)][string]$Nome)
    $k = $Nome.ToLowerInvariant()
    $k = $k -replace '\((x64|x86|64-bit|32-bit|64 bit|32 bit|amd64)\)', ''
    $k = $k -replace '\s+(x64|x86|64-bit|32-bit)\s*$', ''
    $k = $k -replace '[^a-z0-9]+', ' '
    return ($k -replace '\s+', ' ').Trim()
}

function ConvertFrom-MigUninstallEntries {
    <# Normalizza le voci Uninstall del registro (oggetti con DisplayName, DisplayVersion,
       Publisher, InstallDate, UninstallString, SystemComponent, ParentKeyName, ReleaseType,
       Chiave, Ambito, Architettura) nell'inventario software. Funzione pura: testabile
       con fixture simulate, senza leggere il registro vero. #>
    param([Parameter(Mandatory)][AllowEmptyCollection()]$Entries)
    $apps = @()
    foreach ($e in @($Entries)) {
        if (-not $e.DisplayName) { continue }
        if ($e.SystemComponent) { continue }
        if ($e.ParentKeyName) { continue }
        if ($e.ReleaseType -in 'Update', 'Hotfix') { continue }
        $nome = ([string]$e.DisplayName).Trim()
        if ($nome -match '^KB\d{5,}') { continue }
        $data = [string]$e.InstallDate
        if ($data -match '^\d{8}$') { try { $data = [datetime]::ParseExact($data, 'yyyyMMdd', $null).ToString('yyyy-MM-dd') } catch {} }
        $cls = Get-MigAppClassification -Nome $nome -Produttore ([string]$e.Publisher)
        $apps += [pscustomobject]@{
            Chiave = [string]$e.Chiave; Nome = $nome; Versione = ([string]$e.DisplayVersion).Trim()
            Produttore = ([string]$e.Publisher).Trim(); Data = $data; Ambito = [string]$e.Ambito
            Architettura = [string]$e.Architettura; Disinstalla = [string]$e.UninstallString
            Categoria = $cls.Categoria; Trasferibile = $cls.Trasferibile; MotivoEsclusione = $cls.MotivoEsclusione
            WingetId = ''; Selezionato = [bool]$cls.Trasferibile
        }
    }
    # Deduplica per nome normalizzato + versione (stesso programma in piu' chiavi).
    $seen = @{}; $out = @()
    foreach ($a in ($apps | Sort-Object @{ Expression = { if ($_.Ambito -eq 'HKLM') { 0 } else { 1 } } }, Nome)) {
        $key = (Get-MigAppNameKey $a.Nome) + '|' + $a.Versione.ToLowerInvariant()
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true; $out += $a
    }
    return @($out | Sort-Object Nome)
}

function Get-MigInstalledApps {
    <# Inventario dei programmi installati da registro Uninstall: HKLM 64/32-bit e
       HKCU dell'utente indicato (-UserHiveRoot per l'hive montato del profilo sorgente
       o di destinazione; senza, l'utente corrente). Offline: solo HKLM del disco. #>
    param([string]$OfflineRoot, [string]$UserHiveRoot)
    $entries = @()
    $hklm = 'HKLM:\SOFTWARE'
    if ($OfflineRoot) { $hklm = 'Registry::' + (Mount-MigOfflineSoftwareHive -OfflineRoot $OfflineRoot) }
    $sources = @(
        @{ Path = "$hklm\Microsoft\Windows\CurrentVersion\Uninstall\*"; Ambito = 'HKLM'; Arch = '64' },
        @{ Path = "$hklm\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"; Ambito = 'HKLM'; Arch = '32' }
    )
    if (-not $OfflineRoot) {
        $hkcu = if ($UserHiveRoot) { "Registry::$UserHiveRoot\Software" } else { 'HKCU:\Software' }
        $sources += @{ Path = "$hkcu\Microsoft\Windows\CurrentVersion\Uninstall\*"; Ambito = 'HKCU'; Arch = '64' }
    }
    foreach ($src in $sources) {
        foreach ($item in @(Get-ItemProperty -Path $src.Path -ErrorAction SilentlyContinue)) {
            $entries += [pscustomobject]@{
                DisplayName = $item.DisplayName; DisplayVersion = $item.DisplayVersion; Publisher = $item.Publisher
                InstallDate = $item.InstallDate; UninstallString = $item.UninstallString
                SystemComponent = $item.SystemComponent; ParentKeyName = $item.ParentKeyName; ReleaseType = $item.ReleaseType
                Chiave = $item.PSChildName; Ambito = $src.Ambito; Architettura = $src.Arch
            }
        }
    }
    return @(ConvertFrom-MigUninstallEntries -Entries $entries)
}

function Resolve-MigWingetId {
    <# Abbina un programma a un id winget (best-effort): confronto compatto senza
       separatori, poi contenimento. Restituisce '' se nessun abbinamento affidabile. #>
    param([Parameter(Mandatory)][string]$Nome, [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$WingetIds)
    $appCompact = ($Nome.ToLowerInvariant() -replace '[^a-z0-9]', '')
    if (-not $appCompact) { return '' }
    $best = ''; $bestScore = 0
    foreach ($id in @($WingetIds)) {
        if (-not $id) { continue }
        $idCompact = ($id.ToLowerInvariant() -replace '[^a-z0-9]', '')
        if ($idCompact.Length -lt 3) { continue }
        $score = 0
        if ($appCompact -eq $idCompact) { $score = 1000 + $idCompact.Length }
        elseif ($appCompact.Contains($idCompact)) { $score = 500 + $idCompact.Length }
        elseif ($idCompact.Contains($appCompact) -and $appCompact.Length -ge 4) { $score = 400 + $appCompact.Length }
        else {
            $parts = @($id -split '\.' | Where-Object { $_.Length -ge 2 })
            if ($parts.Count -gt 0 -and @($parts | Where-Object { -not $appCompact.Contains(($_.ToLowerInvariant() -replace '[^a-z0-9]', '')) }).Count -eq 0) { $score = 300 + $idCompact.Length }
            else {
                # Ultimo segmento dell'id (nome prodotto) presente come parola nel nome,
                # es. VideoLAN.VLC per "VLC media player".
                $last = ($id -split '\.')[-1].ToLowerInvariant() -replace '[^a-z0-9]', ''
                $tokens = @($Nome.ToLowerInvariant() -split '[^a-z0-9]+' | Where-Object { $_ })
                if ($last.Length -ge 3 -and $tokens -contains $last) { $score = 200 + $last.Length }
            }
        }
        if ($score -gt $bestScore) { $bestScore = $score; $best = $id }
    }
    return $best
}

function Set-MigWingetIds {
    param([Parameter(Mandatory)][AllowEmptyCollection()]$Apps, [AllowEmptyCollection()][string[]]$WingetIds)
    foreach ($a in @($Apps)) { if (-not $a.WingetId) { $a.WingetId = Resolve-MigWingetId -Nome $a.Nome -WingetIds $WingetIds } }
    return $Apps
}

function Get-MigWingetIdsFromExport {
    param([Parameter(Mandatory)][string]$Path)
    try {
        $j = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
        $ids = @()
        foreach ($s in @($j.Sources)) { foreach ($p in @($s.Packages)) { if ($p.PackageIdentifier) { $ids += [string]$p.PackageIdentifier } } }
        return $ids
    } catch { return @() }
}

function ConvertTo-MigVersionParts {
    <# Scompone una versione in segmenti numerici + prerelease. $null se non confrontabile. #>
    param([string]$Versione)
    if (-not $Versione) { return $null }
    $v = $Versione.Trim()
    $v = $v -replace '^[vV](?=\d)', ''
    $v = $v -replace ',', '.'
    if ($v -notmatch '^\d') {
        $m = [regex]::Match($v, '\d+(?:\.\d+)*')
        if (-not $m.Success) { return $null }
        $v = $m.Value
    }
    $v = ($v -split '\+')[0]
    $core = $v; $pre = ''
    if ($v -match '^([^-]+)-(.+)$') { $core = $Matches[1]; $pre = $Matches[2] }
    $segs = @()
    foreach ($seg in ($core -split '\.')) {
        if ($seg -match '^(\d+)') { $segs += [pscustomobject]@{ N = [long]$Matches[1]; Sporco = ($seg -ne $Matches[1]) } }
        elseif ($seg -eq '') { $segs += [pscustomobject]@{ N = 0L; Sporco = $false } }
        else { $segs += [pscustomobject]@{ N = $null; Sporco = $true } }
    }
    if (@($segs | Where-Object { $null -ne $_.N }).Count -eq 0) { return $null }
    return [pscustomobject]@{ Segmenti = $segs; Prerelease = $pre }
}

function Compare-MigVersion {
    <# Confronto versioni: -1 se A < B, 0 se uguali, 1 se A > B, $null se non confrontabili.
       Segmenti numerici confrontati per numero (segmenti mancanti = 0); la prerelease
       (-beta ecc.) vale meno della release; segmenti non numerici rendono il confronto
       impossibile solo se i segmenti precedenti sono pari. #>
    param([string]$VersioneA, [string]$VersioneB)
    $a = ConvertTo-MigVersionParts $VersioneA; $b = ConvertTo-MigVersionParts $VersioneB
    if (-not $a -or -not $b) { return $null }
    $len = [math]::Max($a.Segmenti.Count, $b.Segmenti.Count)
    for ($i = 0; $i -lt $len; $i++) {
        $sa = if ($i -lt $a.Segmenti.Count) { $a.Segmenti[$i] } else { [pscustomobject]@{ N = 0L; Sporco = $false } }
        $sb = if ($i -lt $b.Segmenti.Count) { $b.Segmenti[$i] } else { [pscustomobject]@{ N = 0L; Sporco = $false } }
        if ($null -eq $sa.N -or $null -eq $sb.N) { return $null }
        if ($sa.N -lt $sb.N) { return -1 }
        if ($sa.N -gt $sb.N) { return 1 }
    }
    if ($a.Prerelease -eq $b.Prerelease) { return 0 }
    if (-not $a.Prerelease) { return 1 }
    if (-not $b.Prerelease) { return -1 }
    $pa = $a.Prerelease -split '\.'; $pb = $b.Prerelease -split '\.'
    $pl = [math]::Max($pa.Count, $pb.Count)
    for ($i = 0; $i -lt $pl; $i++) {
        if ($i -ge $pa.Count) { return -1 }
        if ($i -ge $pb.Count) { return 1 }
        $na = $pa[$i] -match '^\d+$'; $nb = $pb[$i] -match '^\d+$'
        if ($na -and $nb) { if ([long]$pa[$i] -lt [long]$pb[$i]) { return -1 }; if ([long]$pa[$i] -gt [long]$pb[$i]) { return 1 } }
        elseif ($na) { return -1 } elseif ($nb) { return 1 }
        else { $c = [string]::Compare($pa[$i], $pb[$i], $true); if ($c -ne 0) { return [math]::Sign($c) } }
    }
    return 0
}

function Get-MigSoftwareCheck {
    <# Confronta l'inventario sorgente (programmi selezionati) con quello di destinazione.
       Abbinamento per WingetId, poi per nome normalizzato. #>
    param([Parameter(Mandatory)][AllowEmptyCollection()]$SourceApps, [Parameter(Mandatory)][AllowEmptyCollection()]$DestApps)
    $byWinget = @{}; $byName = @{}
    foreach ($d in @($DestApps)) {
        if ($d.WingetId -and -not $byWinget.ContainsKey($d.WingetId.ToLowerInvariant())) { $byWinget[$d.WingetId.ToLowerInvariant()] = $d }
        $k = Get-MigAppNameKey $d.Nome
        if (-not $byName.ContainsKey($k)) { $byName[$k] = @() }
        $byName[$k] += $d
    }
    $rows = @()
    foreach ($s in @($SourceApps)) {
        $match = $null
        if ($s.WingetId -and $byWinget.ContainsKey($s.WingetId.ToLowerInvariant())) { $match = $byWinget[$s.WingetId.ToLowerInvariant()] }
        else {
            $k = Get-MigAppNameKey $s.Nome
            if ($byName.ContainsKey($k)) {
                $cands = @($byName[$k])
                $match = $cands[0]
                foreach ($c in $cands) { $cmp = Compare-MigVersion $c.Versione $match.Versione; if ($cmp -eq 1) { $match = $c } }
            }
        }
        $stato = 'Assente'; $rel = ''; $azione = 'Installa'; $vd = ''
        if ($match) {
            $vd = $match.Versione
            $cmp = Compare-MigVersion $match.Versione $s.Versione   # destinazione vs sorgente
            if ($null -eq $cmp) { $stato = 'NonConfrontabile'; $rel = 'NonConfrontabile'; $azione = 'VerificaManuale' }
            elseif ($cmp -eq 0) { $stato = 'StessaVersione'; $rel = 'Uguale'; $azione = 'Nessuna' }
            elseif ($cmp -lt 0) { $stato = 'VersioneDiversa'; $rel = 'DestinazionePiuVecchia'; $azione = 'Aggiorna' }
            else { $stato = 'VersioneDiversa'; $rel = 'DestinazionePiuNuova'; $azione = 'Lascia' }
        }
        $rows += [pscustomobject]@{
            Nome = $s.Nome; Produttore = $s.Produttore; VersioneSorgente = $s.Versione
            VersioneDestinazione = $vd; WingetId = $(if ($s.WingetId) { $s.WingetId } elseif ($match) { $match.WingetId } else { '' })
            Stato = $stato; Relazione = $rel; AzioneConsigliata = $azione
        }
    }
    return $rows
}

function Resolve-MigSoftwarePlan {
    <# Trasforma il controllo in decisioni per programma. Scelte utente (hashtable
       Nome -> Aggiorna|Lascia|Salta) e default per le versioni diverse. Regole fisse:
       mai downgrade automatico; installazioni solo se $InstallConfirmed. #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()]$CheckRows,
        [hashtable]$Choices,
        [ValidateSet('Lascia', 'Aggiorna')][string]$DefaultDifferent = 'Lascia',
        [bool]$InstallConfirmed = $false
    )
    if (-not $Choices) { $Choices = @{} }
    $plan = @()
    foreach ($r in @($CheckRows)) {
        $choice = ''
        if ($Choices.ContainsKey($r.Nome)) { $choice = [string]$Choices[$r.Nome] }
        $esito = ''; $nota = ''
        switch ($r.Stato) {
            'StessaVersione' { $esito = 'GiaPresente'; $nota = 'Stessa versione gia'' presente: nessuna azione.' }
            'Assente' {
                if ($choice -eq 'Salta') { $esito = 'Saltato'; $nota = 'Saltato su scelta dell''utente.' }
                elseif ($r.WingetId -and $InstallConfirmed) { $esito = 'InstallaWinget'; $nota = "Installazione via winget ($($r.WingetId))." }
                elseif ($r.WingetId) { $esito = 'DaInstallareWinget'; $nota = "Installabile via winget ($($r.WingetId)): nessuna installazione senza conferma." }
                else { $esito = 'DaReinstallareManuale'; $nota = 'Nessun pacchetto winget abbinato: reinstallare manualmente.' }
            }
            'VersioneDiversa' {
                if ($r.Relazione -eq 'DestinazionePiuNuova') { $esito = 'VersioneDiversaLasciata'; $nota = 'La destinazione ha una versione piu'' nuova: nessun downgrade automatico.' }
                elseif ($choice -eq 'Salta') { $esito = 'Saltato'; $nota = 'Saltato su scelta dell''utente.' }
                elseif ($choice -eq 'Aggiorna' -or (-not $choice -and $DefaultDifferent -eq 'Aggiorna')) {
                    if ($r.WingetId -and $InstallConfirmed) { $esito = 'AggiornaWinget'; $nota = "Aggiornamento via winget ($($r.WingetId))." }
                    elseif ($r.WingetId) { $esito = 'DaAggiornareWinget'; $nota = "Aggiornabile via winget ($($r.WingetId)): nessun aggiornamento senza conferma." }
                    else { $esito = 'DaAggiornareManuale'; $nota = 'Aggiornamento richiesto ma nessun pacchetto winget: aggiornare manualmente.' }
                }
                else { $esito = 'VersioneDiversaLasciata'; $nota = 'Versione diversa lasciata com''e'' (scelta utente o default).' }
            }
            default {
                if ($choice -eq 'Salta') { $esito = 'Saltato'; $nota = 'Saltato su scelta dell''utente.' }
                else { $esito = 'DaVerificareManuale'; $nota = 'Versioni non confrontabili automaticamente: verificare a mano.' }
            }
        }
        $plan += [pscustomobject]@{
            Nome = $r.Nome; Produttore = $r.Produttore; VersioneSorgente = $r.VersioneSorgente
            VersioneDestinazione = $r.VersioneDestinazione; WingetId = $r.WingetId
            Stato = $r.Stato; Relazione = $r.Relazione; Esito = $esito; Nota = $nota
        }
    }
    return $plan
}

function Invoke-MigSoftwarePlan {
    <# Esegue il piano: installa/aggiorna via winget solo le voci pianificate e solo
       con $Execute. Senza esecuzione le voci restano "da installare/aggiornare". #>
    param([Parameter(Mandatory)][AllowEmptyCollection()]$Plan, [bool]$Execute = $false)
    $winget = $null
    if ($Execute) { $winget = Get-Command winget.exe -ErrorAction SilentlyContinue; if (-not $winget) { Write-MigLog -Level WARN -Message 'Software: winget non disponibile su questo PC: nessuna installazione eseguita.' } }
    foreach ($p in @($Plan)) {
        if ($p.Esito -in 'InstallaWinget', 'AggiornaWinget') {
            if (-not $Execute -or -not $winget) {
                $p.Esito = if ($p.Esito -eq 'InstallaWinget') { 'DaInstallareWinget' } else { 'DaAggiornareWinget' }
                continue
            }
            $verb = if ($p.Esito -eq 'InstallaWinget') { 'install' } else { 'upgrade' }
            Write-MigLog -Level STEP -Message "Software: winget $verb $($p.WingetId) ($($p.Nome))..."
            $out = & winget.exe $verb --id $p.WingetId --exact --silent --accept-package-agreements --accept-source-agreements 2>&1
            if ($LASTEXITCODE -eq 0) {
                $p.Esito = if ($verb -eq 'install') { 'Installato' } else { 'Aggiornato' }
                Write-MigLog -Level OK -Message "Software: $($p.Nome) -> $($p.Esito.ToLower())."
            } else {
                $p.Esito = if ($verb -eq 'install') { 'InstallazioneFallita' } else { 'AggiornamentoFallito' }
                $p.Nota = "winget ha restituito codice $LASTEXITCODE. " + (($out | Select-Object -Last 3) -join ' ')
                Write-MigLog -Level WARN -Message "Software: $($p.Nome) fallito (codice $LASTEXITCODE)."
            }
        }
    }
    return $Plan
}

function Get-MigPackageSoftware {
    <# Legge l'inventario software dal pacchetto: Settings\software.json (formato
       versionato); per i pacchetti vecchi ricade su Settings\apps.json. #>
    param([Parameter(Mandatory)][string]$PackagePath)
    $set = Join-Path $PackagePath 'Settings'
    $swFile = Join-Path $set 'software.json'
    if (Test-Path -LiteralPath $swFile) {
        $j = Get-Content -LiteralPath $swFile -Raw -Encoding UTF8 | ConvertFrom-Json
        return @($j.Applicazioni)
    }
    $appsFile = Join-Path $set 'apps.json'
    if (Test-Path -LiteralPath $appsFile) {
        $old = @(Get-Content -LiteralPath $appsFile -Raw -Encoding UTF8 | ConvertFrom-Json)
        $apps = @()
        foreach ($o in $old) {
            $cls = Get-MigAppClassification -Nome ([string]$o.Nome) -Produttore ([string]$o.Produttore)
            $apps += [pscustomobject]@{
                Chiave = ''; Nome = [string]$o.Nome; Versione = [string]$o.Versione; Produttore = [string]$o.Produttore
                Data = [string]$o.Data; Ambito = ''; Architettura = ''; Disinstalla = [string]$o.Disinstalla
                Categoria = $cls.Categoria; Trasferibile = $cls.Trasferibile; MotivoEsclusione = $cls.MotivoEsclusione
                WingetId = ''; Selezionato = [bool]$cls.Trasferibile
            }
        }
        $wg = Join-Path $set 'winget.json'
        if (Test-Path -LiteralPath $wg) { $apps = @(Set-MigWingetIds -Apps $apps -WingetIds (Get-MigWingetIdsFromExport -Path $wg)) }
        return $apps
    }
    return $null
}

function Write-MigSoftwareReport {
    param([Parameter(Mandatory)][AllowEmptyCollection()]$Rows, [Parameter(Mandatory)][string]$JsonPath, [string]$HtmlPath)
    $counts = @{}
    foreach ($r in @($Rows)) { $counts[$r.Esito] = 1 + [int]$counts[$r.Esito] }
    $report = [ordered]@{ Generato = (Get-Date).ToString('o'); Motore = $script:MigVersion; Riepilogo = $counts; Programmi = @($Rows) }
    $report | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $JsonPath -Encoding UTF8
    if ($HtmlPath) {
        $esc = { param($t) [System.Net.WebUtility]::HtmlEncode([string]$t) }
        $trs = foreach ($r in @($Rows)) {
            '<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td></tr>' -f (& $esc $r.Nome), (& $esc $r.VersioneSorgente), (& $esc $r.VersioneDestinazione), (& $esc $r.Stato), (& $esc $r.Esito), (& $esc $r.Nota)
        }
        $html = @"
<!DOCTYPE html>
<html lang="it"><head><meta charset="utf-8"><title>Controllo software - VM Migration Suite</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#12233f}table{border-collapse:collapse;width:100%}th,td{border:1px solid #c9d6ea;padding:6px 8px;text-align:left;font-size:14px}th{background:#0f1d38;color:#e6f1ff}tr:nth-child(even){background:#f2f6fc}</style></head>
<body><h1>Controllo software</h1><p>Generato il $(Get-Date -Format 'dd/MM/yyyy HH:mm') da VM Migration Suite v$script:MigVersion. Programmi controllati: $(@($Rows).Count).</p>
<table><tr><th>Programma</th><th>Versione sorgente</th><th>Versione destinazione</th><th>Stato</th><th>Esito</th><th>Nota</th></tr>
$($trs -join "`n")
</table></body></html>
"@
        [System.IO.File]::WriteAllText($HtmlPath, $html, (New-Object System.Text.UTF8Encoding($true)))
    }
    return $counts
}

function Invoke-MigSoftwareCheck {
    <# Controllo software completo (usabile anche senza importazione): confronta i
       programmi selezionati nel pacchetto con questo PC, applica scelte e default,
       installa via winget solo se richiesto, scrive i rapporti in Logs del pacchetto. #>
    param(
        [string]$PackagePath,
        [string]$SourceSoftwarePath,   # software.json standalone (flusso Gratis senza pacchetto)
        $DestApps,
        [hashtable]$Choices,
        [ValidateSet('Lascia', 'Aggiorna')][string]$DefaultDifferent = 'Lascia',
        [bool]$InstallSoftware = $false,
        [bool]$WriteReports = $true
    )
    $source = $null
    if ($SourceSoftwarePath) {
        if (-not (Test-Path -LiteralPath $SourceSoftwarePath)) { throw "Inventario software non trovato: $SourceSoftwarePath" }
        $j = Get-Content -LiteralPath $SourceSoftwarePath -Raw -Encoding UTF8 | ConvertFrom-Json
        $source = @($j.Applicazioni)
    } elseif ($PackagePath) { $source = Get-MigPackageSoftware -PackagePath $PackagePath }
    else { throw 'Serve -PackagePath oppure -SourceSoftwarePath.' }
    if ($null -eq $source) { Write-MigLog -Level WARN -Message 'Software: il pacchetto non contiene un inventario software (pacchetto creato con una versione precedente senza apps).'; return @() }
    $selected = @($source | Where-Object { $_.Selezionato })
    if (-not $DestApps) { $DestApps = @(Get-MigInstalledApps) }
    Write-MigLog -Level STEP -Message "Controllo software: $($selected.Count) programmi selezionati da confrontare con questo PC..."
    $check = @(Get-MigSoftwareCheck -SourceApps $selected -DestApps $DestApps)
    $plan = @(Resolve-MigSoftwarePlan -CheckRows $check -Choices $Choices -DefaultDifferent $DefaultDifferent -InstallConfirmed $InstallSoftware)
    $plan = @(Invoke-MigSoftwarePlan -Plan $plan -Execute $InstallSoftware)
    foreach ($p in $plan) { Write-MigLog ("Software: {0} (sorgente {1}, destinazione {2}) -> {3}" -f $p.Nome, $p.VersioneSorgente, $(if ($p.VersioneDestinazione) { $p.VersioneDestinazione } else { 'assente' }), $p.Esito) }
    if ($WriteReports -and $PackagePath) {
        $logs = Join-Path $PackagePath 'Logs'; if (-not (Test-Path -LiteralPath $logs)) { New-Item -ItemType Directory -Path $logs -Force | Out-Null }
        $null = Write-MigSoftwareReport -Rows $plan -JsonPath (Join-Path $logs 'software-report.json') -HtmlPath (Join-Path $logs 'software-report.html')
        Write-MigLog -Level OK -Message 'Software: rapporto scritto in Logs\software-report.html (e .json).'
    }
    return $plan
}

function Export-MigSettings {
    <# Esporta Wi-Fi, stampanti, unita' mappate, app installate, product key, info sistema nella cartella Settings. #>
    param([Parameter(Mandatory)][string]$OutFolder, [Parameter(Mandatory)]$Hive, [Parameter(Mandatory)][string]$ProfilePath, [string]$OfflineRoot, [string[]]$SoftwareSelection, [bool]$IncludeProductKey = $false)
    if (-not (Test-Path -LiteralPath $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder -Force | Out-Null }
    $summary = @{}
    $offline = [bool]$OfflineRoot

    # Wi-Fi (chiavi in chiaro: il pacchetto va trattato come riservato) - solo sistema avviato
    if ($offline) { Write-MigLog -Level INFO -Message 'Modalita'' offline (WinPE): Wi-Fi, stampanti locali e winget non disponibili; leggo quanto possibile dagli hive del disco.' }
    if (-not $offline) { try {
        $wifi = Join-Path $OutFolder 'WiFi'; New-Item -ItemType Directory -Path $wifi -Force | Out-Null
        $null = & netsh.exe wlan export profile key=clear folder="$wifi" 2>&1
        $summary.WiFi = @(Get-ChildItem -LiteralPath $wifi -Filter *.xml -ErrorAction SilentlyContinue).Count
        Write-MigLog -Level OK -Message "Wi-Fi: esportati $($summary.WiFi) profili."
    } catch { Write-MigLog -Level WARN -Message "Wi-Fi: $($_.Exception.Message)" } }

    # Stampanti (locali/IP e connessioni di rete dell'utente)
    try {
        $printers = @()
        $virtualPorts = '^(PORTPROMPT:|nul:|SHRFAX:|XPSPort:|FILE:|Microsoft\.Office\.OneNote|LPT\d|COM\d)'
        $drvFolder = Join-Path $OutFolder 'PrinterDrivers'
        $winDrivers = $null
        foreach ($pr in @($(if ($offline) { @() } else { Get-Printer -ErrorAction SilentlyContinue }))) {
            if ($pr.PortName -match $virtualPorts -or $pr.Name -match '^(Microsoft Print to PDF|Microsoft XPS Document Writer|Fax|OneNote|Send To OneNote|Adobe PDF|Foxit)') { continue }
            if ($pr.Type -eq 'Connection') { continue }   # le connessioni di rete sono gestite dall'hive utente
            $port = $null; try { $port = Get-PrinterPort -Name $pr.PortName -ErrorAction SilentlyContinue } catch {}
            $ip = $null; if ($port -and $port.PSObject.Properties['PrinterHostAddress']) { $ip = $port.PrinterHostAddress }
            $tipoPorta = if ($ip) { 'IP' } elseif ($pr.PortName -like 'WSD-*') { 'WSD' } elseif ($pr.PortName -like 'USB*') { 'USB' } else { 'Altro' }
            # Esporto il pacchetto driver (INF + file) con pnputil per reinstallarlo sul PC di destinazione
            $drvExport = $null
            try {
                $drv = Get-PrinterDriver -Name $pr.DriverName -ErrorAction Stop | Select-Object -First 1
                if ($drv.InfPath -and $drv.InfPath -notlike '*\System32\*ntprint.inf*' -and $drv.InfPath -notlike '*\prnms*.inf*') {
                    if ($null -eq $winDrivers) { $winDrivers = @(Get-WindowsDriver -Online -ErrorAction SilentlyContinue) }
                    $pub = $winDrivers | Where-Object { $_.OriginalFileName -eq $drv.InfPath } | Select-Object -First 1
                    if ($pub) {
                        $dest = Join-Path $drvFolder ($pub.Driver -replace '\.inf$', '')
                        if (-not (Test-Path -LiteralPath $dest)) { New-Item -ItemType Directory -Path $dest -Force | Out-Null; $null = & pnputil.exe /export-driver $pub.Driver "$dest" 2>&1 }
                        if (Get-ChildItem -LiteralPath $dest -Filter *.inf -ErrorAction SilentlyContinue) { $drvExport = (Split-Path -Leaf $dest) }
                    }
                }
            } catch {}
            $printers += [pscustomobject]@{ Nome = $pr.Name; Driver = $pr.DriverName; Porta = $pr.PortName; TipoPorta = $tipoPorta; Tipo = [string]$pr.Type; Condivisa = $pr.Shared; IndirizzoIP = $ip; PacchettoDriver = $drvExport; Posizione = $pr.Location; Commento = $pr.Comment }
            Write-MigLog ("Stampante '{0}': porta {1} ({2}), driver '{3}'{4}" -f $pr.Name, $pr.PortName, $tipoPorta, $pr.DriverName, $(if ($drvExport) { ", pacchetto driver esportato" } elseif ($tipoPorta -eq 'USB') { " - USB: andra' ricollegata (driver esportato se possibile)" } else { " - driver di sistema" }))
        }
        $connKey = "Registry::$($Hive.Root)\Printers\Connections"
        $netPrinters = @()
        if (Test-Path -LiteralPath $connKey) { $netPrinters = @(Get-ChildItem -LiteralPath $connKey | ForEach-Object { ($_.PSChildName -replace ',', '\') }) }
        $defPrinter = $null
        try { $dev = (Get-ItemProperty -LiteralPath "Registry::$($Hive.Root)\Software\Microsoft\Windows NT\CurrentVersion\Windows" -Name Device -ErrorAction Stop).Device; $defPrinter = ($dev -split ',')[0] } catch {}
        $obj = [pscustomobject]@{ Locali = $printers; DiRete = $netPrinters; Predefinita = $defPrinter }
        $obj | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $OutFolder 'printers.json') -Encoding UTF8
        $summary.Stampanti = $printers.Count + $netPrinters.Count
        Write-MigLog -Level OK -Message "Stampanti: $($printers.Count) locali/IP, $($netPrinters.Count) di rete. Predefinita: $defPrinter"
    } catch { Write-MigLog -Level WARN -Message "Stampanti: $($_.Exception.Message)" }

    # Unita' di rete mappate (dalla chiave Network dell'hive)
    try {
        $drives = @()
        $nk = "Registry::$($Hive.Root)\Network"
        if (Test-Path -LiteralPath $nk) {
            foreach ($d in Get-ChildItem -LiteralPath $nk) {
                $p = Get-ItemProperty -LiteralPath $d.PSPath
                $drives += [pscustomobject]@{ Lettera = $d.PSChildName.ToUpper(); Percorso = $p.RemotePath; Utente = $p.UserName; Provider = $p.ProviderName }
            }
        }
        $drives | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath (Join-Path $OutFolder 'drives.json') -Encoding UTF8
        $summary.Unita = $drives.Count
        Write-MigLog -Level OK -Message "Unita' di rete: $($drives.Count) mappature."
    } catch { Write-MigLog -Level WARN -Message "Unita' di rete: $($_.Exception.Message)" }

    # Sfondo desktop
    try {
        $wp = (Get-ItemProperty -LiteralPath "Registry::$($Hive.Root)\Control Panel\Desktop" -Name Wallpaper -ErrorAction SilentlyContinue).Wallpaper
        $style = (Get-ItemProperty -LiteralPath "Registry::$($Hive.Root)\Control Panel\Desktop" -Name WallpaperStyle -ErrorAction SilentlyContinue).WallpaperStyle
        $src = $null
        if ($wp) { $src = [Environment]::ExpandEnvironmentVariables($wp) -replace '^%USERPROFILE%', $ProfilePath }
        $trans = Join-Path $ProfilePath 'AppData\Roaming\Microsoft\Windows\Themes\TranscodedWallpaper'
        if ($src -and (Test-Path -LiteralPath $src)) { Copy-Item -LiteralPath $src -Destination (Join-Path $OutFolder ('wallpaper' + [IO.Path]::GetExtension($src))) -Force }
        elseif (Test-Path -LiteralPath $trans) { Copy-Item -LiteralPath $trans -Destination (Join-Path $OutFolder 'wallpaper.jpg') -Force }
        [pscustomobject]@{ Originale = $wp; Stile = $style } | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $OutFolder 'wallpaper.json') -Encoding UTF8
        Write-MigLog -Level OK -Message "Sfondo: $wp"
    } catch { Write-MigLog -Level WARN -Message "Sfondo: $($_.Exception.Message)" }

    # Applicazioni installate: inventario versionato (software.json) con selezione
    # dei programmi da trasferire + apps.json/csv e winget export per compatibilita'.
    try {
        $apps = @(Get-MigInstalledApps -OfflineRoot $OfflineRoot -UserHiveRoot $Hive.Root)
        $wingetIds = @()
        if (-not $offline -and (Get-Command winget.exe -ErrorAction SilentlyContinue)) {
            $null = & winget.exe export -o (Join-Path $OutFolder 'winget.json') --accept-source-agreements 2>&1
            if (Test-Path -LiteralPath (Join-Path $OutFolder 'winget.json')) { $wingetIds = @(Get-MigWingetIdsFromExport -Path (Join-Path $OutFolder 'winget.json')); Write-MigLog -Level OK -Message "winget: elenco pacchetti esportato (reinstallabile con 'winget import')." }
        }
        if ($wingetIds.Count -gt 0) { $apps = @(Set-MigWingetIds -Apps $apps -WingetIds $wingetIds) }
        if ($SoftwareSelection) {
            foreach ($a in $apps) { $a.Selezionato = ($SoftwareSelection -contains $a.Chiave) -or ($SoftwareSelection -contains $a.Nome) }
        }
        $software = [ordered]@{
            VersioneFormato = 1; Generato = (Get-Date).ToString('o'); Motore = $script:MigVersion
            Computer = $(if ($OfflineRoot) { "(offline: $OfflineRoot)" } else { $env:COMPUTERNAME })
            Applicazioni = $apps
        }
        $software | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $OutFolder 'software.json') -Encoding UTF8
        $apps | ConvertTo-Json -Depth 2 | Set-Content -LiteralPath (Join-Path $OutFolder 'apps.json') -Encoding UTF8
        $apps | Export-Csv -LiteralPath (Join-Path $OutFolder 'apps.csv') -NoTypeInformation -Encoding UTF8 -Delimiter ';'
        $summary.Applicazioni = $apps.Count
        $summary.SoftwareSelezionati = @($apps | Where-Object Selezionato).Count
        Write-MigLog -Level OK -Message "Applicazioni: inventario di $($apps.Count) programmi, $($summary.SoftwareSelezionati) selezionati per il trasferimento (runtime/driver esclusi di default)."
    } catch { Write-MigLog -Level WARN -Message "Applicazioni: $($_.Exception.Message)" }

    # Sistema / licenza / fuso / layout
    try {
        $pk = if ($IncludeProductKey) { Get-MigWindowsProductKey -OfflineRoot $OfflineRoot } else { [pscustomobject]@{ Origine = 'Non esportata (impostazione predefinita)'; Chiave = $null } }
        if ($offline) {
            $sw = Mount-MigOfflineSoftwareHive -OfflineRoot $OfflineRoot
            try {
                $cv = Get-ItemProperty -LiteralPath "Registry::$sw\Microsoft\Windows NT\CurrentVersion" -ErrorAction SilentlyContinue
                $sys = [pscustomobject]@{ Computer = '(offline)'; Dominio = $null; Produttore = $null; Modello = $null; SO = $cv.ProductName; Versione = "$($cv.CurrentMajorVersionNumber).$($cv.CurrentMinorVersionNumber)"; Build = $cv.CurrentBuildNumber; Architettura = $null; FusoOrario = $null; ProductKey = $pk.Chiave; OrigineKey = $pk.Origine; Lingua = $null; LayoutTastiera = @(); DiscoOffline = $OfflineRoot }
            } finally { Dismount-MigOfflineSoftwareHive }
        } else {
            $os = Get-CimInstance Win32_OperatingSystem
            $cs = Get-CimInstance Win32_ComputerSystem
            $sys = [pscustomobject]@{
                Computer = $env:COMPUTERNAME; Dominio = $cs.Domain; Produttore = $cs.Manufacturer; Modello = $cs.Model
                SO = $os.Caption; Versione = $os.Version; Build = $os.BuildNumber; Architettura = $os.OSArchitecture
                FusoOrario = (Get-TimeZone).Id; ProductKey = $pk.Chiave; OrigineKey = $pk.Origine
                Lingua = (Get-Culture).Name; LayoutTastiera = @(Get-WinUserLanguageList -ErrorAction SilentlyContinue | ForEach-Object { $_.LanguageTag })
            }
        }
        $sys | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath (Join-Path $OutFolder 'system.json') -Encoding UTF8
        Write-MigLog -Level OK -Message "Sistema: $($sys.SO) build $($sys.Build) - key $($pk.Origine)"
    } catch { Write-MigLog -Level WARN -Message "Sistema: $($_.Exception.Message)" }

    # Account Outlook: inventario profili + indirizzi (le password restano in Credential Manager e NON sono migrabili)
    try {
        $prof = "Registry::$($Hive.Root)\Software\Microsoft\Office\16.0\Outlook\Profiles"
        if (Test-Path -LiteralPath $prof) {
            $inv = @()
            foreach ($pk in Get-ChildItem -LiteralPath $prof) {
                $accounts = @()
                $accKey = Join-Path $pk.PSPath '9375CFF0413111d3B88A00104B2A6676'
                if (Test-Path -LiteralPath $accKey) {
                    foreach ($ak in Get-ChildItem -LiteralPath $accKey) {
                        $v = Get-ItemProperty -LiteralPath $ak.PSPath
                        $get = { param($n) if ($v.PSObject.Properties[$n]) { $b = $v.$n; if ($b -is [byte[]]) { ([System.Text.Encoding]::Unicode.GetString($b)).TrimEnd([char]0) } else { [string]$b } } }
                        $email = & $get 'Email'; $name = & $get 'Account Name'; $svc = & $get 'clsid'
                        if ($email -or ($name -and $name -notmatch '^(Outlook Address Book|Rubrica)')) { $accounts += [pscustomobject]@{ Nome = $name; Email = $email; Tipo = $(if ($v.PSObject.Properties['Exchange Server'] -or $v.PSObject.Properties['001f6602']) { 'Exchange/M365' } elseif ($v.PSObject.Properties['IMAP Server']) { 'IMAP' } elseif ($v.PSObject.Properties['POP3 Server']) { 'POP3' } else { 'n/d' }) } }
                    }
                }
                $inv += [pscustomobject]@{ Profilo = $pk.PSChildName; Account = $accounts }
            }
            $inv | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $OutFolder 'outlook-accounts.json') -Encoding UTF8
            $tot = ($inv | ForEach-Object { @($_.Account).Count } | Measure-Object -Sum).Sum
            Write-MigLog -Level INFO -Message ("Outlook: {0} profili, {1} account ({2}). Password da reinserire al primo avvio." -f $inv.Count, $tot, (($inv | ForEach-Object { $_.Account } | ForEach-Object { $_.Email } | Where-Object { $_ }) -join ', '))
        }
    } catch { Write-MigLog -Level WARN -Message "Outlook inventario: $($_.Exception.Message)" }

    return $summary
}

# ------------------------------------------------------------------------------
#  ESPORTAZIONE
# ------------------------------------------------------------------------------
function Start-MigExport {
    <#
    .SYNOPSIS  Crea un pacchetto di migrazione: <Destination>\VMIG_<utente>_<data>\{manifest.json, Data\, Registry\, Settings\, Logs\}
    .PARAMETER UserProfile      Oggetto da Get-MigUserProfiles.
    .PARAMETER DataSetIds   Id dei dataset da includere (default: quelli con Default=$true).
    .PARAMETER RegistrySetIds  Id dei set di registro (default: tutti).
    .PARAMETER ExtraFolders Cartelle assolute aggiuntive (es. D:\Lavoro) -> finiscono in Data\_Extra\<nome>.
    .PARAMETER IncludeSettings  Esporta Wi-Fi, stampanti, unita', sfondo, app.
    .PARAMETER PackageName  Nome cartella pacchetto (default auto).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$UserProfile,
        [Parameter(Mandatory)][string]$Destination,
        [string[]]$DataSetIds,
        [string[]]$RegistrySetIds,
        [string[]]$ExtraFolders,
        [bool]$IncludeSettings = $true,
        [bool]$IncludeRegistry = $true,
        [string]$PackageName,
        [string[]]$SoftwareSelection,   # Chiavi o nomi dei programmi da trasferire (default: tutti quelli trasferibili)
        [string]$LicenseDataFolder,     # cartella dati licenze (default %ProgramData%\VM Migration Suite)
        [string[]]$LicensePaths,        # percorsi .lic espliciti (test/supporto; default: ricerca standard)
        [byte[]]$LicensePublicKey,      # chiave pubblica alternativa (solo test)
        [bool]$IncludeProductKey = $false,
        [string]$OfflineRoot      # es. 'E:\' quando si esporta da WinPE un disco Windows non avviato
    )
    if (-not (Test-MigAdmin)) { throw 'Sono necessari privilegi di amministratore.' }
    $licState = Assert-MigTransferLicense -Azione 'Esportazione con dati utente' -DataFolder $LicenseDataFolder -LicensePaths $LicensePaths -PublicKey $LicensePublicKey
    Write-MigLog -Level INFO -Message "Licenza: livello $($licState.Livello) ($($licState.Licenza.nome))."
    if (-not $DataSetIds) { $DataSetIds = @($script:DataSets | Where-Object Default | Select-Object -ExpandProperty Id) }
    if (-not $PackageName) { $PackageName = 'VMIG_{0}_{1}' -f ($UserProfile.Nome -replace '[^\w\-]', '_'), (Get-Date -Format 'yyyyMMdd-HHmm') }
    $pkg = Join-Path $Destination $PackageName
    if ($pkg.TrimEnd('\').ToLower().StartsWith($UserProfile.Percorso.TrimEnd('\').ToLower())) { throw "La destinazione non puo' trovarsi dentro il profilo da esportare." }
    foreach ($d in 'Data','Registry','Settings','Logs') { New-Item -ItemType Directory -Path (Join-Path $pkg $d) -Force | Out-Null }
    $script:LogFile = Join-Path $pkg 'Logs\export.log'
    $started = Get-Date
    Write-MigLog -Level STEP -Message "=== ESPORTAZIONE profilo '$($UserProfile.Account)' ($($UserProfile.SID)) -> $pkg ==="
    Write-MigLog "Motore v$script:MigVersion - $env:COMPUTERNAME - connesso: $($UserProfile.Connesso)"
    if ($UserProfile.Connesso -and $UserProfile.SID -eq ([Security.Principal.WindowsIdentity]::GetCurrent().User.Value)) {
        Write-MigLog -Level WARN -Message "Stai esportando l'utente attualmente connesso: chiudi browser/Outlook per evitare file bloccati o incoerenti."
    }

    # 1. Stima + spazio
    Write-MigProgress -Percent 0 -Status 'Analisi dimensioni...'
    $est = Get-MigExportEstimate -ProfilePath $UserProfile.Percorso -DataSetIds $DataSetIds
    $extraBytes = 0L
    foreach ($ef in @($ExtraFolders | Where-Object { $_ })) { $extraBytes += (Get-MigFolderSize -Path $ef).Bytes }
    $grand = $est.Bytes + $extraBytes
    $free = $null; $driveName = 'destinazione'
    try { $drv = (Get-Item -LiteralPath $Destination).PSDrive; if ($drv) { $driveName = $drv.Name + ':'; $free = (Get-PSDrive -Name $drv.Name).Free } } catch {}
    if ($null -eq $free -and $Destination -like '\\*') { try { $d = New-Object System.IO.DriveInfo($Destination); $free = $d.AvailableFreeSpace } catch {} }
    Write-MigLog ("Da copiare: {0} in {1} file. Spazio libero su {2}: {3}" -f (Format-MigBytes $grand), $est.Files, $driveName, $(if ($null -ne $free) { Format-MigBytes $free } else { 'n/d' }))
    if ($null -ne $free -and $free -lt ($grand * 1.05 + 200MB)) { throw ("Spazio insufficiente sulla destinazione: servono almeno {0}, disponibili {1}." -f (Format-MigBytes ($grand * 1.05 + 200MB)), (Format-MigBytes $free)) }
    Test-MigCancelled

    # 2. Dati
    $done = 0L; $results = @()
    foreach ($ds in $script:DataSets) {
        if ($DataSetIds -notcontains $ds.Id) { continue }
        $filtri = $null; if ($ds.PSObject.Properties['Filtri']) { $filtri = $ds.Filtri }
        foreach ($src in (Resolve-MigDataSetPaths -DataSet $ds -ProfilePath $UserProfile.Percorso)) {
            Test-MigCancelled
            $rel = $src.Substring($UserProfile.Percorso.Length).TrimStart('\')
            $dst = Join-Path (Join-Path $pkg 'Data') $rel
            Write-MigLog -Level STEP -Message "Copio $($ds.Nome): $rel"
            $r = Invoke-MigRobocopy -Source $src -Destination $dst -FileFilters $filtri -LogFile (Join-Path $pkg 'Logs\robocopy.log') -BaseBytes $done -GrandTotal $grand -Label $ds.Nome
            $done += $r.BytesCopied
            $results += [pscustomobject]@{ DataSet = $ds.Id; Relativo = $rel; File = $r.FilesCopied; Byte = $r.BytesCopied; Codice = $r.ExitCode; Ok = $r.Success }
        }
    }
    foreach ($ef in @($ExtraFolders | Where-Object { $_ -and (Test-Path -LiteralPath $_) })) {
        Test-MigCancelled
        $leaf = ($ef -replace '[:\\]+', '_').Trim('_')
        $dst = Join-Path $pkg "Data\_Extra\$leaf"
        Write-MigLog -Level STEP -Message "Copio cartella extra: $ef"
        $r = Invoke-MigRobocopy -Source $ef -Destination $dst -LogFile (Join-Path $pkg 'Logs\robocopy.log') -BaseBytes $done -GrandTotal $grand -Label (Split-Path -Leaf $ef)
        $done += $r.BytesCopied
        $results += [pscustomobject]@{ DataSet = '_Extra'; Relativo = "_Extra\$leaf"; Origine = $ef; File = $r.FilesCopied; Byte = $r.BytesCopied; Codice = $r.ExitCode; Ok = $r.Success }
    }

    # 3. Registro + impostazioni
    $hive = $null; $regFiles = @(); $settings = @{}
    try {
        if ($IncludeRegistry -or $IncludeSettings) {
            Write-MigProgress -Percent 96 -Status 'Registro e impostazioni...'
            $hive = Mount-MigUserHive -SID $UserProfile.SID -ProfilePath $UserProfile.Percorso
            if ($IncludeRegistry) { $regFiles = @(Export-MigRegistry -Hive $hive -OutFolder (Join-Path $pkg 'Registry') -SetIds $RegistrySetIds) }
            if ($IncludeSettings) { $settings = Export-MigSettings -OutFolder (Join-Path $pkg 'Settings') -Hive $hive -ProfilePath $UserProfile.Percorso -OfflineRoot $OfflineRoot -SoftwareSelection $SoftwareSelection -IncludeProductKey $IncludeProductKey }
        }
    } catch { Write-MigLog -Level ERROR -Message "Registro/impostazioni: $($_.Exception.Message)" }
    finally { if ($hive) { Dismount-MigUserHive -Hive $hive }; Dismount-MigOfflineSoftwareHive }

    # 4. Manifest
    $hiveRoot = if ($hive) { $hive.Root } else { "HKEY_USERS\$($UserProfile.SID)" }
    $manifest = [ordered]@{
        Magic = $script:PackageMagic; Versione = $script:MigVersion; Creato = $started.ToString('o'); Completato = (Get-Date).ToString('o')
        Sorgente = [ordered]@{ Computer = $(if ($OfflineRoot) { "(offline: $OfflineRoot)" } else { $env:COMPUTERNAME }); Utente = $UserProfile.Nome; Account = $UserProfile.Account; SID = $UserProfile.SID; Percorso = $UserProfile.Percorso; Tipo = $UserProfile.Tipo; HiveRoot = $hiveRoot; Offline = [bool]$OfflineRoot }
        DataSet = $DataSetIds; Copie = $results; ByteTotali = $done; FileTotali = ($results | Measure-Object -Property File -Sum).Sum
        Registro = $regFiles; Impostazioni = $settings
        Errori = @($results | Where-Object { -not $_.Ok } | ForEach-Object { $_.Relativo })
    }
    $manifest | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $pkg $script:ManifestName) -Encoding UTF8
    $errCount = @($manifest.Errori).Count
    Write-MigProgress -Percent 100 -Status 'Esportazione completata'
    Write-MigLog -Level STEP -Message ("=== COMPLETATO in {0:mm\:ss}: {1} in {2} file, {3} errori. Pacchetto: {4} ===" -f ((Get-Date) - $started), (Format-MigBytes $done), $manifest.FileTotali, $errCount, $pkg)
    return [pscustomobject]@{ Pacchetto = $pkg; Manifest = $manifest; Errori = $errCount }
}

# ------------------------------------------------------------------------------
#  UTENTE E PROFILO DI DESTINAZIONE
# ------------------------------------------------------------------------------
$script:UserEnvType = $null
function Initialize-MigNative {
    if ($script:UserEnvType) { return }
    $script:UserEnvType = Add-Type -Namespace VMig -Name Native -PassThru -MemberDefinition @'
[DllImport("userenv.dll", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern int CreateProfile([MarshalAs(UnmanagedType.LPWStr)] string pszUserSid, [MarshalAs(UnmanagedType.LPWStr)] string pszUserName, [Out, MarshalAs(UnmanagedType.LPWStr)] System.Text.StringBuilder pszProfilePath, uint cchProfilePath);
'@
}

function New-MigLocalUser {
    <# Crea un utente locale (nessun Read-Host: password come SecureString, adatto a GUI). #>
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][securestring]$Password, [string]$FullName, [bool]$Administrator = $false, [bool]$PasswordNeverExpires = $true)
    if (Get-LocalUser -Name $Name -ErrorAction SilentlyContinue) { throw "L'utente '$Name' esiste gia'." }
    $u = New-LocalUser -Name $Name -Password $Password -FullName $(if ($FullName) { $FullName } else { $Name }) -PasswordNeverExpires:$PasswordNeverExpires -AccountNeverExpires -ErrorAction Stop
    # Gruppi: usa i SID per funzionare anche su Windows in italiano (Users = S-1-5-32-545, Administrators = S-1-5-32-544)
    Add-LocalGroupMember -SID 'S-1-5-32-545' -Member $u -ErrorAction SilentlyContinue
    if ($Administrator) { Add-LocalGroupMember -SID 'S-1-5-32-544' -Member $u -ErrorAction Stop }
    Write-MigLog -Level OK -Message "Utente locale '$Name' creato (amministratore: $Administrator)."
    return $u
}

function Resolve-MigTargetUser {
    <#
    .SYNOPSIS  Dato un nome (locale, DOMINIO\utente o Entra "AzureAD\utente"), ritorna SID + percorso profilo,
               creando il profilo con l'API CreateProfile se l'utente non ha mai eseguito l'accesso.
    #>
    param([Parameter(Mandatory)][string]$UserName)
    $acct = New-Object System.Security.Principal.NTAccount($UserName)
    $sid = $acct.Translate([System.Security.Principal.SecurityIdentifier]).Value
    $plKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid"
    $path = $null
    if (Test-Path -LiteralPath $plKey) { $path = [Environment]::ExpandEnvironmentVariables((Get-ItemProperty -LiteralPath $plKey).ProfileImagePath) }
    if (-not $path -or -not (Test-Path -LiteralPath $path)) {
        Write-MigLog "L'utente '$UserName' non ha ancora un profilo: lo creo con CreateProfile()..."
        Initialize-MigNative
        $sb = New-Object System.Text.StringBuilder 260
        $leaf = ($UserName -split '\\')[-1]
        $hr = [VMig.Native]::CreateProfile($sid, $leaf, $sb, 260)
        if ($hr -ne 0) { throw ("CreateProfile fallito (HRESULT 0x{0:X8}) per {1}" -f $hr, $UserName) }
        $path = $sb.ToString()
        Write-MigLog -Level OK -Message "Profilo creato: $path"
    }
    $loaded = Test-Path -LiteralPath "Registry::HKEY_USERS\$sid"
    return [pscustomobject]@{ Nome = ($UserName -split '\\')[-1]; Account = $UserName; SID = $sid; Percorso = $path; Connesso = $loaded }
}

function Repair-MigProfileAcl {
    <# Imposta proprietario e permessi completi all'utente sui dati ripristinati (necessario quando si copia come admin/SYSTEM). #>
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$SID)
    $sidArg = "*$SID"
    $null = & icacls.exe "$Path" /setowner $sidArg /T /C /Q 2>&1
    $null = & icacls.exe "$Path" /grant "${sidArg}:(OI)(CI)F" /T /C /Q 2>&1
}

# ------------------------------------------------------------------------------
#  IMPORTAZIONE
# ------------------------------------------------------------------------------
function Read-MigManifest {
    param([Parameter(Mandatory)][string]$PackagePath)
    if (-not (Test-Path -LiteralPath $PackagePath -PathType Container)) { throw "Pacchetto non trovato: $PackagePath" }
    $mf = Join-Path $PackagePath $script:ManifestName
    if (-not (Test-Path -LiteralPath $mf)) { throw "manifest.json non trovato in ${PackagePath}: non e' un pacchetto VM Migration valido." }
    Assert-MigNoReparsePath -Root $PackagePath -Path $mf -What 'Manifest'
    try { $m = Get-Content -LiteralPath $mf -Raw -Encoding UTF8 | ConvertFrom-Json } catch { throw 'manifest.json non valido.' }
    if ($m.Magic -ne $script:PackageMagic) { throw 'Formato pacchetto non riconosciuto.' }
    if (-not $m.Sorgente) { throw 'Manifest senza sorgente.' }
    $null = Assert-MigSafeText $m.Sorgente.Utente 'Sorgente.Utente' 255
    if ([string]$m.Sorgente.SID -notmatch '^S-1-(5-21|12-1)(-\d+)+$') { throw 'Manifest: SID sorgente non valido.' }
    if ([string]$m.Sorgente.HiveRoot -notmatch '^HKEY_USERS\\(S-1-(5-21|12-1)(-\d+)+|VMIG_[A-Fa-f0-9]{8})$') { throw 'Manifest: HiveRoot non valido.' }
    if ([string]$m.Sorgente.Percorso -notmatch '^[A-Za-z]:\\') { throw 'Manifest: percorso profilo sorgente non valido.' }
    $known = @($script:DataSets | Select-Object -ExpandProperty Id) + '_Extra'
    foreach ($c in @($m.Copie | Where-Object { $null -ne $_ })) {
        if ([string]$c.DataSet -notin $known) { throw "Manifest: dataset non riconosciuto ($($c.DataSet))." }
        $rel = Assert-MigSafeRelativePath ([string]$c.Relativo) 'Manifest.Copie.Relativo'
        if ($c.DataSet -eq '_Extra') { if ($rel -notmatch '^_Extra\\[^\\]+$') { throw 'Manifest: percorso _Extra non valido.' } }
        else {
            $ds = $script:DataSets | Where-Object Id -eq $c.DataSet | Select-Object -First 1
            $ok = $false
            foreach ($base in @($ds.Percorsi)) { $b = ($base -replace '\*$',''); if ($rel -eq $b -or $rel.StartsWith($b + '\', [StringComparison]::OrdinalIgnoreCase)) { $ok = $true } }
            if (-not $ok) { throw "Manifest: percorso fuori dal dataset $($c.DataSet): $rel" }
        }
        foreach ($n in 'File','Byte') { if ($c.PSObject.Properties[$n] -and ([long]$c.$n -lt 0)) { throw "Manifest: $n negativo." } }
        $src = Resolve-MigContainedPath -Root (Join-Path $PackagePath 'Data') -Relative $rel -What 'Dati pacchetto'
        if (Test-Path -LiteralPath $src) { Assert-MigNoReparsePath -Root $PackagePath -Path $src -What 'Dati pacchetto' }
    }
    $allowedReg = @{}
    foreach ($set in $script:RegistryKeys) { foreach ($k in $set.Chiavi) { $allowedReg[$k.ToLowerInvariant()] = $set.Id } }
    foreach ($rf in @($m.Registro | Where-Object { $null -ne $_ })) {
        if ([string]$rf.File -ne (Split-Path -Leaf ([string]$rf.File)) -or [string]$rf.File -notmatch '^[A-Za-z0-9_.-]+\.reg$') { throw 'Manifest: nome file registro non valido.' }
        $key = [string]$rf.Chiave
        if (-not $allowedReg.ContainsKey($key.ToLowerInvariant()) -or $allowedReg[$key.ToLowerInvariant()] -ne [string]$rf.Set) { throw "Manifest: chiave registro non consentita: $key" }
        $file = Resolve-MigContainedPath -Root (Join-Path $PackagePath 'Registry') -Relative ([string]$rf.File) -What 'File registro'
        if (Test-Path -LiteralPath $file) { Assert-MigNoReparsePath -Root $PackagePath -Path $file -What 'File registro' }
    }
    Assert-MigPackageSettings -PackagePath $PackagePath
    return $m
}

# ------------------------------------------------------------------------------
#  BACKUP PRE-IMPORTAZIONE (snapshot ripristinabile)
# ------------------------------------------------------------------------------
function New-MigImportBackup {
    <#
    .SYNOPSIS  Crea uno snapshot dello stato precedente all'importazione: copia dei file
               che l'importazione sovrascrivera' (con elenco di quelli che non esistevano)
               e, in fase di registro, export delle chiavi che verranno importate.
    .OUTPUTS   Percorso della cartella di backup.
    #>
    param(
        [Parameter(Mandatory)][string]$TargetProfilePath,
        [Parameter(Mandatory)][string]$TargetSID,
        [Parameter(Mandatory)][string]$TargetUserName,
        [Parameter(Mandatory)][array]$Copies,      # voci del manifest (DataSet, Relativo)
        [Parameter(Mandatory)][string]$PackagePath
    )
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $backup = Join-Path $TargetProfilePath "VMIG-Backup_$stamp"
    $filesDir = Join-Path $backup 'File'
    New-Item -ItemType Directory -Path $filesDir -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $backup 'Registry') -Force | Out-Null
    $voci = @()
    foreach ($c in $Copies) {
        $relSafe = Assert-MigSafeRelativePath ([string]$c.Relativo) 'Backup.Relativo'
        $src = Resolve-MigContainedPath -Root (Join-Path $PackagePath 'Data') -Relative $relSafe -What 'Dati pacchetto'
        if (Test-Path -LiteralPath $src) { Assert-MigNoReparsePath -Root $PackagePath -Path $src -What 'Dati pacchetto' }
        if (-not (Test-Path -LiteralPath $src)) { continue }
        $dstBase = if ($c.DataSet -eq '_Extra') { Resolve-MigContainedPath -Root $TargetProfilePath -Relative ("Desktop\Cartelle migrate\" + (Split-Path -Leaf $relSafe)) -What 'Destinazione backup' } else { Resolve-MigContainedPath -Root $TargetProfilePath -Relative $relSafe -What 'Destinazione backup' }
        foreach ($f in @(Get-ChildItem -LiteralPath $src -Recurse -File -ErrorAction SilentlyContinue)) {
            $rel = $f.FullName.Substring($src.Length).TrimStart('\', '/')
            $relProfilo = if ($c.DataSet -eq '_Extra') { Join-Path ("Desktop\Cartelle migrate\" + (Split-Path -Leaf $relSafe)) $rel } else { Join-Path $relSafe $rel }
            $null = Assert-MigSafeRelativePath $relProfilo 'Backup.File.Relativo'
            Assert-MigNoReparsePath -Root $src -Path $f.FullName -What 'File pacchetto'
            $dest = Join-Path $dstBase $rel
            $esisteva = Test-Path -LiteralPath $dest -PathType Leaf
            if ($esisteva) {
                $copia = Join-Path $filesDir $relProfilo
                New-Item -ItemType Directory -Path (Split-Path $copia) -Force | Out-Null
                Copy-Item -LiteralPath $dest -Destination $copia -Force
            }
            $voci += [pscustomobject]@{ Relativo = $relProfilo; EsistevaPrima = [bool]$esisteva }
        }
    }
    $manifest = [ordered]@{
        Tipo = 'VMIG-BACKUP'; Creato = (Get-Date).ToString('o'); Utente = $TargetUserName; SID = $TargetSID
        PercorsoProfilo = $TargetProfilePath; Pacchetto = $PackagePath; File = $voci; Registro = @()
    }
    $manifest | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $backup 'backup.json') -Encoding UTF8
    Write-MigLog -Level OK -Message ("Backup pre-importazione creato: {0} ({1} file coinvolti, {2} esistenti copiati)." -f $backup, $voci.Count, @($voci | Where-Object EsistevaPrima).Count)
    return $backup
}

function Add-MigRegistryBackup {
    # Esporta nel backup una chiave di registro prima che l'importazione la tocchi.
    param([Parameter(Mandatory)][string]$BackupPath, [Parameter(Mandatory)][string]$HiveRoot, [Parameter(Mandatory)][string]$Chiave)
    $manifestPath = Join-Path $BackupPath 'backup.json'
    $m = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $esisteva = Test-Path -LiteralPath "Registry::$HiveRoot\$Chiave"
    $file = ''
    if ($esisteva) {
        $file = ($Chiave -replace '[\\/:*?"<>|]', '_') + '.reg'
        $p = Start-Process reg.exe -ArgumentList @('export', "`"$HiveRoot\$Chiave`"", "`"$(Join-Path (Join-Path $BackupPath 'Registry') $file)`"", '/y') -Wait -PassThru -WindowStyle Hidden
        if ($p.ExitCode -ne 0) { throw "Backup della chiave $Chiave fallito (reg export codice $($p.ExitCode))" }
    }
    $m.Registro = @($m.Registro) + [pscustomobject]@{ Chiave = $Chiave; File = $file; EsistevaPrima = [bool]$esisteva }
    $m | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $manifestPath -Encoding UTF8
}

function Restore-MigImportBackup {
    <#
    .SYNOPSIS  Ripristina lo stato precedente a un'importazione da una cartella VMIG-Backup_*:
               ricopia i file salvati, elimina quelli creati dall'importazione e
               reimporta (o elimina) le chiavi di registro salvate.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$BackupPath)
    $manifestPath = Join-Path $BackupPath 'backup.json'
    if (-not (Test-Path -LiteralPath $manifestPath)) { throw "backup.json non trovato in ${BackupPath}: non e' un backup VM Migration Suite." }
    $m = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ([string]$m.Tipo -ne 'VMIG-BACKUP') { throw 'Formato backup non riconosciuto.' }
    $profilo = [string]$m.PercorsoProfilo
    if ($profilo -notmatch '^[A-Za-z]:\\' -or [string]$m.SID -notmatch '^S-1-(5-21|12-1)(-\d+)+$') { throw 'Backup: profilo o SID non validi.' }
    $ripristinati = 0; $rimossi = 0
    foreach ($v in @($m.File)) {
        $relSafe = Assert-MigSafeRelativePath ([string]$v.Relativo) 'Backup.File.Relativo'
        $dest = Resolve-MigContainedPath -Root $profilo -Relative $relSafe -What 'Destinazione ripristino'
        if ([bool]$v.EsistevaPrima) {
            $copia = Resolve-MigContainedPath -Root (Join-Path $BackupPath 'File') -Relative $relSafe -What 'File backup'
            if (Test-Path -LiteralPath $copia) { Assert-MigNoReparsePath -Root $BackupPath -Path $copia -What 'File backup' }
            if (Test-Path -LiteralPath $copia) {
                New-Item -ItemType Directory -Path (Split-Path $dest) -Force | Out-Null
                Copy-Item -LiteralPath $copia -Destination $dest -Force
                $ripristinati++
            }
        } elseif (Test-Path -LiteralPath $dest) {
            Remove-Item -LiteralPath $dest -Force
            $rimossi++
        }
    }
    $regRipristinate = 0
    if (@($m.Registro).Count -gt 0) {
        if (-not (Test-MigAdmin)) { throw 'Sono necessari privilegi di amministratore per ripristinare il registro.' }
        $hive = Mount-MigUserHive -SID ([string]$m.SID) -ProfilePath $profilo
        try {
            foreach ($r in @($m.Registro)) {
                if ([string]$r.Chiave -match '(^|\\)\.\.(\\|$)' -or [string]$r.Chiave -match '^[A-Za-z]+:' -or ([string]$r.File -and [string]$r.File -ne (Split-Path -Leaf ([string]$r.File)))) { throw 'Backup: chiave o file registro non validi.' }
                if ([bool]$r.EsistevaPrima -and $r.File) {
                    $p = Start-Process reg.exe -ArgumentList @('import', "`"$(Join-Path (Join-Path $BackupPath 'Registry') ([string]$r.File))`"") -Wait -PassThru -WindowStyle Hidden
                    if ($p.ExitCode -eq 0) { $regRipristinate++ }
                } elseif (-not [bool]$r.EsistevaPrima) {
                    [void](Start-Process reg.exe -ArgumentList @('delete', "`"$($hive.Root)\$($r.Chiave)`"", '/f') -Wait -PassThru -WindowStyle Hidden)
                    $regRipristinate++
                }
            }
        } finally { Dismount-MigUserHive -Hive $hive }
    }
    Write-MigLog -Level OK -Message ("Ripristino completato da {0}: {1} file ricopiati, {2} file creati dall'importazione rimossi, {3} chiavi di registro ripristinate." -f $BackupPath, $ripristinati, $rimossi, $regRipristinate)
    return [pscustomobject]@{ FileRipristinati = $ripristinati; FileRimossi = $rimossi; ChiaviRipristinate = $regRipristinate }
}

function Start-MigImport {
    <#
    .SYNOPSIS  Ripristina un pacchetto su un utente di questo PC.
    .PARAMETER TargetUser     Nome utente di destinazione (deve esistere; usare New-MigLocalUser prima se serve).
    .PARAMETER DataSetIds     Sottoinsieme dei dataset del pacchetto (default: tutti quelli presenti).
    .PARAMETER SkipNewer      Non sovrascrivere file piu' recenti gia' presenti a destinazione.
    .PARAMETER Restore*       Flag per registro / Wi-Fi / stampanti / unita' / sfondo.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$PackagePath,
        [Parameter(Mandatory)][string]$TargetUser,
        [string[]]$DataSetIds,
        [bool]$SkipNewer = $true,
        [bool]$RestoreRegistry = $true,
        [bool]$RestoreWiFi = $true,
        [bool]$RestorePrinters = $true,
        [bool]$RestoreDrives = $true,
        [bool]$RestoreWallpaper = $true,
        [bool]$FixPermissions = $true,
        [bool]$RestoreOutlookProfile = $false,   # solo tra PC con la stessa versione di Office; altrimenti Outlook ricrea il profilo
        [bool]$BackupPrima = $true,              # snapshot ripristinabile dello stato precedente (VMIG-Backup_*)
        [bool]$ConsentiSenzaBackup = $false,     # se lo snapshot fallisce: $false ferma l'importazione, $true prosegue con avviso
        [bool]$CheckSoftware = $true,            # confronto software sorgente/destinazione con rapporto
        [bool]$InstallSoftware = $false,         # installa/aggiorna via winget (solo con conferma esplicita)
        [hashtable]$SoftwareChoices,             # scelte per programma: Nome -> Aggiorna|Lascia|Salta
        [ValidateSet('Lascia', 'Aggiorna')][string]$SoftwareDifferentVersion = 'Lascia',   # default per versioni diverse (mai downgrade)
        [string]$LicenseDataFolder,   # cartella dati licenze (default %ProgramData%\VM Migration Suite)
        [string[]]$LicensePaths,        # percorsi .lic espliciti (test/supporto; default: ricerca standard)
        [byte[]]$LicensePublicKey       # chiave pubblica alternativa (solo test)
    )
    if (-not (Test-MigAdmin)) { throw 'Sono necessari privilegi di amministratore.' }
    $licState = Assert-MigTransferLicense -Azione 'Importazione' -DataFolder $LicenseDataFolder -LicensePaths $LicensePaths -PublicKey $LicensePublicKey
    $consumo = Test-MigConsumptionAllowed -LicenseState $licState -DataFolder $LicenseDataFolder
    if (-not $consumo.Consentito) { throw $consumo.Motivo }
    Write-MigLog -Level INFO -Message "Licenza: livello $($licState.Livello). $($consumo.Motivo)"
    if ($licState.Livello -eq 'casa') { Assert-MigConsumptionWritable -LicenseState $licState -DataFolder $LicenseDataFolder }
    $m = Read-MigManifest -PackagePath $PackagePath
    $script:LogFile = Join-Path $PackagePath 'Logs\import.log'
    $started = Get-Date
    $target = Resolve-MigTargetUser -UserName $TargetUser
    Write-MigLog -Level STEP -Message "=== IMPORTAZIONE $PackagePath -> '$($target.Account)' ($($target.SID)) in $($target.Percorso) ==="
    Write-MigLog "Sorgente: $($m.Sorgente.Computer)\$($m.Sorgente.Utente) ($($m.Sorgente.SID)) creato $($m.Creato)"
    if ($target.Connesso -and $target.SID -eq ([Security.Principal.WindowsIdentity]::GetCurrent().User.Value)) {
        Write-MigLog -Level WARN -Message "Stai importando sull'utente attualmente connesso: chiudi Explorer-intensive app, browser e Outlook. Alcune impostazioni saranno visibili dopo nuovo accesso."
    }

    # 1. Dati
    $copies = @($m.Copie)
    if ($DataSetIds) { $copies = @($copies | Where-Object { $DataSetIds -contains $_.DataSet }) }
    $grand = ($copies | Measure-Object -Property Byte -Sum).Sum; if (-not $grand) { $grand = 1 }
    $free = $null; try { $free = (Get-PSDrive -Name (Get-Item -LiteralPath $target.Percorso).PSDrive.Name).Free } catch {}
    if ($null -ne $free -and $free -lt ($grand + 500MB)) { throw ("Spazio insufficiente su disco di destinazione: servono {0}, disponibili {1}." -f (Format-MigBytes ($grand + 500MB)), (Format-MigBytes $free)) }
    # 0. Backup pre-importazione: snapshot ripristinabile (Restore-MigImportBackup)
    $backupPath = ''
    if ($BackupPrima) {
        try { $backupPath = New-MigImportBackup -TargetProfilePath $target.Percorso -TargetSID $target.SID -TargetUserName $target.Nome -Copies $copies -PackagePath $PackagePath }
        catch {
            if ($ConsentiSenzaBackup) { Write-MigLog -Level WARN -Message ("Backup pre-importazione fallito ({0}): proseguo senza snapshot come richiesto." -f $_.Exception.Message) }
            else { throw ("Backup pre-importazione fallito: {0}. Importazione fermata prima di modificare qualsiasi file (usa ConsentiSenzaBackup per proseguire comunque)." -f $_.Exception.Message) }
        }
    }
    $done = 0L; $results = @(); $importErrors = New-Object System.Collections.Generic.List[string]
    foreach ($c in $copies) {
        Test-MigCancelled
        $src = Resolve-MigContainedPath -Root (Join-Path $PackagePath 'Data') -Relative ([string]$c.Relativo) -What 'Dati pacchetto'
        if (-not (Test-Path -LiteralPath $src)) { $importErrors.Add("Manca nel pacchetto: $($c.Relativo)"); Write-MigLog -Level WARN -Message "Manca nel pacchetto: $($c.Relativo)"; continue }
        Assert-MigNoReparsePath -Root $PackagePath -Path $src -What 'Dati pacchetto'
        if ($c.DataSet -eq '_Extra') {
            $dst = Resolve-MigContainedPath -Root $target.Percorso -Relative ("Desktop\Cartelle migrate\" + (Split-Path -Leaf ([string]$c.Relativo))) -What 'Destinazione import'
        } else {
            $dst = Resolve-MigContainedPath -Root $target.Percorso -Relative ([string]$c.Relativo) -What 'Destinazione import'
            # Localizzazione: 'Documenti\File di Outlook' -> 'Documents\Outlook Files' etc. e' gestita dai nomi reali in inglese su disco.
        }
        Write-MigLog -Level STEP -Message "Ripristino $($c.DataSet): $($c.Relativo)"
        $r = Invoke-MigRobocopy -Source $src -Destination $dst -LogFile (Join-Path $PackagePath 'Logs\robocopy-import.log') -BaseBytes $done -GrandTotal $grand -Label $c.DataSet -SkipNewerAtDest:$SkipNewer
        $done += $r.BytesCopied
        $results += [pscustomobject]@{ DataSet = $c.DataSet; Relativo = $c.Relativo; File = $r.FilesCopied; Byte = $r.BytesCopied; Codice = $r.ExitCode; Ok = $r.Success }
        if (-not $r.Success -or $r.Failed -gt 0) { $importErrors.Add("Copia non riuscita: $($c.Relativo) (codice $($r.ExitCode), file falliti $($r.Failed))") }
    }

    # 2. Permessi
    if ($FixPermissions) {
        Write-MigProgress -Percent 93 -Status 'Correzione permessi NTFS...'
        Write-MigLog -Level STEP -Message 'Imposto proprietario/permessi sulle cartelle ripristinate...'
        foreach ($c in $results) {
            $p = if ($c.DataSet -eq '_Extra') { Join-Path $target.Percorso 'Desktop\Cartelle migrate' } else { Join-Path $target.Percorso (($c.Relativo -split '\\')[0]) }
            if (Test-Path -LiteralPath $p) { Repair-MigProfileAcl -Path $p -SID $target.SID }
        }
        Write-MigLog -Level OK -Message 'Permessi aggiornati.'
    }

    # 3. Registro + impostazioni
    $hive = $null; $regOk = 0; $regFail = 0
    try {
        Write-MigProgress -Percent 95 -Status 'Registro e impostazioni...'
        $hive = Mount-MigUserHive -SID $target.SID -ProfilePath $target.Percorso
        if ($RestoreRegistry -and $m.Registro) {
            foreach ($rf in @($m.Registro | Where-Object { $null -ne $_ })) {
                $file = Join-Path (Join-Path $PackagePath 'Registry') $rf.File
                if (-not (Test-Path -LiteralPath $file)) { $regFail++; $importErrors.Add("File registro mancante: $($rf.File)"); continue }
                if ($backupPath) { Add-MigRegistryBackup -BackupPath $backupPath -HiveRoot $hive.Root -Chiave ([string]$rf.Chiave) }
                $excl = @()
                if (-not $RestoreOutlookProfile) { $excl += '\\Outlook\\Profiles(\\|$)' }   # profilo MAPI: lascio che Outlook lo ricrei (autodiscover)
                $ok = Import-MigRegistryFile -RegFile $file -OldRoot $m.Sorgente.HiveRoot -NewRoot $hive.Root -OldSID $m.Sorgente.SID -NewSID $target.SID -OldProfilePath $m.Sorgente.Percorso -NewProfilePath $target.Percorso -OldUserName $m.Sorgente.Utente -NewUserName $target.Nome -ExcludeKeyPatterns $excl -AllowedKey ([string]$rf.Chiave)
                if ($ok) { $regOk++ } else { $regFail++; $importErrors.Add("Import registro fallito: $($rf.Chiave)"); Write-MigLog -Level WARN -Message "Import registro fallito: $($rf.Chiave)" }
            }
            Write-MigLog -Level OK -Message "Registro: importate $regOk chiavi, $regFail fallite."
            if (-not $RestoreOutlookProfile) { Write-MigLog -Level INFO -Message 'Outlook: profilo MAPI non importato di proposito (verra'' ricreato al primo avvio con autodiscover). Firme, PST, completamento automatico e impostazioni sono stati migrati.' }
        }
        $set = Join-Path $PackagePath 'Settings'
        # Script "primo accesso": le connessioni a stampanti condivise e le unita' di rete sono PER UTENTE,
        # quindi vanno create nella sessione dell'utente di destinazione, non in quella dell'amministratore che importa.
        $firstLogon = New-Object System.Collections.Generic.List[string]
        $firstLogon.Add('@echo off'); $firstLogon.Add('rem VM Migration Suite - operazioni al primo accesso (generato dall''importazione)')
        if ($RestoreWiFi -and (Test-Path -LiteralPath (Join-Path $set 'WiFi'))) {
            $n = 0
            foreach ($x in Get-ChildItem -LiteralPath (Join-Path $set 'WiFi') -Filter *.xml) { Assert-MigNoReparsePath -Root $PackagePath -Path $x.FullName -What 'Profilo Wi-Fi'; $o = & netsh.exe wlan add profile filename="$($x.FullName)" user=all 2>&1; if ($LASTEXITCODE -eq 0) { $n++ } else { $importErrors.Add("Profilo Wi-Fi non importato: $($x.Name)") } }
            Write-MigLog -Level OK -Message "Wi-Fi: ripristinati $n profili."
        }
        if ($RestoreDrives -and (Test-Path -LiteralPath (Join-Path $set 'drives.json'))) {
            $drives = @(Get-Content -LiteralPath (Join-Path $set 'drives.json') -Raw | ConvertFrom-Json)
            foreach ($d in $drives) {
                if (-not $d.Lettera -or -not $d.Percorso) { continue }
                $k = "Registry::$($hive.Root)\Network\$($d.Lettera.ToLower())"
                if (-not (Test-Path -LiteralPath $k)) { New-Item -Path $k -Force | Out-Null }
                Set-ItemProperty -LiteralPath $k -Name RemotePath -Value $d.Percorso
                Set-ItemProperty -LiteralPath $k -Name UserName -Value $(if ($d.Utente) { $d.Utente } else { '' })
                Set-ItemProperty -LiteralPath $k -Name ProviderName -Value $(if ($d.Provider) { $d.Provider } else { 'Microsoft Windows Network' })
                Set-ItemProperty -LiteralPath $k -Name ProviderType -Value 0x20000 -Type DWord
                Set-ItemProperty -LiteralPath $k -Name ConnectionType -Value 1 -Type DWord
                Set-ItemProperty -LiteralPath $k -Name DeferFlags -Value 4 -Type DWord
            }
            foreach ($d in $drives) { if ($d.Lettera -and $d.Percorso) { $firstLogon.Add(('net use {0}: "{1}" /persistent:yes >nul 2>&1' -f $d.Lettera.TrimEnd(':'), $d.Percorso)) } }
            Write-MigLog -Level OK -Message "Unita' di rete: $($drives.Count) mappature scritte (attive al prossimo accesso)."
        }
        if ($RestorePrinters -and (Test-Path -LiteralPath (Join-Path $set 'printers.json'))) {
            $pr = Get-Content -LiteralPath (Join-Path $set 'printers.json') -Raw | ConvertFrom-Json
            $n = 0
            # 1. Driver esportati dal PC di origine -> driver store di questo PC
            $drvRoot = Join-Path $set 'PrinterDrivers'
            $referencedDrivers = @($pr.Locali | ForEach-Object { if ($_.PSObject.Properties['PacchettoDriver']) { [string]$_.PacchettoDriver } } | Where-Object { $_ } | Select-Object -Unique)
            foreach ($pkgName in $referencedDrivers) {
                $dPath = Resolve-MigContainedPath -Root $drvRoot -Relative $pkgName -What 'Pacchetto driver'
                if (-not (Test-Path -LiteralPath $dPath -PathType Container)) { $importErrors.Add("Pacchetto driver referenziato mancante: $pkgName"); continue }
                Assert-MigNoReparsePath -Root $PackagePath -Path $dPath -What 'Pacchetto driver'
                $infs = @(Get-ChildItem -LiteralPath $dPath -Filter *.inf -File -Force)
                if ($infs.Count -ne 1) { $importErrors.Add("Pacchetto driver ${pkgName}: atteso un solo INF, trovati $($infs.Count)"); continue }
                $inf = $infs[0]; Assert-MigNoReparsePath -Root $PackagePath -Path $inf.FullName -What 'Driver INF'
                $o = & pnputil.exe /add-driver "$($inf.FullName)" /install 2>&1
                Write-MigLog ("Driver stampante {0}: pnputil codice {1}" -f $pkgName, $LASTEXITCODE)
                if ($LASTEXITCODE -ne 0) { $importErrors.Add("Installazione driver $pkgName fallita (pnputil $LASTEXITCODE)") }
            }
            # 2. Stampanti locali IP/WSD/USB
            foreach ($lp in @($pr.Locali | Where-Object { $null -ne $_ })) {
                try {
                    if (-not (Get-PrinterDriver -Name $lp.Driver -ErrorAction SilentlyContinue)) {
                        try { Add-PrinterDriver -Name $lp.Driver -ErrorAction Stop } catch { Write-MigLog -Level WARN -Message "Stampante '$($lp.Nome)': driver '$($lp.Driver)' non disponibile ($($_.Exception.Message)). Installare il driver del produttore e riaggiungere la stampante." ; continue }
                    }
                    if (Get-Printer -Name $lp.Nome -ErrorAction SilentlyContinue) { Write-MigLog "Stampante '$($lp.Nome)' gia' presente."; $n++; continue }
                    $tp = $(if ($lp.PSObject.Properties['TipoPorta']) { $lp.TipoPorta } elseif ($lp.IndirizzoIP) { 'IP' } else { 'Altro' })
                    switch ($tp) {
                        'IP'  { if (-not (Get-PrinterPort -Name $lp.Porta -ErrorAction SilentlyContinue)) { Add-PrinterPort -Name $lp.Porta -PrinterHostAddress $lp.IndirizzoIP -ErrorAction Stop }
                                Add-Printer -Name $lp.Nome -DriverName $lp.Driver -PortName $lp.Porta -ErrorAction Stop; $n++ }
                        'USB' { Write-MigLog -Level INFO -Message "Stampante USB '$($lp.Nome)': driver installato; collegare la stampante e Windows la aggiungera' da sola." }
                        'WSD' { Write-MigLog -Level INFO -Message "Stampante WSD '$($lp.Nome)': driver installato; aggiungerla da Impostazioni > Stampanti (viene rilevata in rete)." }
                        default { Write-MigLog -Level WARN -Message "Stampante '$($lp.Nome)' su porta $($lp.Porta): tipo non ricreabile automaticamente." }
                    }
                } catch { $importErrors.Add("Stampante '$($lp.Nome)': $($_.Exception.Message)"); Write-MigLog -Level WARN -Message "Stampante '$($lp.Nome)': $($_.Exception.Message)" }
            }
            # 3. Stampanti condivise (per utente) + predefinita -> primo accesso
            foreach ($np in @($pr.DiRete)) { $firstLogon.Add(('rundll32 printui.dll,PrintUIEntry /in /q /n "{0}"' -f $np)) }
            if ($pr.Predefinita) {
                $firstLogon.Add(('rundll32 printui.dll,PrintUIEntry /y /q /n "{0}"' -f $pr.Predefinita))
                try { Set-ItemProperty -LiteralPath "Registry::$($hive.Root)\Software\Microsoft\Windows NT\CurrentVersion\Windows" -Name Device -Value "$($pr.Predefinita),winspool,Ne00:" -ErrorAction Stop } catch {}
            }
            Write-MigLog -Level OK -Message ("Stampanti: {0} locali aggiunte ora, {1} condivise verranno collegate al primo accesso dell'utente. Predefinita: {2}" -f $n, @($pr.DiRete).Count, $pr.Predefinita)
        }
        if ($RestoreWallpaper) {
            $wpFile = Get-ChildItem -LiteralPath $set -Filter 'wallpaper.*' -ErrorAction SilentlyContinue | Where-Object { $_.Extension -ne '.json' } | Select-Object -First 1
            if ($wpFile) {
                $destPic = Join-Path $target.Percorso ('Pictures\Sfondo migrato' + $wpFile.Extension)
                New-Item -ItemType Directory -Path (Split-Path $destPic) -Force | Out-Null
                Copy-Item -LiteralPath $wpFile.FullName -Destination $destPic -Force
                Set-ItemProperty -LiteralPath "Registry::$($hive.Root)\Control Panel\Desktop" -Name Wallpaper -Value $destPic
                Write-MigLog -Level OK -Message "Sfondo impostato: $destPic (visibile al prossimo accesso)."
            }
        }
        if ($firstLogon.Count -gt 2) {
            $flPath = Join-Path $target.Percorso 'VMIG-PrimoAccesso.cmd'
            $firstLogon.Add(('del "%~f0" >nul 2>&1'))
            [System.IO.File]::WriteAllLines($flPath, $firstLogon, (New-Object System.Text.UTF8Encoding($false)))
            $ro = "Registry::$($hive.Root)\Software\Microsoft\Windows\CurrentVersion\RunOnce"
            if (-not (Test-Path -LiteralPath $ro)) { New-Item -Path $ro -Force | Out-Null }
            Set-ItemProperty -LiteralPath $ro -Name 'VMIG-PrimoAccesso' -Value ('cmd /c "' + $flPath + '"')
            Write-MigLog -Level OK -Message ("Script primo accesso creato ({0} operazioni): stampanti condivise, predefinita e unita' di rete verranno collegate al primo login di {1}." -f ($firstLogon.Count - 3), $target.Nome)
        }
    } catch { $importErrors.Add("Registro/impostazioni: $($_.Exception.Message)"); Write-MigLog -Level ERROR -Message "Registro/impostazioni: $($_.Exception.Message)" }
    finally { if ($hive) { Dismount-MigUserHive -Hive $hive } }

    # 3b. Controllo software: confronto con il PC di destinazione e rapporto.
    # L'inventario di destinazione include l'HKCU dell'utente di destinazione (hive rimontato).
    $softwareRows = @()
    if ($CheckSoftware) {
        try {
            Write-MigProgress -Percent 97 -Status 'Controllo software...'
            $destApps = $null
            try {
                $hiveSw = Mount-MigUserHive -SID $target.SID -ProfilePath $target.Percorso
                try { $destApps = @(Get-MigInstalledApps -UserHiveRoot $hiveSw.Root) } finally { Dismount-MigUserHive -Hive $hiveSw }
            } catch { $destApps = @(Get-MigInstalledApps) }
            $softwareRows = @(Invoke-MigSoftwareCheck -PackagePath $PackagePath -DestApps $destApps -Choices $SoftwareChoices -DefaultDifferent $SoftwareDifferentVersion -InstallSoftware $InstallSoftware)
            foreach ($row in @($softwareRows)) { if ([string]$row.Esito -match 'fallit|errore') { $importErrors.Add("Software $($row.Nome): $($row.Esito)") } }
        } catch { if ($InstallSoftware) { $importErrors.Add("Controllo/installazione software: $($_.Exception.Message)") }; Write-MigLog -Level WARN -Message "Controllo software: $($_.Exception.Message)" }
    }

    # 4. Report
    $report = [ordered]@{
        Completato = (Get-Date).ToString('o'); Durata = ((Get-Date) - $started).ToString(); Destinazione = $target
        Copie = $results; ByteTotali = $done; RegistroOk = $regOk; RegistroFalliti = $regFail; Backup = $backupPath
        Software = $softwareRows
        Errori = @($importErrors)
        ConsumoRegistrato = $false
        Note = @(
            'Le password salvate nei browser (Chrome/Edge) sono cifrate con DPAPI del vecchio utente e NON sono recuperabili: usare la sincronizzazione account Google/Microsoft.',
            'Outlook: il profilo viene ricreato al primo avvio (autodiscover); gli account da configurare sono elencati in Settings\outlook-accounts.json. Firme, PST, completamento automatico e impostazioni sono gia'' al loro posto. Le password vanno reinserite.',
            'Stampanti condivise, predefinita e unita'' di rete vengono collegate automaticamente al primo accesso dell''utente (script VMIG-PrimoAccesso.cmd via RunOnce).',
            $(if ($CheckSoftware -and $softwareRows.Count -gt 0) { "Controllo software completato su $($softwareRows.Count) programmi: dettaglio in Logs\software-report.html (installazioni via winget solo se richieste: $(if ($InstallSoftware) { 'eseguite' } else { 'non eseguite, serve conferma' }))." } else { 'Controllo software non eseguito: Settings\apps.csv resta la checklist dei programmi (oppure "winget import -i Settings\winget.json").' }),
            'Per vedere tutte le impostazioni, disconnettere e riconnettere l''utente di destinazione.',
            $(if ($backupPath) { "Stato precedente salvato in $backupPath : per annullare l'importazione eseguire l'azione RestoreBackup della CLI su quella cartella." } else { 'Nessun backup pre-importazione creato.' })
        )
    }
    $copiedFiles = ($results | Measure-Object -Property File -Sum).Sum
    $meaningful = ($copiedFiles -gt 0 -or $regOk -gt 0)
    if (-not $meaningful) { $importErrors.Add('Import vuoto: nessun file copiato e nessuna chiave di registro importata.'); $report.Errori = @($importErrors) }
    $success = ($importErrors.Count -eq 0 -and $meaningful)
    $report['Riuscito'] = [bool]$success
    if ($success -and $licState.Livello -eq 'casa') {
        $null = Register-MigMigrationConsumption -LicenseState $licState -DataFolder $LicenseDataFolder
        $report['ConsumoRegistrato'] = $true
    } elseif ($licState.Livello -eq 'casa') {
        Write-MigLog -Level WARN -Message 'Licenza Casa NON consumata: import non completamente riuscito.'
    }
    $report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $PackagePath 'Logs\import-report.json') -Encoding UTF8
    Write-MigProgress -Percent 100 -Status $(if ($success) { 'Importazione completata' } else { 'Importazione completata con errori' })
    Write-MigLog -Level STEP -Message ("=== IMPORTAZIONE COMPLETATA in {0:mm\:ss}: {1}, errori: {2} ===" -f ((Get-Date) - $started), (Format-MigBytes $done), @($report.Errori).Count)
    return [pscustomobject]$report
}

# ------------------------------------------------------------------------------
#  LICENZE (.lic firmato Ed25519, verifica offline - stesso schema di VM ClearCheck)
# ------------------------------------------------------------------------------
# Formato file: { formato: 1, licenza: base64(payload JSON), firma: base64(firma) }
# La firma Ed25519 copre i byte del payload. Payload:
#   nome, id, emessa (AAAA-MM-GG), scadenza (AAAA-MM-GG o null = nessuna scadenza),
#   prodotti: ["migration"] oppure ["clearcheck","migration"] (bundle),
#   livelli: { "migration": "casa"|"tecnico", "clearcheck": "casa"|"tecnico" },
#   permessi: [livello ClearCheck] per compatibilita' con VM ClearCheck (vuoto se
#             il bundle non include ClearCheck: ClearCheck rifiuta i permessi vuoti),
#   migrazioni: 1 e finestra_giorni: 30 (solo Migration Casa).
# Livelli: Gratis = inventario software, controllo versioni, rapporto di migrazione.
# Casa/Tecnico sbloccano il trasferimento (export con dati, invio/ricezione, import).
# Migration Casa: 1 migrazione; al primo import completato si registra un record
# firmato (HMAC) con impronta del PC di destinazione e data: re-import sullo stesso
# PC entro la finestra sono inclusi, un altro PC richiede una nuova licenza.
# Nessuna telefonata a casa: tutto offline, come per VM ClearCheck.
$script:LicensePublicKeyB64 = 'vmn8puAtQYCJt5WFWCNowb2mT7f6lVpiRmOBoOCWXbw='   # stessa chiave pubblica di VM ClearCheck
$script:LicenseMaxBytes = 16384
$script:ShopUrlCasa = ''        # segnaposto: URL di acquisto Paddle (come NEGOZIO_* in ClearCheck)
$script:ShopUrlTecnico = ''
$script:Ed25519Type = $null

function Initialize-MigEd25519 {
    <# Ed25519 (RFC 8032) in C# con BigInteger: .NET Framework e .NET 8 non lo
       espongono, quindi la suite porta la propria implementazione di verifica/firma.
       Verifica "strict": S < L, punti A/R non di piccolo ordine, equazione cofactorless. #>
    if ($script:Ed25519Type) { return }
    $script:Ed25519Type = Add-Type -Namespace VMig -Name Ed25519 -PassThru -MemberDefinition @'
static readonly System.Numerics.BigInteger P = System.Numerics.BigInteger.Pow(2, 255) - 19;
static readonly System.Numerics.BigInteger L = System.Numerics.BigInteger.Pow(2, 252) + System.Numerics.BigInteger.Parse("27742317777372353535851937790883648493");
static readonly System.Numerics.BigInteger D = Mod(-121665 * Inv(121666));
static readonly System.Numerics.BigInteger I = System.Numerics.BigInteger.ModPow(2, (P - 1) / 4, P);

static System.Numerics.BigInteger Mod(System.Numerics.BigInteger x) { var r = x % P; return r < 0 ? r + P : r; }
static System.Numerics.BigInteger Inv(System.Numerics.BigInteger x) { return System.Numerics.BigInteger.ModPow(Mod(x), P - 2, P); }
static System.Numerics.BigInteger FromLE(byte[] b) { var r = System.Numerics.BigInteger.Zero; for (int i = b.Length - 1; i >= 0; i--) r = (r << 8) + b[i]; return r; }
static byte[] ToLE(System.Numerics.BigInteger x, int len) { var b = new byte[len]; var v = x; for (int i = 0; i < len; i++) { b[i] = (byte)(v & 0xff); v >>= 8; } return b; }
static System.Numerics.BigInteger XRecover(System.Numerics.BigInteger y) {
    var xx = Mod((y * y - 1) * Inv(D * y * y + 1));
    var x = System.Numerics.BigInteger.ModPow(xx, (P + 3) / 8, P);
    if (Mod(x * x - xx) != 0) x = Mod(x * I);
    if (!x.IsEven) x = P - x;
    return x;
}
struct Pt { public System.Numerics.BigInteger X, Y, Z, T; }
static Pt BasePoint() { var y = Mod(4 * Inv(5)); var x = XRecover(y); return new Pt { X = x, Y = y, Z = 1, T = Mod(x * y) }; }
static Pt Identity() { return new Pt { X = 0, Y = 1, Z = 1, T = 0 }; }
static Pt Dbl(Pt p) {
    var A = Mod(p.X * p.X); var B = Mod(p.Y * p.Y); var C = Mod(2 * p.Z * p.Z); var Dd = Mod(-A);
    var E = Mod(Mod((p.X + p.Y) * (p.X + p.Y)) - A - B); var G = Mod(Dd + B); var F = Mod(G - C); var H = Mod(Dd - B);
    return new Pt { X = Mod(E * F), Y = Mod(G * H), T = Mod(E * H), Z = Mod(F * G) };
}
static Pt Add(Pt p, Pt q) {
    var A = Mod((p.Y - p.X) * (q.Y - q.X)); var B = Mod((p.Y + p.X) * (q.Y + q.X));
    var C = Mod(2 * D * p.T * q.T); var Dd = Mod(2 * p.Z * q.Z);
    var E = Mod(B - A); var F = Mod(Dd - C); var G = Mod(Dd + C); var H = Mod(B + A);
    return new Pt { X = Mod(E * F), Y = Mod(G * H), T = Mod(E * H), Z = Mod(F * G) };
}
static Pt Mul(Pt p, System.Numerics.BigInteger e) {
    var r = Identity(); var q = p;
    while (e > 0) { if (!e.IsEven) r = Add(r, q); q = Dbl(q); e >>= 1; }
    return r;
}
static byte[] Encode(Pt p) {
    var zi = Inv(p.Z); var x = Mod(p.X * zi); var y = Mod(p.Y * zi);
    var b = ToLE(y, 32); if (!x.IsEven) b[31] |= 0x80;
    return b;
}
static bool TryDecode(byte[] b, out Pt p) {
    p = Identity();
    if (b == null || b.Length != 32) return false;
    var sign = (b[31] & 0x80) != 0;
    var yb = (byte[])b.Clone(); yb[31] &= 0x7f;
    var y = FromLE(yb); if (y >= P) return false;
    var x = XRecover(y);
    if (Mod(-x * x + y * y - 1 - D * x * x * y * y) != 0) return false;
    if ((!x.IsEven) != sign) x = P - x;
    if (x == 0 && sign) return false;
    p = new Pt { X = x, Y = y, Z = 1, T = Mod(x * y) };
    return true;
}
static bool IsSmallOrder(Pt p) { var q = Mul(p, 8); var e = Encode(q); var id = Encode(Identity()); for (int i = 0; i < 32; i++) if (e[i] != id[i]) return false; return true; }
static byte[] Sha512(byte[] data) { using (var h = System.Security.Cryptography.SHA512.Create()) return h.ComputeHash(data); }
static byte[] Concat(params byte[][] parts) { int n = 0; foreach (var p in parts) n += p.Length; var r = new byte[n]; int o = 0; foreach (var p in parts) { System.Array.Copy(p, 0, r, o, p.Length); o += p.Length; } return r; }

public static bool Verify(byte[] publicKey, byte[] message, byte[] signature) {
    if (publicKey == null || publicKey.Length != 32 || signature == null || signature.Length != 64 || message == null) return false;
    var rb = new byte[32]; System.Array.Copy(signature, 0, rb, 0, 32);
    var sb = new byte[32]; System.Array.Copy(signature, 32, sb, 0, 32);
    var S = FromLE(sb); if (S >= L) return false;
    Pt A, R;
    if (!TryDecode(publicKey, out A)) return false;
    if (!TryDecode(rb, out R)) return false;
    if (IsSmallOrder(A) || IsSmallOrder(R)) return false;
    var k = FromLE(Sha512(Concat(rb, publicKey, message))) % L;
    var left = Encode(Mul(BasePoint(), S));
    var right = Encode(Add(R, Mul(A, k)));
    for (int i = 0; i < 32; i++) if (left[i] != right[i]) return false;
    return true;
}
public static byte[] PublicKeyFromSeed(byte[] seed) {
    var h = Sha512(seed); var a = Clamp(h);
    return Encode(Mul(BasePoint(), a));
}
static System.Numerics.BigInteger Clamp(byte[] h) {
    var b = new byte[32]; System.Array.Copy(h, 0, b, 0, 32);
    b[0] &= 248; b[31] &= 63; b[31] |= 64;
    return FromLE(b);
}
public static byte[] Sign(byte[] seed, byte[] message) {
    var h = Sha512(seed); var a = Clamp(h);
    var prefix = new byte[32]; System.Array.Copy(h, 32, prefix, 0, 32);
    var A = Encode(Mul(BasePoint(), a));
    var r = FromLE(Sha512(Concat(prefix, message))) % L;
    var R = Encode(Mul(BasePoint(), r));
    var k = FromLE(Sha512(Concat(R, A, message))) % L;
    var S = (r + k * a) % L;
    return Concat(R, ToLE(S, 32));
}
'@
}

function Test-MigEd25519Signature {
    param([Parameter(Mandatory)][byte[]]$PublicKey, [Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Message, [Parameter(Mandatory)][byte[]]$Signature)
    Initialize-MigEd25519
    return [VMig.Ed25519]::Verify($PublicKey, $Message, $Signature)
}

function Get-MigLicensePublicKey {
    param([string]$PublicKeyB64 = $script:LicensePublicKeyB64)
    if (-not $PublicKeyB64) { return $null }
    try { $k = [Convert]::FromBase64String($PublicKeyB64.Trim()); if ($k.Length -eq 32) { return $k } } catch {}
    return $null
}

function ConvertTo-MigItalianDate {
    param([string]$Iso)
    if ($Iso -match '^\d{4}-\d{2}-\d{2}$') { return '{0}/{1}/{2}' -f $Iso.Substring(8, 2), $Iso.Substring(5, 2), $Iso.Substring(0, 4) }
    return $Iso
}

function Test-MigLicenseText {
    <# Verifica una licenza .lic (testo JSON): firma, date, prodotti e livelli.
       Restituisce i dati o lancia un errore con messaggio chiaro in italiano. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text, [byte[]]$PublicKey, [datetime]$Today = (Get-Date).Date)
    if ([System.Text.Encoding]::UTF8.GetByteCount($Text) -gt $script:LicenseMaxBytes) { throw 'File di licenza troppo grande.' }
    if (-not $PublicKey) { $PublicKey = Get-MigLicensePublicKey }
    if (-not $PublicKey) { throw 'Questa versione non contiene la chiave pubblica per verificare le licenze.' }
    try { $file = $Text | ConvertFrom-Json } catch { throw 'File di licenza non valido: il file non e'' una licenza.' }
    if ($file.formato -ne 1) { throw "File di licenza non valido: versione del formato non supportata ($($file.formato))." }
    try { $payload = [Convert]::FromBase64String([string]$file.licenza) } catch { throw 'File di licenza non valido: contenuto illeggibile.' }
    try { $firma = [Convert]::FromBase64String([string]$file.firma) } catch { throw 'File di licenza non valido: firma illeggibile.' }
    if (-not (Test-MigEd25519Signature -PublicKey $PublicKey -Message $payload -Signature $firma)) { throw 'Firma della licenza non valida.' }
    try { $d = [System.Text.Encoding]::UTF8.GetString($payload) | ConvertFrom-Json } catch { throw 'File di licenza non valido: dati della licenza non validi.' }
    $emessa = [datetime]::MinValue
    if (-not [datetime]::TryParseExact([string]$d.emessa, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$emessa)) { throw 'File di licenza non valido: data di emissione non valida (atteso AAAA-MM-GG).' }
    if ($emessa -gt $Today.AddDays(1)) { throw "Licenza non ancora valida: valida dal $(ConvertTo-MigItalianDate $d.emessa)." }
    $scadenze = @{}
    if ($d.PSObject.Properties['scadenze'] -and $d.scadenze) { foreach ($prop in $d.scadenze.PSObject.Properties) { $scadenze[$prop.Name] = [string]$prop.Value } }
    $migrationExpiry = $null
    if ($scadenze.ContainsKey('migration')) { $migrationExpiry = $scadenze['migration'] }
    elseif ($null -ne $d.scadenza -and [string]$d.scadenza -ne '') {
        # Legacy bundle: scadenza unica vale per i prodotti Tecnico; Casa resta senza scadenza.
        if (-not $d.PSObject.Properties['livelli'] -or -not $d.livelli -or -not $d.livelli.PSObject.Properties['migration'] -or [string]$d.livelli.migration -eq 'tecnico') { $migrationExpiry = [string]$d.scadenza }
    }
    if ($migrationExpiry) {
        $scad = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($migrationExpiry, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$scad)) { throw 'File di licenza non valido: data di scadenza non valida (atteso AAAA-MM-GG).' }
        if ($scad -lt $Today) { throw "Licenza scaduta il $(ConvertTo-MigItalianDate $migrationExpiry)." }
    }
    $d | Add-Member -NotePropertyName ScadenzaMigration -NotePropertyValue $migrationExpiry -Force
    $prodotti = @($d.prodotti)
    if ($prodotti.Count -eq 0) { throw 'File di licenza non valido: nessun prodotto dichiarato.' }
    foreach ($pr in $prodotti) { if ($pr -notin 'migration', 'clearcheck') { throw "File di licenza non valido: prodotto non riconosciuto ($pr)." } }
    if (-not $d.livelli) { throw 'File di licenza non valido: livelli mancanti.' }
    foreach ($pr in $prodotti) {
        $lv = $d.livelli.$pr
        if (-not $lv) { throw "File di licenza non valido: livello mancante per il prodotto $pr." }
        if ($lv -notin 'casa', 'tecnico') { throw "File di licenza non valido: livello non riconosciuto ($lv)." }
    }
    if ($prodotti -contains 'migration' -and $d.livelli.migration -eq 'casa') {
        $mig = 1; $fin = 30
        if ($null -ne $d.migrazioni) { if (-not [int]::TryParse([string]$d.migrazioni, [ref]$mig) -or $mig -lt 1) { throw 'File di licenza non valido: numero di migrazioni non valido.' } }
        if ($null -ne $d.finestra_giorni) { if (-not [int]::TryParse([string]$d.finestra_giorni, [ref]$fin) -or $fin -lt 0) { throw 'File di licenza non valido: finestra di re-import non valida.' } }
        $d | Add-Member -NotePropertyName MigrazioniConsentite -NotePropertyValue $mig -Force
        $d | Add-Member -NotePropertyName FinestraGiorni -NotePropertyValue $fin -Force
    }
    return $d
}

function Get-MigLicenseDataFolder {
    param([string]$DataFolder)
    if ($DataFolder) { return $DataFolder }
    if ($env:VMIG_DATA_FOLDER) { return $env:VMIG_DATA_FOLDER }
    if ($env:ProgramData) { return (Join-Path $env:ProgramData 'VM Migration Suite') }
    return (Join-Path ([System.IO.Path]::GetTempPath()) 'VM Migration Suite')
}

function Get-MigLicenseState {
    <# Stato licenza Migration: cerca i .lic accanto allo script e in
       <dati>\licenze, sceglie il livello Migration piu' alto tra le licenze valide
       che includono il prodotto migration. Senza licenza: livello Gratis + motivo. #>
    param([string]$DataFolder, [string[]]$LicensePaths, [byte[]]$PublicKey, [datetime]$Today = (Get-Date).Date)
    $candidati = @()
    if ($LicensePaths) { $candidati = @($LicensePaths) }
    elseif ($env:VMIG_LICENSE) { $candidati = @($env:VMIG_LICENSE) }
    else {
        $folders = @()
        $licFolder = Join-Path (Get-MigLicenseDataFolder -DataFolder $DataFolder) 'licenze'
        $folders += $licFolder
        if ($script:MigRoot) { $folders += $script:MigRoot }
        foreach ($f in $folders) {
            if (Test-Path -LiteralPath $f) { $candidati += @(Get-ChildItem -LiteralPath $f -Filter '*.lic' -File -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }) }
        }
    }
    $best = $null; $bestPath = ''; $primoErrore = ''
    foreach ($path in $candidati) {
        if (-not (Test-Path -LiteralPath $path)) { continue }
        try {
            $text = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
            $d = Test-MigLicenseText -Text $text -PublicKey $PublicKey -Today $Today
            if (@($d.prodotti) -notcontains 'migration') { if (-not $primoErrore) { $primoErrore = "La licenza in $path non include VM Migration Suite." }; continue }
            $lv = [string]$d.livelli.migration
            if (-not $best -or ($lv -eq 'tecnico' -and $best.livelli.migration -ne 'tecnico')) { $best = $d; $bestPath = $path }
        } catch { if (-not $primoErrore) { $primoErrore = $_.Exception.Message } }
    }
    if ($best) {
        return [pscustomobject]@{ Livello = [string]$best.livelli.migration; Licenza = $best; Percorso = $bestPath; Motivo = '' }
    }
    return [pscustomobject]@{ Livello = 'gratis'; Licenza = $null; Percorso = ''; Motivo = $(if ($primoErrore) { $primoErrore } else { 'Nessuna licenza trovata.' }) }
}

function Assert-MigTransferLicense {
    <# Il trasferimento effettivo richiede Casa o Tecnico. Gratis: inventario,
       controllo versioni e rapporto di migrazione restano disponibili. #>
    param([Parameter(Mandatory)][string]$Azione, [string]$DataFolder, [string[]]$LicensePaths, [byte[]]$PublicKey)
    $state = Get-MigLicenseState -DataFolder $DataFolder -LicensePaths $LicensePaths -PublicKey $PublicKey
    if ($state.Livello -in 'casa', 'tecnico') { return $state }
    $shop = ''
    if ($script:ShopUrlCasa) { $shop = " Acquista Casa (39,90 euro una tantum): $($script:ShopUrlCasa)." }
    elseif ($script:ShopUrlTecnico) { $shop = " Acquista Tecnico (99 euro/anno): $($script:ShopUrlTecnico)." }
    throw "L'azione '$Azione' richiede una licenza Casa o Tecnico di VM Migration Suite (livello attuale: Gratis - inventario, controllo versioni e rapporto di migrazione). Importa il file .lic ricevuto con l'acquisto, oppure acquista una licenza.$shop Dettaglio: $($state.Motivo)"
}

function Get-MigMachineFingerprint {
    <# Impronta stabile del PC di destinazione: SHA-256 del MachineGuid di Windows.
       Nessun dato personale. -Override per i test. #>
    param([string]$Override)
    if ($Override) { return $Override }
    if ($env:VMIG_FINGERPRINT) { return $env:VMIG_FINGERPRINT }
    $guid = ''
    try { $guid = [string](Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Cryptography' -Name MachineGuid -ErrorAction Stop).MachineGuid } catch {}
    if (-not $guid) { try { $guid = [string](Get-CimInstance Win32_ComputerSystemProduct -ErrorAction Stop).UUID } catch {} }
    if (-not $guid) { throw 'Impossibile determinare l''impronta di questo PC (MachineGuid non disponibile).' }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes('VMIG-PC:' + $guid.ToLowerInvariant()))) -replace '-', '').ToLowerInvariant() } finally { $sha.Dispose() }
}

function Get-MigConsumptionKey {
    <# Chiave HMAC del record di consumo: derivata dalla firma della licenza
       (solo chi possiede il .lic puo' produrre un record coerente). #>
    param([Parameter(Mandatory)]$License)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes("VMIG-CONSUMO:$($License.id):$($License.emessa)")) } finally { $sha.Dispose() }
}

function Get-MigConsumptionPath {
    param([Parameter(Mandatory)][string]$DataFolder, [Parameter(Mandatory)]$License)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $idHash = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes([string]$License.id))) -replace '-', '').Substring(0,16).ToLowerInvariant() } finally { $sha.Dispose() }
    return (Join-Path $DataFolder "consumo-$idHash.json")
}
function Assert-MigConsumptionWritable {
    param([Parameter(Mandatory)]$LicenseState, [string]$DataFolder)
    if ($LicenseState.Livello -ne 'casa') { return }
    $folder = Get-MigLicenseDataFolder -DataFolder $DataFolder
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    $probe = Join-Path $folder ('.consumo-probe-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try { [IO.File]::WriteAllText($probe, 'ok'); Remove-Item -LiteralPath $probe -Force } catch { throw "Cartella dati licenza non scrivibile ($folder): import fermato prima delle modifiche." }
    $null = Get-MigConsumptionRecord -DataFolder $folder -License $LicenseState.Licenza
}
function Get-MigConsumptionRecord {
    param([Parameter(Mandatory)][string]$DataFolder, [Parameter(Mandatory)]$License)
    # Valida TUTTE le copie presenti del record di questa licenza (per-licenza
    # autorevole + copia legacy consumo.json): manometterne una qualsiasi deve
    # essere rilevato, non aggirato leggendo solo l'altra. Fail-closed.
    $paths = @()
    $perLicense = Get-MigConsumptionPath -DataFolder $DataFolder -License $License
    if (Test-Path -LiteralPath $perLicense) { $paths += $perLicense }
    $legacy = Join-Path $DataFolder 'consumo.json'
    if (Test-Path -LiteralPath $legacy) { $paths += $legacy }
    $found = $null
    foreach ($path in $paths) {
        try { $rec = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json } catch { throw 'Record di consumo illeggibile: contatta il supporto.' }
        if ([string]$rec.licenza_id -ne [string]$License.id) { continue }   # record di un'altra licenza: ignorato
        $canon = "VMIG-CONSUMO|v1|$($rec.licenza_id)|$($rec.impronta_pc)|$($rec.primo_import)|$($rec.finestra_giorni)|$($rec.ultimo_accesso)"
        $h = New-Object System.Security.Cryptography.HMACSHA256 (, (Get-MigConsumptionKey -License $License))
        try { $expected = [Convert]::ToBase64String($h.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($canon))) } finally { $h.Dispose() }
        $given = $null; try { $given = [Convert]::FromBase64String([string]$rec.firma) } catch {}
        if (-not $given -or -not (Test-MigFixedTimeEquals $given ([Convert]::FromBase64String($expected)))) {
            throw 'Record di consumo non autentico (modificato): la migrazione Casa risulta gia'' utilizzata. Contatta il supporto se ritieni sia un errore.'
        }
        if (-not $found) { $found = $rec }   # il per-licenza (primo) resta autorevole
    }
    return $found
}

function Test-MigConsumptionAllowed {
    <# Per Migration Casa: primo import libero; poi solo stesso PC entro la finestra.
       Tecnico: sempre consentito. Restituisce @{Consentito; Motivo; Record}. #>
    param([Parameter(Mandatory)]$LicenseState, [string]$DataFolder, [string]$Fingerprint, [datetime]$Today = (Get-Date).Date)
    if ($LicenseState.Livello -eq 'tecnico') { return [pscustomobject]@{ Consentito = $true; Motivo = 'Licenza Tecnico: migrazioni illimitate.'; Record = $null } }
    if ($LicenseState.Livello -ne 'casa') { return [pscustomobject]@{ Consentito = $false; Motivo = 'Livello Gratis: trasferimento non incluso.'; Record = $null } }
    $folder = Get-MigLicenseDataFolder -DataFolder $DataFolder
    $rec = Get-MigConsumptionRecord -DataFolder $folder -License $LicenseState.Licenza
    if (-not $rec) { return [pscustomobject]@{ Consentito = $true; Motivo = 'Prima migrazione con questa licenza Casa.'; Record = $null } }
    $fp = Get-MigMachineFingerprint -Override $Fingerprint
    if ($fp -ne [string]$rec.impronta_pc) {
        return [pscustomobject]@{ Consentito = $false; Motivo = 'Questa licenza Casa e'' gia'' stata usata per una migrazione verso un altro PC di destinazione. Per migrare verso questo PC serve una nuova licenza Casa (39,90 euro) o la licenza Tecnico (99 euro/anno, migrazioni illimitate).'; Record = $rec }
    }
    $primo = [datetime]::ParseExact([string]$rec.primo_import, 'yyyy-MM-dd', $null)
    $ultimo = [datetime]::ParseExact([string]$rec.ultimo_accesso, 'yyyy-MM-dd', $null)
    if ($Today -lt $primo -or $Today -lt $ultimo) {
        return [pscustomobject]@{ Consentito = $false; Motivo = 'La data di sistema risulta precedente all''ultimo utilizzo registrato: controlla data e ora del PC e riprova.'; Record = $rec }
    }
    $finestra = [int]$rec.finestra_giorni
    if (($Today - $primo).Days -gt $finestra) {
        return [pscustomobject]@{ Consentito = $false; Motivo = "La finestra di re-import gratuito di $finestra giorni dal primo import ($($rec.primo_import)) e'' scaduta. Per una nuova migrazione serve una nuova licenza Casa (39,90 euro) o la licenza Tecnico (99 euro/anno)."; Record = $rec }
    }
    return [pscustomobject]@{ Consentito = $true; Motivo = "Re-import sullo stesso PC entro la finestra di $finestra giorni (primo import: $($rec.primo_import))."; Record = $rec }
}

function Register-MigMigrationConsumption {
    <# Registra (o aggiorna) il consumo dopo un import completato con licenza Casa. #>
    param([Parameter(Mandatory)]$LicenseState, [string]$DataFolder, [string]$Fingerprint, [datetime]$Today = (Get-Date).Date)
    if ($LicenseState.Livello -ne 'casa') { return $null }
    $folder = Get-MigLicenseDataFolder -DataFolder $DataFolder
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    $existing = Get-MigConsumptionRecord -DataFolder $folder -License $LicenseState.Licenza
    $primo = if ($existing) { [string]$existing.primo_import } else { $Today.ToString('yyyy-MM-dd') }
    $finestra = if ($existing) { [int]$existing.finestra_giorni } else { [int]$LicenseState.Licenza.FinestraGiorni }
    $fp = Get-MigMachineFingerprint -Override $Fingerprint
    $rec = [ordered]@{
        formato = 1; licenza_id = [string]$LicenseState.Licenza.id; impronta_pc = $fp
        primo_import = $primo; finestra_giorni = $finestra; ultimo_accesso = $Today.ToString('yyyy-MM-dd')
    }
    $canon = "VMIG-CONSUMO|v1|$($rec.licenza_id)|$($rec.impronta_pc)|$($rec.primo_import)|$($rec.finestra_giorni)|$($rec.ultimo_accesso)"
    $h = New-Object System.Security.Cryptography.HMACSHA256 (, (Get-MigConsumptionKey -License $LicenseState.Licenza))
    try { $rec.firma = [Convert]::ToBase64String($h.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($canon))) } finally { $h.Dispose() }
    $dest = Get-MigConsumptionPath -DataFolder $folder -License $LicenseState.Licenza
    $tmp = $dest + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    $rec | ConvertTo-Json | Set-Content -LiteralPath $tmp -Encoding UTF8
    if (Test-Path -LiteralPath $dest) { Copy-Item -LiteralPath $dest -Destination ($dest + '.bak') -Force }
    Move-Item -LiteralPath $tmp -Destination $dest -Force
    # Compatibilita' con versioni precedenti/test: copia legacy solo se assente o stessa licenza.
    $legacy = Join-Path $folder 'consumo.json'
    $writeLegacy = $true
    if (Test-Path -LiteralPath $legacy) { try { $old = Get-Content -LiteralPath $legacy -Raw | ConvertFrom-Json; if ([string]$old.licenza_id -ne [string]$LicenseState.Licenza.id) { $writeLegacy = $false } } catch { $writeLegacy = $false } }
    if ($writeLegacy) { Copy-Item -LiteralPath $dest -Destination $legacy -Force }
    Write-MigLog -Level OK -Message "Licenza Casa: migrazione registrata su questo PC (re-import inclusi fino al $($Today.AddDays($finestra - ($Today - [datetime]::ParseExact($primo, 'yyyy-MM-dd', $null)).Days).ToString('dd/MM/yyyy')))."
    return $rec
}

function Import-MigLicense {
    <# Copia un file .lic nella cartella licenze e ne verifica la validita'. #>
    param([Parameter(Mandatory)][string]$Path, [string]$DataFolder, [byte[]]$PublicKey)
    if (-not (Test-Path -LiteralPath $Path)) { throw "File di licenza non trovato: $Path" }
    $text = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $d = Test-MigLicenseText -Text $text -PublicKey $PublicKey
    $folder = Join-Path (Get-MigLicenseDataFolder -DataFolder $DataFolder) 'licenze'
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    $name = if (@($d.prodotti) -contains 'migration') { "migration-$($d.livelli.migration).lic" } else { 'licenza.lic' }
    $dest = Join-Path $folder $name
    [System.IO.File]::WriteAllText($dest, $text, (New-Object System.Text.UTF8Encoding($false)))
    Write-MigLog -Level OK -Message "Licenza importata: $($d.nome) - prodotti: $(@($d.prodotti) -join ', ') - livello Migration: $($d.livelli.migration)."
    return [pscustomobject]@{ Dati = $d; Percorso = $dest }
}

function New-MigLicenseText {
    <# Emette il testo di un .lic firmato (strumento di emissione, non usato dalla suite
       in produzione). La chiave privata (seme Ed25519 32 byte) resta fuori dal repo. #>
    param(
        [Parameter(Mandatory)][byte[]]$PrivateSeed,
        [Parameter(Mandatory)][string]$Nome,
        [string]$Id,
        [Parameter(Mandatory)][string[]]$Prodotti,
        [Parameter(Mandatory)][hashtable]$Livelli,
        [string]$Emessa = (Get-Date).ToString('yyyy-MM-dd'),
        [AllowNull()][string]$Scadenza,
        [int]$Migrazioni = 1,
        [int]$FinestraGiorni = 30,
        [hashtable]$Scadenze
    )
    Initialize-MigEd25519
    if (-not $Id) { $Id = 'VM-' + (Get-Date -Format 'yyyyMMdd') + '-' + ([guid]::NewGuid().ToString('N').Substring(0, 8).ToUpperInvariant()) }
    $liv = [ordered]@{}
    foreach ($pr in $Prodotti) { $liv[$pr] = [string]$Livelli[$pr] }
    $payload = [ordered]@{
        nome = $Nome; id = $Id; emessa = $Emessa; scadenza = $(if ($Scadenza) { $Scadenza } else { $null })
        prodotti = @($Prodotti); livelli = $liv
        permessi = @($(if ($Prodotti -contains 'clearcheck') { [string]$Livelli['clearcheck'] }))
    }
    if ($Scadenze) { $sc = [ordered]@{}; foreach ($pr in $Prodotti) { if ($Scadenze.ContainsKey($pr)) { $sc[$pr] = $Scadenze[$pr] } }; $payload.scadenze = $sc }
    if ($Prodotti -contains 'migration' -and $Livelli['migration'] -eq 'casa') { $payload.migrazioni = $Migrazioni; $payload.finestra_giorni = $FinestraGiorni }
    $payloadBytes = [System.Text.Encoding]::UTF8.GetBytes(($payload | ConvertTo-Json -Depth 4 -Compress))
    $sig = [VMig.Ed25519]::Sign($PrivateSeed, $payloadBytes)
    $file = [ordered]@{ formato = 1; licenza = [Convert]::ToBase64String($payloadBytes); firma = [Convert]::ToBase64String($sig) }
    return ($file | ConvertTo-Json)
}

# ------------------------------------------------------------------------------
#  RETE: FIREWALL, DISCOVERY, TRASFERIMENTO
# ------------------------------------------------------------------------------
function Enable-MigFirewall {
    param([int]$TcpPort = $script:DefaultTcpPort, [int]$UdpPort = $script:DefaultUdpPort)
    try {
        Get-NetFirewallRule -DisplayName "$script:FirewallPrefix*" -ErrorAction SilentlyContinue | Remove-NetFirewallRule -ErrorAction SilentlyContinue
        New-NetFirewallRule -DisplayName "$script:FirewallPrefix TCP $TcpPort" -Direction Inbound -Protocol TCP -LocalPort $TcpPort -Action Allow -Profile Any | Out-Null
        New-NetFirewallRule -DisplayName "$script:FirewallPrefix UDP $UdpPort" -Direction Inbound -Protocol UDP -LocalPort $UdpPort -Action Allow -Profile Any | Out-Null
        Write-MigLog -Level OK -Message "Firewall: regole temporanee create (TCP $TcpPort, UDP $UdpPort)."
    } catch { Write-MigLog -Level WARN -Message "Firewall: impossibile creare le regole ($($_.Exception.Message)). Il trasferimento potrebbe essere bloccato." }
}
function Disable-MigFirewall {
    try { Get-NetFirewallRule -DisplayName "$script:FirewallPrefix*" -ErrorAction SilentlyContinue | Remove-NetFirewallRule -ErrorAction SilentlyContinue; Write-MigLog 'Firewall: regole temporanee rimosse.' } catch {}
}

function Get-MigLocalIPs {
    try { return @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop | Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254.*' -and $_.PrefixOrigin -ne 'WellKnown' } | Sort-Object InterfaceMetric | Select-Object -ExpandProperty IPAddress) }
    catch {
        $hostName = $env:COMPUTERNAME; if (-not $hostName) { $hostName = [System.Net.Dns]::GetHostName() }
        return @([System.Net.Dns]::GetHostAddresses($hostName) | Where-Object { $_.AddressFamily -eq 'InterNetwork' } | ForEach-Object { $_.ToString() })
    }
}

function ConvertTo-MigNormalizedCode {
    <# Normalizza il codice di accoppiamento digitato dall'utente: via trattini e spazi,
       maiuscole, O->0 e I/L->1 (caratteri esclusi dall'alfabeto del codice).
       Ritorna il codice canonico di 12 caratteri o lancia un errore chiaro. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Code)
    $n = ($Code -replace '[\s\-]', '').ToUpperInvariant().Replace('O', '0').Replace('I', '1').Replace('L', '1')
    if ($n -notmatch '^[0-9ABCDEFGHJKMNPQRSTVWXYZ]{12}$') {
        throw "Codice di accoppiamento non valido: deve essere di 12 caratteri (formato XXXX-XXXX-XXXX), come mostrato sul PC di destinazione."
    }
    return $n
}

function New-MigPairingCode {
    # Codice di 12 caratteri da un alfabeto di 32 simboli senza ambiguita' (niente I, L, O, U):
    # 60 bit di entropia da RNG crittografico. Il codice deriva le chiavi del canale cifrato
    # (PBKDF2), quindi deve resistere anche a un attacco offline sul traffico catturato:
    # le vecchie 6 cifre (~20 bit) non bastavano piu'. 256 e' divisibile per 32: niente bias.
    $alfabeto = '0123456789ABCDEFGHJKMNPQRSTVWXYZ'
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $b = New-Object byte[] 12
        $rng.GetBytes($b)
        $s = -join ($b | ForEach-Object { $alfabeto[$_ % 32] })
        return ('{0}-{1}-{2}' -f $s.Substring(0, 4), $s.Substring(4, 4), $s.Substring(8, 4))
    } finally { $rng.Dispose() }
}

function Get-MigHmac {
    param([byte[]]$Data, [string]$Code)
    $h = New-Object System.Security.Cryptography.HMACSHA256 (, [System.Text.Encoding]::UTF8.GetBytes("VMIG:$Code"))
    try { return $h.ComputeHash($Data) } finally { $h.Dispose() }
}

# ------------------------------------------------------------------------------
#  CANALE CIFRATO VMIG/2
#  AES-256-CBC + HMAC-SHA256 (encrypt-then-MAC), chiavi derivate dal codice di
#  accoppiamento con PBKDF2-HMAC-SHA256 (600.000 iterazioni, sale casuale di
#  sessione). Perche' non AES-GCM o TLS: l'app gira su Windows PowerShell 5.1
#  (.NET Framework), dove AesGcm non esiste e i certificati effimeri per
#  SslStream sono fragili; CBC+HMAC con le API classiche funziona identico su
#  5.1 e 7 ed e' verificabile con test unitari senza rete.
#  Ogni messaggio: [int32 lunghezza][IV 16][ciphertext][HMAC 32], con HMAC su
#  (sequenza 8 byte big-endian || IV || ciphertext): manomissione, replay e
#  riordino vengono rilevati. Chiavi separate per direzione.
# ------------------------------------------------------------------------------
$script:MigPbkdf2Iterations = 600000
$script:MigChunkSize = 256KB
$script:MigMaxFrame = 2MB

function Test-MigFixedTimeEquals {
    param([byte[]]$A, [byte[]]$B)
    if ($null -eq $A -or $null -eq $B -or $A.Length -ne $B.Length) { return $false }
    $diff = 0
    for ($i = 0; $i -lt $A.Length; $i++) { $diff = $diff -bor ($A[$i] -bxor $B[$i]) }
    return ($diff -eq 0)
}

function Get-MigDerivedKeys {
    <# Dal codice normalizzato e dal sale di sessione deriva 4 chiavi da 32 byte:
       cifratura e MAC per ciascuna direzione (C2S = mittente->ricevente). #>
    param([Parameter(Mandatory)][string]$NormalizedCode, [Parameter(Mandatory)][byte[]]$Salt)
    $pw = [System.Text.Encoding]::UTF8.GetBytes("VMIG2:$NormalizedCode")
    try {
        $pbkdf2 = New-Object System.Security.Cryptography.Rfc2898DeriveBytes($pw, $Salt, $script:MigPbkdf2Iterations, [System.Security.Cryptography.HashAlgorithmName]::SHA256)
        try { $master = $pbkdf2.GetBytes(32) } finally { $pbkdf2.Dispose() }
    } catch { throw 'PBKDF2-HMAC-SHA256 non disponibile: aggiornare .NET Framework ad almeno 4.7.2. Nessun fallback SHA1.' }
    $expand = {
        param([string]$Label)
        $h = New-Object System.Security.Cryptography.HMACSHA256 (, $master)
        try { return , $h.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Label)) } finally { $h.Dispose() }
    }
    return @{
        EncC2S = (& $expand 'VMIG2-ENC-C2S'); MacC2S = (& $expand 'VMIG2-MAC-C2S')
        EncS2C = (& $expand 'VMIG2-ENC-S2C'); MacS2C = (& $expand 'VMIG2-MAC-S2C')
    }
}

function Protect-MigFrame {
    <# Cifra un messaggio: ritorna IV || ciphertext || HMAC(seq || IV || ciphertext). #>
    param([Parameter(Mandatory)][byte[]]$EncKey, [Parameter(Mandatory)][byte[]]$MacKey, [Parameter(Mandatory)][uint64]$Seq, [AllowEmptyCollection()][byte[]]$Plain = @())
    $aes = [System.Security.Cryptography.Aes]::Create()
    try {
        $aes.KeySize = 256; $aes.Mode = [System.Security.Cryptography.CipherMode]::CBC; $aes.Padding = [System.Security.Cryptography.PaddingMode]::PKCS7
        $aes.Key = $EncKey; $aes.GenerateIV()
        $enc = $aes.CreateEncryptor()
        try { $cipher = $enc.TransformFinalBlock($Plain, 0, $Plain.Length) } finally { $enc.Dispose() }
        $iv = $aes.IV
    } finally { $aes.Dispose() }
    $seqB = [BitConverter]::GetBytes($Seq); if ([BitConverter]::IsLittleEndian) { [array]::Reverse($seqB) }
    $macData = New-Object byte[] (8 + $iv.Length + $cipher.Length)
    [Array]::Copy($seqB, 0, $macData, 0, 8); [Array]::Copy($iv, 0, $macData, 8, $iv.Length); [Array]::Copy($cipher, 0, $macData, 8 + $iv.Length, $cipher.Length)
    $h = New-Object System.Security.Cryptography.HMACSHA256 (, $MacKey)
    try { $mac = $h.ComputeHash($macData) } finally { $h.Dispose() }
    $frame = New-Object byte[] ($iv.Length + $cipher.Length + 32)
    [Array]::Copy($iv, 0, $frame, 0, $iv.Length); [Array]::Copy($cipher, 0, $frame, $iv.Length, $cipher.Length); [Array]::Copy($mac, 0, $frame, $iv.Length + $cipher.Length, 32)
    return , $frame
}

function Unprotect-MigFrame {
    <# Verifica l'HMAC (tempo costante) e decifra. Lancia se il frame e' manomesso,
       fuori sequenza o con chiave errata: nessun contenuto viene restituito. #>
    param([Parameter(Mandatory)][byte[]]$EncKey, [Parameter(Mandatory)][byte[]]$MacKey, [Parameter(Mandatory)][uint64]$Seq, [Parameter(Mandatory)][byte[]]$Frame)
    if ($Frame.Length -lt 48) { throw "Frame cifrato troppo corto: trasferimento interrotto." }
    $iv = New-Object byte[] 16; [Array]::Copy($Frame, 0, $iv, 0, 16)
    $cipherLen = $Frame.Length - 48
    $cipher = New-Object byte[] $cipherLen; [Array]::Copy($Frame, 16, $cipher, 0, $cipherLen)
    $mac = New-Object byte[] 32; [Array]::Copy($Frame, 16 + $cipherLen, $mac, 0, 32)
    $seqB = [BitConverter]::GetBytes($Seq); if ([BitConverter]::IsLittleEndian) { [array]::Reverse($seqB) }
    $macData = New-Object byte[] (8 + 16 + $cipherLen)
    [Array]::Copy($seqB, 0, $macData, 0, 8); [Array]::Copy($Frame, 0, $macData, 8, 16 + $cipherLen)
    $h = New-Object System.Security.Cryptography.HMACSHA256 (, $MacKey)
    try { $expected = $h.ComputeHash($macData) } finally { $h.Dispose() }
    if (-not (Test-MigFixedTimeEquals $mac $expected)) { throw "Integrita' del canale cifrato non verificata (dati manomessi o codice errato): trasferimento interrotto." }
    $aes = [System.Security.Cryptography.Aes]::Create()
    try {
        $aes.KeySize = 256; $aes.Mode = [System.Security.Cryptography.CipherMode]::CBC; $aes.Padding = [System.Security.Cryptography.PaddingMode]::PKCS7
        $aes.Key = $EncKey; $aes.IV = $iv
        $dec = $aes.CreateDecryptor()
        try { return , $dec.TransformFinalBlock($cipher, 0, $cipher.Length) } finally { $dec.Dispose() }
    } finally { $aes.Dispose() }
}

function Read-MigExact {
    param([Parameter(Mandatory)][System.IO.Stream]$Stream, [Parameter(Mandatory)][int]$Count)
    $buf = New-Object byte[] $Count; $read = 0
    while ($read -lt $Count) {
        $n = $Stream.Read($buf, $read, $Count - $read)
        if ($n -le 0) { throw 'Connessione chiusa durante il trasferimento.' }
        $read += $n
    }
    return , $buf
}

function New-MigSecureChannel {
    <# Canale cifrato su uno stream gia' autenticato. Role: 'Client' (mittente) o 'Server' (ricevente). #>
    param([Parameter(Mandatory)][System.IO.Stream]$Stream, [Parameter(Mandatory)][hashtable]$Keys, [Parameter(Mandatory)][ValidateSet('Client', 'Server')][string]$Role)
    if ($Role -eq 'Client') { $sendEnc = $Keys.EncC2S; $sendMac = $Keys.MacC2S; $recvEnc = $Keys.EncS2C; $recvMac = $Keys.MacS2C }
    else { $sendEnc = $Keys.EncS2C; $sendMac = $Keys.MacS2C; $recvEnc = $Keys.EncC2S; $recvMac = $Keys.MacC2S }
    return [pscustomobject]@{
        Stream = $Stream; SendEnc = $sendEnc; SendMac = $sendMac; RecvEnc = $recvEnc; RecvMac = $recvMac
        SendSeq = [uint64]0; RecvSeq = [uint64]0
    }
}

function Write-MigSecureMessage {
    param([Parameter(Mandatory)]$Channel, [AllowEmptyCollection()][byte[]]$Bytes = @())
    $frame = Protect-MigFrame -EncKey $Channel.SendEnc -MacKey $Channel.SendMac -Seq $Channel.SendSeq -Plain $Bytes
    $Channel.Stream.Write([BitConverter]::GetBytes([int32]$frame.Length), 0, 4)
    $Channel.Stream.Write($frame, 0, $frame.Length)
    $Channel.SendSeq++
}

function Read-MigSecureMessage {
    param([Parameter(Mandatory)]$Channel)
    $len = [BitConverter]::ToInt32((Read-MigExact -Stream $Channel.Stream -Count 4), 0)
    if ($len -lt 48 -or $len -gt $script:MigMaxFrame) { throw "Frame cifrato con lunghezza non valida ($len): trasferimento interrotto." }
    $frame = Read-MigExact -Stream $Channel.Stream -Count $len
    $plain = Unprotect-MigFrame -EncKey $Channel.RecvEnc -MacKey $Channel.RecvMac -Seq $Channel.RecvSeq -Frame $frame
    $Channel.RecvSeq++
    return , $plain
}

function Start-MigDiscoveryResponder {
    <# Risponde ai broadcast UDP "VMIG_DISCOVER" con "VMIG_HERE|<nome>|<porta tcp>". Loop finche' $Stop.Value e' $false. #>
    param([int]$UdpPort = $script:DefaultUdpPort, [int]$TcpPort = $script:DefaultTcpPort, [Parameter(Mandatory)][ref]$Stop)
    $udp = New-Object System.Net.Sockets.UdpClient
    $udp.Client.SetSocketOption([System.Net.Sockets.SocketOptionLevel]::Socket, [System.Net.Sockets.SocketOptionName]::ReuseAddress, $true)
    $udp.Client.Bind((New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, $UdpPort)))
    $udp.Client.ReceiveTimeout = 500
    try {
        while (-not $Stop.Value) {
            $ep = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
            try { $data = $udp.Receive([ref]$ep) } catch { continue }
            if ([System.Text.Encoding]::ASCII.GetString($data) -eq 'VMIG_DISCOVER') {
                $resp = [System.Text.Encoding]::ASCII.GetBytes("VMIG_HERE|$env:COMPUTERNAME|$TcpPort")
                [void]$udp.Send($resp, $resp.Length, $ep)
            }
        }
    } finally { $udp.Close() }
}

function Find-MigReceivers {
    <# Invia broadcast su tutte le interfacce e raccoglie i PC in ascolto per ~2s. #>
    param([int]$UdpPort = $script:DefaultUdpPort, [int]$TimeoutMs = 2000)
    $found = @{}
    $udp = New-Object System.Net.Sockets.UdpClient
    $udp.EnableBroadcast = $true
    $udp.Client.ReceiveTimeout = 400
    try {
        $req = [System.Text.Encoding]::ASCII.GetBytes('VMIG_DISCOVER')
        [void]$udp.Send($req, $req.Length, (New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Broadcast, $UdpPort)))
        try { foreach ($ip in (Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop | Where-Object { $_.PrefixLength -lt 32 -and $_.IPAddress -notlike '127.*' })) {
            $bytes = ([System.Net.IPAddress]::Parse($ip.IPAddress)).GetAddressBytes(); [array]::Reverse($bytes); $n = [BitConverter]::ToUInt32($bytes, 0)
            $mask = [uint32]([math]::Pow(2, 32) - [math]::Pow(2, 32 - $ip.PrefixLength)); $b = ($n -bor (-bnot $mask -band 0xFFFFFFFF)); $bb = [BitConverter]::GetBytes([uint32]$b); [array]::Reverse($bb)
            [void]$udp.Send($req, $req.Length, (New-Object System.Net.IPEndPoint((New-Object System.Net.IPAddress(, $bb)), $UdpPort)))
        } } catch {}
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while ($sw.ElapsedMilliseconds -lt $TimeoutMs) {
            $ep = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
            try { $data = $udp.Receive([ref]$ep) } catch { continue }
            $msg = [System.Text.Encoding]::ASCII.GetString($data)
            if ($msg -like 'VMIG_HERE|*') { $parts = $msg -split '\|'; $found[$ep.Address.ToString()] = [pscustomobject]@{ IP = $ep.Address.ToString(); Nome = $parts[1]; Porta = [int]$parts[2] } }
        }
    } finally { $udp.Close() }
    return @($found.Values)
}

function Connect-MigSecureClient {
    <# Lato mittente dell'handshake VMIG/2 su uno stream gia' connesso:
       magic, sale, verificatore dal codice, canale cifrato, READY del ricevente.
       Se il ricevente chiude senza sale, usa una versione precedente (VMIG/1). #>
    param([Parameter(Mandatory)][System.IO.Stream]$Stream, [Parameter(Mandatory)][string]$Code)
    $codeNorm = ConvertTo-MigNormalizedCode $Code
    $enc = [System.Text.Encoding]::UTF8
    try {
        $Stream.Write($enc.GetBytes('VMIG2'), 0, 5)
        $salt = Read-MigExact -Stream $Stream -Count 32
        $keys = Get-MigDerivedKeys -NormalizedCode $codeNorm -Salt $salt
        $h = New-Object System.Security.Cryptography.HMACSHA256 (, $keys.MacC2S)
        try { $verifier = $h.ComputeHash($enc.GetBytes('VMIG2-CLIENT') + $salt) } finally { $h.Dispose() }
        $Stream.Write($verifier, 0, 32)
        $resp = New-Object byte[] 2; $Stream.Read($resp, 0, 2) | Out-Null
    }
    catch { throw 'Il PC di destinazione usa una versione precedente di VM Migration Suite (protocollo VMIG/1 in chiaro, non piu'' supportato) o non e'' raggiungibile: aggiorna entrambe le copie alla versione 3.2.0 e riprova.' }
    if ($enc.GetString($resp) -ne 'OK') { throw 'Codice di accoppiamento rifiutato dal PC di destinazione.' }
    $ch = New-MigSecureChannel -Stream $Stream -Keys $keys -Role Client
    $ready = Read-MigSecureMessage -Channel $ch
    if ($enc.GetString($ready) -ne 'READY') { throw 'Il PC di destinazione non ha dimostrato di conoscere il codice: trasferimento interrotto.' }
    return $ch
}

function Accept-MigSecureServer {
    <# Lato ricevente dell'handshake VMIG/2: rifiuta VMIG/1 con messaggio chiaro,
       verifica il codice in tempo costante, apre il canale cifrato e invia READY. #>
    param([Parameter(Mandatory)][System.IO.Stream]$Stream, [Parameter(Mandatory)][string]$Code, [string]$Remote = '')
    $codeNorm = ConvertTo-MigNormalizedCode $Code
    $enc = [System.Text.Encoding]::UTF8
    $magic = $enc.GetString((Read-MigExact -Stream $Stream -Count 5))
    if ($magic -eq 'VMIG1') {
        $Stream.Write($enc.GetBytes('NO'), 0, 2)
        throw "Client $Remote con protocollo VMIG/1 (versioni precedenti, in chiaro) rifiutato: aggiorna entrambe le copie di VM Migration Suite alla versione 3.2.0."
    }
    if ($magic -ne 'VMIG2') { throw "Client $Remote non valido (magic errato)." }
    $salt = New-Object byte[] 32; [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($salt)
    $Stream.Write($salt, 0, 32)
    $keys = Get-MigDerivedKeys -NormalizedCode $codeNorm -Salt $salt
    $verifier = Read-MigExact -Stream $Stream -Count 32
    $h = New-Object System.Security.Cryptography.HMACSHA256 (, $keys.MacC2S)
    try { $expected = $h.ComputeHash($enc.GetBytes('VMIG2-CLIENT') + $salt) } finally { $h.Dispose() }
    if (-not (Test-MigFixedTimeEquals $verifier $expected)) { $Stream.Write($enc.GetBytes('NO'), 0, 2); throw "Codice errato dal client $Remote. Connessione rifiutata." }
    $Stream.Write($enc.GetBytes('OK'), 0, 2)
    $ch = New-MigSecureChannel -Stream $Stream -Keys $keys -Role Server
    Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('READY')
    return $ch
}

function Send-MigPackage {
    <#
    .SYNOPSIS  Invia una cartella pacchetto al PC in ascolto (Receive-MigPackage).
    .DESCRIPTION
      Protocollo VMIG/2 (TCP, canale cifrato AES-256-CBC + HMAC-SHA256):
        C->S  "VMIG2"
        S->C  sale[32]                       (casuale, per sessione)
        C->S  HMAC-SHA256("VMIG2-CLIENT"||sale, chiave derivata dal codice)[32]
        S->C  "OK" | "NO"                    (autenticazione con codice di accoppiamento)
        poi solo messaggi cifrati (frame con IV, ciphertext, HMAC e numero di sequenza):
        S->C  "READY"                        (prova che anche il ricevente conosce il codice)
        C->S  per ogni file: messaggio JSON {r=relpath,s=size,m=mtime}
              S->C  "S" (gia' presente: ripresa) | "G" (invia)
              C->S  messaggi dati (blocchi da 256 KB) + messaggio sha256[32]
              S->C  "A" (ack) | "E" (hash errato -> ritrasmesso una volta)
        C->S  messaggio vuoto (fine)
        S->C  "DONE"
      Le chiavi derivano dal codice con PBKDF2-HMAC-SHA256 (600.000 iterazioni).
      Un ricevitore VMIG/1 (versioni precedenti) chiude l'handshake: l'invio si
      ferma con un messaggio chiaro, senza degradare al protocollo in chiaro.
    #>
    param([Parameter(Mandatory)][string]$PackagePath, [Parameter(Mandatory)][string]$TargetHost, [int]$Port = $script:DefaultTcpPort, [Parameter(Mandatory)][string]$Code, [string]$LicenseDataFolder, [string[]]$LicensePaths, [byte[]]$LicensePublicKey)
    $codeNorm = ConvertTo-MigNormalizedCode $Code
    $null = Assert-MigTransferLicense -Azione 'Invio via rete' -DataFolder $LicenseDataFolder -LicensePaths $LicensePaths -PublicKey $LicensePublicKey
    # Normalizza a nome lungo: %TEMP% o percorsi 8.3 (es. RUNNER~1) non coinciderebbero con i FullName enumerati
    $PackagePath = (Get-Item -LiteralPath $PackagePath).FullName.TrimEnd('\')
    $files = @(Get-ChildItem -LiteralPath $PackagePath -Recurse -File -Force)
    if ($files.Count -gt 0 -and -not $files[0].FullName.StartsWith($PackagePath, [System.StringComparison]::OrdinalIgnoreCase)) {
        try { $PackagePath = (New-Object -ComObject Scripting.FileSystemObject).GetFolder($PackagePath).Path.TrimEnd('\') } catch {}
    }
    $total = ($files | Measure-Object -Property Length -Sum).Sum; if (-not $total) { $total = 1 }
    Write-MigLog -Level STEP -Message ("Invio {0} file ({1}) a {2}:{3}" -f $files.Count, (Format-MigBytes $total), $TargetHost, $Port)
    $tcp = New-Object System.Net.Sockets.TcpClient
    $tcp.SendBufferSize = 1MB; $tcp.NoDelay = $true
    $tcp.Connect($TargetHost, $Port)
    $ns = $tcp.GetStream(); $ns.ReadTimeout = 60000; $ns.WriteTimeout = 60000
    $enc = [System.Text.Encoding]::UTF8
    try {
        $ch = Connect-MigSecureClient -Stream $ns -Code $Code
        Write-MigLog -Level OK -Message 'Autenticazione riuscita, canale cifrato attivo.'
        $sent = 0L; $skipped = 0; $sw = [System.Diagnostics.Stopwatch]::StartNew(); $buf = New-Object byte[] $script:MigChunkSize
        $pkgLeaf = Split-Path -Leaf $PackagePath
        $i = 0
        foreach ($f in $files) {
            Test-MigCancelled
            $i++
            $rel = $pkgLeaf + '\' + $f.FullName.Substring($PackagePath.Length + 1)
            Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes((@{ r = $rel; s = $f.Length; m = $f.LastWriteTimeUtc.Ticks } | ConvertTo-Json -Compress))
            $ack = $enc.GetString((Read-MigSecureMessage -Channel $ch))
            if ($ack -eq 'S') { $skipped++; $sent += $f.Length; continue }   # gia' presente -> ripresa
            if ($ack -ne 'G') { throw "Risposta inattesa dal ricevitore ('$ack')." }
            $attempt = 0; $okAck = $false
            do {
                $attempt++
                $sha = [System.Security.Cryptography.SHA256]::Create()
                $fs = [System.IO.File]::Open($f.FullName, 'Open', 'Read', 'ReadWrite')
                try {
                    $fileSent = 0L
                    while (($n = $fs.Read($buf, 0, $buf.Length)) -gt 0) {
                        if ($n -eq $buf.Length) { $chunk = $buf } else { $chunk = New-Object byte[] $n; [Array]::Copy($buf, 0, $chunk, 0, $n) }
                        Write-MigSecureMessage -Channel $ch -Bytes $chunk
                        $sha.TransformBlock($buf, 0, $n, $null, 0) | Out-Null
                        $fileSent += $n
                        if ($sw.ElapsedMilliseconds % 300 -lt 20) {
                            $spd = (($sent + $fileSent) / 1MB) / [math]::Max(0.001, $sw.Elapsed.TotalSeconds)
                            Write-MigProgress -Percent ((($sent + $fileSent) / $total) * 100) -Status ("Invio {0}/{1}: {2}" -f $i, $files.Count, $f.Name) -BytesDone ($sent + $fileSent) -BytesTotal $total -SpeedMBs $spd
                        }
                    }
                    $sha.TransformFinalBlock($buf, 0, 0) | Out-Null
                    Write-MigSecureMessage -Channel $ch -Bytes $sha.Hash
                } finally { $fs.Close(); $sha.Dispose() }
                $okAck = ($enc.GetString((Read-MigSecureMessage -Channel $ch)) -eq 'A')
                if (-not $okAck) { Write-MigLog -Level WARN -Message "Hash errato per $rel, ritrasmetto (tentativo $attempt)..." }
            } while (-not $okAck -and $attempt -lt 2)
            if (-not $okAck) { throw "Integrita' non verificata per $rel dopo 2 tentativi." }
            $sent += $f.Length
        }
        Write-MigSecureMessage -Channel $ch -Bytes @()
        if ($enc.GetString((Read-MigSecureMessage -Channel $ch)) -ne 'DONE') { throw 'Il ricevitore non ha confermato il completamento.' }
        Write-MigProgress -Percent 100 -Status 'Trasferimento completato'
        Write-MigLog -Level STEP -Message ("Trasferimento completato: {0} in {1:mm\:ss} ({2} file saltati perche' gia' presenti)." -f (Format-MigBytes $total), $sw.Elapsed, $skipped)
    } finally { $ns.Close(); $tcp.Close() }
}

function Receive-MigPackage {
    <#
    .SYNOPSIS  Si mette in ascolto, autentica il mittente con il codice e salva il pacchetto in <Destination>\<nomePacchetto>.
               Ritorna il percorso del pacchetto ricevuto. Usa $Stop ([ref] bool) per annullare l'attesa.
    #>
    param([Parameter(Mandatory)][string]$Destination, [int]$Port = $script:DefaultTcpPort, [Parameter(Mandatory)][string]$Code, [ref]$Stop, [string]$LicenseDataFolder, [string[]]$LicensePaths, [byte[]]$LicensePublicKey, [long]$MaxBytes = 0, [int]$MaxFiles = 200000)
    $codeNorm = ConvertTo-MigNormalizedCode $Code
    $null = Assert-MigTransferLicense -Azione 'Ricezione via rete' -DataFolder $LicenseDataFolder -LicensePaths $LicensePaths -PublicKey $LicensePublicKey
    if (-not (Test-Path -LiteralPath $Destination)) { New-Item -ItemType Directory -Path $Destination -Force | Out-Null }
    $Destination = (Get-Item -LiteralPath $Destination).FullName
    if (((Get-Item -LiteralPath $Destination -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) { throw 'Cartella di ricezione con reparse point rifiutata.' }
    if ($MaxBytes -le 0) {
        try { $free = (Get-PSDrive -Name (Get-Item -LiteralPath $Destination).PSDrive.Name).Free; $MaxBytes = [math]::Max(0, [long]$free - 500MB) } catch { $MaxBytes = 2TB }
    }
    $enc = [System.Text.Encoding]::UTF8
    $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Any, $Port)
    $listener.Start()
    Write-MigLog -Level STEP -Message ("In ascolto su TCP {0} - IP: {1}" -f $Port, ((Get-MigLocalIPs) -join ', '))
    $client = $null; $pkgRoot = $null
    try {
        while (-not $listener.Pending()) { if ($Stop -and $Stop.Value) { throw [System.OperationCanceledException]::new('Attesa annullata.') }; Start-Sleep -Milliseconds 250 }
        $client = $listener.AcceptTcpClient(); $client.ReceiveBufferSize = 1MB
        $remote = $client.Client.RemoteEndPoint.ToString()
        $ns = $client.GetStream(); $ns.ReadTimeout = 120000; $ns.WriteTimeout = 60000
        $ch = Accept-MigSecureServer -Stream $ns -Code $Code -Remote $remote
        Write-MigLog -Level OK -Message "Client $remote autenticato, canale cifrato attivo. Ricezione in corso..."
        $recv = 0L; $count = 0; $declared = 0L; $seen = @{}; $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while ($true) {
            $hdrBytes = Read-MigSecureMessage -Channel $ch
            if ($hdrBytes.Length -eq 0) { break }
            try { $h = $enc.GetString($hdrBytes) | ConvertFrom-Json } catch { throw 'Intestazione file LAN non valida.' }
            $rel = Assert-MigSafeRelativePath ([string]$h.r) 'Percorso LAN'
            if ($rel -notmatch '^[^\\]+\\') { throw "Percorso LAN senza cartella pacchetto rifiutato: $rel" }
            $rootName = ($rel -split '\\')[0]
            if (-not $pkgRoot) { $pkgRoot = Resolve-MigContainedPath -Root $Destination -Relative $rootName -What 'Radice pacchetto LAN' }
            elseif ($rootName -ne (Split-Path -Leaf $pkgRoot)) { throw "File LAN fuori dalla radice unica del pacchetto rifiutato: $rel" }
            if ($seen.ContainsKey($rel.ToLowerInvariant())) { throw "File LAN duplicato rifiutato: $rel" }
            $seen[$rel.ToLowerInvariant()] = $true
            $size = 0L; if (-not [long]::TryParse([string]$h.s, [ref]$size) -or $size -lt 0) { throw "Dimensione file LAN non valida: $rel" }
            $mtime = 0L; if (-not [long]::TryParse([string]$h.m, [ref]$mtime) -or $mtime -lt 0 -or $mtime -gt [DateTime]::MaxValue.Ticks) { throw "Data file LAN non valida: $rel" }
            if (($count + 1) -gt $MaxFiles) { throw "Quota LAN superata: piu' di $MaxFiles file." }
            if (($declared + $size) -gt $MaxBytes) { throw "Quota LAN superata: dimensione dichiarata oltre il limite/spazio disponibile." }
            $declared += $size
            $dest = Resolve-MigContainedPath -Root $Destination -Relative $rel -What 'File LAN'
            $dir = Split-Path -Parent $dest
            Assert-MigNoReparsePath -Root $Destination -Path $dir -What 'Cartella LAN'
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            Assert-MigNoReparsePath -Root $Destination -Path $dir -What 'Cartella LAN'
            if (Test-Path -LiteralPath $dest) { Assert-MigNoReparsePath -Root $Destination -Path $dest -What 'File LAN' }
            if (Test-Path -LiteralPath ($dest + '.part')) { Assert-MigNoReparsePath -Root $Destination -Path ($dest + '.part') -What 'File LAN parziale'; Remove-Item -LiteralPath ($dest + '.part') -Force }
            if ((Test-Path -LiteralPath $dest) -and ((Get-Item -LiteralPath $dest -Force).Length -eq $size) -and ((Get-Item -LiteralPath $dest -Force).LastWriteTimeUtc.Ticks -eq $mtime)) {
                Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('S'); $recv += $size; $count++; continue
            }
            Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('G')
            $attempt = 0; $ok = $false
            do {
                $attempt++
                $sha = [System.Security.Cryptography.SHA256]::Create()
                $fs = [System.IO.File]::Create($dest + '.part')
                $remaining = $size
                try {
                    while ($remaining -gt 0) {
                        $chunk = Read-MigSecureMessage -Channel $ch
                        if ($chunk.Length -eq 0 -or $chunk.Length -gt $remaining) { throw "Blocco dati non valido per $($h.r): trasferimento interrotto." }
                        $fs.Write($chunk, 0, $chunk.Length); $sha.TransformBlock($chunk, 0, $chunk.Length, $null, 0) | Out-Null; $remaining -= $chunk.Length
                        if ($sw.ElapsedMilliseconds % 300 -lt 20) {
                            $spd = (($recv + ($size - $remaining)) / 1MB) / [math]::Max(0.001, $sw.Elapsed.TotalSeconds)
                            Write-MigProgress -Percent 0 -Status ("Ricevuti {0} file, {1}" -f $count, (Format-MigBytes ($recv + ($size - $remaining)))) -BytesDone ($recv + ($size - $remaining)) -BytesTotal -1 -SpeedMBs $spd
                        }
                    }
                    $sha.TransformFinalBlock((New-Object byte[] 0), 0, 0) | Out-Null
                } finally { $fs.Close() }
                $theirs = Read-MigSecureMessage -Channel $ch
                $ok = ($theirs.Length -eq 32) -and (Test-MigFixedTimeEquals $theirs $sha.Hash)
                $sha.Dispose()
                if ($ok) {
                    Move-Item -LiteralPath ($dest + '.part') -Destination $dest -Force
                    [System.IO.File]::SetLastWriteTimeUtc($dest, (New-Object DateTime($mtime, 'Utc')))
                    Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('A')
                } else { Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('E'); Write-MigLog -Level WARN -Message "Hash errato: $($h.r) (tentativo $attempt)" }
            } while (-not $ok -and $attempt -lt 2)
            if (-not $ok) { throw "Integrita' non verificata per $($h.r)." }
            $recv += $size; $count++
        }
        Write-MigSecureMessage -Channel $ch -Bytes $enc.GetBytes('DONE')
        Write-MigProgress -Percent 100 -Status 'Ricezione completata'
        Write-MigLog -Level STEP -Message ("Ricevuti {0} file ({1}) in {2:mm\:ss}. Pacchetto: {3}" -f $count, (Format-MigBytes $recv), $sw.Elapsed, $pkgRoot)
        return $pkgRoot
    } finally {
        if ($client) { $client.Close() }
        $listener.Stop()
    }
}

Export-ModuleMember -Function *-Mig*, Format-MigBytes, Write-MigLog, Write-MigProgress, Initialize-MigLogging, Test-MigAdmin
