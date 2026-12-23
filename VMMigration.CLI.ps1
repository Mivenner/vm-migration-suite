#Requires -Version 5.1
<#
.SYNOPSIS
    VM Migration Suite - riga di comando (senza interfaccia). Per script, WinPE/Hiren's BootCD, RMM.
.EXAMPLE
    # Elenco profili
    .\VMMigration.CLI.ps1 -Action List
    # Elenco profili di un disco non avviato (WinPE)
    .\VMMigration.CLI.ps1 -Action List -OfflineRoot E:\
    # Esportazione con dataset consigliati
    .\VMMigration.CLI.ps1 -Action Export -User mario.rossi -Destination D:\Migrazioni
    # Esportazione offline di tutto, piu' una cartella extra
    .\VMMigration.CLI.ps1 -Action Export -User mario.rossi -OfflineRoot E:\ -Destination D:\Migrazioni -DataSets All -ExtraFolders E:\Lavoro
    # Importazione su utente esistente
    .\VMMigration.CLI.ps1 -Action Import -Package D:\Migrazioni\VMIG_mario.rossi_20261108-1500 -TargetUser mario.rossi
    # Importazione creando un nuovo utente locale
    .\VMMigration.CLI.ps1 -Action Import -Package ... -TargetUser mario -CreateUser -Password (Read-Host -AsSecureString) -Administrator
    # Ricezione / invio via LAN
    .\VMMigration.CLI.ps1 -Action Receive -Destination C:\Migrazioni -Code K7QX-4M2P-9TWD
    .\VMMigration.CLI.ps1 -Action Send -Package D:\Migrazioni\VMIG_... -TargetHost 192.168.1.50 -Code K7QX-4M2P-9TWD
    # Livello Gratis: inventario software, controllo versioni, rapporto di migrazione
    .\VMMigration.CLI.ps1 -Action SoftwareInventory -Destination D:\Inventario
    .\VMMigration.CLI.ps1 -Action SoftwareCheck -Package D:\Migrazioni\VMIG_...
    .\VMMigration.CLI.ps1 -Action SoftwareCheck -SoftwareFile D:\Inventario\software.json
    .\VMMigration.CLI.ps1 -Action Report -User mario.rossi -Destination D:\Rapporti
    # Licenze
    .\VMMigration.CLI.ps1 -Action License
    .\VMMigration.CLI.ps1 -Action ImportLicense -LicenseFile D:\migration-casa.lic
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('List','Estimate','Export','Import','RestoreBackup','Receive','Send','Discover','SoftwareInventory','SoftwareCheck','Report','License','ImportLicense')][string]$Action,
    [string]$User,
    [string]$OfflineRoot,
    [string]$Destination,
    [string[]]$DataSets,            # Id (vedi -Action List) oppure 'All' / 'Default'
    [string[]]$RegistrySets,
    [string[]]$ExtraFolders,
    [switch]$NoSettings,
    [switch]$NoRegistry,
    [string]$Package,
    [string]$TargetUser,
    [switch]$CreateUser,
    [securestring]$Password,
    [switch]$Administrator,
    [switch]$Overwrite,              # importazione: sovrascrivi anche i file piu' recenti
    [switch]$OutlookProfile,         # importazione: importa anche il profilo MAPI di Outlook (stessa versione Office)
    [switch]$InstallSoftware,        # importazione/controllo: installa e aggiorna via winget (conferma esplicita)
    [switch]$NoSoftwareCheck,
    [switch]$IncludeProductKey,        # importazione: salta il controllo software
    [ValidateSet('Lascia','Aggiorna')][string]$SoftwareDifferentVersion = 'Lascia',  # default per versioni diverse (mai downgrade)
    [string[]]$SoftwareSelection,    # export/inventario: nomi o chiavi dei programmi da trasferire
    [string]$SoftwareFile,           # SoftwareCheck/Report: software.json sorgente (flusso Gratis)
    [string]$LicenseFile,            # ImportLicense: file .lic da importare
    [string]$TargetHost,
    [int]$Port = 8888,
    [string]$Code,
    [string]$LogFile
)

$root = $PSScriptRoot
if (-not $root) { $root = Split-Path -Parent ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) }
$EngineText = [System.IO.File]::ReadAllText((Join-Path $root 'VMMigration.Engine.psm1'), [System.Text.Encoding]::UTF8)
Import-Module (New-Module -Name 'VMMigration.Engine' -ScriptBlock ([scriptblock]::Create($EngineText))) -Force

$colors = @{ INFO = 'Gray'; OK = 'Green'; WARN = 'Yellow'; ERROR = 'Red'; STEP = 'Cyan' }
$lastPct = -1
Initialize-MigLogging -LogPath $LogFile -OnLog { param($l, $m) Write-Host ("[{0}] {1}" -f $l, $m) -ForegroundColor $colors[$l] } -OnProgress {
    param($pct, $status, $done, $tot, $spd)
    $p = [int]$pct
    if ($p -ne $script:lastPct -or $status) { $script:lastPct = $p; Write-Progress -Activity 'VM Migration Suite' -Status $status -PercentComplete ([math]::Min(100, [math]::Max(0, $p))) }
}

try {
    switch ($Action) {
        'List' {
            Write-Host "`nPROFILI:" -ForegroundColor Cyan
            Get-MigUserProfiles -OfflineRoot $OfflineRoot | Format-Table Account, Tipo, Connesso, UltimoUso, Percorso, SID -AutoSize
            Write-Host "DATASET DISPONIBILI (Id - Nome [default]):" -ForegroundColor Cyan
            Get-MigDataSets | ForEach-Object { Write-Host ("  {0,-14} {1}{2}" -f $_.Id, $_.Nome, $(if ($_.Default) { '  [*]' } else { '' })) }
            Write-Host "SET REGISTRO:" -ForegroundColor Cyan
            Get-MigRegistrySets | ForEach-Object { Write-Host ("  {0,-14} {1}" -f $_.Id, $_.Nome) }
        }
        'Estimate' {
            $p = Get-MigUserProfiles -OfflineRoot $OfflineRoot | Where-Object { $_.Nome -eq $User -or $_.Account -eq $User -or $_.SID -eq $User } | Select-Object -First 1
            if (-not $p) { throw "Profilo '$User' non trovato." }
            $ids = $null; if ($DataSets -and $DataSets -ne 'Default') { $ids = if ($DataSets -eq 'All') { @(Get-MigDataSets | Select-Object -ExpandProperty Id) } else { $DataSets } }
            $e = Get-MigExportEstimate -ProfilePath $p.Percorso -DataSetIds $ids
            $e.Dettaglio | Where-Object Bytes -gt 0 | Sort-Object Bytes -Descending | Format-Table Nome, @{n='Dimensione';e={Format-MigBytes $_.Bytes}}, Files -AutoSize
            Write-Host ("TOTALE: {0} in {1} file" -f (Format-MigBytes $e.Bytes), $e.Files) -ForegroundColor Cyan
        }
        'Export' {
            if (-not $User -or -not $Destination) { throw 'Servono -User e -Destination.' }
            $p = Get-MigUserProfiles -OfflineRoot $OfflineRoot | Where-Object { $_.Nome -eq $User -or $_.Account -eq $User -or $_.SID -eq $User } | Select-Object -First 1
            if (-not $p) { throw "Profilo '$User' non trovato (usa -Action List)." }
            $ids = $null; if ($DataSets -and $DataSets -ne 'Default') { $ids = if ($DataSets -eq 'All') { @(Get-MigDataSets | Select-Object -ExpandProperty Id) } else { $DataSets } }
            $r = Start-MigExport -UserProfile $p -Destination $Destination -DataSetIds $ids -RegistrySetIds $RegistrySets -ExtraFolders $ExtraFolders -IncludeSettings (-not $NoSettings) -IncludeRegistry (-not $NoRegistry) -OfflineRoot $OfflineRoot -SoftwareSelection $SoftwareSelection -IncludeProductKey $IncludeProductKey.IsPresent
            Write-Host "`nPacchetto: $($r.Pacchetto)  (errori: $($r.Errori))" -ForegroundColor Cyan
            if ($r.Errori -gt 0) { exit 2 }
            if ($TargetHost -and $Code) { Send-MigPackage -PackagePath $r.Pacchetto -TargetHost $TargetHost -Port $Port -Code $Code }
        }
        'Import' {
            if (-not $Package -or -not $TargetUser) { throw 'Servono -Package e -TargetUser.' }
            if ($CreateUser) { if (-not $Password) { throw '-CreateUser richiede -Password (SecureString).' }; New-MigLocalUser -Name $TargetUser -Password $Password -Administrator $Administrator.IsPresent | Out-Null }
            $r = Start-MigImport -PackagePath $Package -TargetUser $TargetUser -DataSetIds $DataSets -SkipNewer (-not $Overwrite) -RestoreOutlookProfile $OutlookProfile.IsPresent -CheckSoftware (-not $NoSoftwareCheck) -InstallSoftware $InstallSoftware.IsPresent -SoftwareDifferentVersion $SoftwareDifferentVersion
            Write-Host ("`nImportazione completata su {0}: {1}, registro {2} ok / {3} falliti, errori copia {4}" -f $r.Destinazione.Account, (Format-MigBytes $r.ByteTotali), $r.RegistroOk, $r.RegistroFalliti, @($r.Errori).Count) -ForegroundColor Cyan
            if (@($r.Software).Count -gt 0) { $r.Software | Format-Table Nome, VersioneSorgente, VersioneDestinazione, Esito -AutoSize }
            $r.Note | ForEach-Object { Write-Host " - $_" -ForegroundColor Yellow }
            if (-not $r.Riuscito) { Write-Host 'Importazione completata con errori: licenza Casa non consumata.' -ForegroundColor Red; exit 2 }
        }
        'RestoreBackup' {
            if (-not $Package) { throw 'Serve -Package (cartella VMIG-Backup_* creata dall''importazione).' }
            $r = Restore-MigImportBackup -BackupPath $Package
            Write-Host ("`nRipristino completato: {0} file ricopiati, {1} file rimossi, {2} chiavi di registro ripristinate" -f $r.FileRipristinati, $r.FileRimossi, $r.ChiaviRipristinate) -ForegroundColor Cyan
        }
        'Receive' {
            if (-not $Destination) { throw 'Serve -Destination.' }
            if (-not $Code) { $Code = New-MigPairingCode }
            Write-Host "`n  CODICE DI ACCOPPIAMENTO: $Code`n" -ForegroundColor Green
            Enable-MigFirewall -TcpPort $Port
            $stop = [ref]$false
            $disc = [powershell]::Create(); $disc.AddScript({ param($e, $p, $s) Import-Module (New-Module -Name 'VMMigration.Engine' -ScriptBlock ([scriptblock]::Create($e))) -Force; Start-MigDiscoveryResponder -TcpPort $p -Stop $s }).AddArgument($EngineText).AddArgument($Port).AddArgument($stop) | Out-Null
            $null = $disc.BeginInvoke()
            try { $pkg = Receive-MigPackage -Destination $Destination -Port $Port -Code $Code -Stop $stop; Write-Host "`nPacchetto ricevuto: $pkg" -ForegroundColor Cyan }
            finally { $stop.Value = $true; try { $disc.Stop(); $disc.Dispose() } catch {}; Disable-MigFirewall }
        }
        'Send' {
            if (-not $Package -or -not $TargetHost -or -not $Code) { throw 'Servono -Package, -TargetHost e -Code.' }
            Send-MigPackage -PackagePath $Package -TargetHost $TargetHost -Port $Port -Code $Code
        }
        'SoftwareInventory' {
            if (-not $Destination) { throw 'Serve -Destination (cartella dove scrivere software.json).' }
            $inv = Export-MigSoftwareInventory -OutFolder $Destination -OfflineRoot $OfflineRoot -SoftwareSelection $SoftwareSelection -IncludeProductKey $IncludeProductKey.IsPresent
            $inv.Applicazioni | Format-Table Nome, Versione, Produttore, @{n='Da trasferire';e={$_.Selezionato}}, WingetId -AutoSize
            Write-Host "`nInventario: $($inv.SoftwareJson)" -ForegroundColor Cyan
        }
        'SoftwareCheck' {
            if (-not $Package -and -not $SoftwareFile) { throw 'Serve -Package (pacchetto) oppure -SoftwareFile (software.json sorgente).' }
            $rows = @(Invoke-MigSoftwareCheck -PackagePath $Package -SourceSoftwarePath $SoftwareFile -InstallSoftware $InstallSoftware.IsPresent -DefaultDifferent $SoftwareDifferentVersion)
            if ($rows.Count -eq 0) { Write-Host 'Nessun programma da controllare.' -ForegroundColor Yellow }
            else { $rows | Format-Table Nome, VersioneSorgente, VersioneDestinazione, Stato, Esito -AutoSize }
        }
        'Report' {
            if (-not $User -or -not $Destination) { throw 'Servono -User e -Destination.' }
            $p = Get-MigUserProfiles -OfflineRoot $OfflineRoot | Where-Object { $_.Nome -eq $User -or $_.Account -eq $User -or $_.SID -eq $User } | Select-Object -First 1
            if (-not $p) { throw "Profilo '$User' non trovato." }
            $ids = $null; if ($DataSets -and $DataSets -ne 'Default') { $ids = if ($DataSets -eq 'All') { @(Get-MigDataSets | Select-Object -ExpandProperty Id) } else { $DataSets } }
            $rep = New-MigMigrationReport -ProfilePath $p.Percorso -DataSetIds $ids -PackagePath $Package -SourceSoftwarePath $SoftwareFile -OutFolder $Destination
            Write-Host ("`nRapporto di migrazione (simulazione gratuita): {0} in {1} file" -f (Format-MigBytes $rep.Stima.Bytes), $rep.Stima.Files) -ForegroundColor Cyan
            Write-Host "HTML: $($rep.Html)`nJSON: $($rep.Json)" -ForegroundColor Cyan
            if (@($rep.Software).Count -gt 0) { $rep.Software | Format-Table Nome, VersioneSorgente, VersioneDestinazione, Esito -AutoSize }
        }
        'License' {
            $st = Get-MigLicenseState
            Write-Host "`nLivello attuale: $($st.Livello)" -ForegroundColor Cyan
            if ($st.Licenza) {
                Write-Host "  Intestatario: $($st.Licenza.nome)  Id: $($st.Licenza.id)"
                Write-Host "  Prodotti: $(@($st.Licenza.prodotti) -join ', ')  Scadenza: $(if ($st.Licenza.scadenza) { $st.Licenza.scadenza } else { 'nessuna' })"
                Write-Host "  File: $($st.Percorso)"
                if ($st.Livello -eq 'casa') {
                    $c = Test-MigConsumptionAllowed -LicenseState $st
                    Write-Host "  Migrazione Casa: $($c.Motivo)"
                }
            } else { Write-Host "  $($st.Motivo) Gratis include inventario software, controllo versioni e rapporto di migrazione; il trasferimento richiede Casa (39,90 euro) o Tecnico (99 euro/anno)." }
        }
        'ImportLicense' {
            if (-not $LicenseFile) { throw 'Serve -LicenseFile (file .lic ricevuto con l''acquisto).' }
            $imp = Import-MigLicense -Path $LicenseFile
            Write-Host "`nLicenza importata in $($imp.Percorso): livello Migration $($imp.Dati.livelli.migration)." -ForegroundColor Cyan
        }
        'Discover' {
            $f = @(Find-MigReceivers)
            if ($f.Count -eq 0) { Write-Host 'Nessun PC in ascolto.' -ForegroundColor Yellow } else { $f | Format-Table IP, Nome, Porta -AutoSize }
        }
    }
    Write-Progress -Activity 'VM Migration Suite' -Completed
    exit 0
} catch {
    Write-Progress -Activity 'VM Migration Suite' -Completed
    Write-Host "ERRORE: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
