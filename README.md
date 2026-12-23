<!-- header -->
<p align="center"><img src="logo.png" width="96" alt="vm technology"></p>
<h1 align="center">VM Migration Suite</h1>
<p align="center">Migrazione dei profili utente Windows 10/11 da un PC all'altro: dati, browser, Office, registro, Wi-Fi, stampanti e unità di rete. Via disco/USB o direttamente in LAN.</p>
<p align="center">
  <a href="https://github.com/Mivenner/vm-migration-suite/actions/workflows/build.yml"><img src="https://github.com/Mivenner/vm-migration-suite/actions/workflows/build.yml/badge.svg" alt="Build"></a>
  <img src="https://img.shields.io/badge/Windows-10%20%7C%2011-0078D4" alt="Windows 10 | 11">
  <img src="https://img.shields.io/badge/PowerShell-5.1%20%7C%207-5391FE" alt="PowerShell 5.1 | 7">
</p>

> **Anteprima 3.2.0, non in vendita:** pre-release non Latest stabile. La prova completa su due PC Windows veri in LAN non è ancora stata eseguita. Scaricare solo dalla pre-release versionata e verificare SHA256; eseguibile non firmato, SmartScreen possibile.

Altri strumenti vm technology: [Migration Suite](https://github.com/Mivenner/vm-migration-suite) · [Health Check](https://github.com/Mivenner/vm-health-check) · [Setup Suite](https://github.com/Mivenner/vm-setup-suite) · [Printer Manager](https://github.com/Mivenner/vm-printer-manager)

---

Strumento open source **vm technology** (licenza MIT) per migrare profili utente Windows (10/11) fra PC: dati, browser, Office/Outlook, impostazioni di registro, Wi-Fi, stampanti, unità di rete, sfondo. Funziona su disco/USB/cartella di rete, via LAN con codice di accoppiamento, e da WinPE/Hiren's BootCD su dischi non avviati.

```
VM-Migration-Suite\
├── VMMigration.Engine.psm1   motore (export/import/rete) - nessuna UI
├── VMMigration.GUI.ps1       interfaccia WPF (wizard 4 passi)
├── VMMigration.CLI.ps1       riga di comando (script, WinPE, RMM)
├── GUI.xaml                  layout interfaccia
├── app.ico / logo.png        branding vm technology
├── Build.ps1                 compila VMMigrationSuite.exe (PS2EXE) + installer (Inno Setup 6)
├── installer.iss             script Inno Setup
├── Tests\Test-Syntax.ps1     controllo sintassi (eseguito anche dal build)
├── Tests\Test-Engine.Unit.ps1 test protocollo di rete in loopback
├── Tests\Test-CanaleCifrato.ps1 test canale LAN cifrato (frame, handshake, vecchio protocollo)
├── Tests\Test-Software.ps1   test inventario software, confronto versioni, decisioni import
├── Tests\Test-Licenze.ps1    test licenze Ed25519, livelli, consumo Casa
├── Tests\Test-Backup.ps1     test backup pre-importazione
├── tools\New-MigLicense.ps1  strumento di emissione licenze .lic (chiave privata fuori dal repo)
└── ANALISI-E-CONFRONTO.md    difetti della versione precedente e confronto con USMT/Transwiz/PCmover/...
```

## Requisiti
- Windows 10/11 (x64), PowerShell 5.1 (incluso) o 7.x. Privilegi di **amministratore** (l'app si rilancia elevata da sola).
- Per compilare: `Install-Module ps2exe`, facoltativo Inno Setup 6 (`winget install JRSoftware.InnoSetup`).
- Nessuna dipendenza esterna a runtime (robocopy, reg, netsh, icacls sono di Windows).

## Quattro modi per distribuirla
1. **Portable dai sorgenti (nessuna compilazione)**: copia la cartella e lancia `Avvia-GUI.cmd`. Nessun exe, nessun avviso SmartScreen.
2. **Exe portable**: `.\Build.ps1 -SkipInstaller` → `dist\VMMigrationSuite_Portable_<ver>.zip` (richiede solo il modulo ps2exe, installato in automatico).
3. **Pre-release versionata**: zip portable e installer con file `.sha256` nella release `v3.2.0` marcata anteprima. Nessun link Latest stabile finché la prova su due PC veri non passa.
4. **Compilazione automatica su GitHub**: con `.github\workflows\build.yml` ogni push su `main` produce exe, zip portable e `Setup.exe` (scaricabili da *Actions → Artifacts*); un tag `v3.2.0` crea una *pre-release anteprima* con asset e SHA256. Non serve avere PS2EXE né Inno Setup sul proprio PC.

## Avvio rapido
**Senza compilare**: doppio clic su `Avvia-GUI.cmd` (imposta da solo `-ExecutionPolicy Bypass`), oppure
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -STA -File .\VMMigration.GUI.ps1
```
Il motore viene caricato in memoria (`New-Module`), quindi l'exe funziona anche con ExecutionPolicy `Restricted` o imposta da GPO.
**Compilato**: `.\Build.ps1` → `dist\VMMigrationSuite.exe` (+ `dist\VMMigrationSuite_Setup_3.2.0.exe` se Inno Setup è installato). La versione vive in un solo punto (`$script:MigVersion` nel motore) e da lì la leggono build, installer e CI. L'exe legge `VMMigration.Engine.psm1`, `GUI.xaml` e `logo.png` dalla propria cartella: tenerli insieme.

## Flusso tipico (due PC in LAN)
1. **Nuovo PC** → *Ricevi un pacchetto dalla rete* → annota il **codice di accoppiamento** (12 caratteri, formato `XXXX-XXXX-XXXX`) e l'IP mostrati → *Mettiti in ascolto* (le regole firewall vengono create e poi rimosse automaticamente).
2. **Vecchio PC** → *Esporta un profilo utente* → scegli profilo, dati, impostazioni, destinazione locale (serve spazio pari ai dati) → spunta *Invia subito il pacchetto* e inserisci IP + codice → *Avvia esportazione*.
3. **Nuovo PC** → al termine della ricezione premi *Importa ora* → scegli utente di destinazione (esistente, di dominio/Entra o nuovo locale) → *Avvia importazione* → disconnetti/riconnetti l'utente.

**Con USB/disco esterno**: esporta su `E:\Migrazioni`, porta il disco sul nuovo PC, *Importa un pacchetto*.

**Da WinPE / disco secondario**: *Esporta* → spunta *Disco Windows non avviato* → radice `D:\` (dove si trovano `\Windows` e `\Users`) → *Aggiorna*. In WinPE senza WPF usare la CLI: `VMMigration.CLI.ps1 -Action Export -User nome -OfflineRoot D:\ -Destination E:\Migrazioni`.

## Riga di comando
```powershell
.\VMMigration.CLI.ps1 -Action List [-OfflineRoot E:\]
.\VMMigration.CLI.ps1 -Action Estimate -User mario.rossi -DataSets All
.\VMMigration.CLI.ps1 -Action Export -User mario.rossi -Destination D:\Migrazioni [-DataSets Desktop,Documents,Chrome] [-ExtraFolders D:\Lavoro] [-TargetHost 192.168.1.50 -Code K7QX-4M2P-9TWD]
.\VMMigration.CLI.ps1 -Action Import -Package D:\Migrazioni\VMIG_mario.rossi_20261108-1500 -TargetUser mario.rossi [-Overwrite] [-InstallSoftware]
.\VMMigration.CLI.ps1 -Action Import -Package ... -TargetUser mario -CreateUser -Password (Read-Host -AsSecureString) -Administrator
.\VMMigration.CLI.ps1 -Action RestoreBackup -Package C:\Users\mario\VMIG-Backup_20261208-1500
.\VMMigration.CLI.ps1 -Action Receive -Destination C:\Migrazioni [-Code K7QX-4M2P-9TWD] [-Port 8888]
.\VMMigration.CLI.ps1 -Action Send -Package ... -TargetHost PC-NUOVO -Code K7QX-4M2P-9TWD
.\VMMigration.CLI.ps1 -Action Discover
# Livello Gratis (nessuna licenza richiesta)
.\VMMigration.CLI.ps1 -Action SoftwareInventory -Destination D:\Inventario
.\VMMigration.CLI.ps1 -Action SoftwareCheck -Package D:\Migrazioni\VMIG_... [-InstallSoftware]
.\VMMigration.CLI.ps1 -Action SoftwareCheck -SoftwareFile D:\Inventario\software.json
.\VMMigration.CLI.ps1 -Action Report -User mario.rossi -Destination D:\Rapporti
# Licenze
.\VMMigration.CLI.ps1 -Action License
.\VMMigration.CLI.ps1 -Action ImportLicense -LicenseFile D:\migration-casa.lic
```
Codice di uscita 0 = ok, 1 = errore (per RMM/script).

## Struttura del pacchetto `VMIG_<utente>_<data>\`
```
manifest.json      origine (PC, utente, SID, percorso, hive), dataset, byte/file, errori
Data\              copia 1:1 delle cartelle del profilo (+ _Extra\ per cartelle fuori profilo)
Registry\*.reg     chiavi HKCU esportate (rimappate in import su nuovo SID/percorso)
Settings\          WiFi\*.xml (con chiave), printers.json, drives.json, wallpaper.*, software.json (inventario versionato), apps.csv/json, winget.json, system.json (product key esclusa salvo richiesta esplicita)
Logs\              export.log, robocopy.log, import.log, import-report.json, software-report.html/json
```
Il pacchetto è una cartella normale: si può ispezionare, copiare con qualunque mezzo o ripristinare a mano. **Contiene password Wi-Fi in chiaro**: trattarlo come riservato, non lasciarlo su dischi condivisi e cancellarlo a migrazione conclusa. La product key Windows non viene esportata per impostazione predefinita; solo CLI `-IncludeProductKey` la include consapevolmente in `Settings\system.json`.

## Sicurezza: cosa viaggia e come
- **Trasferimento LAN cifrato (protocollo VMIG/2, dalla 3.2.0).** Tutto il contenuto (nomi file, documenti, chiavi Wi-Fi, product key) viaggia in un canale autenticato e cifrato: chiavi derivate dal codice di accoppiamento con PBKDF2-HMAC-SHA256 (600.000 iterazioni, sale casuale di 32 byte per sessione), frame AES-256-CBC con IV casuale e HMAC-SHA256 verificato su ogni messaggio (encrypt-then-MAC, chiavi separate per direzione, numeri di sequenza anti-replay), più SHA-256 per file come prima. Il codice di accoppiamento è di 12 caratteri (alfabeto di 32 simboli, 60 bit di entropia, generato con RNG crittografico): serve a derivare le chiavi in sicurezza, non solo ad autenticare. Entrambe le parti devono usare la 3.2.0: un client o un ricevitore con il vecchio protocollo VMIG/1 (in chiaro) viene rifiutato con un messaggio esplicito, senza degradare in silenzio. In chiaro restano solo metadati di connessione: il magic `VMIG2`, il sale, l'esito `OK`/`NO` dell'autenticazione e le lunghezze dei frame (da cui un osservatore può stimare dimensione totale e tempi, non i contenuti). Il ricevitore accetta una sola connessione e le regole firewall sono temporanee. AES-GCM e TLS con certificato effimero sono stati scartati perché non disponibili o fragili su Windows PowerShell 5.1 (.NET Framework): AES-CBC+HMAC con le API classiche funziona identico su 5.1 e 7 ed è verificabile con test unitari.
- **Il pacchetto è riservato**: contiene password Wi-Fi in chiaro. Product key esclusa salvo `-IncludeProductKey`. Cancellalo a migrazione conclusa.
- **Pacchetti non fidati**: manifest, percorsi, registro, impostazioni e driver vengono validati; vengono installati solo driver INF referenziati da una stampante. I pacchetti di Printer Manager non sono intercambiabili con quelli Migration: importare solo pacchetti creati da sé o da tecnici di fiducia.
- **Backup pre-importazione (dalla 3.1.1):** prima di sovrascrivere file e registro, l'importazione crea `VMIG-Backup_<data>` nel profilo di destinazione con copia dei file che verranno sovrascritti, elenco di quelli nuovi ed export delle chiavi di registro toccate. Se lo snapshot fallisce, l'importazione si ferma. Per annullare: `VMMigration.CLI.ps1 -Action RestoreBackup -Package <cartella VMIG-Backup_*>`.

## Controllo software (dalla 3.2.0)
- **Inventario sul PC sorgente**: programmi installati da registro Uninstall (HKLM 64/32-bit e HKCU dell'utente) con nome, versione, editore e data; abbinamento best-effort agli id winget dall'export winget. L'inventario viaggia nel pacchetto come `Settings\software.json` (formato versionato) e in GUI/CLI si scelgono i programmi da trasferire: di default sono selezionati tutti tranne runtime (Visual C++, .NET, WebView2, DirectX, Java runtime), driver hardware e componenti di sistema (es. Microsoft Edge), che si reinstallano con Windows o con le applicazioni.
- **Controllo in importazione**: per ogni programma selezionato il PC di destinazione viene confrontato con la sorgente (abbinamento per id winget, poi per nome normalizzato; confronto versioni per segmenti numerici, con prerelease e formati sporchi gestiti; versioni non confrontabili marcate "da verificare a mano"). Esiti: già presente con la stessa versione (nessuna azione), assente (installabile via winget se abbinato, altrimenti da reinstallare a mano), presente con versione diversa: se la destinazione è più vecchia si può aggiornare, se è più nuova non viene mai fatto un downgrade automatico. Nessuna installazione avviene senza conferma esplicita (spunta GUI o `-InstallSoftware` in CLI); in quel caso l'installazione/aggiornamento avviene con `winget install/upgrade --silent`.
- **Rapporto**: l'import scrive `Logs\software-report.html` e `.json` con l'esito per programma (già presente, installato, aggiornato, saltato, da reinstallare a mano, versione diversa lasciata, da verificare) e lo include nel rapporto di importazione. Il controllo è disponibile anche da solo, senza migrazione: pulsante *Controlla software* in GUI, `-Action SoftwareCheck` in CLI (anche da un `software.json` esportato con `-Action SoftwareInventory`, livello Gratis). I pacchetti creati con versioni precedenti (solo `apps.json`) vengono letti in fallback.
- I programmi **non** vengono copiati "in place" come fa PCmover: vengono reinstallati con i loro installer (winget) o segnalati per la reinstallazione manuale; alcuni possono richiedere la riattivazione del produttore sul nuovo PC.

## Licenze e prezzi
VM Migration Suite è gratuita per valutare la migrazione e a pagamento per eseguirla. Le licenze sono file `.lic` firmati Ed25519 con verifica offline (stesso sistema di VM ClearCheck, stessa chiave: il bundle è un unico file valido per entrambi i prodotti), nessun server di attivazione, nessuna telefonata a casa.

| Livello | Prezzo (IVA inclusa) | Include |
|---------|----------------------|---------|
| **Gratis** | 0 € | Inventario software completo, controllo versioni sul PC di destinazione, rapporto di migrazione (simulazione). Nessun trasferimento effettivo. |
| **Casa** | 39,90 € una tantum | 1 migrazione completa (una coppia sorgente→destinazione): export con dati, trasferimento LAN/USB, import. Tentativi e re-import sullo stesso PC inclusi per 30 giorni dal primo import completamente riuscito e non vuoto; import parziale/fallito non consuma. |
| **Tecnico** | 99 €/anno | Migrazioni illimitate su PC diversi, aggiornamenti inclusi per il periodo di validità. |
| **Bundle Casa** (con VM ClearCheck Casa) | 59,90 € una tantum | ClearCheck Casa + Migration Casa (invece di 69,80 € separati). |
| **Bundle Tecnico** (con VM ClearCheck Tecnico) | 129 €/anno | ClearCheck Tecnico + Migration Tecnico (invece di 158 €/anno separati). |

Termini essenziali:
- La licenza Casa è **per trasferimento**: al primo import completato la suite registra localmente sul PC di destinazione (`%ProgramData%\VM Migration Suite\consumo.json`, record firmato con impronta SHA-256 del MachineGuid e data; nessun dato personale) il consumo della migrazione. Re-import sullo stesso PC entro 30 giorni sono inclusi; un secondo PC di destinazione o la finestra scaduta richiedono una nuova licenza Casa o la Tecnico. La verifica è offline e onesta: senza server non è inattaccabile, come per i concorrenti consumer.
- La licenza Tecnico scade alla data indicata nel `.lic`; alla scadenza la suite torna al livello Gratis (inventario, controllo e rapporto restano disponibili) finché non si importa un rinnovo.
- I file `.lic` si importano dalla GUI (*Importa licenza .lic*) o con `-Action ImportLicense`; vengono conservati in `%ProgramData%\VM Migration Suite\licenze\`. Livelli e prodotti sono dichiarati esplicitamente nel payload firmato: licenze senza livello o con valori sconosciuti vengono rifiutate, mai concesse per implicito.
- La migrazione reinstalla i programmi tramite installer/winget o li segnala: alcuni programmi possono richiedere la **riattivazione del produttore** sul nuovo PC (licenze legate alla macchina, es. Office retail, software con attivazione hardware). Le password nei browser/Outlook non sono migrabili per design di Windows (DPAPI).
- **Emissione licenze**: oggi manuale con `tools\New-MigLicense.ps1` (la chiave privata Ed25519 resta fuori dal repository; la suite contiene solo la chiave pubblica). In futuro la stessa emissione verrà agganciata al webhook Paddle già progettato per VM ClearCheck. Nota per il bundle: il payload dichiara `scadenza: null` per Casa; VM ClearCheck deve accettare la scadenza nulla nella sua verifica licenze (oggi si aspetta una data) prima di vendere il bundle Casa — in alternativa emettere Casa con scadenza `2099-12-31`.

## Stampanti e Outlook: come funzionano in v3.1
- **Stampanti locali/IP**: il pacchetto driver viene esportato dal PC di origine (`Settings\PrinterDrivers\`, via `pnputil /export-driver`) e reinstallato sul nuovo PC; porta IP e stampante vengono ricreate. USB/WSD: driver installato, la stampante si aggiunge al collegamento/rilevamento.
- **Stampanti condivise da server, predefinita, unità di rete**: sono *per utente*, quindi vengono collegate da `VMIG-PrimoAccesso.cmd` (RunOnce) **al primo accesso dell'utente di destinazione**, non durante l'importazione.
- **Outlook**: per default il profilo MAPI **non** viene importato (si corrompe con OST mancante e credenziali DPAPI del vecchio utente): al primo avvio Outlook ricrea il profilo con autodiscover; gli account da configurare sono in `Settings\outlook-accounts.json`. Firme, PST, completamento automatico (RoamCache), modelli e impostazioni vengono migrati. Spuntare "Importa anche il profilo Outlook" solo tra PC con la stessa versione di Office.

## Cosa NON viene migrato (per design di Windows)
- Password salvate in browser/Outlook/Credential Manager (DPAPI legata al vecchio account) → usare la sincronizzazione account o esportare dal browser prima.
- Programmi copiati "in place": la suite li reinstalla via winget (con conferma) o li segnala nel rapporto software; in alternativa `winget import -i Settings\winget.json --accept-package-agreements`.
- File OST di Outlook (si rigenerano), cache browser, Temp.
Per migrazioni che richiedono le impostazioni interne di applicazioni non coperte si può affiancare **USMT** (`scanstate /i:MigApp.xml`) o **Transwiz**; vedi `ANALISI-E-CONFRONTO.md`.

## Risoluzione problemi
| Sintomo | Causa / rimedio |
|---------|-----------------|
| "L'esecuzione di script è disabilitata nel sistema" | Versioni < 3.0.2: aggiornare. Per la CLI usare `Avvia-CLI.cmd` o `powershell -ExecutionPolicy Bypass -File`. |
| SmartScreen "PC protetto da Windows" / Defender segnala l'exe | Eseguibile non firmato (PS2EXE e' spesso un falso positivo). Click su *Ulteriori informazioni → Esegui comunque*, oppure firmare l'exe con un certificato code-signing (`signtool sign /fd SHA256 /a dist\VMMigrationSuite.exe`) e aggiungere un'esclusione Defender per la cartella di installazione. In alternativa usare `Avvia-GUI.cmd` dai sorgenti, che non passa da PS2EXE. |
| "Impossibile caricare l'hive" | L'utente sorgente ha ancora processi attivi: disconnetterlo (o esportare da un altro account admin / WinPE). |
| Nessun PC trovato con *Cerca in rete* | Reti diverse / VLAN / Wi-Fi guest con isolamento client: inserire l'IP a mano. Il ricevitore deve già essere *in ascolto*. |
| Codice rifiutato | Codice errato o scaduto: su *Ricevi* premere *Genera nuovo codice* e riavviare l'ascolto. Il codice è di 12 caratteri (`XXXX-XXXX-XXXX`): maiuscole/minuscole e trattini sono indifferenti. |
| "Usa una versione precedente (VMIG/1)" / client VMIG/1 rifiutato | L'altro PC ha una versione < 3.2.0: aggiornare entrambe le copie alla 3.2.0. Il vecchio protocollo in chiaro non viene più accettato. |
| "Richiede una licenza Casa o Tecnico" | Livello Gratis: inventario, controllo software e rapporto di migrazione sono disponibili; per il trasferimento importa il `.lic` (GUI: *Importa licenza .lic*; CLI: `-Action ImportLicense`). |
| "Licenza Casa già usata per un altro PC" / finestra scaduta | La migrazione Casa è stata consumata su un altro PC di destinazione, o sono passati più di 30 giorni dal primo import: serve una nuova Casa o la Tecnico. |
| Programma "da verificare a mano" nel rapporto software | Le versioni sorgente/destinazione non sono confrontabili automaticamente (formato non numerico): controlla la versione installata e aggiorna a mano se serve. |
| robocopy codice ≥ 8 | File bloccati o percorsi > 256 caratteri: vedere `Logs\robocopy.log`; rilanciare l'export (copia solo il mancante). |
| Impostazioni non visibili dopo import | Serve disconnessione/riconnessione dell'utente di destinazione (Explorer rilegge l'hive). |
| Stampanti IP non aggiunte | Driver assente sul nuovo PC: la porta viene creata; installare il driver e aggiungere la stampante. |

## Test
```powershell
.\Tests\Test-Syntax.ps1          # parser di tutti gli script + XAML
.\Tests\Test-Engine.Unit.ps1     # trasferimento LAN in loopback: hash, ripresa, codice errato (Windows)
.\Tests\Test-CanaleCifrato.ps1   # canale cifrato: frame, manomissione, replay, handshake, VMIG/1 rifiutato
.\Tests\Test-Software.ps1        # inventario da fixture, confronto versioni, decisioni di import
.\Tests\Test-Licenze.ps1         # Ed25519 (RFC 8032), licenze, livelli, consumo Casa
.\Tests\Test-Backup.ps1          # backup pre-importazione e ripristino
```
I test del canale cifrato esercitano handshake e protocollo veri su stream in memoria duplex, perché non tutti gli ambienti consentono socket TCP in loopback; il test loopback su socket reali resta `Test-Engine.Unit.ps1` (Windows/CI).

## Note di release 3.2.0 — anteprima
- **Non in vendita, non Latest stabile**: prova due PC veri ancora da eseguire.
- Sanificazione pacchetti/LAN, product key esclusa di default, consumo Casa solo a successo completo.
- **Trasferimento LAN cifrato (VMIG/2)**: AES-256-CBC + HMAC-SHA256 con chiavi da PBKDF2-HMAC-SHA256 (600.000 iterazioni) sul codice di accoppiamento, ora di 12 caratteri (60 bit). Il vecchio protocollo in chiaro VMIG/1 viene rifiutato con messaggio chiaro: aggiornare entrambe le copie.
- **Controllo software**: inventario versionato nel pacchetto con selezione dei programmi, confronto versioni in import (mai downgrade automatico), installazioni winget solo con conferma, rapporto software HTML/JSON. Controllo e inventario disponibili anche da soli (livello Gratis).
- **Licenze**: livelli Gratis/Casa/Tecnico con `.lic` Ed25519 offline (stesso sistema e stessa chiave di VM ClearCheck, bundle in un unico file). Casa = 1 migrazione con re-import sullo stesso PC per 30 giorni (consumo registrato localmente). Strumento di emissione in `tools\New-MigLicense.ps1`.
- **Rapporto di migrazione gratuito**: simulazione con stima dati e controllo software, senza trasferire nulla (GUI: *Rapporto di migrazione*; CLI: `-Action Report`).
