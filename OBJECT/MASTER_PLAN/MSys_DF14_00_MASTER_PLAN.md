# MSys_DF14 - Micro master plan: librerie DLL precaricate

## 1. Scopo

Mettere a disposizione degli utenti Access, in un unico punto facilmente raggiungibile, le **librerie di sistema di Access dal 2000 al 2011**, da precaricare quando il VBA si blocca per una libreria mancante o con versione sbagliata (riferimenti "MISSING" in *Strumenti > Riferimenti*).

Il micro-progetto contiene:
- la cartella `DLL_LIBRERIE\` con i file delle librerie (copiata dall'utente);
- il database `MDB\MSys_DF14.mdb` con la tabella di catalogo `Msys_DF14_Tbl01_DLL`;
- la form di elenco e la form master (menu di navigazione).

## 2. Menu navigabile

| Voce | Oggetto Access | Cosa fa |
|---|---|---|
| Gestione librerie | `Msys_DF14_Frm01_M01_GESTIONE_DLL` | Form master con tab control. Il tab *ELENCO LIBRERIE* incorpora l'elenco. |
| Elenco librerie | `Msys_DF14_Frm01_S01_ELENCO_DLL` | Elenco continuo delle librerie della tabella `Msys_DF14_Tbl01_DLL`. |
| Dati | `Msys_DF14_Tbl01_DLL` (tabella) | Un record per libreria: codice, nome, tipo, percorso, note. |

Il tab *NOTE* della master è previsto ma non ancora compilato (vedi sezione 6).

## 3. Librerie presenti oggi (`DLL_LIBRERIE\`)

Stato alla data di creazione: 15 file binari (DLL, OCX, TLB, OLB). I file di aiuto (`.CHM`, `.chw`, `.TXT`) non sono librerie e non entrano nel catalogo.

| Codice | File | Tipo | Percorso relativo | Note (da completare) |
|---|---|---|---|---|
| DF14_DLL_01 | comdlg32.dll | DLL | `DLL_LIBRERIE\comdlg32.dll` | Finestre comuni di Windows (apri/salva file) |
| DF14_DLL_02 | dao360.dll | DLL | `DLL_LIBRERIE\dao360.dll` | DAO 3.6, accesso dati ai database Jet/Access |
| DF14_DLL_03 | MSACC.OLB | OLB | `DLL_LIBRERIE\Office12\MSACC.OLB` | Libreria oggetti di Access (versione 12, Access 2007) |
| DF14_DLL_04 | msado15.dll | DLL | `DLL_LIBRERIE\msado15.dll` | ADO, accesso dati via OLE DB |
| DF14_DLL_05 | MSADO21.TLB | TLB | `DLL_LIBRERIE\MSADO21.TLB` | Libreria di tipi ADO 2.1 |
| DF14_DLL_06 | MSCOMCTL.OCX | OCX | `DLL_LIBRERIE\MSCOMCTL.OCX` | Controlli comuni (TreeView, ListView, ecc.) |
| DF14_DLL_07 | MSO.DLL | DLL | `DLL_LIBRERIE\MSO.DLL` | Componenti condivisi di Office (versione 12) |
| DF14_DLL_08 | MSO9.DLL | DLL | `DLL_LIBRERIE\MSO9.DLL` | Componenti condivisi di Office (versione 9) |
| DF14_DLL_09 | scrrun.dll | DLL | `DLL_LIBRERIE\scrrun.dll` | Scripting Runtime (FileSystemObject, Dictionary) |
| DF14_DLL_10 | VBACV10.DLL | DLL | `DLL_LIBRERIE\VBACV10.DLL` | Conversione VBA (versione 10) |
| DF14_DLL_11 | VBACV10D.DLL | DLL | `DLL_LIBRERIE\VBACV10D.DLL` | Conversione VBA (versione 10, debug) |
| DF14_DLL_12 | VBACV20.DLL | DLL | `DLL_LIBRERIE\VBACV20.DLL` | Conversione VBA (versione 20) |
| DF14_DLL_13 | VBE6.DLL | DLL | `DLL_LIBRERIE\VBE6.DLL` | Ambiente di sviluppo VBA 6 |
| DF14_DLL_14 | VBE6EXT.OLB | OLB | `DLL_LIBRERIE\VBE6EXT.OLB` | Estensibilita' dell'ambiente VBA 6 |
| DF14_DLL_15 | VBE6INTL.DLL | DLL | `DLL_LIBRERIE\1040\VBE6INTL.DLL` | Risorse internazionali VBA 6 (lingua 1040 = italiano) |

Le note sono provvisorie: vanno verificate sulla documentazione Microsoft prima di usarle come riferimento.

## 4. Regole di costruzione del catalogo

1. **Un record per libreria**, con codice univoco `DF14_DLL_NN` (indice `UQ_DF14_DLL_CODICE`).
2. **Percorso sempre relativo a `MSys_DF14\`** nella colonna `PERCORSO_s`, cosi' il progetto si puo' spostare senza riscrivere i dati.
3. **Tipo** (`TIPO_s`): DLL, OCX, TLB, OLB.
4. **Nessuna libreria copiata in altri progetti**: il riferimento si fa sempre a questa cartella.
5. **Versione Access da 2000 a 2011**: campo da aggiungere al catalogo (vedi sezione 6).

## 5. Regole del codice e modello di base

Le regole di costruzione del codice e del progetto base sono previste in `MSys_BASE_DEF_PROJECT`, ma **la cartella risulta vuota** alla data di questo documento. Finche' non vengono caricate, questo micro-progetto segue il modello delle altre form del progetto (tab control con sottoform di elenco).

## 6. Stato e cose da fare

| # | Attivita' | Stato |
|---|---|---|
| 1 | Database `MDB\MSys_DF14.mdb` con tabella `Msys_DF14_Tbl01_DLL` (15 righe) | Fatto |
| 2 | Form di elenco `Msys_DF14_Frm01_S01_ELENCO_DLL` | Fatto |
| 3 | Form master `Msys_DF14_Frm01_M01_GESTIONE_DLL` con tab e sottoform | Fatto (didascalia della pagina 1 non impostata) |
| 4 | Campo versione Access (2000, 2002, 2003, 2007, 2010, 2011) nel catalogo | Da fare |
| 5 | Compilazione del tab *NOTE* e delle didascalie delle pagine | Da fare |
| 6 | Copertura di tutte le librerie 2000-2011: oggi sono presenti 15 file, da verificare contro le versioni | Da verificare |
| 7 | Correzione della voce di `Msys_DF14_DLL_LIBRERIE` nel catalogo `Msys_TB99_LINK` (oggi punta a `MSys_DF13`) | Da fare |
| 8 | Caricamento delle regole in `MSys_BASE_DEF_PROJECT` | Da fare (cartella vuota) |

## 7. Oggetti del database (generato)

Questa sezione è riscritta automaticamente da `STRUMENTI\GENERA_MASTER_PLAN_GENERICO.ps1` (livello 1 di MSYS). Non modificarla a mano: le modifiche vanno nella Description dell'oggetto Access, poi si rigenera. Il resto del file si modifica normalmente.

<!-- GENERATO:INIZIO -->
Generato il 2026-12-08 18:41 da GENERA_MASTER_PLAN_GENERICO.ps1 (database: `MDB\MSys_DF14.mdb`).

| Tipo | Nome | Descrizione | Nota |
|---|---|---|---|
| Form | Msys_DF14_Frm01_M01_GESTIONE_DLL | MANCANTE |  |
| Form | Msys_DF14_Frm01_S01_ELENCO_DLL | MANCANTE |  |
| Tabella | Msys_DF14_Tbl01_DLL | MANCANTE | campi: 6 |

Oggetti totali: 3. Senza descrizione: 3. Nomi oltre 64 caratteri: 0.
<!-- GENERATO:FINE -->
