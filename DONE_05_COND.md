# DONE - COND (livello 05, condominio)

Cosa è fatto nel livello 05; le voci nuove in cima. Dove ripartire: `TODO_05_COND.md`.

## Database Access riordinati nei micro; MASTER con la regola dei nomi `P05_MAST_` (2026-12-17)
Richiesta dell'utente: riordinare tutti i `.mdb` copiati dal vecchio progetto `C:\CASA\CDM\GE_COND`, compreso il MASTER che stava a parte, con le regole generali (`97_REGOLE\NOMI.md`, `ACCESS.md`). Collegamenti tutti dentro il livello 05. Durante il lavoro l'utente ha precisato che il vecchio progetto aveva solo brevi aggiustamenti e va ripensato. Per questo **il MASTER è la base** e i vecchi database restano **fonti in sola lettura** (oggetti interni non rinominati: `TODO_05_COND.md`, punto 1).

**Salvataggio prima del lavoro:** `SALVATAGGI\05_COND_MDB_Backup\05_COND_MDB_Backup_2026_12_17\` (16 file com'erano, con impronte uguali agli originali).

**Cartelle e file** (regola `<NN>_<MICR>_<NOME>`). `05_GRD` diventa `05_GIUR`, `05_TAB` diventa `05_MILL` (il micro Millesimi del catalogo). `05_BILA` è nuova, con la copia di `GE_COND\BIL\BIL.mdb`.

| Micro | File | Era (nel livello) | Originale in `GE_COND` |
|---|---|---|---|
| ANAG | `05_ANAG_DATI.mdb`, `05_ANAG_GESTIONE.mdb` | `ANAGR.mdb`, `GE_ANAGR.mdb` | `ANAGR\MDB\` |
| BILA | `05_BILA_BILANCIO.mdb` | (nuovo) | `BIL\BIL.mdb` |
| CONS | `05_CONS_CONSUNTIVO.mdb` | `05_CONS.mdb` | `CONS\CONS.mdb` |
| GIUR | `05_GIUR_DATI.mdb`, `05_GIUR_GESTIONE.mdb` | `05_GIUR.mdb`, `GE_05_GIUR.mdb` | `GIUR\MDB\TB01_GIUR.mdb`, `GIUR.mdb` |
| MAST | `05_MAST_DATI.accdb` (back-end), `05_MAST_GESTIONE.accdb` (front-end) | `05_MAST.accdb`, `05_DATI.accdb` (**nomi scambiati**: `05_DATI` era il front-end) | `MASTER\MASTER_DATI.accdb`, `MASTER.accdb` |
| MILL | `05_MILL_TB01`...`TB06.mdb`, `05_MILL_GESTIONE.mdb` | `05_TAB5,4,3,2,1,6.mdb` (**numeri invertiti**), `GE_TBM.mdb` | `TABELLE\TB01`...`TB06_MILL.mdb`, `GE_TABELLE_MILL.mdb` |
| PREV | `05_PREV_PREVENTIVO.mdb` | `PREV.mdb` | `PREV\PREV.mdb` |

**Collegamenti dentro il livello 05:** nuovo strumento `BAT\RICOLLEGA_MDB.ps1` (navigatore `K` 6; regola in `97_REGOLE\ACCESS.md`). Per ogni tabella collegata cerca il database del macro in cui la tabella è locale; se ce ne sono più d'uno decide l'indizio nel percorso vecchio, poi il nome del file più simile. Risultato: **341 collegamenti** ricollegati e tutti apribili, 0 fuori dal livello, **54 tolti** perché già rotti negli originali (elenco nel log `LOG\RICOLLEGA_MDB\RIC_2026-12-17_17-37-58_LOG.txt`). La seconda passata non trova niente da cambiare.
- Importate in `05_GIUR_DATI.mdb` (proprietario dentro il 05) 4 tabelle che stavano fuori: `UTIL_TB09_ATTI` (21 righe) e `UTIL_Tb02_ATTIVITA` (45) da `GE_COND\UTILIT\UTIL.mdb`, che non si porta; `GEST_Tb01_N01_PARAM_OGGETTI` (619) e `..._TMP` (1) da `C:\CASA\LTT\LTT\UTILTT\UTILTT.mdb`, del macro LTT: un macro non usa un altro macro.
- Alias: `GIUR_Tb03_PARAMETRI_GESTIONE` → `GIUR_Tb03_utile_01` e `GIUR_Tb04_CONDOMINI_ATTIVI` → `GIUR_Tb04_utile_02` (stessi campi e dati, rinominate nel vecchio GIUR); `TB06_MILL_RIMESSA` → `TB06_RIMESSA` (da verificare, TODO punto 2).

**MASTER (micro `MAST`):** il generatore è entrato in git, in `05_MAST\SRC\`, copiato da `GE_COND\MASTER\SRC` (senza i log). Ha avuto 3 cambiamenti:
- **Nomi** cambiati alla fonte, per parola intera, nei `.bas` e negli script. I moduli e i loro file si chiamano `P05_MAST_TB00_Mdl_01_CORE`, `_02_COSTRUZIONE`, `_03_COLLAUDO`.
- **Percorsi** del livello 05: back-end `05_MAST_DATI.accdb` (`BE_NOME`), fonti della migrazione nei micro del 05.
- **Log** in `05_COND\LOG\MAST\`: si aggiungono invece di essere cancellati (regola d'oro 7).

Nuovo passo `Descrizioni` del generatore: la Description di ogni oggetto, ricavata dal nome (`NOMI.md`, sezione 5); il back-end ha la sua. Il README è diventato `05_MAST\README_MAST.MD`.
- Back-end: 12 tabelle rinominate sul posto con DAO, righe identiche a prima (6, 24, 60, 232, 247, 14, 927, 62, 27, 316, 48, 5894), 16 relazioni che seguono i nomi.
- Front-end rigenerato con `02_CREA_FRONTEND.ps1 -Test`: **costruzione completata, collaudo OK**. Il vecchio è in `05_MAST_GESTIONE_BAK_20261217_174151.accdb`. Nello script `AutomationSecurity = 1`: senza, il Centro protezione blocca il VBA della sessione automatica.
- Scanner (`BAT\SCANNER_MDB.ps1`, ora accetta anche `.accdb`): front-end **103 oggetti, 103 conformi**; back-end **12 su 12 conformi** (1 avviso: il file non è nella colonna `DatabaseAccess`, TODO punto 6). Inventari in `03_CODICI\OGGETTI\OGGETTI_05_MAST_*.csv`.
- Prova della migrazione su una copia in `%TEMP%` (fonti copiate, back-end vero non toccato): `01_CREA_BACKEND.ps1` e `03_CARICA_ACQUA.ps1` funzionano con i nomi nuovi. Righe uguali al back-end vero in tutte le tabelle tranne `TB12_RIPARTO`, che la migrazione lascia vuota (il riparto lo calcola il master).
- **Non provate a video** le maschere e le stampe (TODO, ATTIVE).

**Catalogo:** nuove righe `MAST`, `GIUR`, `PREV`, `CONS` (PROPOSTO, senza crate Rust finché non servono); `DatabaseAccess` compilato per ANAG, BILA, MILL e le nuove. Rigenerati raccordi (`CODICI_<COD>.MD` nei micro), `03_CODICI.mdb` (26 righe) e master plan. `CONTROLLA_LIVELLI`: 0 errori, 8 avvisi attesi (micro proposti senza `Cargo.toml`, `DF01` senza cartella). Collaudo Rust: fmt, clippy e test verdi.

Corrispondenza dei nomi del MASTER (prima → dopo):

| Tipo | Prima | Dopo |
|---|---|---|
| Tbl | `MS_T00_PARAMETRI` | `P05_MAST_TB13_PARAMETRI` |
| Tbl | `MS_T01_CONDOMINI` | `P05_MAST_TB01_CONDOMINI` |
| Tbl | `MS_T02_ESERCIZI` | `P05_MAST_TB02_ESERCIZI` |
| Tbl | `MS_T03_SOGGETTI` | `P05_MAST_TB03_SOGGETTI` |
| Tbl | `MS_T04_UNITA` | `P05_MAST_TB04_UNITA` |
| Tbl | `MS_T05_TITOLARITA` | `P05_MAST_TB05_TITOLARITA` |
| Tbl | `MS_T06_TABELLE_MILL` | `P05_MAST_TB06_TABELLE_MILL` |
| Tbl | `MS_T07_MILLESIMI` | `P05_MAST_TB07_MILLESIMI` |
| Tbl | `MS_T08_PIANO_CONTI` | `P05_MAST_TB08_PIANO_CONTI` |
| Tbl | `MS_T09_PREVENTIVO` | `P05_MAST_TB09_PREVENTIVO` |
| Tbl | `MS_T10_MASTRO` | `P05_MAST_TB10_MASTRO` |
| Tbl | `MS_T11_SALDI_INIZIALI` | `P05_MAST_TB11_SALDI_INIZIALI` |
| Tbl | `MS_T12_RIPARTO` | `P05_MAST_TB12_RIPARTO` |
| Frm | `F00_MENU` | `P05_MAST_TB00_Frm_01_MENU` |
| Frm | `F05_PROSPETTO_MILL` | `P05_MAST_TB00_Frm_02_PROSPETTO_MILL` |
| Frm | `F08_RIPARTO` | `P05_MAST_TB00_Frm_03_RIPARTO` |
| Frm | `F01_CONDOMINI` | `P05_MAST_TB01_Frm_01_CONDOMINI` |
| QrySlc | `Q00_CONDOMINI` | `P05_MAST_TB01_QrySlc_01_CONDOMINI` |
| Frm | `F01S_ESERCIZI` | `P05_MAST_TB02_Frm_01_SUB_ESERCIZI` |
| QrySlc | `Q00_ESERCIZI_COND` | `P05_MAST_TB02_QrySlc_01_ESERCIZI_COND` |
| Frm | `F02_SOGGETTI` | `P05_MAST_TB03_Frm_01_SOGGETTI` |
| Frm | `F10_SCHEDA_PROPRIETARIO` | `P05_MAST_TB03_Frm_02_SCHEDA_PROPRIETARIO` |
| QrySlc | `Q00_SOGGETTI` | `P05_MAST_TB03_QrySlc_01_SOGGETTI` |
| QrySlc | `Q00_SOGG_COND` | `P05_MAST_TB03_QrySlc_02_SOGG_COND` |
| QrySlc | `Q10_SOGG_COND` | `P05_MAST_TB03_QrySlc_03_SOGG_COND` |
| QrySlc | `QR01_ANAGRAFICA` | `P05_MAST_TB03_QrySlc_04_ANAGRAFICA_STAMPA` |
| Rpt | `R01_ANAGRAFICA` | `P05_MAST_TB03_Rpt_01_ANAGRAFICA` |
| Frm | `F03_UNITA` | `P05_MAST_TB04_Frm_01_UNITA` |
| QrySlc | `Q00_UNITA_ALL` | `P05_MAST_TB04_QrySlc_01_UNITA_ALL` |
| QrySlc | `Q00_UNITA_COND` | `P05_MAST_TB04_QrySlc_02_UNITA_COND` |
| QrySlc | `Q01_UNITA_COND` | `P05_MAST_TB04_QrySlc_03_UNITA_COND` |
| QrySlc | `Q03_MILL_UNITA_XTAB` | `P05_MAST_TB04_QrySlc_04_MILL_UNITA_XTAB` |
| Frm | `F02S_TITOLARITA` | `P05_MAST_TB05_Frm_01_SUB_TITOLARITA` |
| Frm | `F03S_TITOLARI` | `P05_MAST_TB05_Frm_02_SUB_TITOLARI` |
| Frm | `F10S_TIT` | `P05_MAST_TB05_Frm_03_SUB_TIT` |
| QrySlc | `Q01_TIT_ALL` | `P05_MAST_TB05_QrySlc_01_TIT_ALL` |
| QrySlc | `Q02_PROPR_PERIODO` | `P05_MAST_TB05_QrySlc_02_PROPR_PERIODO` |
| QrySlc | `Q02_TIT_ATTIVE` | `P05_MAST_TB05_QrySlc_03_TIT_ATTIVE` |
| QrySlc | `Q03_MILL_SOGG_DETT` | `P05_MAST_TB05_QrySlc_04_MILL_SOGG_DETT` |
| QrySlc | `Q03_MILL_SOGG_TAB` | `P05_MAST_TB05_QrySlc_05_MILL_SOGG_TAB` |
| QrySlc | `Q03_MILL_XTAB` | `P05_MAST_TB05_QrySlc_06_MILL_XTAB` |
| QrySlc | `Q10_MILL_XTAB_TOT` | `P05_MAST_TB05_QrySlc_07_MILL_XTAB_TOT` |
| QrySlc | `Q10_MILL_XTAB_UNITA` | `P05_MAST_TB05_QrySlc_08_MILL_XTAB_UNITA` |
| QrySlc | `Q10_TIT_SOGG` | `P05_MAST_TB05_QrySlc_09_TIT_SOGG` |
| Rpt | `R03S_TOT_TABELLE` | `P05_MAST_TB05_Rpt_01_SUB_TOT_TABELLE` |
| Rpt | `R03_PROPRIETARI_MILLESIMI` | `P05_MAST_TB05_Rpt_02_PROPRIETARI_MILLESIMI` |
| Frm | `F04S_QUADR` | `P05_MAST_TB06_Frm_01_SUB_QUADR` |
| Frm | `F04_TABELLE` | `P05_MAST_TB06_Frm_02_TABELLE` |
| QrySlc | `Q00_TABELLE_COND` | `P05_MAST_TB06_QrySlc_01_TABELLE_COND` |
| QrySlc | `Q01_TAB_COND` | `P05_MAST_TB06_QrySlc_02_TAB_COND` |
| QrySlc | `Q04_QUADRATURA_TAB` | `P05_MAST_TB06_QrySlc_03_QUADRATURA_TAB` |
| QrySlc | `QR02_TABELLE` | `P05_MAST_TB06_QrySlc_04_TABELLE_STAMPA` |
| Rpt | `R02_TABELLE_MILLESIMALI` | `P05_MAST_TB06_Rpt_01_TABELLE_MILLESIMALI` |
| Frm | `F03S_MILLESIMI` | `P05_MAST_TB07_Frm_01_SUB_MILLESIMI` |
| Frm | `F04S_MILL` | `P05_MAST_TB07_Frm_02_SUB_MILL` |
| QrySlc | `Q04_MILL_TAB` | `P05_MAST_TB07_QrySlc_01_MILL_TAB` |
| QrySlc | `Q04_UNITA_SENZA_PROPR` | `P05_MAST_TB07_QrySlc_02_UNITA_SENZA_PROPR` |
| Frm | `F06_PIANO_CONTI` | `P05_MAST_TB08_Frm_01_PIANO_CONTI` |
| Frm | `F11_CONSUNTIVO` | `P05_MAST_TB08_Frm_02_CONSUNTIVO` |
| QrySlc | `Q00_CONTI_ESER` | `P05_MAST_TB08_QrySlc_01_CONTI_ESER` |
| QrySlc | `Q00_CONTI_SPESA` | `P05_MAST_TB08_QrySlc_02_CONTI_SPESA` |
| QrySlc | `Q06_PIANO` | `P05_MAST_TB08_QrySlc_03_PIANO` |
| QrySlc | `Q07_CONSUNTIVO_CONTI` | `P05_MAST_TB08_QrySlc_04_CONSUNTIVO_CONTI` |
| Rpt | `R08_CONSUNTIVO` | `P05_MAST_TB08_Rpt_01_CONSUNTIVO` |
| Frm | `F07S_TOT_TAB` | `P05_MAST_TB09_Frm_01_SUB_TOT_TAB` |
| Frm | `F07_PREVENTIVO` | `P05_MAST_TB09_Frm_02_PREVENTIVO` |
| QrySlc | `Q05_PREVENTIVO` | `P05_MAST_TB09_QrySlc_01_PREVENTIVO` |
| QrySlc | `Q05_PREV_STAMPA` | `P05_MAST_TB09_QrySlc_02_PREV_STAMPA` |
| QrySlc | `Q05_PREV_TOT_TAB` | `P05_MAST_TB09_QrySlc_03_PREV_TOT_TAB` |
| QrySlc | `Q07A_PREV_CONTO` | `P05_MAST_TB09_QrySlc_04_PREV_CONTO` |
| Rpt | `R04S_TOT_TABELLE` | `P05_MAST_TB09_Rpt_01_SUB_TOT_TABELLE` |
| Rpt | `R04_PREVENTIVO` | `P05_MAST_TB09_Rpt_02_PREVENTIVO` |
| Frm | `F09_MASTRO` | `P05_MAST_TB10_Frm_01_MASTRO` |
| Frm | `F10S_VERS` | `P05_MAST_TB10_Frm_02_SUB_VERS` |
| QrySlc | `Q06_MASTRO` | `P05_MAST_TB10_QrySlc_01_MASTRO` |
| QrySlc | `Q06_MASTRO_STAMPA` | `P05_MAST_TB10_QrySlc_02_MASTRO_STAMPA` |
| QrySlc | `Q07B_MASTRO_CONTO` | `P05_MAST_TB10_QrySlc_03_MASTRO_CONTO` |
| QrySlc | `Q09_VERSAMENTI` | `P05_MAST_TB10_QrySlc_04_VERSAMENTI` |
| QrySlc | `Q10_VERS_SOGG` | `P05_MAST_TB10_QrySlc_05_VERS_SOGG` |
| Rpt | `R06_GIORNALE` | `P05_MAST_TB10_Rpt_01_GIORNALE` |
| Rpt | `R07_MASTRO` | `P05_MAST_TB10_Rpt_02_MASTRO` |
| Frm | `F10S_SIT` | `P05_MAST_TB11_Frm_01_SUB_SIT` |
| Frm | `F12_SITUAZIONE` | `P05_MAST_TB11_Frm_02_SITUAZIONE` |
| QrySlc | `Q09_SITUAZIONE` | `P05_MAST_TB11_QrySlc_01_SITUAZIONE` |
| QrySlc | `Q09_SIT_UNION` | `P05_MAST_TB11_QrySlc_02_SIT_UNION` |
| QrySlc | `Q10_SIT_SOGG` | `P05_MAST_TB11_QrySlc_03_SIT_SOGG` |
| Rpt | `R10_SITUAZIONE` | `P05_MAST_TB11_Rpt_01_SITUAZIONE` |
| Frm | `F10S_RIP_C` | `P05_MAST_TB12_Frm_01_SUB_RIP_C` |
| Frm | `F10S_RIP_P` | `P05_MAST_TB12_Frm_02_SUB_RIP_P` |
| QrySlc | `Q08_RIPARTO_DETT` | `P05_MAST_TB12_QrySlc_01_RIPARTO_DETT` |
| QrySlc | `Q08_RIP_ELENCO` | `P05_MAST_TB12_QrySlc_02_RIP_ELENCO` |
| QrySlc | `Q08_RIP_QUADRATURA` | `P05_MAST_TB12_QrySlc_03_RIP_QUADRATURA` |
| QrySlc | `Q08_RIP_SEL` | `P05_MAST_TB12_QrySlc_04_RIP_SEL` |
| QrySlc | `Q08_RIP_SOGG_CONTO` | `P05_MAST_TB12_QrySlc_05_RIP_SOGG_CONTO` |
| QrySlc | `Q08_RIP_XTAB` | `P05_MAST_TB12_QrySlc_06_RIP_XTAB` |
| QrySlc | `Q10_RIP_C_SOGG` | `P05_MAST_TB12_QrySlc_07_RIP_C_SOGG` |
| QrySlc | `Q10_RIP_P_SOGG` | `P05_MAST_TB12_QrySlc_08_RIP_P_SOGG` |
| QrySlc | `QR05_RIP_P` | `P05_MAST_TB12_QrySlc_09_RIP_P_STAMPA` |
| QrySlc | `QR09_RIP_C` | `P05_MAST_TB12_QrySlc_10_RIP_C_STAMPA` |
| Rpt | `R05_RIPARTO_PREVENTIVO` | `P05_MAST_TB12_Rpt_01_RIPARTO_PREVENTIVO` |
| Rpt | `R09_RIPARTO_CONSUNTIVO` | `P05_MAST_TB12_Rpt_02_RIPARTO_CONSUNTIVO` |
| Mdl | `mdl_MS_Core` | `P05_MAST_TB00_Mdl_01_CORE` |
| Mdl | `mdl_MS_Build` | `P05_MAST_TB00_Mdl_02_COSTRUZIONE` |
| Mdl | `mdl_MS_Test` | `P05_MAST_TB00_Mdl_03_COLLAUDO` |

## Livello creato (2026-12-12)
- Creato dal modello `02_BASE\TEMPLATE_MICRO` (`BAT\NUOVO_MICRO.ps1`), crate `cond`.
