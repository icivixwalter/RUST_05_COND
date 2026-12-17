# README_MAST - MASTER condominio (multicondominio / multianno)

Micro `05_COND\05_MAST` (codice `MAST`, livello 05). È il progetto Access del condominio **ripensato**: un back-end con i dati normalizzati e un front-end **generato da codice**. I vecchi database del livello (`05_ANAG`, `05_GIUR`, `05_PREV`, `05_CONS`, `05_MILL`, `05_BILA`) erano piccoli aggiustamenti successivi: restano come **fonti in sola lettura** della migrazione. Regole dei nomi: `97_REGOLE\NOMI.md` (prefisso `P05_MAST_`); Access: `97_REGOLE\ACCESS.md`. Cosa resta da fare: `TODO_05_COND.md`.

| File | Contenuto |
|---|---|
| `MDB\05_MAST_GESTIONE.accdb` | **Front-end**: maschere, query, stampe, codice VBA. Aprire questo (si apre la maschera `P05_MAST_TB00_Frm_01_MENU`). |
| `MDB\05_MAST_DATI.accdb` | **Back-end**: tutti i dati (tabelle `P05_MAST_TB01_CONDOMINI` … `P05_MAST_TB12_RIPARTO`). |
| `SRC\01_CREA_BACKEND.ps1` | Crea lo schema e **migra** i dati dai vecchi database del livello (`05_ANAG_DATI`, `05_GIUR_DATI`, `05_PREV_PREVENTIVO`, `05_CONS_CONSUNTIVO`). |
| `SRC\02_CREA_FRONTEND.ps1` | Genera il front-end (query, maschere e report sono creati da codice); con `-Test` esegue anche il collaudo `P05_MAST_TB00_Mdl_03_COLLAUDO`. |
| `SRC\03_CARICA_ACQUA.ps1` | Ricarica la tabella a consumo T_IDR di Le Torri da `SRC\DATI\LETORRI_ACQUA_2023.csv`. Tocca solo T_IDR. |
| `SRC\P05_MAST_TB00_Mdl_01_CORE.bas` | Logica: parametri, riparti, attivazione e chiusura dell'esercizio. |
| `SRC\P05_MAST_TB00_Mdl_02_COSTRUZIONE.bas` | Generatore di query, maschere, report e delle loro Description (rigenerabile). |
| `05_COND\LOG\MAST\` | Log degli script (`migrazione.log`, `frontend.log`, `acqua.log`, `test.log`): si aggiungono, non si cancellano; fuori da git. |

I sorgenti (`SRC`) sono in git; i database (`MDB`) no. Il front-end all'apertura si ricollega da solo a `05_MAST_DATI.accdb` **nella stessa cartella** (`BE_NOME` in `P05_MAST_TB00_Mdl_01_CORE`).
I vecchi database **non vengono modificati**: sono usati solo in lettura per la migrazione.

**Nomi (dal 2026-12-17):** tabelle `P05_MAST_TB<NN>_<NOME>` (`TB13_PARAMETRI` è la tabella locale del front-end, prima `MS_T00`); query, maschere, report `P05_MAST_TB<NN>_<Tipo>_<NN>_<NOME>`, dove `TB<NN>` è la tabella di cui l'oggetto lavora i dati (`TB00` = non legato a una tabella: menu, moduli); le sottomaschere hanno `SUB_` nel nome. Corrispondenza con i nomi di prima (`MS_Tnn`, `Qnn_`, `Fnn`, `Rnn`, `mdl_MS_`): `DONE_05_COND.md`.

> Attenzione: rieseguire `01_CREA_BACKEND.ps1` **ricrea i dati da zero** a partire dai vecchi archivi. Il back-end precedente viene rinominato `05_MAST_DATI_BAK_<data>.accdb`, ma quanto inserito nel MASTER andrebbe perso. Dopo l'avvio dell'uso reale va rieseguito solo `02_CREA_FRONTEND.ps1`, che rigenera l'interfaccia senza toccare i dati.

## Modello dati (back-end)

```
P05_MAST_TB01_CONDOMINI ──< P05_MAST_TB02_ESERCIZI (anno, date, STATO) ──< P05_MAST_TB08_PIANO_CONTI (per anno) ──< P05_MAST_TB09_PREVENTIVO
        │                     │                                      │
        │                     ├──< P05_MAST_TB10_MASTRO (movimenti) >───────┘
        │                     ├──< P05_MAST_TB11_SALDI_INIZIALI (per condomino)
        │                     └──< P05_MAST_TB12_RIPARTO (P=preventivo, C=consuntivo)
        ├──< P05_MAST_TB04_UNITA ──< P05_MAST_TB05_TITOLARITA >── P05_MAST_TB03_SOGGETTI (anagrafica MASTER di tutti i proprietari)
        │          │            (ruolo, quota %, DATA_INGRESSO, DATA_USCITA)
        └──< P05_MAST_TB06_TABELLE_MILL ──< P05_MAST_TB07_MILLESIMI >── P05_MAST_TB04_UNITA
              (una GENERALE + speciali)
```

* **Anagrafica MASTER** (`P05_MAST_TB03_SOGGETTI`): ogni persona o società compare una sola volta, anche se possiede immobili in più condomini.
* **Ingresso / uscita** (`P05_MAST_TB05_TITOLARITA`): chi possiede quale unità e da quando a quando (proprietario, usufruttuario, conduttore, con quota %). Un passaggio di proprietà si registra chiudendo la riga del venditore (`DATA_USCITA`) e aprendo quella dell'acquirente (`DATA_INGRESSO`).
* **Millesimi per tabella e per condominio**: ogni condominio ha la sua tabella **GENERALE** (guida la proprietà e dà il *totale generale*) e le sue tabelle **SPECIALI** (scale, torri, box…). Le speciali si raccordano ai proprietari tramite le stesse unità.
* **Piano dei conti per anno** (`P05_MAST_TB08_PIANO_CONTI`): ogni conto ha un tipo (U = spesa da ripartire, E = entrate/quote, F = finanziario) e una **tabella di riparto**.

## Ciclo di vita dell'esercizio

```
PREVENTIVO ──(Approva e attiva)──> ATTIVO ──(Chiudi esercizio)──> CHIUSO
 piano dei conti                    mastro aperto                  consuntivo + riparto consuntivo
 preventivo                         registrazioni                  saldi → esercizio successivo
 riparto preventivo
```

1. **Piano dei conti** dell'anno (copiabile da un altro esercizio, anche di un altro condominio: le tabelle sono rimappate per codice).
2. **Preventivo**: righe per conto. Il riparto segue la tabella del conto.
3. **Calcola riparto preventivo**: importo × millesimi / totale della tabella × frazione di possesso. La frazione tiene conto dei giorni di possesso nell'esercizio (pro rata temporis) e della quota %.
4. **Approva e attiva**: l'esercizio passa ad ATTIVO, il preventivo si blocca e si apre il **mastro**.
5. **Mastro**: registrazioni con data, conto, entrate e uscite. Sui conti E si indica il condomino, così i versamenti finiscono nella sua situazione.
6. **Consuntivo**: per ogni conto, preventivo, mastro e scostamento. Il **riparto consuntivo** reparte le spese effettive.
7. **Chiudi esercizio**: calcola il riparto consuntivo e crea l'anno successivo, se manca, copiando il piano dei conti e il preventivo. Riporta poi i **saldi finali** (saldo iniziale + quota consuntivo − versato) come saldi iniziali e mette l'esercizio in stato CHIUSO (sola lettura). Il pulsante *Riapri esercizio* annulla lo stato.

Convenzione: **saldo positivo = debito del condomino**, negativo = credito.

## Maschere (menu `P05_MAST_TB00_Frm_01_MENU`)

| Maschera | Uso |
|---|---|
| `P05_MAST_TB01_Frm_01_CONDOMINI` Condomini ed esercizi | dati del condominio e anni di gestione |
| `P05_MAST_TB03_Frm_01_SOGGETTI` Anagrafica MASTER soggetti | tutti i proprietari e conduttori, con le loro proprietà in tutti i condomini |
| `P05_MAST_TB04_Frm_01_UNITA` Unità immobiliari | unità, titolari (ingresso/uscita) e millesimi per tabella |
| `P05_MAST_TB06_Frm_02_TABELLE` Tabelle millesimali | tabelle con millesimi per unità, totale e **quadratura** (OK / DA VERIFICARE / VUOTA) |
| `P05_MAST_TB00_Frm_02_PROSPETTO_MILL` Prospetto millesimi | proprietari × tabelle con **totale generale**; unità × tabelle |
| **`P05_MAST_TB03_Frm_02_SCHEDA_PROPRIETARIO` Scheda proprietario** | il proprietario con le sue proprietà, i millesimi per tabella e il totale generale, il riparto preventivo, i versamenti del mastro, il riparto consuntivo e la situazione |
| `P05_MAST_TB08_Frm_01_PIANO_CONTI` Piano dei conti | conti dell'anno con la tabella di riparto |
| `P05_MAST_TB09_Frm_02_PREVENTIVO` Preventivo | righe di preventivo, totali per tabella, calcolo del riparto, approvazione |
| `P05_MAST_TB00_Frm_03_RIPARTO` Riparto | condomini × tabelle, dettaglio e quadratura per conto (preventivo o consuntivo) |
| `P05_MAST_TB10_Frm_01_MASTRO` Mastro | registrazioni, filtro per conto e totali |
| `P05_MAST_TB08_Frm_02_CONSUNTIVO` Consuntivo | preventivo e mastro per conto, riparto consuntivo, chiusura |
| `P05_MAST_TB11_Frm_02_SITUAZIONE` Situazione condomini | saldo iniziale, quote, rata, versato e saldi |

## Stampe

`P05_MAST_TB03_Rpt_01_ANAGRAFICA` Anagrafica proprietari · `P05_MAST_TB06_Rpt_01_TABELLE_MILLESIMALI` Tabelle millesimali · `P05_MAST_TB05_Rpt_02_PROPRIETARI_MILLESIMI` Proprietari: millesimi per tabella e totale generale · `P05_MAST_TB09_Rpt_02_PREVENTIVO` Preventivo (con riepilogo per tabella) · `P05_MAST_TB12_Rpt_01_RIPARTO_PREVENTIVO` Riparto preventivo per condomino (con rata e saldo) · `P05_MAST_TB10_Rpt_01_GIORNALE` Giornale di cassa · `P05_MAST_TB10_Rpt_02_MASTRO` Mastro per conto · `P05_MAST_TB08_Rpt_01_CONSUNTIVO` Consuntivo · `P05_MAST_TB12_Rpt_02_RIPARTO_CONSUNTIVO` Riparto consuntivo per condomino · `P05_MAST_TB11_Rpt_01_SITUAZIONE` Situazione condomini.

## Dati migrati e punti da verificare

* **Condomini**: 6, da `GIUR_Tb01_PARAMETRI_CONDOMINIO`. Il codice `LaQuercia` dell'anagrafica è stato unificato in `LAQUERCIA`. La denominazione di FANT66 è stata corretta.
* **Esercizi**: storici da `GIUR_Tb02_PARAMETRI_GENERALI` (CHIUSO se precedenti al 2022), più LETORRI 2022 (ATTIVO, con il mastro) e LETORRI 2023 (PREVENTIVO).
* **Le Torri**:
  * unità e proprietari presi da `LeTorri_Tb01_RipartoConsuntivo`;
  * conduttori presi da `ANAGR_Tb03_LOCAZIONI`;
  * tabelle millesimali: per ogni tabella è stata scelta la fonte più completa (riparto consuntivo oppure `LeTorri_Tb10_MILLESIMI_PREV_2023`). I valori palesemente errati (es. 3936 invece di 3,936) sono stati sostituiti.
* **Tabelle da verificare** (si vedono in `P05_MAST_TB06_Frm_02_TABELLE`): T02A somma 986,01, T03A 762,74, T03B 749,05. Il riparto divide sempre per il totale effettivo della tabella, quindi la spesa è ripartita al 100%. Se però mancano unità, la loro quota finisce a carico delle altre.
* **T_IDR – servizio idrico (a consumo)**: ricavata dagli elaborati firmati dall'amministratore, «SERVIZIO IDRICO INTEGRATO consumi 2023» e «SCHEMA LETTURA ACQUA Torre A / Torre B» (cartella `LeTorri\2024\ASSEMBLEA_ORDINARIA\2024_04_18_ASSEMBLEA_ORDINARIA`). I dati sono trascritti in `SRC\DATI\LETORRI_ACQUA_2023.csv`: 100 utenze, 3.513 m³ (pari ai consumi fatturati da AEA). Il peso di ogni unità è quanto addebitato all'utenza: quota fissa di 167,48 € più m³ × 1,3854 €, **esclusi gli interessi di mora**, che sono un addebito personale. Le utenze B202/B203, B310/B311 e B314/B315 sono sommate nelle unità accorpate del MASTER; le unità «_bis» non hanno contatore e restano a 0. Per un nuovo anno basta aggiornare il CSV e rilanciare `03_CARICA_ACQUA.ps1`. La stessa tabella vale anche per il consuntivo 2022, perché quelle letture (mail AEA del 22/04/2023) non sono in formato leggibile.
* **La Quercia**: un'unità per proprietario, con i millesimi totali dell'anagrafica (totale 1000).
* **Piano dei conti** 2022/2023 di Le Torri: costruito sui codici del mastro dell'amministratore (1 Assicurazione, 5 Banca, 14A Energia Torre A, … 42/43/44 quote). Ogni conto ha la sua tabella.
* **Preventivo 2023**: 27 righe, 198.452,30 €.
* **Mastro 2022**: 316 movimenti. La colonna entrata/uscita è stata ricavata dal tipo del conto, perché il vecchio archivio riportava lo stesso importo in entrambe le colonne. 117 versamenti sono stati collegati al condomino leggendo "Sub NNN" dalla descrizione.
* **Saldi iniziali 2023**: presi da `PREV_TB25_RIPARTO_PREV_MATTEI_2023.RIPART_SAL_GEST_2022_dbl`, con il **segno invertito**: nella fonte il negativo indicava il debito, come mostrano i versamenti «quote residue precedenti» di pari importo. Il totale dei debiti pregressi è di 425.293,55 €. Se si chiude il 2022 dal MASTER, questi saldi vengono sostituiti da quelli calcolati.
