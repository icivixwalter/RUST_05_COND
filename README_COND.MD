# README_COND - Condominio multigestione (livello 05)

Scopo: gestire più condomini e più anni (anagrafica dei proprietari, unità, millesimi, preventivo, mastro, consuntivo e riparti). Oggi il lavoro è in Access; il passaggio a Rust (F10) partirà dal modello dati del MASTER.

| Micro | Cosa contiene | Ruolo oggi |
|---|---|---|
| `05_MAST` | MASTER: back-end `05_MAST_DATI.accdb`, front-end `05_MAST_GESTIONE.accdb`, generatore in `SRC` | **il progetto del condominio** (`05_MAST\README_MAST.MD`) |
| `05_ANAG`, `05_GIUR`, `05_PREV`, `05_CONS` | vecchi database Access | fonti in sola lettura della migrazione del MASTER |
| `05_MILL`, `05_BILA` | vecchi database Access (tabelle millesimali, bilancio) | archivio; non letti dalla migrazione |
| `05_DF01` | definizione dei codici dei condomini | solo nel catalogo |

Ogni database sta nella cartella `MDB` del suo micro (fuori da git) e i collegamenti puntano solo a database di questo livello (`BAT\RICOLLEGA_MDB.ps1`). Regole: `97_REGOLE\ACCESS.md`, `NOMI.md`. Dove ripartire: `TODO_05_COND.md`; cosa è fatto: `DONE_05_COND.md`.
