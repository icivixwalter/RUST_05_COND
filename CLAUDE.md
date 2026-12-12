# COND - Condominio multigestione

Regole generali: vedi la radice (`CLAUDE.md` e `97_REGOLE\`). Qui solo le differenze.
Salvataggi, bat e log: vedi `CLAUDE.md` della radice (cartelle libere `SALVATAGGI`, `BAT`, `LOG`).

## Scopo
(2 righe)

## Crate
- nome: `cond` (livello `05`, cartella `05_COND`, padre: nessuno (progetto))
- dipende solo da: `base_err` e dalle librerie di `02_BASE` (regola R2: mai da un altro progetto)
- tabelle possedute: nessuna per ora (prefisso oggetti Access `P05_COND_`)

## Comandi
- `cargo test -p cond`
- `cargo clippy -p cond -- -D warnings`

## Eccezioni alle regole generali
(nessuna)
