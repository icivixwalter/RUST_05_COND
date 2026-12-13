@echo off
REM GIT_COND_3_PULL.BAT - RUST_05_COND (05_COND): pull da GitHub (solo --ff-only, solo se non ci sono commit da inviare), anche dei micro.
REM Generato da BAT\GENERA_BAT_GIT.ps1: non modificare a mano. La logica e' in BAT\GIT_REPOSITORY.ps1 (97_REGOLE\PROCESSO.md, sezione Git).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0..\BAT\GIT_REPOSITORY.ps1" -Azione Pull -Cartella "05_COND"
if not defined NAVIGATORE_RUST pause
