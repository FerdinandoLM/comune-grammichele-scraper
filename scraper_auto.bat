@echo off
REM ═══════════════════════════════════════════════════════════
REM  Scraper Comune di Grammichele - Esecuzione Automatica
REM  Da usare con Operazioni Pianificate di Windows.
REM
REM  Configurazione:
REM    --auto          = tutte le sezioni, 1 pagina (default)
REM    --tutte         = tutte le sezioni
REM    --pagine N      = numero max pagine (es. --pagine 2)
REM    --sezione N     = solo una sezione specifica
REM
REM  Per modificare il comportamento, cambia la riga python qui sotto.
REM ═══════════════════════════════════════════════════════════

cd /D "%~dp0"
python scraper.py --auto >> scraper_auto.log 2>&1
