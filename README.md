# Scraper Comune di Grammichele

Strumento in Python per raccogliere in modo incrementale atti pubblici, metadati e allegati dal portale dei servizi del **Comune di Grammichele** (`servizi.comune.grammichele.ct.it`), esportando l'indice strutturato in Excel e organizzando i documenti scaricati in cartelle locali.

## Funzionalità principali

- **6 sezioni supportate**: Albo Pretorio, Storico Pretorio, Pubblicazioni di Matrimonio, Delibere, Determine e Ordinanze.
- **Scraping incrementale**: salva l'avanzamento in `stato.json` e, alle esecuzioni successive, scarica solo i nuovi atti pubblicati dopo l'ultimo link elaborato.
- **Archivio Excel unificato**: esporta e aggiorna automaticamente `Archivio.xlsx` con un foglio dedicato per ogni sezione, evitando duplicati tramite la colonna `ID` (e creando un file di backup se `Archivio.xlsx` risulta aperto).
- **Download organizzato degli allegati**: salva i file in sottocartelle strutturate per sezione, data e numero atto.
- **Menu interattivo e CLI**: utilizzabile sia da menu testuale sia da riga di comando per automazioni e pianificazioni.
- **Resilienza e rispetto del server**: sessione HTTP persistente, retry con backoff esponenziale e pausa configurabile tra le richieste.

## Sezioni coperte

| # | Sezione | Foglio Excel / Cartella |
| :-: | :--- | :--- |
| `1` | Albo Pretorio | `AlboPretorio` |
| `2` | Storico Pretorio | `StoricoPretorio` |
| `3` | Pubblicazioni Matrimoni | `PubbMatrimoni` |
| `4` | Delibere | `Delibere` |
| `5` | Determine | `Determine` |
| `6` | Ordinanze | `Ordinanze` |

È inoltre disponibile il download diretto degli allegati da un singolo URL di pubblicazione di matrimonio (salvati in `allegati_matrimoni/`).

## Requisiti

- Python **3.9+**
- Dipendenze elencate in [`requirements.txt`](requirements.txt)

## Installazione

```bash
git clone https://github.com/FerdinandoLM/<nome-repository>.git
cd <nome-repository>
```

Consigliato creare un ambiente virtuale:

```bash
python -m venv .venv
```

Attivazione su **Windows (PowerShell)**:

```powershell
.\.venv\Scripts\Activate.ps1
```

Attivazione su **Linux / macOS**:

```bash
source .venv/bin/activate
```

Installazione delle dipendenze:

```bash
pip install -r requirements.txt
```

## Utilizzo

### Modalità interattiva

Avviando lo script senza argomenti (oppure con doppio clic su `scraper.bat` su Windows) si apre il menu interattivo:

```bash
python scraper.py
```

### Riga di comando (CLI)

```bash
# Tutte le sezioni (tutte le pagine fino all'ultimo link salvato)
python scraper.py --tutte

# Tutte le sezioni, solo la prima pagina
python scraper.py --tutte --pagine 1

# Modalità automatica (equivalente a --tutte --pagine 1)
python scraper.py --auto

# Solo una sezione specifica (es. 4 = Delibere)
python scraper.py --sezione 4

# Solo una sezione, limitando alle prime 3 pagine
python scraper.py --sezione 4 --pagine 3

# Forza il riscaricamento ignorando l'ultimo link salvato in stato.json
python scraper.py --sezione 4 --pagine 1 --forza

# Scarica gli allegati di una singola pubblicazione di matrimonio
python scraper.py --matrimonio-url "https://servizi.comune.grammichele.ct.it/..."

# Mostra lo stato corrente dello scraping
python scraper.py --stato
```

#### Riepilogo opzioni CLI

| Opzione | Descrizione |
| :--- | :--- |
| `--sezione {1..6}` | Elabora solo la sezione indicata |
| `--tutte` | Elabora tutte le sezioni |
| `--pagine N` | Numero massimo di pagine per sezione (`0` = tutte, `1` = solo prima) |
| `--auto` | Modalità automatica: tutte le sezioni, solo prima pagina |
| `--forza` | Ignora l'ultimo link salvato in `stato.json` e rielabora gli elementi |
| `--matrimonio-url URL` | Scarica gli allegati da un singolo URL di pubblicazione matrimonio |
| `--stato` | Mostra lo stato dell'ultimo scraping per ciascuna sezione |

### Esecuzione pianificata su Windows

La repository include due script batch:

- `scraper.bat`: avvia il menu interattivo nella cartella dello script.
- `scraper_auto.bat`: esegue `python scraper.py --auto` salvando l'output in `scraper_auto.log`, pronto per essere collegato a **Utilità di pianificazione** (Task Scheduler) di Windows.

## Struttura del progetto e output

File tracciati nella repository:

```text
.
├── scraper.py          # Script principale (CLI + menu interattivo)
├── scraper.bat         # Avvio rapido interattivo (Windows)
├── scraper_auto.bat    # Avvio automatico per Task Scheduler (Windows)
├── requirements.txt    # Dipendenze Python
├── .gitignore          # Esclusione di archivi, stato, log e allegati
├── LICENSE             # Licenza MIT
└── README.md
```

File e cartelle generati automaticamente a runtime (esclusi da Git):

```text
.
├── Archivio.xlsx       # Indice Excel con un foglio per sezione
├── stato.json          # Stato incrementale (ultimo link scaricato per sezione)
├── scraper.log         # Log dettagliato delle operazioni
├── AlboPretorio/       # Cartelle degli allegati (es. 2026-04-16_123/)
├── StoricoPretorio/
├── PubbMatrimoni/
├── Delibere/
├── Determine/
├── Ordinanze/
└── allegati_matrimoni/
```

## Note e Disclaimer

- **Trasparenza e uso responsabile**: questo progetto è sviluppato esclusivamente per finalità di archiviazione personale, ricerca e trasparenza civica su atti pubblicati online dal Comune di Grammichele. Evitare di ridurre eccessivamente i tempi di attesa tra le richieste (`REQUEST_DELAY`) per non sovraccaricare il server istituzionale.
- **Privacy (GDPR)**: alcuni atti dell'Albo Pretorio e delle Pubblicazioni di Matrimonio possono contenere dati personali di cittadini. **Non pubblicare o ridistribuire** `Archivio.xlsx` o le cartelle degli allegati scaricati senza aver verificato la conformità alla normativa vigente in materia di protezione dei dati personali.
- **Nessuna affiliazione**: questo software è un progetto indipendente e non è affiliato né approvato dal Comune di Grammichele. Eventuali modifiche alla struttura HTML del portale comunale potrebbero richiedere aggiornamenti ai selettori di parsing.

## Licenza

Distribuito sotto licenza [MIT](LICENSE).
