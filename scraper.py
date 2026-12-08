"""
Scraper unificato - Comune di Grammichele
==========================================
Uso:
  python scraper.py                          # Menu interattivo
  python scraper.py --tutte                  # Tutte le sezioni
  python scraper.py --tutte --pagine 1       # Tutte, solo prima pagina
  python scraper.py --sezione 4              # Solo Delibere
  python scraper.py --sezione 4 --pagine 3   # Delibere, prime 3 pagine
  python scraper.py --matrimonio-url URL     # Scarica allegati matrimonio
  python scraper.py --auto                   # Automatico (tutte, 1 pagina)
"""

import json
import os
import re
import sys
import time
import logging
import argparse
import traceback
from datetime import datetime

import requests
from bs4 import BeautifulSoup
import pandas as pd
from tqdm import tqdm
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- CONFIGURAZIONE -----------------------------------------------------------

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_URL = "https://servizi.comune.grammichele.ct.it"
STATO_FILE = os.path.join(SCRIPT_DIR, "stato.json")
EXCEL_FILE = os.path.join(SCRIPT_DIR, "Archivio.xlsx")
LOG_FILE = os.path.join(SCRIPT_DIR, "scraper.log")
REQUEST_DELAY = 1.0
MAX_RETRIES = 5
RETRY_BACKOFF = 5
DEFAULT_TIMEOUT = 120

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
                  'AppleWebKit/537.36 (KHTML, like Gecko) '
                  'Chrome/120.0.0.0 Safari/537.36'
}

SEZIONI = {
    1: {
        'nome': 'AlboPretorio',
        'nome_display': 'Albo Pretorio',
        'url': f'{BASE_URL}/mc/mc_p_ricerca.php?x=&pag=',
        'tipo': 'mc',
        'folder_key': 'Numero pubblicazione',
        'id_prefix': 'albo',
    },
    2: {
        'nome': 'StoricoPretorio',
        'nome_display': 'Storico Pretorio',
        'url': f'{BASE_URL}/mc/mc_p_ricerca.php?servizio=&sto=1&pag=',
        'tipo': 'mc',
        'folder_key': 'Numero pubblicazione',
        'id_prefix': 'stor',
    },
    3: {
        'nome': 'PubbMatrimoni',
        'nome_display': 'Pubblicazioni Matrimoni',
        'url': f'{BASE_URL}/grammichele/mc/mc_matri_p_ricerca.php?pag=',
        'tipo': 'mc_matrimoni',
        'folder_key': 'Numero pubblicazione',
        'id_prefix': 'matr',
    },
    4: {
        'nome': 'Delibere',
        'nome_display': 'Delibere',
        'url': f'{BASE_URL}/zf/index.php/atti-amministrativi/delibere/index/table-delibere-public-page/',
        'tipo': 'zf',
        'folder_key': 'Numero delibera',
        'id_prefix': 'del',
    },
    5: {
        'nome': 'Determine',
        'nome_display': 'Determine',
        'url': f'{BASE_URL}/zf/index.php/atti-amministrativi/determine/index/table-determine-public-page/',
        'tipo': 'zf',
        'folder_key': 'Registro generale',
        'id_prefix': 'det',
    },
    6: {
        'nome': 'Ordinanze',
        'nome_display': 'Ordinanze',
        'url': f'{BASE_URL}/zf/index.php/atti-amministrativi/ordinanze/index/table-ordinanze-public-page/',
        'tipo': 'zf',
        'folder_key': 'Registro generale',
        'id_prefix': 'ord',
    },
}

# --- LOGGING ------------------------------------------------------------------

logger = logging.getLogger('scraper')

def setup_logging():
    logger.setLevel(logging.DEBUG)
    fh = logging.FileHandler(LOG_FILE, encoding='utf-8')
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter('%(asctime)s [%(levelname)s] %(message)s'))
    ch = logging.StreamHandler()
    ch.setLevel(logging.INFO)
    ch.setFormatter(logging.Formatter('%(message)s'))
    logger.addHandler(fh)
    logger.addHandler(ch)

# --- GESTIONE STATO (stato.json) ----------------------------------------------

def carica_stato():
    """Carica stato da stato.json o migra dai vecchi file .txt."""
    if os.path.exists(STATO_FILE):
        with open(STATO_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)

    # Migrazione dai vecchi file .txt
    stato = {"versione": 1, "sezioni": {}}
    for i in SEZIONI:
        txt_file = os.path.join(SCRIPT_DIR, f'{i}.txt')
        ultimo_link = ''
        if os.path.exists(txt_file):
            with open(txt_file, 'r') as f:
                ultimo_link = f.read().strip()
        stato["sezioni"][str(i)] = {
            "nome": SEZIONI[i]['nome'],
            "ultimo_link": ultimo_link,
            "ultimo_aggiornamento": "",
            "elementi_scaricati": 0
        }
    salva_stato(stato)
    logger.info("Stato migrato dai file .txt a stato.json")
    return stato

def salva_stato(stato):
    with open(STATO_FILE, 'w', encoding='utf-8') as f:
        json.dump(stato, f, indent=2, ensure_ascii=False)

def get_ultimo_link(stato, sezione):
    return stato.get("sezioni", {}).get(str(sezione), {}).get("ultimo_link", "")

def set_ultimo_link(stato, sezione, link, nuovi_elementi=0):
    key = str(sezione)
    if key not in stato["sezioni"]:
        stato["sezioni"][key] = {"nome": SEZIONI[sezione]['nome']}
    stato["sezioni"][key]["ultimo_link"] = link
    stato["sezioni"][key]["ultimo_aggiornamento"] = datetime.now().isoformat()
    prev = stato["sezioni"][key].get("elementi_scaricati", 0)
    stato["sezioni"][key]["elementi_scaricati"] = prev + nuovi_elementi
    salva_stato(stato)

# --- HTTP HELPERS -------------------------------------------------------------

session = requests.Session()

def richiedi(url, max_retries=MAX_RETRIES):
    """GET con retry e backoff esponenziale usando sessione persistente."""
    for tentativo in range(max_retries):
        try:
            resp = session.get(url, headers=HEADERS, timeout=DEFAULT_TIMEOUT, verify=False)
            resp.raise_for_status()
            return resp
        except requests.exceptions.RequestException as e:
            wait = RETRY_BACKOFF * (2 ** tentativo)
            logger.warning(f"Tentativo {tentativo+1}/{max_retries} fallito per {url}: {e}. Attesa {wait} secondi...")
            if tentativo < max_retries - 1:
                time.sleep(wait)
            else:
                logger.error(f"Fallito definitivamente: {url}")
                raise
    return None

def scarica_file(url, path):
    """Scarica un file con retry ed introduce una pausa dopo il download."""
    try:
        resp = richiedi(url)
        if resp and resp.status_code == 200 and len(resp.content) > 500:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, 'wb') as f:
                f.write(resp.content)
            time.sleep(REQUEST_DELAY)  # Pausa dopo ogni download per non sovraccaricare il server
            return True
        else:
            logger.warning(f"File vuoto o troppo piccolo: {url}")
            return False
    except Exception as e:
        logger.error(f"Errore download {url}: {e}")
        return False

# --- RACCOLTA LINK ------------------------------------------------------------

def normalizza_url(url):
    """Normalizza URL: forza https, dominio servizi.comune.grammichele.ct.it e azzera indice pagina in ZF."""
    url = url.replace('http://', 'https://')
    url = url.replace('://comune.grammichele.ct.it', '://servizi.comune.grammichele.ct.it')
    url = re.sub(r'(/dettaglio/table-[^/]+-page/)\d+(/atto/)', r'\g<1>0\g<2>', url)
    return url

def raccogli_link(url_base, ultimo_link, max_pagine=0, start_page=0):
    """
    Raccoglie i link dalle pagine di ricerca.
    max_pagine=0 → tutte le pagine (senza limiti di sicurezza bassi, es. 10000).
    Restituisce lista di URL dal più recente al più vecchio.
    """
    limite = max_pagine if max_pagine > 0 else 10000
    tutti_link = []
    ultimo_link_norm = normalizza_url(ultimo_link) if ultimo_link else ""
    link_pagina_precedente = []

    for p in range(start_page, start_page + limite):
        try:
            resp = richiedi(url_base + str(p))
        except Exception:
            logger.error(f"Impossibile caricare pagina {p} di {url_base}")
            break

        soup = BeautifulSoup(resp.text, 'html.parser')
        tabella = soup.find('table')
        if not tabella:
            logger.warning(f"Nessuna tabella trovata a pagina {p}")
            break

        # Salta righe header (contengono <th>) e tieni solo righe dati (contengono <td>)
        righe = [tr for tr in tabella.find_all('tr') if tr.find('td')]
        if not righe:
            break

        link_pagina = []
        for riga in righe:
            a_tag = riga.find('a')
            if a_tag and a_tag.get('href'):
                href = a_tag['href']
                # Tieni solo i link che portano al dettaglio di una pubblicazione
                if 'dettaglio' not in href:
                    continue
                if not href.startswith('http'):
                    href = BASE_URL + href
                href = normalizza_url(href)
                link_pagina.append(href)

        if not link_pagina:
            logger.info(f"  Pagina {p+1}: nessun link di dettaglio, fine paginazione")
            break

        # Controlla se i link sono identici alla pagina precedente (pagina fantasma)
        if link_pagina == link_pagina_precedente:
            logger.info(f"  Pagina {p+1}: link duplicati della pagina precedente, fine paginazione")
            break
        link_pagina_precedente = link_pagina

        logger.info(f"  Pagina {p+1}: {len(link_pagina)} link trovati")
        tutti_link.extend(link_pagina)

        # Se troviamo l'ultimo link già scaricato, ci fermiamo
        if ultimo_link_norm and ultimo_link_norm in link_pagina:
            break

        time.sleep(REQUEST_DELAY)

    return tutti_link


# --- ESTRAZIONE ALLEGATI ------------------------------------------------------

def estrai_allegati_mc(soup):
    """Allegati per sezioni mc (1, 2) — link con javascript:void(0) e onclick."""
    allegati = []
    seen = set()
    for link in soup.find_all('a', {'href': 'javascript:void(0);'}):
        onclick = link.attrs.get('onclick', '')
        if not onclick:
            continue
        try:
            url_part = onclick.split("'")[1]
            url = f"{BASE_URL}/mc/{url_part}"
            nome = link.text.strip()
            if url not in seen and nome:
                seen.add(url)
                allegati.append((url, nome))
        except (IndexError, KeyError):
            continue
    return allegati

def estrai_allegati_matrimoni(soup):
    """Allegati per sezione matrimoni (3) — usa regex come pubbmatr.py."""
    allegati = []
    seen = set()
    matches = re.findall(r'mc_attachment\.php\?mc=(\d+)', str(soup))
    for mc_id in matches:
        if mc_id not in seen:
            seen.add(mc_id)
            url = f"{BASE_URL}/grammichele/mc/mc_attachment.php?mc={mc_id}"
            allegati.append((url, f"allegato_{mc_id}.pdf"))
    return allegati

def estrai_allegati_zf(soup):
    """Allegati per sezioni zf (4, 5, 6) — link con target=_blank."""
    allegati = []
    seen = set()
    for link in soup.find_all('a', {'target': '_blank'}):
        href = link.attrs.get('href', '')
        if not href:
            continue
        url = href if href.startswith('http') else (BASE_URL + href)
        nome = link.text.strip()
        if url not in seen and nome:
            seen.add(url)
            allegati.append((url, nome))
    return allegati

# --- ELABORAZIONE SEZIONE -----------------------------------------------------

def genera_id(prefix, attrs, folder_key, idx):
    """Genera un ID univoco tipo ord_2026-04-16_31."""
    try:
        old_date = attrs.get('Data inizio pubblicazione', '').replace('/', '-')
        date_str = datetime.strptime(old_date, "%d-%m-%Y").strftime("%Y-%m-%d")
    except (ValueError, KeyError):
        date_str = 'nodate'
    numero = attrs.get(folder_key, str(idx)).strip()
    # Rimuovi caratteri problematici dal numero
    numero = re.sub(r'[^\w\-]', '_', numero)
    return f"{prefix}_{date_str}_{numero}"

def elabora_sezione(num_sezione, stato, max_pagine=0, forza=False):
    """Elabora una singola sezione: raccoglie link, scarica allegati, salva Excel.
    Se forza=True, ignora l'ultimo link salvato e rielabora tutto."""
    sez = SEZIONI[num_sezione]
    nome = sez['nome']
    tipo = sez['tipo']
    folder_key = sez['folder_key']
    id_prefix = sez['id_prefix']

    logger.info(f"\n{'='*60}")
    logger.info(f"Sezione {num_sezione}: {sez['nome_display']}")
    logger.info(f"{'='*60}")

    if forza:
        ultimo_link = ""
        logger.info("MODALITÀ FORZATA: ignoro ultimo link salvato")
    else:
        ultimo_link = get_ultimo_link(stato, num_sezione)
        if ultimo_link:
            logger.info(f"Ultimo link salvato: {ultimo_link}")
        else:
            logger.info("Nessun ultimo link salvato — primo avvio per questa sezione")

    # 1. Raccolta link
    logger.info("Raccolta link in corso...")
    try:
        start_page = 1 if tipo == 'zf' else 0
        tutti_link = raccogli_link(sez['url'], ultimo_link, max_pagine, start_page=start_page)
    except Exception as e:
        logger.error(f"Errore nella raccolta link: {e}")
        return

    if not tutti_link:
        logger.info("Nessun link trovato.")
        return

    # Filtra solo i link nuovi (fino all'ultimo scaricato)
    if forza:
        link_nuovi = tutti_link
    else:
        link_nuovi = []
        ultimo_norm = normalizza_url(ultimo_link) if ultimo_link else ""
        for l in tutti_link:
            if ultimo_norm and normalizza_url(l) == ultimo_norm:
                break
            link_nuovi.append(l)

    if not link_nuovi:
        logger.info("Nessun nuovo elemento da scaricare.")
        return

    logger.info(f"Trovati {len(link_nuovi)} elementi da elaborare")

    # 2. Scraping dettagli e download allegati
    all_attrs = []
    for idx, link in enumerate(tqdm(link_nuovi, desc=f"  {nome}")):
        try:
            resp = richiedi(link)
        except Exception as e:
            logger.error(f"Errore caricando {link}: {e}")
            continue

        soup = BeautifulSoup(resp.text, 'html.parser')
        attrs = {}

        # Estrai metadati dalle righe di dettaglio
        for row in soup.find_all(class_='detail-row'):
            label_el = row.find(class_='detail-label')
            value_el = row.find(class_='detail-value')
            if label_el and value_el:
                attrs[label_el.text.strip()] = value_el.text.strip()

        # Genera ID univoco
        attrs['ID'] = genera_id(id_prefix, attrs, folder_key, idx)

        # Estrai allegati in base al tipo
        if tipo == 'mc':
            allegati = estrai_allegati_mc(soup)
        elif tipo == 'mc_matrimoni':
            allegati = estrai_allegati_matrimoni(soup)
        elif tipo == 'zf':
            allegati = estrai_allegati_zf(soup)
        else:
            allegati = []

        # Crea cartella per i file
        try:
            old_date = attrs.get('Data inizio pubblicazione', '').replace('/', '-')
            new_time = datetime.strptime(old_date, "%d-%m-%Y").strftime("%Y-%m-%d")
            folder_name = f"{new_time}_{attrs.get(folder_key, str(idx))}"
        except (ValueError, KeyError):
            folder_name = f"Row_{idx}"

        folder_path = os.path.join(SCRIPT_DIR, nome, folder_name)

        # Scarica allegati: sempre se la cartella non esiste (anche se già in Excel)
        cartella_esiste = os.path.isdir(folder_path)
        nomi_file = []
        if not cartella_esiste and allegati:
            logger.info(f"  Cartella mancante, riscarico: {folder_name}")
        for file_url, file_nome in allegati:
            file_path = os.path.join(folder_path, file_nome)
            if not os.path.exists(file_path):
                if scarica_file(file_url, file_path):
                    nomi_file.append(file_nome)
                    logger.debug(f"  Scaricato: {file_nome}")
                # Aggiunge un piccolo ritardo tra il download dei singoli file
                time.sleep(REQUEST_DELAY)
            else:
                nomi_file.append(file_nome)

        attrs['Document Names in Folder'] = ', '.join(nomi_file)
        attrs['Link'] = link
        all_attrs.append(attrs)

        time.sleep(REQUEST_DELAY)

    # 3. Salva su Excel
    if all_attrs:
        nuovi = salva_excel(all_attrs, nome)
        logger.info(f"Salvati {nuovi} nuovi record nel foglio '{nome}'")

    # 4. Aggiorna stato SOLO DOPO il completamento
    primo_link = link_nuovi[0]
    set_ultimo_link(stato, num_sezione, primo_link, len(all_attrs))
    logger.info(f"Stato aggiornato. Ultimo link: {primo_link}")

# --- EXCEL --------------------------------------------------------------------

def salva_excel(all_attrs, sheet_name):
    """
    Salva i dati nel file Excel, appendendo ai dati esistenti.
    Usa la colonna 'ID' per evitare duplicati.
    Restituisce il numero di righe effettivamente aggiunte.
    """
    df_nuovi = pd.DataFrame(all_attrs).fillna('')

    # Assicura che 'ID' sia la prima colonna
    if 'ID' in df_nuovi.columns:
        cols = ['ID'] + [c for c in df_nuovi.columns if c != 'ID']
        df_nuovi = df_nuovi[cols]

    # Leggi tutti i fogli esistenti
    all_sheets = {}
    if os.path.exists(EXCEL_FILE):
        try:
            xls = pd.ExcelFile(EXCEL_FILE, engine='openpyxl')
            for sn in xls.sheet_names:
                all_sheets[sn] = pd.read_excel(xls, sheet_name=sn, engine='openpyxl')
            xls.close()
        except Exception as e:
            logger.warning(f"Errore lettura Excel esistente: {e}")

    # Unisci con i dati esistenti del foglio corrente, rimuovendo duplicati per ID
    if sheet_name in all_sheets:
        df_existing = all_sheets[sheet_name].fillna('')
        # Converti colonna ID a stringa per confronto sicuro
        if 'ID' in df_existing.columns:
            df_existing['ID'] = df_existing['ID'].astype(str)
            df_nuovi['ID'] = df_nuovi['ID'].astype(str)
            # Filtra solo i nuovi che non esistono già
            ids_esistenti = set(df_existing['ID'].tolist())
            df_da_aggiungere = df_nuovi[~df_nuovi['ID'].isin(ids_esistenti)]
            nuovi_count = len(df_da_aggiungere)
            if nuovi_count > 0:
                df_finale = pd.concat([df_existing, df_da_aggiungere], ignore_index=True)
            else:
                logger.info(f"Tutti i {len(df_nuovi)} record esistono già nel foglio '{sheet_name}'")
                return 0
        else:
            # Il foglio esiste ma non ha colonna ID (dati vecchi) — accoda tutto
            df_finale = pd.concat([df_existing, df_nuovi], ignore_index=True)
            nuovi_count = len(df_nuovi)
    else:
        df_finale = df_nuovi
        nuovi_count = len(df_nuovi)

    # Aggiorna il foglio corrente
    all_sheets[sheet_name] = df_finale

    # Scrivi TUTTI i fogli in un colpo solo (evita problemi con mode='a')
    try:
        with pd.ExcelWriter(EXCEL_FILE, mode="w", engine="openpyxl") as writer:
            for sn, df_sheet in all_sheets.items():
                df_sheet.to_excel(writer, sheet_name=sn, index=False)
    except PermissionError:
        logger.error(f"ERRORE: Il file '{EXCEL_FILE}' è aperto in un altro programma. Chiudilo e riprova.")
        # Salva su file di backup
        backup = EXCEL_FILE.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
        with pd.ExcelWriter(backup, mode="w", engine="openpyxl") as writer:
            for sn, df_sheet in all_sheets.items():
                df_sheet.to_excel(writer, sheet_name=sn, index=False)
        logger.info(f"Dati salvati nel backup: {backup}")

    return nuovi_count

# --- MATRIMONIO SINGOLO (ex pubbmatr.py) --------------------------------------

def scarica_matrimonio(url, cartella="allegati_matrimoni"):
    """Scarica allegati da una singola pubblicazione di matrimonio."""
    logger.info(f"Scaricamento allegati matrimonio da: {url}")
    cartella_path = os.path.join(SCRIPT_DIR, cartella)
    os.makedirs(cartella_path, exist_ok=True)

    try:
        resp = richiedi(url)
    except Exception as e:
        logger.error(f"Errore caricando {url}: {e}")
        return

    matches = re.findall(r'mc_attachment\.php\?mc=(\d+)', resp.text)
    id_unici = list(dict.fromkeys(matches))  # rimuove duplicati preservando ordine

    if not id_unici:
        logger.info("Nessun allegato trovato.")
        return

    logger.info(f"Trovati {len(id_unici)} allegati")
    for mc_id in id_unici:
        file_url = f"{BASE_URL}/grammichele/mc/mc_attachment.php?mc={mc_id}"
        filename = f"allegato_{mc_id}.pdf"
        filepath = os.path.join(cartella_path, filename)
        if scarica_file(file_url, filepath):
            logger.info(f"  Scaricato: {filename}")
        else:
            logger.warning(f"  Fallito: {filename}")
        # Aggiunge un piccolo ritardo tra il download dei singoli file
        time.sleep(REQUEST_DELAY)

# --- MENU INTERATTIVO ---------------------------------------------------------

def mostra_stato(stato):
    """Mostra lo stato corrente di ogni sezione."""
    print("\n  Stato attuale:")
    print(f"  {'-'*56}")
    for i in SEZIONI:
        info = stato.get("sezioni", {}).get(str(i), {})
        ultimo = info.get("ultimo_link", "-")
        data = info.get("ultimo_aggiornamento", "mai")
        count = info.get("elementi_scaricati", 0)
        if len(ultimo) > 40:
            ultimo = "..." + ultimo[-37:]
        print(f"  {i}. {SEZIONI[i]['nome_display']:<28} | {data[:16]:<16} | {count} elem.")
    print()

def chiedi_pagine():
    """Chiede all'utente quante pagine elaborare."""
    print("  Quante pagine?")
    print("    0 = Tutte le pagine")
    print("    1 = Solo prima pagina")
    print("    N = Numero personalizzato")
    try:
        pag = int(input("  Scelta (0/1/N): ").strip() or "0")
    except ValueError:
        pag = 0
    return pag

def menu_interattivo():
    """Mostra il menu e gestisce la scelta dell'utente."""
    stato = carica_stato()

    while True:
        print(f"\n+{'='*56}+")
        print(f"| {'Scraper Comune di Grammichele':^54} |")
        print(f"+{'='*56}+")
        for i in SEZIONI:
            print(f"|  {i}. {SEZIONI[i]['nome_display']:<53}|")
        print(f"|  7. Scarica allegato matrimonio (per URL)              |")
        print(f"| {'-'*55}|")
        print(f"|  A. Esegui TUTTE le sezioni                            |")
        print(f"|  P. Esegui TUTTE (solo prima pagina)                   |")
        print(f"|  F. FORZA download (ignora ultimo link)                |")
        print(f"| {'-'*55}|")
        print(f"|  S. Mostra stato ultimo scraping                       |")
        print(f"|  Q. Esci                                               |")
        print(f"+{'='*56}+")

        scelta = input("\n  Scelta: ").strip().upper()

        if scelta == 'Q':
            print("Arrivederci!")
            break
        elif scelta == 'S':
            mostra_stato(stato)
        elif scelta == 'A':
            pag = chiedi_pagine()
            for i in SEZIONI:
                elabora_sezione(i, stato, max_pagine=pag)
            print("\n  Tutte le sezioni completate!")
        elif scelta == 'P':
            for i in SEZIONI:
                elabora_sezione(i, stato, max_pagine=1)
            print("\n  Tutte le sezioni completate (prima pagina)!")
        elif scelta == 'F':
            print("  FORZA DOWNLOAD — ignora ultimo link salvato")
            pag = chiedi_pagine()
            print("  Quale sezione?")
            print("    0 = Tutte le sezioni")
            for i in SEZIONI:
                print(f"    {i} = {SEZIONI[i]['nome_display']}")
            try:
                sez = int(input("  Scelta: ").strip() or "0")
            except ValueError:
                sez = 0
            if sez == 0:
                for i in SEZIONI:
                    elabora_sezione(i, stato, max_pagine=pag, forza=True)
                print("\n  Download forzato completato (tutte le sezioni)!")
            elif sez in SEZIONI:
                elabora_sezione(sez, stato, max_pagine=pag, forza=True)
                print(f"\n  Download forzato completato ({SEZIONI[sez]['nome_display']})!")
            else:
                print("  Sezione non valida.")
        elif scelta == '7':
            url = input("  URL della pubblicazione: ").strip()
            if url:
                scarica_matrimonio(url)
            else:
                print("  URL non valido.")
        elif scelta.isdigit() and int(scelta) in SEZIONI:
            num = int(scelta)
            pag = chiedi_pagine()
            elabora_sezione(num, stato, max_pagine=pag)
        else:
            print("  Scelta non valida.")

# --- CLI ----------------------------------------------------------------------

def parse_args():
    parser = argparse.ArgumentParser(description="Scraper Comune di Grammichele")
    parser.add_argument('--sezione', type=int, choices=range(1, 7),
                        help='Numero sezione da elaborare (1-6)')
    parser.add_argument('--tutte', action='store_true',
                        help='Elabora tutte le sezioni')
    parser.add_argument('--pagine', type=int, default=0,
                        help='Max pagine per sezione (0=tutte, 1=solo prima)')
    parser.add_argument('--auto', action='store_true',
                        help='Modalità automatica: tutte le sezioni, 1 pagina')
    parser.add_argument('--forza', action='store_true',
                        help='Ignora ultimo link salvato, rielabora tutto')
    parser.add_argument('--matrimonio-url', type=str,
                        help='URL pubblicazione matrimonio da scaricare')
    parser.add_argument('--stato', action='store_true',
                        help='Mostra lo stato corrente')
    return parser.parse_args()

# --- MAIN ---------------------------------------------------------------------

def main():
    setup_logging()
    args = parse_args()

    # Se nessun argomento, mostra menu interattivo
    if len(sys.argv) == 1:
        menu_interattivo()
        return

    stato = carica_stato()
    forza = getattr(args, 'forza', False)

    if args.stato:
        mostra_stato(stato)
        return

    if args.matrimonio_url:
        scarica_matrimonio(args.matrimonio_url)
        return

    if args.auto:
        logger.info("Modalità automatica: tutte le sezioni, 1 pagina")
        for i in SEZIONI:
            try:
                elabora_sezione(i, stato, max_pagine=1, forza=forza)
            except Exception as e:
                logger.error(f"Errore sezione {i}: {e}\n{traceback.format_exc()}")
        logger.info("Esecuzione automatica completata.")
        return

    if args.tutte:
        for i in SEZIONI:
            try:
                elabora_sezione(i, stato, max_pagine=args.pagine, forza=forza)
            except Exception as e:
                logger.error(f"Errore sezione {i}: {e}\n{traceback.format_exc()}")
        return

    if args.sezione:
        try:
            elabora_sezione(args.sezione, stato, max_pagine=args.pagine, forza=forza)
        except Exception as e:
            logger.error(f"Errore sezione {args.sezione}: {e}\n{traceback.format_exc()}")
        return

    # Fallback: menu interattivo
    menu_interattivo()

if __name__ == '__main__':
    main()
