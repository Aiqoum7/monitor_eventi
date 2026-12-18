#!/usr/bin/env python3
"""
Monitoraggio eventi esterni per I-Com.

Ogni esecuzione:
  1. cerca sul web gli eventi per ciascun tema (solo nei giorni indicati in config.yaml);
  2. legge le fonti fisse;
  3. (facoltativo) controlla la presenza dei soggetti target negli eventi nuovi;
  4. aggiorna l'Excel;
  5. il venerdì prepara la bozza della mail settimanale per area e progetto.

Uso:
    python3 monitor.py                    esecuzione normale
    python3 monitor.py --mail             prepara subito la bozza della mail settimanale
    python3 monitor.py --ricerca-web      forza la ricerca web anche se oggi non è previsto
    python3 monitor.py --tema "Underwater - cavi sottomarini"   ricerca web su un solo tema
    python3 monitor.py --target           attiva il modulo target solo per questa esecuzione
    python3 monitor.py --ricontrolla-target   ricontrolla i target su tutti gli eventi futuri
    python3 monitor.py --solo-excel       rigenera Excel (e mail, con --mail) senza nuove ricerche
"""

import argparse
import datetime as dt
import hashlib
import html
import io
import json
import logging
import os
import re
import sqlite3
import subprocess
import sys
from pathlib import Path
from urllib.parse import urlencode, urljoin, urlparse

import requests
import yaml
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
OGGI = dt.date.today()
HEADERS_HTTP = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36", "Accept-Language": "it-IT,it;q=0.9"}
# Credenziali: se non sono già impostate nel Terminale, le legge dal Portachiavi del Mac
# (servizio "monitor_eventi"). Così funzionano anche quando lo script parte da solo.
NOMI_CREDENZIALI = ("APIFY_TOKEN",)


def carica_credenziali_portachiavi():
    for nome in NOMI_CREDENZIALI:
        if os.environ.get(nome):
            continue
        try:
            r = subprocess.run(["security", "find-generic-password", "-s", "monitor_eventi", "-a", nome, "-w"],
                               capture_output=True, text=True, timeout=10)
            if r.returncode == 0 and r.stdout.strip():
                os.environ[nome] = r.stdout.strip()
        except Exception:
            pass


carica_credenziali_portachiavi()

GIORNI = ["lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato", "domenica"]
MESI = ["gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno", "luglio",
        "agosto", "settembre", "ottobre", "novembre", "dicembre"]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[
        logging.FileHandler(BASE / "monitor.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("monitor")


# ---------------------------------------------------------------------------
# Configurazione
# ---------------------------------------------------------------------------

def indice_giorno(nome: str) -> int:
    nome = (nome or "").strip().lower().replace("ì", "i")
    for i, g in enumerate(GIORNI):
        if g.replace("ì", "i").startswith(nome[:3]):
            return i
    raise ValueError(f"Giorno non riconosciuto in config.yaml: {nome}")


def carica_config(percorso: Path) -> dict:
    with open(percorso, encoding="utf-8") as f:
        cfg = yaml.safe_load(f) or {}
    cfg.setdefault("impostazioni", {})
    cfg.setdefault("temi", [])
    cfg["fonti"] = cfg.get("fonti") or []
    cfg["target"] = cfg.get("target") or []
    imp = cfg["impostazioni"]
    imp.setdefault("motore", "gratuito")  # "gratuito" (Apify + regole) oppure "claude" (API Anthropic)
    apify = cfg.get("apify") or {}
    cfg["apify"] = apify
    apify.setdefault("attore", "apify~google-search-scraper")
    apify.setdefault("solo_pagine_recenti", True)
    apify.setdefault("max_pagine_da_aprire_per_tema", 15)
    apify.setdefault("punteggio_minimo", 2)
    vecchio = imp.get("modello", "claude-sonnet-5-5")  # compatibilità con la versione precedente
    modelli = imp.setdefault("modelli", {})
    modelli.setdefault("ricerca_web", vecchio)
    modelli.setdefault("leggero", "claude-haiku-5-5")
    modelli.setdefault("mail", vecchio)
    imp.setdefault("orizzonte_giorni", 90)
    imp.setdefault("ricerche_per_tema", 4)
    imp.setdefault("giorni_ricerca_web", ["lunedì", "giovedì"])
    imp.setdefault("recupero_ricerca_dopo_giorni", 4)
    imp.setdefault("paese", "Italia")
    imp.setdefault("includi_bruxelles", True)
    imp.setdefault("file_excel", "eventi_icom.xlsx")
    imp.setdefault("database", "monitor.db")
    imp.setdefault("modulo_target", False)
    imp["_contesto_icom"] = cfg.get("contesto_icom", "")
    luoghi = cfg.get("luoghi") or {}
    cfg["luoghi"] = luoghi
    luoghi.setdefault("principale", "Roma")
    luoghi.setdefault("secondarie", ["Milano"])
    luoghi.setdefault("max_altre_citta_per_area", 1)

    mail = cfg.get("mail") or {}
    cfg["mail"] = mail
    mail.setdefault("attiva", True)
    mail.setdefault("giorno", "venerdì")
    mail.setdefault("settimane", 3)
    mail.setdefault("max_eventi_per_area", 10)
    mail.setdefault("cartella", "mail")
    mail.setdefault("apri_bozza", True)
    mail.setdefault("aree", [])
    mail.setdefault("apertura", "Buongiorno a tutti,\ndi seguito trovate una selezione dei principali "
                                "eventi esterni in programma nelle prossime settimane, suddivisi per "
                                "area tematica e progetto.")
    mail.setdefault("chiusura", "")
    cfg["progetti"] = cfg.get("progetti") or {}
    cfg["regole_progetti"] = cfg.get("regole_progetti") or {}
    unisci_progetti_aggiunti(cfg, Path(percorso).resolve().parent / FILE_PROGETTI_AGGIUNTI)
    return cfg


# Progetti aggiunti dal sito (menu "+ Aggiungi progetto"): stanno in un file a parte,
# così config.yaml e i suoi commenti non vengono mai riscritti dal programma.
FILE_PROGETTI_AGGIUNTI = "progetti_aggiunti.json"


def leggi_progetti_aggiunti(percorso: Path) -> list:
    try:
        return json.loads(Path(percorso).read_text(encoding="utf-8")) or []
    except FileNotFoundError:
        return []
    except (OSError, ValueError) as e:
        logging.getLogger("monitor").error("File %s non leggibile: %s", percorso, e)
        return []


def unisci_progetti_aggiunti(cfg: dict, percorso: Path):
    aree = {a["nome"]: a for a in cfg["mail"]["aree"]}
    for pr in leggi_progetti_aggiunti(percorso):
        nome, area = (pr.get("nome") or "").strip(), pr.get("area")
        if not nome or area not in aree:
            continue
        lista = aree[area].setdefault("progetti", [])
        if nome not in lista:
            lista.append(nome)
        if pr.get("descrizione"):
            cfg["progetti"].setdefault(nome, pr["descrizione"])
        if nome not in cfg["regole_progetti"]:
            cfg["regole_progetti"][nome] = {"parole_chiave": pr.get("parole_chiave") or [], "aggiunto_dal_sito": True}


# ---------------------------------------------------------------------------
# Archivio (SQLite)
# ---------------------------------------------------------------------------

SCHEMA = """
CREATE TABLE IF NOT EXISTS link_esclusi (
    link       TEXT PRIMARY KEY,
    motivo     TEXT,
    escluso_il TEXT
);
CREATE TABLE IF NOT EXISTS eventi (
    chiave        TEXT PRIMARY KEY,
    data          TEXT,
    ora           TEXT,
    titolo        TEXT,
    sala          TEXT,
    via           TEXT,
    citta         TEXT,
    organizzatore TEXT,
    link          TEXT,
    temi          TEXT,
    aree          TEXT,
    prima_vista   TEXT,
    ultima_vista  TEXT,
    target_controllato INTEGER DEFAULT 0,
    fonte         TEXT,
    data_fine     TEXT,
    iscrizione    TEXT,
    note          TEXT
);
CREATE TABLE IF NOT EXISTS portale_visti (
    link        TEXT PRIMARY KEY,
    titolo      TEXT,
    pertinente  INTEGER,
    valutato_il TEXT
);
CREATE TABLE IF NOT EXISTS presenze (
    chiave_evento TEXT,
    target        TEXT,
    persona       TEXT,
    ruolo         TEXT,
    presenza      TEXT,
    evidenza      TEXT,
    trovato_il    TEXT,
    UNIQUE(chiave_evento, target, persona, presenza)
);
CREATE TABLE IF NOT EXISTS stato (
    chiave TEXT PRIMARY KEY,
    valore TEXT
);
"""

CAMPI_EVENTO = ["ora", "sala", "via", "citta", "organizzatore", "link", "data_fine", "iscrizione", "note",
                "verifica", "online"]


def apri_db(percorso: Path) -> sqlite3.Connection:
    con = sqlite3.connect(percorso)
    con.row_factory = sqlite3.Row
    con.executescript(SCHEMA)
    colonne = {r["name"] for r in con.execute("PRAGMA table_info(eventi)")}
    for col in ("fonte", "data_fine", "iscrizione", "note", "verifica", "online"):  # archivi delle versioni precedenti
        if col not in colonne:
            con.execute(f"ALTER TABLE eventi ADD COLUMN {col} TEXT")
    if "punteggio" not in colonne:
        con.execute("ALTER TABLE eventi ADD COLUMN punteggio INTEGER")
    if "online_controllato" not in colonne:
        con.execute("ALTER TABLE eventi ADD COLUMN online_controllato INTEGER")
    con.execute("CREATE TABLE IF NOT EXISTS web_visti (url TEXT PRIMARY KEY, visto_il TEXT)")
    con.executescript(SCHEMA_STORICO)
    prepara_correzioni(con)
    return con


def prepara_correzioni(con):
    """Area e progetto scelti a mano dal sito (hanno sempre la precedenza sulle regole) e
    registro delle correzioni, da usare come esempi per migliorare le parole chiave."""
    colonne = {r[1] for r in con.execute("PRAGMA table_info(eventi)")}
    for col in ("area_manuale", "progetto_manuale"):
        if col not in colonne:
            con.execute(f"ALTER TABLE eventi ADD COLUMN {col} TEXT")
    con.execute("""CREATE TABLE IF NOT EXISTS correzioni_collocazione (
        chiave_evento TEXT, titolo TEXT, prima TEXT, dopo TEXT, corretto_il TEXT)""")
    con.commit()


# Storico degli eventi segnalati nella mail: una riga per evento, con le date delle mail
# in cui è comparso e tre campi compilati a mano dall'ufficio nel foglio "Storico" dell'Excel.
SCHEMA_STORICO = """
CREATE TABLE IF NOT EXISTS segnalati (
    chiave_evento  TEXT PRIMARY KEY,
    mail           TEXT,
    area           TEXT,
    progetto       TEXT,
    resoconto      TEXT,
    link_materiali TEXT,
    partecipanti   TEXT
);
"""
# (campo nel database, intestazione nel foglio Storico)
COLONNE_MANUALI = [("resoconto", "Resoconto / cosa è emerso"),
                   ("link_materiali", "Link materiali (video, slide, comunicati)"),
                   ("partecipanti", "Chi di I-Com ha partecipato")]


def registra_segnalati(con, voci, giorno_mail: str):
    """voci: [(chiave_evento, area, progetto)] degli eventi messi nella bozza della mail."""
    for k, area, prog in voci:
        r = con.execute("SELECT mail, area, progetto FROM segnalati WHERE chiave_evento=?", (k,)).fetchone()
        if r:
            con.execute("UPDATE segnalati SET mail=?, area=?, progetto=? WHERE chiave_evento=?",
                        (unisci(r["mail"], giorno_mail), unisci(r["area"], area), unisci(r["progetto"], prog), k))
        else:
            con.execute("INSERT INTO segnalati (chiave_evento, mail, area, progetto) VALUES (?,?,?,?)",
                        (k, giorno_mail, area, prog or ""))
    con.commit()


def recupera_note_storico(con, percorso: Path):
    """Prima di riscrivere l'Excel, salva nel database quanto scritto a mano nel foglio Storico,
    così non va perso. Le celle vuote non cancellano quanto già salvato."""
    if not percorso.exists():
        return
    try:
        wb = load_workbook(percorso, read_only=True)
    except Exception as e:
        log.warning("Non riesco a leggere il foglio Storico esistente (%s): note manuali non aggiornate.", e)
        return
    if "Storico" not in wb.sheetnames:
        wb.close()
        return
    righe = wb["Storico"].iter_rows(values_only=True)
    intest = [str(x or "").strip() for x in next(righe, [])]
    if "Codice" not in intest:
        wb.close()
        return
    i_cod = intest.index("Codice")
    indici = {campo: intest.index(nome) for campo, nome in COLONNE_MANUALI if nome in intest}
    n = 0
    for riga in righe:
        if not riga or i_cod >= len(riga) or not riga[i_cod]:
            continue
        for campo, i in indici.items():
            v = riga[i] if i < len(riga) else None
            if v not in (None, ""):
                n += con.execute(f"UPDATE segnalati SET {campo}=? WHERE chiave_evento=? AND COALESCE({campo},'')<>?",
                                 (str(v), str(riga[i_cod]), str(v))).rowcount
    wb.close()
    con.commit()
    if n:
        log.info("Storico: salvate %d note scritte a mano nell'Excel.", n)


def importa_storico_da_mail(con, percorso: Path) -> int:
    """Ricostruisce lo storico da una bozza di mail già prodotta, abbinando i link agli eventi in archivio."""
    giorno = re.search(r"(\d{4}-\d{2}-\d{2})", percorso.name)
    giorno = giorno.group(1) if giorno else OGGI.isoformat()
    area = prog = None
    voci = []
    for riga in percorso.read_text(encoding="utf-8").splitlines():
        riga = riga.strip()
        if riga.startswith("Area "):
            area, prog = riga[5:].strip(), None
        elif riga.endswith(":") and "link evento" not in riga and riga != "Progetti:":
            prog = riga[:-1].strip()
        m = re.search(r"link evento: (\S+)", riga)
        if m and area:
            r = con.execute("SELECT chiave FROM eventi WHERE link=?", (m.group(1),)).fetchone()
            if r:
                voci.append((r["chiave"], area, prog))
    registra_segnalati(con, voci, giorno)
    return len(voci)


def leggi_stato(con, chiave):
    r = con.execute("SELECT valore FROM stato WHERE chiave=?", (chiave,)).fetchone()
    return r["valore"] if r else None


def scrivi_stato(con, chiave, valore):
    con.execute("INSERT OR REPLACE INTO stato VALUES (?,?)", (chiave, valore))
    con.commit()


def normalizza(testo: str) -> str:
    testo = (testo or "").lower()
    testo = re.sub(r"[^a-z0-9àèéìòù ]+", " ", testo)
    return re.sub(r"\s+", " ", testo).strip()


def chiave_evento(ev: dict) -> str:
    """Chiave per riconoscere lo stesso evento trovato più volte:
    data + prime parole del titolo (più robusta del link, che può variare)."""
    titolo = " ".join(normalizza(ev.get("titolo")).split()[:8])
    return hashlib.sha1(f"{ev.get('data')}|{titolo}".encode()).hexdigest()[:16]


def unisci(valore_db, nuovo):
    voci = set(filter(None, (valore_db or "").split("; ")))
    if nuovo:
        voci.add(nuovo)
    return "; ".join(sorted(voci))


PAROLE_VUOTE = {"il", "lo", "la", "i", "gli", "le", "di", "del", "della", "dei", "delle", "e", "a", "in", "per",
                "con", "su", "the", "of", "and", "save", "date", "torna", "edizione", "nell", "dell", "all",
                "dall", "sull", "un", "una", "uno", "l", "d"}


def inizio_titolo(titolo: str, n: int = 3) -> tuple:
    parole = [w for w in normalizza(titolo).split() if w not in PAROLE_VUOTE and not w.isdigit()]
    return tuple(parole[:n])


def evento_simile(con, ev: dict):
    """Chiave di un evento già in archivio con le stesse prime 3 parole significative del titolo
    e una data vicina (±1 giorno): "Forum ICT Security 2026: torna a Roma..." e
    "Forum ICT Security 2026 a Roma: NIS2..." sono lo stesso evento."""
    testa = inizio_titolo(ev.get("titolo"))
    if len(testa) < 3:
        return None
    try:
        giorno = dt.date.fromisoformat(str(ev.get("data"))[:10])
    except ValueError:
        return None
    for r in con.execute("SELECT chiave, titolo FROM eventi WHERE data BETWEEN ? AND ?",
                         ((giorno - dt.timedelta(days=1)).isoformat(), (giorno + dt.timedelta(days=1)).isoformat())):
        if inizio_titolo(r["titolo"]) == testa:
            return r["chiave"]
    return None


def link_escluso(con, link) -> bool:
    """True se il link è stato tolto a mano dal sito MeE (non va più riproposto)."""
    if not link:
        return False
    return bool(con.execute("SELECT 1 FROM link_esclusi WHERE link=?", (link.strip(),)).fetchone())


def salva_evento(con, ev: dict, tema: str, area: str, fonte: str = "") -> bool:
    """Inserisce o aggiorna un evento. Restituisce True se è nuovo."""
    if link_escluso(con, ev.get("link")):
        return False
    k = chiave_evento(ev)
    riga = con.execute("SELECT temi, aree, fonte FROM eventi WHERE chiave=?", (k,)).fetchone()
    if not riga:
        simile = evento_simile(con, ev)
        if simile:
            k = simile
            riga = con.execute("SELECT temi, aree, fonte FROM eventi WHERE chiave=?", (k,)).fetchone()
    oggi = OGGI.isoformat()
    if riga:
        set_campi = ", ".join(f"{c}=COALESCE(NULLIF({c},''), ?)" for c in CAMPI_EVENTO)
        con.execute(
            f"UPDATE eventi SET temi=?, aree=?, fonte=?, ultima_vista=?, {set_campi} WHERE chiave=?",
            (unisci(riga["temi"], tema), unisci(riga["aree"], area), unisci(riga["fonte"], fonte), oggi,
             *[ev.get(c) for c in CAMPI_EVENTO], k))
        if "online" in ev:
            con.execute("UPDATE eventi SET online_controllato=1 WHERE chiave=?", (k,))
        return False
    con.execute(
        f"""INSERT INTO eventi (chiave, data, titolo, temi, aree, fonte, prima_vista, ultima_vista,
                {', '.join(CAMPI_EVENTO)}) VALUES ({', '.join('?' * (8 + len(CAMPI_EVENTO)))})""",
        (k, ev.get("data"), ev.get("titolo"), tema, area, fonte, oggi, oggi,
         *[ev.get(c) for c in CAMPI_EVENTO]))
    if "online" in ev:
        con.execute("UPDATE eventi SET online_controllato=1 WHERE chiave=?", (k,))
    return True


# ---------------------------------------------------------------------------
# Chiamate al modello
# ---------------------------------------------------------------------------

def client_anthropic():
    if not os.environ.get("ANTHROPIC_API_KEY"):
        log.error("Manca la chiave API: imposta la variabile ANTHROPIC_API_KEY (vedi README).")
        sys.exit(1)
    import anthropic
    return anthropic.Anthropic()


def chiedi(client, modello: str, prompt: str, ricerche: int = 0, max_tokens: int = 8000) -> str:
    """Invia un prompt al modello, con ricerca web se ricerche > 0.
    Gestisce lo stop 'pause_turn' delle ricerche lunghe."""
    messaggi = [{"role": "user", "content": prompt}]
    tools = []
    if ricerche > 0:
        tools = [{
            "type": "web_search_20250305",
            "name": "web_search",
            "max_uses": ricerche,
            "user_location": {"type": "approximate", "country": "IT", "timezone": "Europe/Rome"},
        }]
    risposta = None
    for _ in range(5):
        kwargs = dict(model=modello, max_tokens=max_tokens, messages=messaggi)
        if tools:
            kwargs["tools"] = tools
        risposta = client.messages.create(**kwargs)
        if risposta.stop_reason == "pause_turn":
            messaggi = [messaggi[0], {"role": "assistant", "content": risposta.content}]
            continue
        break
    return "".join(b.text for b in risposta.content if getattr(b, "type", "") == "text")


def estrai_json(testo: str):
    """Estrae il primo blocco JSON (lista o oggetto) da una risposta testuale."""
    m = re.search(r"```(?:json)?\s*(.*?)```", testo or "", re.S)
    candidato = m.group(1) if m else (testo or "")
    for apri, chiudi in (("[", "]"), ("{", "}")):
        i, j = candidato.find(apri), candidato.rfind(chiudi)
        if i != -1 and j > i:
            try:
                return json.loads(candidato[i:j + 1])
            except json.JSONDecodeError:
                continue
    return None


FORMATO_EVENTO = """Rispondi SOLO con un array JSON, senza altro testo. Ogni elemento:
{
  "titolo": "titolo ufficiale dell'evento",
  "data": "AAAA-MM-GG (primo giorno)",
  "data_fine": "AAAA-MM-GG (ultimo giorno, solo se l'evento dura più giorni) oppure null",
  "ora": "orario di inizio e fine nel formato HH:MM-HH:MM, oppure solo HH:MM, oppure null",
  "sala": "sede e sala, es. 'Camera dei Deputati, Sala della Regina' oppure null",
  "via": "indirizzo con numero civico oppure null",
  "citta": "città oppure 'Online' se solo in streaming",
  "organizzatore": "ente o enti organizzatori",
  "link": "URL della pagina ufficiale per registrarsi o vedere il programma",
  "iscrizione": "solo se l'iscrizione avviene per email: l'indirizzo email, altrimenti null",
  "note": "nota breve solo se utile: diretta streaming (dove), presenza annunciata di ministri, sottosegretari o vertici di istituzioni e autorità (es. 'Prevista la presenza del Ministro X'); altrimenti null"
}
Regole:
- Includi solo eventi che hai trovato in una fonte reale: non inventare nulla.
- Se un campo non è indicato nella fonte, metti null: non dedurlo.
- Il link deve essere la pagina ufficiale dell'evento (organizzatore o piattaforma di registrazione), non un articolo di giornale, quando disponibile.
- Escludi eventi già passati, webinar commerciali di vendita e corsi a pagamento.
- Se non trovi eventi, rispondi con [].
"""


def regola_luoghi(luoghi: dict) -> str:
    sec = ", ".join(luoghi.get("secondarie", []))
    return (f"PRIORITÀ GEOGRAFICA: concentrati sugli eventi a {luoghi['principale']}"
            + (f"; poi, in secondo piano, {sec}" if sec else "")
            + ". Eventi in altre città (o solo online, o all'estero) includili solo se sono "
              "particolarmente affini e interessanti per uno specifico tema o progetto di I-Com, e in numero ridotto.")


def livello_citta(citta, luoghi: dict) -> int:
    """1 = città principale, 2 = città secondarie, 3 = altre città, online o non indicata."""
    c = normalizza(citta)
    if normalizza(luoghi["principale"]) in c and c:
        return 1
    if any(normalizza(s) in c for s in luoghi.get("secondarie", [])) and c:
        return 2
    return 3


def etichetta_luogo(citta, luoghi: dict) -> str:
    return {1: luoghi["principale"], 2: "/".join(luoghi.get("secondarie", [])) or "Altra città",
            3: "Altra città"}[livello_citta(citta, luoghi)]


def prompt_tema(tema: dict, imp: dict, luoghi: dict) -> str:
    fine = OGGI + dt.timedelta(days=int(imp["orizzonte_giorni"]))
    contesto = imp.get("_contesto_icom") or "I-Com, Istituto per la Competitività, è un think tank italiano."
    return f"""Oggi è il {OGGI.isoformat()}. Lavori per I-Com.
CONTESTO: {contesto.strip()}

{regola_luoghi(luoghi)}

Cerca sul web eventi pubblici (convegni, conferenze, tavole rotonde, presentazioni di rapporti, audizioni e seminari aperti, forum) in programma tra il {OGGI.isoformat()} e il {fine.isoformat()}, sul tema:

TEMA: {tema['nome']} (area {tema.get('area', '')})
PAROLE CHIAVE: {', '.join(tema.get('parole_chiave', []))}
Escludi gli eventi organizzati da I-Com stessa.

Dai priorità a eventi organizzati da istituzioni, autorità di regolazione, associazioni di categoria, think tank, università e grandi aziende, con relatori istituzionali o aziendali.

{FORMATO_EVENTO}"""


def prompt_fonte(fonte: dict, testo_pagina: str, temi: list, imp: dict) -> str:
    fine = OGGI + dt.timedelta(days=int(imp["orizzonte_giorni"]))
    elenco_temi = "\n".join(f"- {t['nome']}: {', '.join(t.get('parole_chiave', []))}" for t in temi)
    return f"""Oggi è il {OGGI.isoformat()}. Qui sotto c'è il testo della pagina eventi di "{fonte['nome']}" ({fonte['url']}).
Estrai gli eventi in programma tra il {OGGI.isoformat()} e il {fine.isoformat()} pertinenti ad almeno uno di questi temi:
{elenco_temi}

Aggiungi a ogni elemento il campo "tema" con il nome esatto del tema più pertinente tra quelli elencati.
Se nella pagina il link è relativo, completalo usando il dominio {fonte['url']}.

{FORMATO_EVENTO}

TESTO DELLA PAGINA:
{testo_pagina[:60000]}"""


# ---------------------------------------------------------------------------
# Lettura pagine web e PDF
# ---------------------------------------------------------------------------

def scarica_testo(url: str, segui_programma: bool = False, limite: int = 60000, sessione=None) -> str:
    """Scarica una pagina (HTML o PDF) e ne restituisce il testo.
    Con segui_programma=True apre anche fino a 2 link a 'programma' o PDF."""
    try:
        r = (sessione or requests).get(url, headers=HEADERS_HTTP, timeout=30)
        r.raise_for_status()
    except requests.RequestException as e:
        log.warning("  impossibile aprire %s (%s)", url, e)
        return ""
    if "pdf" in r.headers.get("Content-Type", "").lower() or url.lower().endswith(".pdf"):
        return testo_pdf(r.content)[:limite]

    soup = BeautifulSoup(r.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "noscript"]):
        tag.decompose()
    testo = re.sub(r"\n\s*\n+", "\n", soup.get_text("\n"))

    if segui_programma:
        extra = []
        for a in soup.find_all("a", href=True):
            href = urljoin(url, a["href"])
            if not href.lower().startswith(("http://", "https://")):  # es. "javascript:void(0);"
                continue
            etichetta = (a.get_text() or "").lower()
            if href.lower().endswith(".pdf") or "programma" in etichetta or "agenda" in etichetta:
                extra.append(href)
        for href in list(dict.fromkeys(extra))[:2]:
            testo += "\n\n--- PROGRAMMA ---\n" + scarica_testo(href, limite=limite // 2, sessione=sessione)
    return testo[:limite]


def testo_pdf(contenuto: bytes) -> str:
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(contenuto)) as pdf:
            return "\n".join((p.extract_text() or "") for p in pdf.pages[:15])
    except Exception as e:  # PDF scansionati o protetti
        log.warning("  PDF non leggibile (%s)", e)
        return ""


# ---------------------------------------------------------------------------
# Validazione eventi
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# Filtro anti-rumore
# ---------------------------------------------------------------------------

MESI_R = ["gennaio","febbraio","marzo","aprile","maggio","giugno","luglio","agosto",
          "settembre","ottobre","novembre","dicembre"]
# Filtro "anti-rumore": regole ricavate dalle 93 pagine della ricerca Google scartate il 20/11/2026
# (articoli di giornale, pagine elenco, titoli generici, date contraddette dal titolo).
TITOLI_GENERICI = re.compile(
    r"^(news|notizie|eventi|events|agenda|calendario|i prossimi eventi|eventi per data|eventi italia|"
    r"eventi e formazione.*|formazione.*|lavoro e impresa|agenda digitale|filo diretto|spazio|"
    r"(conferenza|convegno|forum)( 20\d\d)?|chi interverr.*|news\W.*|20\d\d|www\..*|.*\.(it|com|eu|org))$", re.I)
PERCORSO_ARTICOLO = re.compile(
    r"/(notizie|news|cronaca|comunicati|comunicati-stampa|stampa|ufficio-stampa|note-stampa|video|"
    r"rubriche|articolo|articoli|blog|leggi-notizia|giochi-e-scommesse|giochi-e-lotterie|in-salute|"
    r"notizielocali|attualita|comunicati-e-news|articles?|resources|press|newsroom)(/|$)|/20\d\d/\d{1,2}/|articolo\.aspx|[?&]p=vedi", re.I)
PERCORSO_ELENCO = re.compile(r"/(eventi|events|news|category|categoria|tag|agenda-eventi|appuntamenti)/?$|"
                             r"/category/|/aree-tematiche/|/formazione[^/]*/?$", re.I)
TESTATE = ("ilmessaggero.", "ansa.", "teleborsa", "repubblica.", "adnkronos.", "virgilio.", "lagazzettadelmezzogiorno.",
           "stream24.ilsole24ore", "borsaitaliana.", "lamiafinanza.", "lentepubblica.", "industriaitaliana.",
           "ildenaro.", "giornalesm.", "pisanews.", "ferraratoday.", "zarabaza.", "adige.tv", "agipress.",
           "talkymedia.", "safetysecuritymagazine.", "quotidianoenergia.", "staffettaonline.", "energmagazine.",
           "solareb2b.", "buildnews.", "disalute.", "promisalute.", "marcheaccese.", "eventi.news",
           "stampaparlamento.", "canaleenergia.", "usb.it", "studiobrandelli.", "toninocantelmi.")
TITOLO_NOTIZIA = re.compile(
    r"\b(prevede|nasce|interviene|porta al|chiedono|aderisce|forma i|cresce|protagonista|"
    r"co-presiede|cercano|tra le più|svolta|da record|nota stampa|calendario dal|al via la)\b", re.I)
RE_GIORNO_MESE = re.compile(r"\b(\d{1,2})(?:\s*(?:[-–/e]|ed)\s*(\d{1,2}))*\s+(" + "|".join(MESI_R) + r")\b", re.I)


def motivo_rumore(titolo: str, link: str, data: str = None, data_fine: str = None, organizzatore: str = ""):
    """Motivo per cui la voce sembra una pagina non pertinente (None = sembra un evento vero)."""
    t = re.sub(r"[⁠-⁤​]", "", (titolo or "")).strip(" -–|")
    u = (link or "").lower()
    host = urlparse(u).netloc
    if re.search(r"\bi-?com\b|istituto per la competitivit|forum indipendenza energetica",
                 (t + " " + (organizzatore or "")).lower()) or "i-com.it" in host:
        return "evento organizzato da I-Com"
    if TITOLI_GENERICI.match(t):
        return "titolo generico"
    if any(d in host for d in TESTATE):
        return "articolo di giornale o blog"
    if PERCORSO_ELENCO.search(urlparse(u).path):
        return "pagina elenco, non scheda dell'evento"
    if PERCORSO_ARTICOLO.search(u):
        return "articolo, non pagina ufficiale dell'evento"
    if TITOLO_NOTIZIA.search(t):
        return "titolo da notizia"
    if data:
        try:
            ini = dt.date.fromisoformat(data[:10])
            fin = dt.date.fromisoformat(data_fine[:10]) if data_fine else ini
        except ValueError:
            return None
        citate = []
        for m in RE_GIORNO_MESE.finditer(t):
            mese = MESI_R.index(m.group(3).lower()) + 1
            giorni = [int(x) for x in re.findall(r"\d{1,2}", m.group(0)[:-len(m.group(3))])]
            citate += [(g, mese) for g in giorni if 1 <= g <= 31]
        if citate and not any((g, ms) in {((ini + dt.timedelta(i)).day, (ini + dt.timedelta(i)).month)
                                          for i in range((fin - ini).days + 1)} for g, ms in citate):
            return "la data nel titolo non coincide con quella estratta"
    return None


def pulisci_evento(ev: dict, imp: dict):
    if not isinstance(ev, dict) or not ev.get("titolo"):
        return None
    try:
        data = dt.date.fromisoformat(str(ev.get("data"))[:10])
    except ValueError:
        log.info("  scartato (data mancante o non valida): %s", ev.get("titolo"))
        return None
    pulito = {k: (str(v).strip() if v not in (None, "", "null") else None) for k, v in ev.items()}
    try:
        fine = dt.date.fromisoformat(str(pulito.get("data_fine"))[:10]) if pulito.get("data_fine") else None
    except ValueError:
        fine = None
    ultimo = fine if fine and fine > data else data
    if ultimo < OGGI or data > OGGI + dt.timedelta(days=int(imp["orizzonte_giorni"])):
        return None
    motivo = motivo_rumore(pulito.get("titolo"), pulito.get("link"), data.isoformat(),
                           fine.isoformat() if fine else None, pulito.get("organizzatore") or "")
    if motivo:
        log.info("  scartato (%s): %s", motivo, (pulito.get("titolo") or "")[:80])
        return None
    if pulito.get("titolo"):
        pulito["titolo"] = re.sub(r"\b(20\d{2})(\s+\1)+\b", r"\1", pulito["titolo"])
    pulito["data"] = data.isoformat()
    pulito["data_fine"] = fine.isoformat() if fine and fine > data else None
    return pulito


# ---------------------------------------------------------------------------
# un portale di eventi: non più usato, restano solo i formati di data
# ---------------------------------------------------------------------------

TESTI_PAGINA_SUCC = {"avanti", "successivo", "successiva", "succ", "»", "›", "pagina successiva", "next"}


# ---------------------------------------------------------------------------
# Ricerca web, fonti fisse, soggetti target
# ---------------------------------------------------------------------------

def ricerca_web_oggi(con, cfg) -> bool:
    imp = cfg["impostazioni"]
    giorni = {indice_giorno(g) for g in (imp["giorni_ricerca_web"] or [])}
    if not giorni:
        return False  # ricerca Google automatica disattivata
    if OGGI.weekday() in giorni:
        return True
    ultima = leggi_stato(con, "ultima_ricerca_web")
    if not ultima:
        return True  # prima esecuzione
    passati = (OGGI - dt.date.fromisoformat(ultima)).days
    if passati >= int(imp["recupero_ricerca_dopo_giorni"]):
        log.info("Ricerca web di recupero: l'ultima risale a %d giorni fa.", passati)
        return True
    return False


def cerca_per_temi(client, con, cfg, solo_tema=None) -> int:
    imp, nuovi = cfg["impostazioni"], 0
    for tema in cfg["temi"]:
        if solo_tema and tema["nome"].lower() != solo_tema.lower():
            continue
        log.info("Ricerca per tema: %s", tema["nome"])
        try:
            testo = chiedi(client, imp["modelli"]["ricerca_web"], prompt_tema(tema, imp, cfg["luoghi"]),
                           ricerche=int(tema.get("ricerche", imp["ricerche_per_tema"])))
        except Exception as e:
            log.error("  errore nella ricerca: %s", e)
            continue
        eventi = estrai_json(testo) or []
        trovati = 0
        for ev in eventi if isinstance(eventi, list) else []:
            ev = pulisci_evento(ev, imp)
            if ev:
                trovati += 1
                nuovi += salva_evento(con, ev, tema["nome"], tema.get("area", ""), "Ricerca web")
        con.commit()
        log.info("  %d eventi validi", trovati)
    if not solo_tema:
        scrivi_stato(con, "ultima_ricerca_web", OGGI.isoformat())
    return nuovi


def leggi_fonti(client, con, cfg) -> int:
    imp, nuovi = cfg["impostazioni"], 0
    aree = {t["nome"]: t.get("area", "") for t in cfg["temi"]}
    for fonte in cfg["fonti"]:
        log.info("Lettura fonte: %s", fonte["nome"])
        testo = scarica_testo(fonte["url"])
        if not testo:
            continue
        try:
            risposta = chiedi(client, imp["modelli"]["leggero"], prompt_fonte(fonte, testo, cfg["temi"], imp))
        except Exception as e:
            log.error("  errore nell'estrazione: %s", e)
            continue
        for ev in estrai_json(risposta) or []:
            ev = pulisci_evento(ev, imp)
            if ev:
                tema = ev.pop("tema", None) or "Da fonte: " + fonte["nome"]
                nuovi += salva_evento(con, ev, tema, aree.get(tema, ""), fonte["nome"])
        con.commit()
    return nuovi


def prompt_target(ev, testo: str, target: list) -> str:
    elenco = "\n".join(
        f"- {t['nome']} ({t.get('tipo', '')})" + (f"; altri nomi: {', '.join(t['alias'])}" if t.get("alias") else "")
        for t in target)
    return f"""Evento: "{ev['titolo']}" del {ev['data']} ({ev['link']}).
Controlla nel testo seguente (pagina dell'evento e programma) se compaiono i soggetti di questo elenco, come relatori, moderatori, sponsor, partner, patrocinatori o organizzatori:
{elenco}

Per un'azienda o associazione, segnala anche le persone che intervengono in sua rappresentanza.
Rispondi SOLO con un array JSON, senza altro testo. Ogni elemento:
{{"target": "nome esatto del soggetto come nell'elenco",
  "persona": "nome della persona che interviene oppure null",
  "ruolo": "ruolo/carica indicati nel programma oppure null",
  "presenza": "relatore | moderatore | sponsor | partner | patrocinio | organizzatore | altro",
  "evidenza": "breve frase del testo che lo conferma"}}
Includi solo corrispondenze esplicite nel testo. Se non ce ne sono, rispondi con [].

TESTO:
{testo}"""


def controlla_target(client, con, cfg) -> int:
    imp, target = cfg["impostazioni"], cfg["target"]
    if not target:
        log.warning("Modulo target attivo ma l'elenco 'target' in config.yaml è vuoto.")
        return 0
    da_controllare = con.execute(
        "SELECT * FROM eventi WHERE target_controllato=0 AND data>=? AND link IS NOT NULL",
        (OGGI.isoformat(),)).fetchall()
    log.info("Modulo target: %d eventi da controllare", len(da_controllare))
    trovate = 0
    for ev in da_controllare:
        testo = scarica_testo(ev["link"], segui_programma=True)
        try:
            if testo.strip():
                risposta = chiedi(client, imp["modelli"]["leggero"], prompt_target(ev, testo, target),
                                  max_tokens=3000)
            else:
                # pagina non leggibile direttamente: il modello cerca il programma sul web
                risposta = chiedi(client, imp["modelli"]["ricerca_web"],
                                  prompt_target(ev, "(pagina non accessibile: cerca sul web il programma "
                                                    "ufficiale dell'evento)", target),
                                  ricerche=2, max_tokens=3000)
        except Exception as e:
            log.error("  errore su '%s': %s", ev["titolo"], e)
            continue
        for p in estrai_json(risposta) or []:
            if isinstance(p, dict) and p.get("target"):
                cur = con.execute(
                    "INSERT OR IGNORE INTO presenze VALUES (?,?,?,?,?,?,?)",
                    (ev["chiave"], p.get("target"), p.get("persona"), p.get("ruolo"),
                     p.get("presenza"), p.get("evidenza"), OGGI.isoformat()))
                trovate += cur.rowcount
        con.execute("UPDATE eventi SET target_controllato=1 WHERE chiave=?", (ev["chiave"],))
        con.commit()
    log.info("  %d nuove presenze di soggetti target", trovate)
    return trovate


# ---------------------------------------------------------------------------
# Formati di date e orari
# ---------------------------------------------------------------------------

def data_it(iso):
    try:
        return dt.date.fromisoformat(iso).strftime("%d/%m/%Y")
    except (TypeError, ValueError):
        return iso


def periodo_it(inizio, fine):
    """Data per l'Excel: '16/11/2026' oppure '16/11/2026 - 18/11/2026'."""
    return data_it(inizio) + (f" - {data_it(fine)}" if fine else "")


def data_mail(inizio_iso, fine_iso=None) -> str:
    """Date nello stile della mail: '24 novembre', '16/17/18 novembre', '1/2 dicembre'."""
    a = dt.date.fromisoformat(inizio_iso)
    b = dt.date.fromisoformat(fine_iso) if fine_iso else a
    if b <= a:
        return f"{a.day} {MESI[a.month - 1]}"
    if a.month == b.month and (b - a).days <= 4:
        return "/".join(str(d) for d in range(a.day, b.day + 1)) + f" {MESI[a.month - 1]}"
    if a.month == b.month:
        return f"dal {a.day} al {b.day} {MESI[a.month - 1]}"
    return f"dal {a.day} {MESI[a.month - 1]} al {b.day} {MESI[b.month - 1]}"


def ora_mail(ora: str) -> str:
    return (ora or "").replace(":", ".").replace(" ", "")


# ---------------------------------------------------------------------------
# Mail settimanale
# ---------------------------------------------------------------------------

def mail_da_fare(con, cfg) -> bool:
    m = cfg["mail"]
    if not m.get("attiva"):
        return False
    giorno = indice_giorno(m["giorno"])
    ultimo_giorno_mail = OGGI - dt.timedelta(days=(OGGI.weekday() - giorno) % 7)
    if (OGGI - ultimo_giorno_mail).days > 2:  # troppo tardi: si aspetta la settimana dopo
        return False
    fatta = leggi_stato(con, "ultima_mail")
    return not fatta or dt.date.fromisoformat(fatta) < ultimo_giorno_mail


def prompt_mail(eventi: list, cfg: dict, inizio, fine) -> str:
    m, imp = cfg["mail"], cfg["impostazioni"]
    struttura = "\n".join(
        f"- Area \"{a['nome']}\"; progetti: {', '.join(a.get('progetti', [])) or 'nessuno'}"
        for a in m["aree"])
    righe = "\n".join(
        f"{i}. {e['data']}{' → ' + e['data_fine'] if e['data_fine'] else ''} | {e['titolo']} | "
        f"{e['organizzatore'] or ''} | {e['citta'] or ''} | temi: {e['temi']} | progetti collegati: {e['progetti']}"
        for i, e in enumerate(eventi))
    return f"""CONTESTO: {imp['_contesto_icom'].strip()}

Prepari la selezione per la mail settimanale interna di I-Com sugli eventi esterni dal {inizio.isoformat()} al {fine.isoformat()}.
La mail è divisa per area; dentro ogni area ci sono gli eventi generali dell'area e poi gli eventi collegati ai singoli progetti.

STRUTTURA (usa esattamente questi nomi):
{struttura}

Regole:
- Seleziona gli eventi più utili per le attività di ricerca, i progetti e le relazioni istituzionali di I-Com: rilevanza del tema, livello di organizzatori e relatori.
- {regola_luoghi(cfg['luoghi'])} Nella mail al massimo {cfg['luoghi']['max_altre_citta_per_area']} evento per area fuori da {', '.join([cfg['luoghi']['principale']] + cfg['luoghi'].get('secondarie', []))}.
- Al massimo {m['max_eventi_per_area']} eventi per area, progetti inclusi.
- Assegna un evento a un progetto solo se il tema è chiaramente legato a quel progetto; altrimenti lascialo nell'area generale ("progetto": null).
- Un evento può comparire in due aree solo se è davvero rilevante per entrambe.
- Scarta eventi marginali, troppo locali o puramente commerciali.

Rispondi SOLO con un array JSON, senza altro testo: [{{"n": numero, "area": "nome area", "progetto": "nome progetto oppure null"}}]

EVENTI CANDIDATI:
{righe}"""


def formatta_evento_mail(e) -> str:
    luogo = []
    for parte in (e["sala"], e["via"], e["citta"]):
        if parte and not any(parte.lower() in p.lower() for p in luogo):
            luogo.append(parte)
    testo = f"{data_mail(e['data'], e['data_fine'])}, {e['titolo']}"
    if luogo:
        testo += ", " + ", ".join(luogo)
    if e["ora"]:
        testo += f", ore {ora_mail(e['ora'])}"
    if e.get("online"):
        testo += f", {e['online']}"
    if e["link"]:
        testo += f", link evento: {e['link']}"
    if e["iscrizione"]:
        testo += f"\nPer iscriversi scrivere a: {e['iscrizione']}."
    nota = (e["note"] or "").strip()
    if e.get("online") and re.fullmatch(r"(?i)prevista diretta streaming\.?", nota):
        nota = ""  # già indicato nella riga dell'evento
    if nota:
        testo += f"\n({nota.rstrip('.').strip('()')})"
    return testo


def genera_mail(client, con, cfg):
    m = cfg["mail"]
    inizio = OGGI + dt.timedelta(days=1)
    fine = inizio + dt.timedelta(days=7 * int(m["settimane"]) - 1)
    progetti_per_tema = {t["nome"]: t.get("progetti", []) for t in cfg["temi"]}
    righe = con.execute(
        """SELECT * FROM eventi WHERE data<=? AND COALESCE(data_fine, data)>=?
           ORDER BY data, ora""", (fine.isoformat(), inizio.isoformat())).fetchall()
    eventi = []
    for r in righe:
        e = dict(r)
        e["progetti"] = "; ".join(dict.fromkeys(
            p for t in (r["temi"] or "").split("; ") for p in progetti_per_tema.get(t, [])))
        eventi.append(e)
    log.info("Mail settimanale: %d eventi candidati dal %s al %s", len(eventi), inizio, fine)

    nomi_aree = [a["nome"] for a in m["aree"]]
    progetti_area = {a["nome"]: a.get("progetti", []) for a in m["aree"]}
    scelte = []  # (indice evento, area, progetto)
    if eventi and client is not None:
        try:
            ris = chiedi(client, cfg["impostazioni"]["modelli"]["mail"],
                         prompt_mail(eventi, cfg, inizio, fine), max_tokens=4000)
            for x in estrai_json(ris) or []:
                if (isinstance(x, dict) and isinstance(x.get("n"), int) and 0 <= x["n"] < len(eventi)
                        and x.get("area") in nomi_aree):
                    prog = x.get("progetto") if x.get("progetto") in progetti_area[x["area"]] else None
                    scelte.append((x["n"], x["area"], prog))
        except Exception as e:
            log.error("  errore nella selezione per la mail: %s", e)
    if eventi and not scelte:
        # Selezione con regole: per area, gli eventi con punteggio di pertinenza più alto;
        # progetto solo se il tema ha un "progetto_mail" indicato in config.yaml
        if client is not None:
            log.warning("  selezione automatica non riuscita: uso la selezione con regole.")
        # stessa collocazione dell'Excel: ogni evento in una sola area e sezione
        per_area = {a: [] for a in nomi_aree}
        for i, e in enumerate(eventi):
            area, prog, sezione = colloca(e, cfg)
            if area in per_area:
                per_area[area].append((e.get("punteggio") or 0, i, prog or (TRA_AREE if sezione == TRA_AREE else None)))
        for area, voci in per_area.items():
            for _, i, prog in sorted(voci, reverse=True)[:int(m["max_eventi_per_area"])]:
                scelte.append((i, area, prog))

    # Priorità geografica: le altre città vanno in coda a ogni sezione e sono limitate per area
    luoghi = cfg["luoghi"]
    livello = {i: livello_citta(e["citta"], luoghi) for i, e in enumerate(eventi)}
    blocchi = [m["apertura"].strip()]
    in_bozza = []  # (chiave, area, progetto) per lo storico
    for area in nomi_aree:
        della_area = sorted({(i, p) for i, a, p in scelte if a == area},
                            key=lambda x: (livello[x[0]] == 3, eventi[x[0]]["data"], eventi[x[0]]["ora"] or ""))
        altre = [x for x in della_area if livello[x[0]] == 3]
        if len(altre) > int(luoghi["max_altre_citta_per_area"]):
            scartati = set(altre[int(luoghi["max_altre_citta_per_area"]):])
            della_area = [x for x in della_area if x not in scartati]
        if not della_area:
            continue
        in_bozza += [(eventi[i]["chiave"], area, p) for i, p in della_area]
        blocchi.append(f"Area {area}")
        blocchi += [formatta_evento_mail(eventi[i]) for i, p in della_area if p is None]
        tra = [formatta_evento_mail(eventi[i]) for i, p in della_area if p == TRA_AREE]
        if tra:
            blocchi.append(f"{TRA_AREE}:")
            blocchi += tra
        progetti = [p for p in progetti_area[area] if any(pp == p for _, pp in della_area)]
        if progetti:
            blocchi.append("Progetti:")
            for p in progetti:
                blocchi.append(f"{p}:")
                blocchi += [formatta_evento_mail(eventi[i]) for i, pp in della_area if pp == p]
    if m.get("chiusura"):
        blocchi.append(m["chiusura"].strip())
    testo = "\n\n".join(blocchi) + "\n"

    if cfg["impostazioni"]["motore"] == "gratuito":
        genera_file_chatgpt(con, cfg, eventi, inizio, fine)
    cartella = BASE / m["cartella"]
    cartella.mkdir(exist_ok=True)
    percorso = cartella / f"mail_eventi_{OGGI.isoformat()}.txt"
    percorso.write_text(testo, encoding="utf-8")
    scrivi_stato(con, "ultima_mail", OGGI.isoformat())
    registra_segnalati(con, in_bozza, OGGI.isoformat())
    log.info("Storico: %d eventi della bozza registrati.", len(in_bozza))
    log.info("Bozza della mail salvata: %s", percorso)
    if m.get("apri_bozza") and sys.platform == "darwin":
        subprocess.run(["open", "-e", str(percorso)], check=False)  # apre in TextEdit
    return percorso


# ---------------------------------------------------------------------------
# MODALITÀ GRATUITA: ricerca Google con Apify + estrazione dei dati con regole
# (nessun modello di intelligenza artificiale; la selezione finale per la mail
#  si fa incollando il file "per_chatgpt" nel ChatGPT dell'ufficio)
# ---------------------------------------------------------------------------

RE_MESI = "|".join(MESI)
RE_DATA_TESTO = re.compile(
    rf"\b(\d{{1,2}})(?:°|º)?(?:\s*(?:-|–|/|e|al|-al)\s*(\d{{1,2}}))?\s+({RE_MESI})(?:\s+(\d{{4}}))?", re.I)
RE_DATA_NUM = re.compile(r"\b(\d{1,2})[./](\d{1,2})[./](20\d{2})\b")
RE_ORA = re.compile(r"(?:\bore|\bh\.?|\bdalle)\s*(\d{1,2})[:.](\d{2})(?:\s*(?:-|–|alle)\s*(\d{1,2})[:.](\d{2}))?", re.I)
RE_ORA_INTERVALLO = re.compile(r"\b(\d{1,2})[:.](\d{2})\s*(?:-|–)\s*(\d{1,2})[:.](\d{2})\b(?![./]\d)")
# formato un portale di eventi: "17.11.2026 10:00 – 17.11.2026 12:00"
RE_ORA_TTD = re.compile(r"\b\d{1,2}[./]\d{1,2}[./]20\d{2}\s+(\d{1,2}):(\d{2})\s*(?:-|–)\s*"
                        r"(?:\d{1,2}[./]\d{1,2}[./]20\d{2}\s+)?(\d{1,2}):(\d{2})")
RE_VIA = re.compile(r"\b(?:Via|Viale|V\.le|Piazza|P\.zza|Piazzale|Largo|Corso|Lungotevere|Vicolo|Salita)\s+"
                    r"[A-ZÀ-Úa-zà-ú'’. ]{2,45}?,?\s*\d{1,4}(?:/?[A-Za-z])?\b")
RE_SALA = re.compile(r"\b(Sala|Auditorium|Aula|Palazzo|Centro Congressi|Teatro|Hotel|Camera dei Deputati|"
                     r"Senato della Repubblica|Biblioteca|Residenza|Museo|Spazio|Campus)\b")
RE_EMAIL = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
PAROLE_EVENTO = ["convegno", "conferenza", "evento", "forum", "tavola rotonda", "seminario", "workshop",
                 "presentazione", "webinar", "summit", "stati generali", "incontro", "giornata di studio",
                 "festival", "panel", "talk", "audizione", "iscriviti", "registrati", "programma"]
CITTA_NOTE = ["Roma", "Milano", "Torino", "Napoli", "Bologna", "Firenze", "Genova", "Venezia", "Bari",
              "Palermo", "Trieste", "Verona", "Padova", "Cagliari", "Catania", "Perugia", "Ancona", "Trento",
              "Bolzano", "Pescara", "Lecce", "Parma", "Modena", "Brescia", "Bergamo", "Pisa", "Siena",
              "Cernobbio", "Bruxelles", "Brussels", "Strasburgo", "Lussemburgo"]
DOMINI_ESCLUSI = ("portale-eventi.", "youtube.", "facebook.", "linkedin.", "instagram.", "twitter.", "x.com", "wikipedia.",
                  "tiktok.", "amazon.", "i-com.it")


def correggi_codifica(r):
    """Se il sito non dichiara la codifica, requests la legge come ISO-8859-1 e le lettere
    accentate diventano "piÃ¹": in quel caso si usa la codifica dichiarata nella pagina o UTF-8."""
    try:
        tipo = r.headers.get("Content-Type", "").lower()
        if "charset" in tipo or "pdf" in tipo:
            return
        if b"charset=utf-8" in r.content[:5000].lower() or b'charset="utf-8"' in r.content[:5000].lower():
            r.encoding = "utf-8"
        else:
            r.encoding = r.apparent_encoding or "utf-8"
    except Exception:
        pass  # in caso di dubbio si lascia la lettura predefinita


def scarica_pagina(url: str, sessione=None, limite: int = 60000):
    """Scarica una pagina e restituisce (titolo, testo, nome_sito) oppure None."""
    try:
        r = (sessione or requests).get(url, headers=HEADERS_HTTP, timeout=25)
        r.raise_for_status()
        correggi_codifica(r)
    except requests.RequestException as e:
        log.info("  pagina non raggiungibile: %s (%s)", url, e)
        return None
    if "pdf" in r.headers.get("Content-Type", "").lower() or url.lower().endswith(".pdf"):
        return ("", testo_pdf(r.content)[:limite], "")
    soup = BeautifulSoup(r.text, "html.parser")
    meta = lambda prop: (soup.find("meta", property=prop) or {}).get("content", "") if soup.find("meta", property=prop) else ""
    titolo = meta("og:title") or (soup.h1.get_text(" ", strip=True) if soup.h1 else "") or \
        (soup.title.get_text(strip=True) if soup.title else "")
    sito = meta("og:site_name")
    for tag in soup(["script", "style", "nav", "footer", "noscript", "header"]):
        tag.decompose()
    testo = re.sub(r"[ \t]+", " ", soup.get_text("\n"))
    testo = re.sub(r"\n\s*\n+", "\n", testo)
    titolo = re.sub(r"^\s*Sponsorizzato\s*", "", html.unescape(titolo))
    return (titolo.strip(), html.unescape(testo[:limite]), html.unescape(sito).strip())


def _data(giorno, mese, anno):
    try:
        return dt.date(int(anno), int(mese), int(giorno))
    except ValueError:
        return None


def trova_date(testo: str, imp: dict, escludi_oggi: bool = True):
    """Restituisce [(data_inizio, data_fine|None, posizione)] delle date future entro l'orizzonte."""
    limite = OGGI + dt.timedelta(days=int(imp["orizzonte_giorni"]))
    trovate = []
    for m in RE_DATA_TESTO.finditer(testo):
        mese = MESI.index(m.group(3).lower()) + 1
        anno = int(m.group(4)) if m.group(4) else OGGI.year
        inizio = _data(m.group(1), mese, anno)
        if inizio and not m.group(4) and inizio < OGGI - dt.timedelta(days=30):
            inizio = _data(m.group(1), mese, anno + 1)  # "12 gennaio" letto a dicembre = anno prossimo
        fine = _data(m.group(2), mese, inizio.year) if (inizio and m.group(2)) else None
        if inizio and fine and fine < inizio:
            fine = None
        trovate.append((inizio, fine, m.start()))
    for m in RE_DATA_NUM.finditer(testo):
        inizio = _data(m.group(1), m.group(2), m.group(3))
        seguito = RE_DATA_NUM.search(testo[m.end():m.end() + 30])  # es. "16.11.2026 09:00–20.11.2026"
        fine = _data(*seguito.groups()) if seguito else None
        trovate.append((inizio, fine if fine and inizio and fine > inizio else None, m.start()))
    if escludi_oggi:  # sulle pagine web la data di oggi è spesso quella di pubblicazione
        validi = [(a, b, p) for a, b, p in trovate if a and a > OGGI and a <= limite]
    else:             # su un portale di eventi vale la prima data, anche per eventi in corso
        validi = [(a, b, p) for a, b, p in trovate if a and (b or a) >= OGGI and a <= limite]
        return sorted(validi, key=lambda x: x[2])[:1]

    def forza(x):
        """Quanto una data sembra quella dell'evento e non di pubblicazione o scadenza."""
        _, _, p = x
        prima, dopo = testo[max(0, p - 60):p].lower(), testo[p:p + 120]
        punti = 0
        if RE_ORA.search(dopo) or RE_ORA_INTERVALLO.search(dopo) or re.search(r"\b\d{1,2}[:.]\d{2}\b", dopo[:40]):
            punti += 2
        if re.search(r"(lunedì|martedì|mercoledì|giovedì|venerdì|sabato|domenica)\s*,?\s*$", prima):
            punti += 1
        if re.search(r"(si terrà|si svolgerà|in programma|appuntamento|prossimo|il giorno|dal|data)\W*\S*\s*$", prima):
            punti += 1
        if re.search(r"(pubblicat|aggiornat|scadenza|entro il|entro)\W*\S*\s*$", prima):
            punti -= 3
        return punti
    return sorted(validi, key=lambda x: (-forza(x), x[0], x[2]))


# ---------------------------------------------------------------------------
# Eventi seguibili online: "in presenza e online" oppure "solo online"
# ---------------------------------------------------------------------------

# righe di menu dei siti da ignorare (es. un portale di eventi: "Webinar e Corsi", località "evento online")
RIGHE_MENU_ONLINE = re.compile(r"^\s*(webinar e corsi|webinar|evento online|eventi online|online|youtube|"
                               r"web ?tv|streaming|diretta)\s*$", re.I | re.M)
# parole che indicano un'iscrizione o un modulo online, non la diretta dell'evento
PRIMA_ESCLUSA = re.compile(r"(iscri|registr|modul|form|compil|acquist|bigliett|prenot|candidat|accredit)\w*\W+(\w+\W+){0,3}$", re.I)
RE_ANCHE_ONLINE = re.compile(
    r"\b(?:diretta|live)[ -]?streaming\b|\bin streaming\b|\bstreaming\s+(?:su|sul|sulla|sui|live|video)\b|"
    r"\btrasmess[oa]\s+(?:anche\s+)?(?:in diretta|in streaming|online|on line|sul|sulla|su)\b|"
    r"\bin diretta\s+(?:su|sul|sulla|sui|streaming|web|video|online)\b|"
    r"\b(?:segui|seguire|seguirlo|seguirla|seguibile|seguirà|seguita)\b[^.\n]{0,40}?\b(?:online|on line|diretta|streaming|remoto|web)\b(?!\s+presso)|"
    r"\b(?:partecipa|partecipare|partecipazione|collegarsi|collegamento|connettersi)\b[^.\n]{0,30}?"
    r"\b(?:online|on line|da remoto|in remoto|in videoconferenza|alla diretta)\b|"
    r"\b(?:sulla|sul canale|dalla|in diretta)\s+web ?tv\b|\b(?:canale|diretta|live)\s+(?:su\s+)?youtube\b|\b(?:su|sul canale)\s+youtube\b|"
    r"\b(?:piattaforma|link|via|su|tramite)\s+(?:zoom|microsoft teams|teams|webex|gotomeeting)\b|"
    r"\b(?:formato|modalità|evento|forma)\s+(?:ibrid[ao]|mista)\b|\bibrido\s*[–-]\s*in presenza\b|"
    r"\bin presenza\s+(?:e|o|oppure|ed anche|e anche)\s+(?:online|on line|in streaming|da remoto|collegamento)\b|"
    r"\b(?:online|on line|da remoto)\s+(?:e|o|oppure)\s+in presenza\b|"
    r"\b(?:anche|e)\s+(?:online|on line|in streaming)\b|\bda remoto\b", re.I)
RE_SOLO_ONLINE = re.compile(
    r"\b(?:solo|soltanto|esclusivamente|interamente)\s+(?:online|on line|in streaming|da remoto|"
    r"in modalità (?:online|virtuale|telematica))\b|\bwebinar\b|\b(?:evento|incontro|conferenza|seminario)\s+"
    r"(?:online|on line|virtuale|digitale)\b|\bsi (?:terrà|svolgerà|tiene|svolge)\s+(?:online|on line|in streaming)\b|"
    r"\bin modalità (?:online|virtuale|telematica)\b|\bdove:\s*(?:evento\s+)?online\b", re.I)


def _trova_online(regola, testo: str) -> bool:
    for m in regola.finditer(testo):
        if not PRIMA_ESCLUSA.search(testo[max(0, m.start() - 40): m.start()]):
            return True
    return False


def modalita_online(titolo: str, testo: str, sala=None, via=None, citta=None):
    """'solo online', 'in presenza e online' oppure None (non indicato nella pagina).
    Si considerano solo indicazioni esplicite: diretta streaming, web tv, webinar, formato ibrido..."""
    pulito = RIGHE_MENU_ONLINE.sub("", testo or "")
    pulito = re.sub(r"(?i)\bwebinar e corsi\b", "", pulito)
    t = (titolo or "") + "\n" + pulito
    solo = _trova_online(RE_SOLO_ONLINE, t) or bool(citta and re.search(r"\bonline\b", citta, re.I))
    anche = _trova_online(RE_ANCHE_ONLINE, t)
    luogo_fisico = bool(sala or via or (citta and not re.search(r"online", citta, re.I)))
    presenza_esplicita = bool(re.search(r"\bin presenza\b|\bibrid[ao]\b", t, re.I))
    if solo and not presenza_esplicita and not (sala or via):
        return "solo online"
    if solo or anche:
        return "in presenza e online" if (luogo_fisico or presenza_esplicita) else "solo online"
    return None


def aggiorna_online(con, cfg, tutti: bool = False, massimo: int = 120) -> int:
    """Controlla se gli eventi futuri già in archivio si possono seguire online
    (riapre la pagina dell'evento una sola volta)."""
    if tutti:
        con.execute("UPDATE eventi SET online_controllato=0 WHERE COALESCE(data_fine, data)>=?", (OGGI.isoformat(),))
    # alcune fonti indicano "evento online" nel campo dove: non è una città
    con.execute("UPDATE eventi SET citta='Online' WHERE lower(trim(citta)) IN ('evento online', 'online', 'on line')")
    righe = con.execute("""SELECT chiave, titolo, link, sala, via, citta FROM eventi
                           WHERE COALESCE(data_fine, data)>=? AND COALESCE(online_controllato, 0)=0
                           ORDER BY data LIMIT ?""", (OGGI.isoformat(), massimo)).fetchall()
    if not righe:
        return 0
    log.info("Controllo eventi seguibili online: %d eventi da verificare", len(righe))
    trovati = 0
    for r in righe:
        pagina = None
        if r["link"] and "portale-eventi.example" in r["link"]:
            # un portale di eventi non si consulta più: l'evento resta com'è
            con.execute("UPDATE eventi SET online_controllato=1 WHERE chiave=?", (r["chiave"],))
            continue
        if r["link"]:
            pagina = scarica_pagina(r["link"], limite=30000)
        if r["link"] and not pagina:
            continue  # si riprova alla prossima esecuzione
        testo = pagina[1] if pagina else ""
        modalita = modalita_online(r["titolo"], testo, r["sala"], r["via"], r["citta"])
        con.execute("UPDATE eventi SET online=?, online_controllato=1 WHERE chiave=?", (modalita, r["chiave"]))
        if modalita:
            trovati += 1
            log.info("  %s: %s", modalita.upper(), (r["titolo"] or "")[:80])
    con.commit()
    log.info("  %d eventi seguibili online su %d controllati", trovati, len(righe))
    return trovati


def estrai_evento_regole(titolo: str, testo: str, url: str, sito: str, imp: dict, luoghi: dict,
                         escludi_oggi: bool = True):
    """Estrae data, ora, luogo, email d'iscrizione da una pagina, con regole fisse."""
    date = trova_date(testo, imp, escludi_oggi)
    if not date or not titolo:
        return None
    inizio, fine, pos = date[0]
    finestra = testo[max(0, pos - 500): pos + 700]

    ora = None
    m = RE_ORA_TTD.search(finestra) or RE_ORA.search(finestra) or RE_ORA_INTERVALLO.search(finestra)
    if m:
        g = m.groups()
        ora = f"{int(g[0]):02d}:{g[1]}" + (f"-{int(g[2]):02d}:{g[3]}" if g[2] else "")

    def cerca_citta(t):
        conteggio = {c: len(re.findall(rf"\b{c}\b", t)) for c in CITTA_NOTE}
        presenti = [c for c, n in conteggio.items() if n]
        for preferita in [luoghi["principale"]] + luoghi.get("secondarie", []):
            if preferita in presenti:
                return preferita
        return max(presenti, key=conteggio.get) if presenti else None
    citta = cerca_citta(finestra) or cerca_citta(testo[:5000])
    if citta == "Brussels":
        citta = "Bruxelles"
    online = re.search(r"\b(online|webinar|in streaming|diretta streaming)\b", finestra, re.I)
    if not citta and online:
        citta = "Online"

    sala = None
    for riga in finestra.split("\n"):
        riga = riga.strip(" -–•|:,·")
        if riga in ("Camera dei Deputati", "Senato della Repubblica"):  # voci di menu dei siti
            continue
        if (4 < len(riga) <= 70 and RE_SALA.search(riga) and not RE_DATA_TESTO.search(riga)
                and riga[0].isupper() and not re.search(r"\b(si svolgerà|ospiterà|presso|del|della)$", riga)):
            sala = riga
            break
    if not sala:  # sala citata dentro una frase: "presso la Sala Zuccari, Palazzo Giustiniani"
        m_sala = re.search(r"\b(?:Sala|Auditorium|Aula|Palazzo|Centro Congressi|Teatro|Hotel)\s+"
                           r"[A-ZÀ-Ú][\wÀ-ú'’]*(?:\s+(?:[A-ZÀ-Ú][\wÀ-ú'’]*|di|dei|del|della|delle))*", finestra)
        sala = m_sala.group(0).strip() if m_sala else None
    via = RE_VIA.search(finestra)

    iscrizione = None
    for m in RE_EMAIL.finditer(testo):
        intorno = testo[max(0, m.start() - 120): m.start()].lower()
        if re.search(r"iscri|registr|rsvp|accredit|conferm|partecip", intorno):
            iscrizione = m.group(0).rstrip(".")
            break

    note = None  # la diretta streaming ora va nel campo "online"
    modalita = modalita_online(titolo, testo, sala, via.group(0) if via else None, citta)
    if modalita == "solo online" and not via:
        citta = citta if citta and not re.search(r"online", citta, re.I) else "Online"
    titolo = titolo.split(" | ")[0].strip()  # toglie il nome del sito dopo "|"
    parti = re.split(r"\s+[–-]\s+", titolo)
    if len(parti) > 1 and len(parti[-1]) <= 25 and sito and sito.lower() in parti[-1].lower():
        titolo = " - ".join(parti[:-1])  # toglie il nome del sito dopo "-"
    return {
        "titolo": titolo, "data": inizio.isoformat(), "data_fine": fine.isoformat() if fine else None,
        "ora": ora, "sala": sala, "via": via.group(0).strip() if via else None, "citta": citta,
        "organizzatore": sito or urlparse(url).netloc.removeprefix("www."), "link": url,
        "iscrizione": iscrizione, "note": note, "verifica": "sì", "online": modalita,
    }


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").lower().replace("’", "'").replace("`", "'"))


def _presente(parola_chiave: str, testo: str) -> bool:
    """Vero se la frase c'è, oppure se ci sono tutte le sue parole significative."""
    k = _norm(parola_chiave)
    if len(k) <= 4:  # sigle e parole brevi (AI, IA, SSN, TLC, ETS): solo a parola intera
        return bool(re.search(rf"(?<![\w]){re.escape(k)}(?![\w])", testo))
    if k in testo:
        return True
    parole = [w for w in re.split(r"[\s']+", k) if len(w) > 3]
    return bool(parole) and all(re.search(rf"\b{re.escape(w[:-1])}", testo) for w in parole)


def punteggio_tema(tema: dict, titolo: str, testo: str) -> int:
    """Pertinenza: parole chiave del tema nel titolo (peso 3) e nel testo (peso 1, max 5)."""
    t, x = _norm(titolo), _norm(testo)
    nel_titolo = sum(1 for k in tema.get("parole_chiave", []) if _presente(k, t))
    nel_testo = sum(1 for k in tema.get("parole_chiave", []) if _presente(k, x))
    return 3 * nel_titolo + min(nel_testo, 5)


def presente_esatto(parola_chiave: str, testo: str) -> bool:
    """Come _presente, ma solo la frase intera (niente corrispondenza parola per parola)."""
    k, t = _norm(parola_chiave), _norm(testo)
    if len(k) <= 4:
        return bool(re.search(rf"(?<![\w]){re.escape(k)}(?![\w])", t))
    return bool(re.search(rf"(?<![\w]){re.escape(k)}", t))


def progetto_nel_titolo(tema: dict, titolo: str) -> bool:
    """Vero se il tema è legato a un progetto e il titolo contiene una sua parola SPECIFICA
    (le parole generiche come "transizione" o "energia" non bastano: 25/11/2026)."""
    generiche = {_norm(k) for k in PAROLE_GENERICHE_PREDEFINITE + PAROLE_GENERICHE_PROGETTI}
    return bool(tema.get("progetto_mail")) and any(
        presente_esatto(k, titolo) for k in tema.get("parole_chiave", []) if _norm(k) not in generiche)


# parole dei temi legati ai progetti troppo generiche per dare la precedenza al tema
PAROLE_GENERICHE_PROGETTI = ["salute", "sanità", "sanitario", "health", "healthcare", "transizione", "green",
                             "mobilità", "auto", "farmaci", "farmaco", "SSN", "prevenzione"]


PAROLE_GENERICHE_PREDEFINITE = [
    "energia", "energetico", "energy", "elettricità", "digitale", "digital", "ICT", "innovazione digitale",
    "trasformazione digitale PA", "salute", "sanità", "sanitario", "health", "imprese", "industria", "economia",
    "competitività", "auto", "mobilità", "ambiente", "clima", "green", "transizione", "AI", "IA", "PA",
    "pubblica amministrazione", "cloud", "connettività", "reti digitali", "spazio"]


def ha_parola_specifica(tema: dict, testo: str, generiche: set) -> bool:
    """Vero se nel testo c'è, come frase intera, almeno una parola chiave non generica del tema."""
    return any(presente_esatto(k, testo) for k in tema.get("parole_chiave", []) if _norm(k) not in generiche)


def tema_migliore(temi: list, titolo: str, testo: str = "", preferito=None):
    """Tema più pertinente. Un tema legato a un progetto (progetto_mail) che compare nel titolo
    ha la precedenza sui temi generici: "L'underwater nel Mediterraneo... capacità industriali"
    è Underwater, non Competitività solo perché contiene "industriali"."""
    punteggi = [(t, punteggio_tema(t, titolo, testo)) for t in temi]
    di_progetto = [(t, p) for t, p in punteggi if progetto_nel_titolo(t, titolo)]
    candidati = di_progetto or punteggi
    return max(candidati, key=lambda x: (x[1], x[0] is preferito))


def riclassifica_archivio(con, cfg):
    """Ricontrolla il tema degli eventi futuri già in archivio con le regole attuali (sul titolo)."""
    temi = {t["nome"]: t for t in cfg["temi"]}
    cambiati = 0
    for e in con.execute("SELECT chiave, titolo FROM eventi").fetchall():  # anno ripetuto nel titolo
        pulito = re.sub(r"\b(20\d{2})(\s+\1)+\b", r"\1", e["titolo"] or "")
        if pulito != (e["titolo"] or ""):
            con.execute("UPDATE eventi SET titolo=? WHERE chiave=?", (pulito, e["chiave"]))
    for e in con.execute("SELECT chiave, titolo, temi FROM eventi WHERE COALESCE(data_fine, data)>=?",
                         (OGGI.isoformat(),)).fetchall():
        attuali = [temi[t] for t in (e["temi"] or "").split("; ") if t in temi]
        migliore, punti = tema_migliore(cfg["temi"], e["titolo"] or "")
        if punti < 3 or migliore in attuali:
            continue
        tit = e["titolo"] or ""
        progetto_mancante = progetto_nel_titolo(migliore, tit) and not any(t.get("progetto_mail") for t in attuali)
        nessun_riscontro = all(punteggio_tema(t, tit, "") == 0 for t in attuali)
        progetto_sbagliato = any(t.get("progetto_mail") and not progetto_nel_titolo(t, tit) for t in attuali)
        if progetto_mancante or nessun_riscontro or progetto_sbagliato:
            con.execute("UPDATE eventi SET temi=?, aree=? WHERE chiave=?",
                        (migliore["nome"], migliore.get("area", ""), e["chiave"]))
            log.info("  tema corretto: %s -> %s", (e["titolo"] or "")[:60], migliore["nome"])
            cambiati += 1
    con.commit()
    if cambiati:
        log.info("Archivio: %d eventi riclassificati.", cambiati)


def sembra_evento(titolo: str, testo: str, url: str = "") -> bool:
    if re.search(r"/(event|events|evento|eventi|agenda|programma|registrazione|iscrizione)\b|"
                 r"^https?://(agenda|events?|eventi)\.|eventbrite|portale-eventi|forms\.", url.lower()):
        return True
    if any(p in titolo.lower() for p in PAROLE_EVENTO):
        return True
    t = (titolo + " " + testo[:4000]).lower()
    return sum(1 for p in PAROLE_EVENTO if p in t) >= 2


def salva_con_punteggio(con, ev, tema, punteggio, fonte, luoghi) -> bool:
    bonus = {1: 3, 2: 1, 3: 0}[livello_citta(ev.get("citta"), luoghi)]
    nuovo = salva_evento(con, ev, tema["nome"], tema.get("area", ""), fonte)
    chiave = chiave_evento(ev)
    if not con.execute("SELECT 1 FROM eventi WHERE chiave=?", (chiave,)).fetchone():
        chiave = evento_simile(con, ev) or chiave
    con.execute("UPDATE eventi SET punteggio=MAX(COALESCE(punteggio,0), ?) WHERE chiave=?",
                (punteggio + bonus, chiave))
    return nuovo


def query_tema(tema: dict, n: int, cfg: dict) -> list:
    """Costruisce le ricerche Google per un tema (in maggioranza su Roma)."""
    principale = cfg["luoghi"]["principale"]
    parole = tema.get("parole_chiave", [])[:max(n, 1)]
    query = []
    for i, k in enumerate(parole[:n]):
        luogo = principale if i < max(n - 1, 1) else ""
        m1, m2 = MESI[OGGI.month - 1], MESI[OGGI.month % 12]
        query.append(f'"{k}" (convegno OR conferenza OR forum OR "tavola rotonda") '
                     f'({m1} OR {m2}) {luogo}'.strip())
    urls = []
    for q in query:
        parametri = {"q": q, "hl": "it", "gl": "it", "num": 10}
        if cfg["apify"]["solo_pagine_recenti"]:
            parametri["tbs"] = "qdr:m"  # pagine dell'ultimo mese
        urls.append("https://www.google.com/search?" + urlencode(parametri))
    return urls


def ricerca_google_apify(urls: list, cfg: dict) -> list:
    token = os.environ.get("APIFY_TOKEN")
    if not token:
        log.error("Manca APIFY_TOKEN: imposta la chiave di Apify (vedi README).")
        return []
    endpoint = f"https://api.apify.com/v2/acts/{cfg['apify']['attore']}/run-sync-get-dataset-items"
    try:
        r = requests.post(endpoint, params={"timeout": 300},
                          headers={"Authorization": f"Bearer {token}"},
                          json={"queries": "\n".join(urls), "maxPagesPerQuery": 1,
                                "countryCode": "it", "languageCode": "it"},
                          timeout=330)
        r.raise_for_status()
    except requests.RequestException as e:
        codice = getattr(getattr(e, "response", None), "status_code", None)
        if codice == 401:
            log.error("  Apify ha rifiutato il token (401): controlla APIFY_TOKEN, deve iniziare con apify_api_")
        else:
            log.error("  errore nella ricerca Apify: %s", str(e).split("?")[0])
        return []
    risultati = []
    for pagina in r.json():
        for o in pagina.get("organicResults", []) or []:
            if o.get("url"):
                risultati.append({"url": o["url"], "titolo": o.get("title", ""),
                                  "descrizione": o.get("description", "")})
    return risultati


def cerca_per_temi_gratuito(con, cfg, solo_tema=None) -> int:
    imp, ap, luoghi, nuovi = cfg["impostazioni"], cfg["apify"], cfg["luoghi"], 0
    gia_visti = {r["url"] for r in con.execute("SELECT url FROM web_visti")}
    for tema in cfg["temi"]:
        if solo_tema and tema["nome"].lower() != solo_tema.lower():
            continue
        log.info("Ricerca Google (Apify) per tema: %s", tema["nome"])
        n = int(tema.get("ricerche", imp["ricerche_per_tema"]))
        risultati = ricerca_google_apify(query_tema(tema, n, cfg), cfg)
        candidati = []
        for ris in risultati:
            u = ris["url"].split("#")[0]
            if u in gia_visti or any(d in urlparse(u).netloc for d in DOMINI_ESCLUSI):
                continue
            gia_visti.add(u)
            candidati.append(u)
        trovati = 0
        for u in candidati[:int(ap["max_pagine_da_aprire_per_tema"])]:
            con.execute("INSERT OR REPLACE INTO web_visti VALUES (?,?)", (u, OGGI.isoformat()))
            pagina = scarica_pagina(u)
            if not pagina:
                continue
            titolo, testo, sito = pagina
            if not sembra_evento(titolo, testo, u):
                log.info("  scartata (non sembra un evento): %s", u)
                continue
            # il tema dell'evento è quello più pertinente al contenuto della pagina,
            # non quello della ricerca che l'ha trovata (prima un forum di cybersecurity
            # trovato cercando "cavi sottomarini" finiva sotto Underwater)
            tema_ev, punti = tema_migliore(cfg["temi"], titolo, testo, preferito=tema)
            if punti < int(ap["punteggio_minimo"]):
                log.info("  scartata (pertinenza %d < %s): %s", punti, ap["punteggio_minimo"], u)
                continue
            ev = estrai_evento_regole(titolo, testo, u, sito, imp, luoghi)
            if not ev:
                log.info("  scartata (nessuna data futura entro %s giorni): %s", imp["orizzonte_giorni"], u)
            elif not pulisci_evento(ev, imp):
                log.info("  scartata (dati non validi): %s", u)
            else:
                log.info("  EVENTO: %s %s, %s", ev["data"], ev["titolo"][:70], ev["citta"] or "città ?")
            if ev and pulisci_evento(ev, imp):
                trovati += 1
                nuovi += salva_con_punteggio(con, pulisci_evento(ev, imp), tema_ev, punti,
                                             "Ricerca Google", luoghi)
        con.commit()
        log.info("  %d risultati, %d pagine aperte, %d eventi validi", len(risultati),
                 min(len(candidati), int(ap["max_pagine_da_aprire_per_tema"])), trovati)
    if not solo_tema:
        scrivi_stato(con, "ultima_ricerca_web", OGGI.isoformat())
    return nuovi


# ---------------------------------------------------------------------------
# FONTI FISSE in modalità gratuita: aggregatori (es. Infoparlamento) e pagine
# eventi degli organizzatori concorrenti (es. 24 ORE Eventi, TEHA).
# ---------------------------------------------------------------------------

MESI_BREVI = {m[:3]: i + 1 for i, m in enumerate(MESI)}
RE_DATA_BLOCCO = re.compile(
    r"\b(\d{1,2})\s+(" + "|".join(MESI) + r"|gen|feb|mar|apr|mag|giu|lug|ago|set|ott|nov|dic)\b\.?"
    r"(?:\s+(20\d{2}))?", re.I)
PERCORSI_ESCLUSI = re.compile(r"/(page|categoria|category|tag|author|autore|contatti|chi-siamo|privacy|cookie|"
                              r"area-riservata|login|newsletter|feed|archivio|search|cerca)\b|/eventi/?$|#", re.I)


def date_blocco(testo: str):
    """Data di inizio e fine scritte in un elenco: "17 nov 2026", "30 nov - 01 dic 2026",
    "06 maggio 2027 - 07 maggio 2027", "Giovedì 1 aprile 2027"."""
    # date numeriche ("22/10/2025", "18.06.2026") riscritte in lettere, così valgono le stesse regole
    testo = RE_DATA_NUM.sub(lambda m: f"{int(m.group(1))} {MESI[int(m.group(2)) - 1]} {m.group(3)}"
                            if 1 <= int(m.group(2)) <= 12 else m.group(0), testo or "")
    trovate = list(RE_DATA_BLOCCO.finditer(testo))
    if not trovate:
        return None, None
    anni = [int(m.group(3)) for m in trovate if m.group(3)]

    def a_data(m, anno_vicino):
        anno = int(m.group(3)) if m.group(3) else (anno_vicino or OGGI.year)
        d = _data(m.group(1), MESI_BREVI[m.group(2).lower()[:3]], anno)
        if d and not m.group(3) and not anno_vicino and d < OGGI - dt.timedelta(days=30):
            d = _data(m.group(1), MESI_BREVI[m.group(2).lower()[:3]], anno + 1)  # "15 gen" letto a dicembre
        return d
    primo = trovate[0]
    anno_dopo = next((int(m.group(3)) for m in trovate if m.group(3)), None)
    inizio = a_data(primo, anno_dopo)
    fine = None
    if len(trovate) > 1 and re.fullmatch(r"\s*(?:-|–|al|/)\s*(?:[a-zà-ù]+\s*)?",
                                          testo[primo.end():trovate[1].start()], re.I):
        fine = a_data(trovate[1], anni[-1] if anni else None)
    if inizio and fine and fine <= inizio:
        fine = None
    return inizio, fine


def leggi_elenco_fonte(fonte: dict) -> dict:
    """Legge le pagine-elenco di una fonte e restituisce {link: (titolo, testo del blocco, inizio, fine)}."""
    trovati = {}
    filtro = re.compile(fonte["link"]) if fonte.get("link") else None
    dominio = urlparse(fonte["url"]).netloc
    prossima, n = fonte["url"], 0
    while prossima and n < int(fonte.get("max_pagine", 3)):
        n += 1
        try:
            r = requests.get(prossima, headers=HEADERS_HTTP, timeout=30)
            r.raise_for_status()
            correggi_codifica(r)
        except requests.RequestException as e:
            log.warning("  %s: impossibile aprire %s (%s)", fonte["nome"], prossima, e)
            break
        soup = BeautifulSoup(r.text, "html.parser")
        for tag in soup(["script", "style", "nav", "footer", "noscript", "header"]):
            tag.decompose()
        futuri_in_pagina = 0
        for a in soup.find_all("a", href=True):
            link = urljoin(prossima, a["href"]).split("?")[0]
            if urlparse(link).netloc != dominio or PERCORSI_ESCLUSI.search(urlparse(link).path):
                continue
            if filtro and not filtro.search(link):
                continue
            nome = html.unescape(a.get_text(" ", strip=True))
            # il blocco dell'evento: il primo contenitore che riporta una data, ma non troppo grande
            blocco, inizio, fine = a, None, None
            for _ in range(5):
                testo_b = re.sub(r"\s+", " ", blocco.get_text(" ")).strip()
                if len(testo_b) > 900:
                    break
                inizio, fine = date_blocco(testo_b)
                if inizio:
                    break
                if not blocco.parent:
                    break
                blocco = blocco.parent
            if not inizio:
                continue
            testo_b = html.unescape(re.sub(r"\s+", " ", blocco.get_text(" ")).strip())
            # titolo: il primo pezzo di testo del link che non sia una data (nei link che contengono
            # data, titolo, città e slogan, come su 24 ORE Eventi, si tiene solo il titolo)
            pezzi = [html.unescape(t).strip() for t in a.stripped_strings]
            pezzi = [t for t in pezzi if len(t) >= 8 and not RE_DATA_BLOCCO.fullmatch(t)
                     and RE_DATA_BLOCCO.sub("", t).strip(" -–,") ]
            titolo = pezzi[0] if pezzi else RE_DATA_BLOCCO.sub(" ", nome)
            titolo = RE_DATA_BLOCCO.sub(" ", titolo) if RE_DATA_BLOCCO.match(titolo) else titolo
            titolo = re.sub(r"^[\s\-–,|·]+|\s+[\-–]\s*$", "", re.sub(r"\s+", " ", titolo)).strip()
            if len(titolo) < 12:
                vicino = blocco.find(["h1", "h2", "h3", "h4", "strong"])
                titolo = vicino.get_text(" ", strip=True) if vicino else titolo
            if len(titolo) < 12:
                continue
            if (fine or inizio) >= OGGI:
                futuri_in_pagina += 1
            prec = trovati.get(link)
            if not prec or len(titolo) > len(prec[0]):
                trovati[link] = (titolo[:250], testo_b[:600], inizio, fine)
        if not futuri_in_pagina:  # elenco ordinato: niente più eventi futuri nelle pagine seguenti
            break
        succ = soup.find("a", rel="next") or next(
            (a for a in soup.find_all("a", href=True)
             if a.get_text(strip=True).lower() in TESTI_PAGINA_SUCC
             or a.get_text(strip=True).lower().startswith("successiv")), None)  # "Successivi 12 elementi »"
        prossima = urljoin(prossima, succ["href"]) if succ else None
    return trovati


def leggi_fonti_gratuito(con, cfg) -> int:
    imp, luoghi, nuovi = cfg["impostazioni"], cfg["luoghi"], 0
    con.execute("CREATE TABLE IF NOT EXISTS fonti_visti (link TEXT PRIMARY KEY, fonte TEXT, "
                "pertinente INTEGER, valutato_il TEXT)")
    gia_visti = {r["link"] for r in con.execute("SELECT link FROM fonti_visti")}
    limite = OGGI + dt.timedelta(days=int(imp["orizzonte_giorni"]))
    generiche = {_norm(k) for k in (imp.get("parole_generiche") or PAROLE_GENERICHE_PREDEFINITE)}
    # prima le pagine degli organizzatori: i loro dati (sede, città) valgono più di quelli degli aggregatori
    ordinate = sorted(cfg["fonti"], key=lambda f: f.get("tipo", "aggregatore") != "organizzatore")
    for fonte in ordinate:
        if fonte.get("attiva") is False or not fonte.get("url"):
            continue
        log.info("Lettura fonte: %s", fonte["nome"])
        elenco = leggi_elenco_fonte(fonte)
        da_valutare = {l: v for l, v in elenco.items() if l not in gia_visti}
        log.info("  %d eventi in elenco, %d da valutare", len(elenco), len(da_valutare))
        trovati = 0
        for link, (titolo, blocco, inizio, fine) in da_valutare.items():
            if (fine or inizio) < OGGI or inizio > limite:
                continue  # passato o troppo lontano: si rivaluta in un'altra esecuzione
            tema, punti = tema_migliore(cfg["temi"], titolo + " " + blocco)
            pertinente = punti >= 3
            # gli aggregatori pubblicano eventi di ogni tipo: serve almeno una parola chiave
            # specifica ("efficienza energetica", "data center"), non solo "energia" o "competitività"
            if pertinente and fonte.get("tipo", "aggregatore") == "aggregatore":
                specifici = [t for t in cfg["temi"] if ha_parola_specifica(t, titolo + " " + blocco, generiche)]
                if specifici:
                    tema, punti = tema_migliore(specifici, titolo + " " + blocco)
                    punti = max(punti, 3)
                else:
                    pertinente = False
            con.execute("INSERT OR REPLACE INTO fonti_visti VALUES (?,?,?,?)",
                        (link, fonte["nome"], int(pertinente), OGGI.isoformat()))
            if not pertinente:
                log.info("  non pertinente: %s", titolo[:90])
                continue
            pagina = scarica_pagina(link, limite=20000)
            testo_scheda = pagina[1] if pagina else ""
            data_testo = f"{inizio.day} {MESI[inizio.month - 1]} {inizio.year}"
            ev = estrai_evento_regole(titolo, data_testo + "\n" + blocco + "\n" + testo_scheda, link, "",
                                      imp, luoghi, escludi_oggi=False)
            if not ev:
                log.info("  pertinente ma senza dati leggibili: %s", link)
                continue
            # la città scritta nell'elenco accanto all'evento vale più di quella trovata nella scheda,
            # dove "Roma" può comparire nel menu o nel piè di pagina del sito
            citta_elenco = [(m.start(), c) for c in CITTA_NOTE
                            for m in [re.search(rf"\b{c}\b", titolo + " " + blocco)] if m]
            if citta_elenco:
                ev["citta"] = min(citta_elenco)[1].replace("Brussels", "Bruxelles")
            if ev.get("sala"):  # "Roma, Palazzo Rospigliosi, Via XXIV Maggio 43" -> "Palazzo Rospigliosi"
                sala = ev["sala"]
                if ev.get("via"):
                    sala = sala.replace(ev["via"], "")
                if ev.get("citta"):
                    sala = re.sub(rf"^\s*{re.escape(ev['citta'])}\s*[,–-]\s*", "", sala)
                ev["sala"] = sala.strip(" ,–-") or None
            ev["data"] = inizio.isoformat()  # la data dell'elenco è la più affidabile
            ev["data_fine"] = fine.isoformat() if fine else None
            ev["organizzatore"] = fonte.get("organizzatore") if fonte.get("tipo") == "organizzatore" else None
            ev = pulisci_evento(ev, imp)
            if ev:
                log.info("  EVENTO: %s %s, %s [%s]", ev["data"], ev["titolo"][:70], ev["citta"] or "città ?",
                         tema["nome"])
                trovati += 1
                nuovi += salva_con_punteggio(con, ev, tema, punti, fonte["nome"], luoghi)
        con.commit()
        log.info("  %d eventi pertinenti da %s", trovati, fonte["nome"])
    return nuovi


def controlla_target_gratuito(con, cfg) -> int:
    """Cerca i nomi dei soggetti target (e i loro alias) nella pagina e nel programma degli eventi."""
    target = cfg["target"]
    if not target:
        log.warning("Modulo target attivo ma l'elenco 'target' in config.yaml è vuoto.")
        return 0
    da_controllare = con.execute(
        "SELECT * FROM eventi WHERE target_controllato=0 AND COALESCE(data_fine, data)>=? AND link IS NOT NULL",
        (OGGI.isoformat(),)).fetchall()
    log.info("Modulo target: %d eventi da controllare", len(da_controllare))
    trovate = 0
    for ev in da_controllare:
        testo = scarica_testo(ev["link"], segui_programma=True)
        for t in target:
            for nome in [t["nome"]] + list(t.get("alias") or []):
                m = re.search(rf"\b{re.escape(nome)}\b", testo, re.I)
                if m:
                    evidenza = re.sub(r"\s+", " ", testo[max(0, m.start() - 80): m.end() + 80]).strip()
                    cur = con.execute("INSERT OR IGNORE INTO presenze VALUES (?,?,?,?,?,?,?)",
                                      (ev["chiave"], t["nome"], None, None, "menzionato nel programma",
                                       evidenza, OGGI.isoformat()))
                    trovate += cur.rowcount
                    break
        con.execute("UPDATE eventi SET target_controllato=1 WHERE chiave=?", (ev["chiave"],))
        con.commit()
    log.info("  %d nuove presenze di soggetti target", trovate)
    return trovate


# ---------------------------------------------------------------------------
# MONITORAGGIO SOGGETTI: una persona (o un ente) da seguire per un periodo.
# Si cerca il nome nei programmi degli eventi in archivio e, con Apify, su Google.
# Solo partecipazioni a eventi pubblici di figure pubbliche o istituzionali.
# ---------------------------------------------------------------------------

SCHEMA_SOGGETTI = """
CREATE TABLE IF NOT EXISTS soggetti (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nome TEXT NOT NULL,
    alias TEXT,
    nota TEXT,
    fino_al TEXT,
    creato_il TEXT,
    ultimo_controllo TEXT,
    ultima_ricerca_web TEXT
);
CREATE TABLE IF NOT EXISTS presenze_soggetti (
    soggetto_id INTEGER,
    link TEXT,
    chiave_evento TEXT,
    data TEXT,
    titolo TEXT,
    citta TEXT,
    evidenza TEXT,
    fonte TEXT,
    trovato_il TEXT,
    visto INTEGER DEFAULT 0,
    tipo TEXT DEFAULT 'soggetto',
    persona TEXT DEFAULT '',
    ruolo_persona TEXT,
    UNIQUE(soggetto_id, link, tipo, persona)
);
CREATE TABLE IF NOT EXISTS testi_eventi (
    chiave TEXT PRIMARY KEY,
    testo TEXT,
    scaricato_il TEXT
);
"""


def prepara_soggetti(con):
    colonne_p = {r[1] for r in con.execute("PRAGMA table_info(presenze_soggetti)")}
    if colonne_p and "tipo" not in colonne_p:  # versione precedente: si ricrea la tabella con i nuovi campi
        con.execute("ALTER TABLE presenze_soggetti RENAME TO presenze_soggetti_vecchia")
        con.executescript(SCHEMA_SOGGETTI)
        con.execute("""INSERT OR IGNORE INTO presenze_soggetti (soggetto_id, link, chiave_evento, data, titolo, citta,
                       evidenza, fonte, trovato_il, visto) SELECT soggetto_id, link, chiave_evento, data, titolo, citta,
                       evidenza, fonte, trovato_il, visto FROM presenze_soggetti_vecchia""")
        con.execute("DROP TABLE presenze_soggetti_vecchia")
    con.executescript(SCHEMA_SOGGETTI)
    colonne_s = {r[1] for r in con.execute("PRAGMA table_info(soggetti)")}
    for col in ("ruolo", "azienda", "cerca_carica"):
        if col not in colonne_s:
            con.execute(f"ALTER TABLE soggetti ADD COLUMN {col} TEXT")
    colonne_p = {r[1] for r in con.execute("PRAGMA table_info(presenze_soggetti)")}
    for col in ("corrispondenza", "conferma"):
        if col not in colonne_p:
            con.execute(f"ALTER TABLE presenze_soggetti ADD COLUMN {col} TEXT")
    con.commit()


PAROLE_NON_NOMI = {
    "presidente", "vicepresidente", "direttore", "direttrice", "amministratore", "delegato", "delegata", "ministro",
    "ministra", "sottosegretario", "sottosegretaria", "senatore", "senatrice", "onorevole", "deputato", "deputata",
    "segretario", "segretaria", "generale", "responsabile", "head", "chief", "officer", "ceo", "manager", "partner",
    "founder", "sala", "roma", "milano", "italia", "italiana", "italiano", "senato", "camera", "repubblica",
    "programma", "saluti", "istituzionali", "tavola", "rotonda", "modera", "moderano", "modera:", "intervengono",
    "interviene", "conclusioni", "introduce", "apertura", "lavori", "keynote", "panel", "coffee", "break", "light",
    "lunch", "registrazione", "ore", "dott", "dott.ssa", "prof", "ing", "avv", "sen", "on", "fondazione",
    "associazione", "istituto", "università", "gruppo", "società", "spa", "s.p.a", "srl", "unione", "europea",
    "commissione", "parlamento", "agenzia", "autorità", "regione", "comune", "ministero", "public", "affairs",
    "relazioni", "esterne", "istituzionali", "affari", "regolatori", "comunicazione", "sostenibilità", "energia",
    "digitale", "salute", "sanità", "the", "and", "of", "vice", "president", "director", "senior", "national"}
RE_NOME_PERSONA = re.compile(
    r"\b([A-ZÀ-Ý][a-zà-ÿ'’]{1,20}(?:\s+(?:(?:de|di|da|del|della|dei|De|Di|Da|Del|Della|Dal|Dalla|Lo|La|Li|"
    r"van|von|Van|Von)\s+)?[A-ZÀ-Ý][a-zà-ÿ'’]{1,20}){1,3})\b")


def rappresentanti(testo: str, aziende: list, escludi: list) -> list:
    """Persone citate accanto al nome dell'azienda: "Mario Rossi, Direttore Affari Regolatori, Enel"
    oppure "Mario Rossi (Enel)". Restituisce [(persona, ruolo, estratto)]; persona vuota se l'azienda
    compare senza un nome riconoscibile."""
    trovati, escludi_n = [], {normalizza(e) for e in escludi}
    for az in aziende:
        schema = r"\s+".join(re.escape(p) for p in az.split())
        for m in re.finditer(rf"(?<![\w]){schema}(?![\w])", testo or "", re.I):
            prima = testo[max(0, m.start() - 160): m.start()]
            riga = prima.split("\n")[-1] if "\n" in prima[-120:] else prima
            estratto = re.sub(r"\s+", " ", testo[max(0, m.start() - 140): m.end() + 60]).strip()
            persona, ruolo = "", None
            candidati = [c for c in RE_NOME_PERSONA.finditer(riga)
                         if not any(w.lower().strip(".,:") in PAROLE_NON_NOMI for w in c.group(1).split()[:1])
                         and not all(w.lower() in PAROLE_NON_NOMI for w in c.group(1).split())]
            if candidati:
                c = candidati[-1]  # il nome più vicino all'azienda
                nome = " ".join(w for w in c.group(1).split() if w.lower() not in PAROLE_NON_NOMI)
                if len(nome.split()) >= 2:
                    persona = nome
                    ruolo = re.sub(r"^[\s,–\-–(:]+|[\s,–\-(:]+$", "", riga[c.end():]).strip() or None
                    if ruolo and len(ruolo) > 90:
                        ruolo = None
            if persona and normalizza(persona) in escludi_n:
                continue
            trovati.append((persona, ruolo, estratto))
    # una riga per persona (o una sola riga "azienda presente" se nessun nome)
    visti, unici = set(), []
    for p, r, e in trovati:
        k = normalizza(p)
        if k not in visti:
            visti.add(k)
            unici.append((p, r, e))
    if any(p for p, _, _ in unici):
        unici = [x for x in unici if x[0]]
    return unici


ACCENTI = str.maketrans("àáâäèéêëìíîïòóôöùúûüÀÁÂÄÈÉÊËÌÍÎÏÒÓÔÖÙÚÛÜ’`", "aaaaeeeeiiiioooouuuuAAAAEEEEIIIIOOOOUUUU''")
PARTICELLE = {"de", "di", "da", "del", "della", "dei", "dal", "dalla", "lo", "la", "li", "van", "von", "d'"}
TITOLI = (r"On\.?|Onorevole|Sen\.?|Senatore|Senatrice|Dott\.?(?:ssa)?|Dottor|Dottoressa|Prof\.?(?:ssa)?|Professor|"
          r"Professoressa|Ing\.?|Avv\.?|Ministro|Ministra|Viceministro|Viceministra|Vice\s+Ministro|Sottosegretario|"
          r"Sottosegretaria|Presidente|Vicepresidente|Assessore|Assessora|Commissario|Commissaria|Direttore|Direttrice|"
          r"Amministratore\s+Delegato|Amministratrice\s+Delegata|AD|CEO|Sindaco|Sindaca|Governatore|Segretario|Segretaria")
LIVELLI = {"nome": "nome completo", "alias": "altro nome indicato", "iniziale": "iniziale e cognome: da verificare",
           "titolo": "titolo e cognome: da verificare", "carica": "solo la carica: da verificare"}


def cognome_di(nome: str) -> str:
    parti = nome.split()
    if len(parti) >= 3 and parti[-2].lower() in PARTICELLE:
        return " ".join(parti[-2:])
    return parti[-1] if parti else ""


def schema_parole(testo: str) -> str:
    return r"\s+".join(re.escape(p.translate(ACCENTI)) for p in testo.split())


def varianti_nome(nome: str, alias: str = "", ruolo: str = "", cerca_carica: bool = False) -> list:
    """Forme con cui cercare un soggetto, dalla più sicura alla meno sicura: [(livello, schema regex)].
    Il confronto ignora maiuscole e accenti."""
    nome = (nome or "").strip()
    v = []
    if nome:
        parti = nome.split()
        cognome = cognome_di(nome)
        primo = parti[0]
        v.append(("nome", schema_parole(nome)))
        if len(parti) == 2:
            v.append(("nome", schema_parole(f"{parti[1]} {parti[0]}")))
        if len(parti) > 2 and cognome != " ".join(parti[1:]):  # "Anna Maria De Luca" -> "Anna De Luca"
            v.append(("nome", schema_parole(f"{primo} {cognome}")))
        if len(parti) >= 2:
            v.append(("iniziale", rf"{re.escape(primo[0])}\.\s*{schema_parole(cognome)}"))
            v.append(("titolo", rf"(?:{TITOLI})(?:\s+[\w'’.]+){{0,3}}?\s+{schema_parole(cognome)}"))
    for a in re.split(r"[;,]", alias or ""):
        if len(a.strip()) >= 4:
            v.append(("alias", schema_parole(a.strip())))
    if cerca_carica and len((ruolo or "").strip()) >= 8:
        v.append(("carica", schema_parole(ruolo.strip())))
    return v


PAROLE_VUOTE_RUOLO = {"della", "delle", "dello", "degli", "dell", "del", "dei", "per", "and", "the", "con", "sulla",
                      "alla", "alle", "agli", "nazionale", "italiana", "italiano", "italia"}
CONFERME = {
    "azienda": "confermato: nome e azienda", "ruolo": "confermato: nome e ruolo",
    "azienda_evento": "azienda citata nell'evento, non accanto al nome", "titolo": "titolo coerente con il ruolo noto",
    "nessuna": "nessuna conferma da azienda o ruolo: possibile omonimo",
    "non_verificabile": "nome completo (aggiungi ruolo o azienda per confermare)"}


def parole_ruolo(ruolo: str) -> list:
    return [w for w in re.split(r"[\s,;'’/()-]+", (ruolo or "").translate(ACCENTI).lower())
            if len(w) > 3 and w not in PAROLE_VUOTE_RUOLO]


def conferma_vicina(semplice: str, inizio: int, fine: int, aziende: list, ruolo: str):
    """Cerca azienda e ruolo accanto al nome (stessa riga o riga successiva, dove i programmi scrivono
    ruolo ed ente del relatore) e, in subordine, nel resto della pagina dell'evento."""
    inizio_riga = semplice.rfind("\n", 0, inizio) + 1
    fine_riga = semplice.find("\n", fine)
    fine_riga = len(semplice) if fine_riga < 0 else fine_riga
    riga_dopo_fine = semplice.find("\n", fine_riga + 1)
    riga_dopo_fine = len(semplice) if riga_dopo_fine < 0 else riga_dopo_fine
    zona = semplice[max(inizio_riga, inizio - 150): min(riga_dopo_fine, fine + 220)].lower()
    for az in aziende:
        if re.search(rf"(?<![\w]){schema_parole(az)}(?![\w])", zona, re.I):
            return "azienda"
    pr = parole_ruolo(ruolo)
    if pr:
        trovate = sum(1 for w in pr if re.search(rf"\b{re.escape(w)}", zona))
        if trovate >= max(1, (len(pr) + 1) // 2):
            return "ruolo"
    for az in aziende:
        if re.search(rf"(?<![\w]){schema_parole(az)}(?![\w])", semplice, re.I):
            return "azienda_evento"
    return "nessuna" if (aziende or pr) else "non_verificabile"


def trova_nome(testo: str, varianti: list, aziende: list = None, ruolo: str = ""):
    """Cerca il soggetto nel testo e restituisce la citazione più affidabile:
    (estratto, livello, come_citato, conferma), oppure None.
    - livello: come è scritto il nome (nome completo, alias, iniziale, titolo, carica);
    - conferma: se accanto al nome compaiono l'azienda o il ruolo noti (contro gli omonimi).
    Iniziale+cognome e titolo+cognome valgono solo se confermati da azienda o ruolo."""
    if not testo:
        return None
    aziende = [a for a in (aziende or []) if len(a.strip()) >= 2]
    semplice = testo.translate(ACCENTI)  # stessa lunghezza del testo: le posizioni coincidono
    punti_livello = {"nome": 3, "alias": 3, "iniziale": 1, "titolo": 1, "carica": 1}
    punti_conferma = {"azienda": 3, "ruolo": 2, "titolo": 1, "azienda_evento": 1, "nessuna": 0, "non_verificabile": 0}
    migliore = None
    for livello, schema in varianti:
        if isinstance(livello, str) and livello not in LIVELLI:  # compatibilità: elenco di semplici nomi
            livello, schema = "nome", schema_parole(livello)
        for m in re.finditer(rf"(?<![\w]){schema}(?![\w])", semplice, re.I):
            conferma = conferma_vicina(semplice, m.start(), m.end(), aziende, ruolo)
            if livello == "titolo" and conferma not in ("azienda", "ruolo"):
                titolo_usato = semplice[m.start():m.end()].split()[0].lower().rstrip(".")
                if titolo_usato in parole_ruolo(ruolo):  # "Ministro Urso" e ruolo noto "Ministro delle Imprese…"
                    conferma = "titolo"
            if livello in ("iniziale", "titolo") and conferma not in ("azienda", "ruolo", "titolo"):
                continue  # "Presidente Rossi" senza azienda né ruolo accanto: troppo incerto
            punti = punti_livello[livello] + punti_conferma[conferma]
            if migliore and punti <= migliore[0]:
                continue
            estratto = re.sub(r"\s+", " ", testo[max(0, m.start() - 120): m.end() + 120]).strip()
            dopo = testo[m.end(): m.end() + 120].split("\n")[0]
            come = None
            if re.match(r"\s*[,(–\-:]", dopo):  # "Mario Rossi, Direttore…" / "Mario Rossi (Enel)"
                come = re.sub(r"^[\s,–\-(:]+", "", dopo).split(")")[0].strip(" ,;.–-") or None
            if livello in ("titolo", "carica"):
                come = re.sub(r"\s+", " ", testo[m.start():m.end()]).strip()
            if come and (len(come) > 90 or len(come) < 3):
                come = None
            migliore = (punti, (estratto, livello, come, conferma))
    return migliore[1] if migliore else None


def testo_evento(con, ev) -> str:
    """Testo della scheda e del programma di un evento, conservato per 3 giorni."""
    r = con.execute("SELECT testo, scaricato_il FROM testi_eventi WHERE chiave=?", (ev["chiave"],)).fetchone()
    if r and r["scaricato_il"] and (OGGI - dt.date.fromisoformat(r["scaricato_il"])).days < 3:
        return r["testo"] or ""
    if not ev["link"]:
        return ""
    if "portale-eventi.example" in ev["link"]:  # un portale di eventi non si consulta più
        return (r["testo"] or "") if r else ""
    testo = scarica_testo(ev["link"], segui_programma=True)
    con.execute("INSERT OR REPLACE INTO testi_eventi VALUES (?,?,?)", (ev["chiave"], testo, OGGI.isoformat()))
    return testo


def query_soggetto(nome: str) -> list:
    q = f'"{nome}" (convegno OR conferenza OR forum OR evento OR "tavola rotonda" OR interviene OR interverrà)'
    return ["https://www.google.com/search?" + urlencode({"q": q, "hl": "it", "gl": "it", "num": 10,
                                                         "tbs": "qdr:m"})]


RUOLO_PROFESSIONALE = re.compile(
    r"\b(manager|director|direttore|direttrice|responsabile|head|chief|officer|ceo|cfo|cto|coo|cio|ad|"
    r"amministratore|amministratrice|presidente|vicepresidente|president|founder|fondatore|fondatrice|"
    r"partner|engineer|ingegnere|lead|vp|vice president|country|public policy|policy|affari|relazioni|"
    r"government|regulatory|consigliere|consigliera|segretario|segretaria|analyst|specialist|advisor|"
    r"consulente|coordinatore|coordinatrice|dirigente|executive|senior|counsel|legale|ricercatore|"
    r"ricercatrice|economist|economista|portavoce|delegato|delegata|sales|marketing|communications?|"
    r"comunicazione|strategy|strategia|business|sviluppo|account)\b", re.I)


def pagina_articolo(titolo: str, link: str):
    """Motivo per cui una pagina è un articolo e non vale come presenza a un evento (None = va bene)."""
    motivo = motivo_rumore(titolo, link)
    if motivo and motivo != "pagina elenco, non scheda dell'evento":
        return motivo
    return None


def rappresentante_valido(persona: str, ruolo, aziende: list) -> bool:
    """Una presenza "azienda" vale solo se è una persona con un ruolo professionale (non un prodotto,
    non un nome qualsiasi vicino al nome dell'azienda in un articolo)."""
    if not persona or not ruolo or len(persona.split()) > 4:
        return False
    if any(normalizza(a) in normalizza(persona) for a in aziende):
        return False
    return bool(RUOLO_PROFESSIONALE.search(ruolo))


def controlla_soggetti(con, cfg, solo_id=None, forza_web=False) -> list:
    """Controlla i soggetti attivi. Restituisce le nuove presenze trovate [(nome, data, titolo)]."""
    prepara_soggetti(con)
    imp, luoghi = cfg["impostazioni"], cfg["luoghi"]
    sql = "SELECT * FROM soggetti WHERE (fino_al IS NULL OR fino_al>=?)"
    parametri = [OGGI.isoformat()]
    if solo_id is not None:
        sql += " AND id=?"
        parametri.append(solo_id)
    soggetti = con.execute(sql, parametri).fetchall()
    if not soggetti:
        return []
    log.info("Monitoraggio soggetti: %d attivi", len(soggetti))
    nuove = []

    def registra(sog, link, chiave, data, titolo, citta, evidenza, fonte, tipo="soggetto", persona="", ruolo=None,
                 livello=None, conferma=None):
        if link_escluso(con, link):
            return  # link tolto a mano dal sito
        cur = con.execute("INSERT OR IGNORE INTO presenze_soggetti (soggetto_id, link, chiave_evento, data, titolo, "
                          "citta, evidenza, fonte, trovato_il, tipo, persona, ruolo_persona, corrispondenza, conferma) "
                          "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                          (sog["id"], link, chiave, data, titolo, citta, evidenza, fonte, OGGI.isoformat(),
                           tipo, persona or "", ruolo, livello, conferma))
        if not cur.rowcount and tipo == "soggetto" and livello:  # già trovata: si aggiorna con la verifica attuale
            con.execute("UPDATE presenze_soggetti SET corrispondenza=?, conferma=?, evidenza=?, ruolo_persona=? WHERE "
                        "soggetto_id=? AND link=? AND tipo='soggetto' AND persona=''",
                        (livello, conferma, evidenza, ruolo, sog["id"], link))
        if cur.rowcount:
            chi = sog["nome"] if tipo == "soggetto" else f"{persona or sog['azienda']} ({sog['azienda']})"
            nuove.append((chi, data, titolo))
            log.info("  PRESENZA %s: %s -> %s %s", tipo, chi, data, (titolo or "")[:70])

    def aziende_di(sog):
        return [a.strip() for a in re.split(r";", sog["azienda"] or "") if len(a.strip()) >= 2]

    def controlla_testo(sog, testo, link, chiave, data, titolo, luogo, fonte):
        if pagina_articolo(titolo, link):
            return  # gli articoli non valgono come presenza a un evento
        nomi = varianti[sog["id"]]
        trovato = trova_nome(testo, nomi, aziende_di(sog), sog["ruolo"] or "") if nomi else None
        if trovato:
            estratto, livello, come, conferma = trovato
            registra(sog, link, chiave, data, titolo, luogo, estratto, fonte, ruolo=come, livello=livello,
                     conferma=conferma)
        aziende = aziende_di(sog)
        if aziende:
            esclusi = [sog["nome"]] + [a for a in re.split(r"[;,]", sog["alias"] or "") if a.strip()]
            for persona, ruolo, estratto in rappresentanti(testo, aziende, [e for e in esclusi if e]):
                if not rappresentante_valido(persona, ruolo, aziende):
                    continue  # l'azienda è solo citata: nessuna persona con un ruolo
                registra(sog, link, chiave, data, titolo, luogo, estratto, fonte, "azienda", persona, ruolo)

    # 1) programmi degli eventi già in archivio
    eventi = con.execute("SELECT * FROM eventi WHERE COALESCE(data_fine, data)>=? AND link IS NOT NULL "
                         "ORDER BY data", (OGGI.isoformat(),)).fetchall()
    varianti = {s["id"]: varianti_nome(s["nome"], s["alias"], s["ruolo"], s["cerca_carica"] == "1")
                for s in soggetti}
    for ev in eventi:
        testo = ev["titolo"] + "\n" + testo_evento(con, ev)
        luogo = ", ".join(x for x in (ev["sala"], ev["citta"]) if x)
        for sog in soggetti:
            controlla_testo(sog, testo, ev["link"], ev["chiave"], ev["data"], ev["titolo"], luogo, "Programma evento")
        con.commit()

    # 2) ricerca Google (Apify): alla prima aggiunta e poi una volta a settimana per soggetto
    if os.environ.get("APIFY_TOKEN"):
        for sog in soggetti:
            ultima = sog["ultima_ricerca_web"]
            if not forza_web and ultima and (OGGI - dt.date.fromisoformat(ultima)).days < 7:
                continue
            cerca = [x for x in [sog["nome"]] + aziende_di(sog)[:1] if (x or "").strip()]
            log.info("  ricerca Google per: %s", " / ".join(cerca))
            risultati = []
            for x in cerca:
                risultati += ricerca_google_apify(query_soggetto(x), cfg)[:8]
            for ris in risultati:
                u = ris["url"].split("#")[0]
                if any(d in urlparse(u).netloc for d in DOMINI_ESCLUSI):
                    continue
                pagina = scarica_pagina(u)
                if not pagina:
                    continue
                titolo, testo, sito = pagina
                if not sembra_evento(titolo, testo, u):
                    continue
                ev = estrai_evento_regole(titolo, testo, u, sito, imp, luoghi)
                if ev:
                    luogo = ", ".join(x for x in (ev.get("sala"), ev.get("citta")) if x)
                    controlla_testo(sog, titolo + "\n" + testo, u, None, ev["data"], ev["titolo"], luogo,
                                    "Ricerca Google")
            con.execute("UPDATE soggetti SET ultima_ricerca_web=? WHERE id=?", (OGGI.isoformat(), sog["id"]))
            con.commit()
    for sog in soggetti:
        con.execute("UPDATE soggetti SET ultimo_controllo=? WHERE id=?",
                    (dt.datetime.now().strftime("%Y-%m-%d %H:%M"), sog["id"]))
    con.commit()
    log.info("  %d nuove presenze di soggetti monitorati", len(nuove))
    return nuove


def notifica_mac(titolo: str, testo: str):
    """Notifica del Mac (Centro notifiche). Non fa nulla su altri sistemi."""
    if sys.platform != "darwin":
        return
    pulisci = lambda t: t.replace("\\", " ").replace('"', "'")
    subprocess.run(["osascript", "-e", f'display notification "{pulisci(testo)[:200]}" '
                                         f'with title "{pulisci(titolo)}" sound name "Glass"'], check=False)


def avvisa_presenze(nuove: list):
    if not nuove:
        return
    if len(nuove) == 1:
        nome, data, titolo = nuove[0]
        testo = f"{nome}: {data_it(data)} - {titolo}"
    else:
        testo = f"{len(nuove)} nuove presenze: " + "; ".join(sorted({n for n, _, _ in nuove}))
    notifica_mac("Monitoraggio soggetti I-Com", testo)


def genera_file_chatgpt(con, cfg, eventi: list, inizio, fine):
    """File da incollare nel ChatGPT dell'ufficio: istruzioni + eventi candidati del periodo."""
    m, luoghi = cfg["mail"], cfg["luoghi"]
    struttura = "\n".join(f"- Area {a['nome']}; progetti: {', '.join(a.get('progetti', []))}" for a in m["aree"])
    struttura += ("\n  Ogni progetto sta in una sola area e ogni evento compare una sola volta. Gli eventi che "
                  "riguardano insieme più aree e non appartengono a un progetto vanno in Area Trasversale, "
                  f"sotto \"{TRA_AREE}\".")
    righe = []
    for e in sorted(eventi, key=lambda e: (livello_citta(e["citta"], luoghi), e["data"])):
        righe.append(" | ".join(str(x) for x in (
            data_mail(e["data"], e["data_fine"]), e["titolo"], e["sala"] or "", e["via"] or "",
            e["citta"] or "", ora_mail(e["ora"]) or "", e["online"] or "", e["link"] or "", e["iscrizione"] or "",
            e["note"] or "", f"temi: {e['temi']}",
            "collocazione proposta: " + " > ".join(x for x in colloca(e, cfg)[::2] if x != "generali"))))
    testo = f"""Lavori per I-Com, Istituto per la Competitività. Qui sotto trovi gli eventi esterni raccolti in automatico da fonti online dal {inizio.strftime('%d/%m')} al {fine.strftime('%d/%m/%Y')}. I dati sono estratti con regole automatiche e possono contenere errori.

Prepara la bozza della mail settimanale interna:
1. Apri i link degli eventi che selezioni e verifica data, sede, via e orario; correggi i dati sbagliati e scarta gli eventi già passati, non pubblici o fuori tema.
2. Seleziona al massimo {m['max_eventi_per_area']} eventi per area, privilegiando rilevanza per i temi e i progetti di I-Com e il livello istituzionale di organizzatori e relatori.
3. Priorità geografica: Roma, poi Milano. Eventi in altre città o solo online solo se molto affini a un tema o progetto specifico, al massimo {luoghi['max_altre_citta_per_area']} per area, in fondo alla sezione.
4. Struttura per area e, dentro ogni area, prima gli eventi generali e poi "Progetti:" con i singoli progetti:
{struttura}
5. Formato di ogni evento, su una riga: "24 novembre, Titolo, Sede e sala, Via e civico, Città, ore 10.00-12.30, in presenza e online, link evento: URL". Dopo l'orario scrivi "in presenza e online" se l'evento si può seguire anche in diretta streaming, web TV o collegamento da remoto, oppure "solo online" se non c'è una sede fisica; se la pagina non lo dice, non scrivere nulla. La colonna "online" qui sotto è un'indicazione automatica: verificala aprendo il link. Se l'iscrizione è via email aggiungi sotto "Per iscriversi scrivere a: indirizzo". Se è annunciata la presenza di ministri o vertici istituzionali, o una diretta streaming, aggiungi sotto una nota tra parentesi.
6. Inizia con:
{m['apertura'].strip()}
7. Non inventare nulla. Rispondi solo con la bozza della mail.

EVENTI CANDIDATI (data | titolo | sede | via | città | ore | online | link | iscrizione | note | temi | collocazione proposta, da correggere se sbagliata):
""" + "\n".join(righe) + "\n"
    cartella = BASE / m["cartella"]
    cartella.mkdir(exist_ok=True)
    percorso = cartella / f"per_chatgpt_{OGGI.isoformat()}.txt"
    percorso.write_text(testo, encoding="utf-8")
    log.info("File per ChatGPT salvato: %s", percorso)
    return percorso


# ---------------------------------------------------------------------------
# Collocazione degli eventi: area e progetto (unica regola per Excel e mail)
# ---------------------------------------------------------------------------

TRA_AREE = "Eventi tra più aree"


def _parole_nel_titolo(parole, titolo) -> bool:
    return any(presente_esatto(k, titolo) for k in parole or [] if str(k).strip())


def progetto_da_regole(titolo: str, cfg: dict):
    """Primo progetto (nell'ordine di regole_progetti) le cui parole chiave sono nel titolo.
    Le parole in "escludi" bloccano il progetto; i gruppi "insieme" devono esserci tutti."""
    progetti_validi = {p for a in cfg["mail"]["aree"] for p in a.get("progetti", [])}
    for nome, regola in (cfg.get("regole_progetti") or {}).items():
        if nome not in progetti_validi or not isinstance(regola, dict):
            continue
        if _parole_nel_titolo(regola.get("escludi"), titolo):
            continue
        if _parole_nel_titolo(regola.get("parole_chiave"), titolo):
            return nome
        gruppi = regola.get("insieme") or []
        if gruppi and all(_parole_nel_titolo(g, titolo) for g in gruppi):
            return nome
    return None


def colloca_automatica(e, cfg):
    """Collocazione con le regole, senza tener conto delle correzioni manuali."""
    aree_cfg = [a["nome"] for a in cfg["mail"]["aree"]]
    area_progetto = {p: a["nome"] for a in cfg["mail"]["aree"] for p in a.get("progetti", [])}
    p = progetto_da_regole(e.get("titolo") or "", cfg)
    if p in area_progetto:
        return area_progetto[p], p, p
    temi_cfg = {t["nome"]: t for t in cfg["temi"]}
    temi_ev = [t for t in (e.get("temi") or "").split("; ") if t]
    aree = []
    for t in temi_ev:
        for a in str(temi_cfg.get(t, {}).get("area") or "").split(";"):
            a = a.strip()
            if a in aree_cfg and a not in aree:
                aree.append(a)
    if not aree:
        aree = [a.strip() for a in (e.get("aree") or "").split(";") if a.strip() in aree_cfg]
    tematiche = [a for a in aree if a != "Trasversale"]
    if len(tematiche) > 1 and "Trasversale" in aree_cfg:
        return "Trasversale", None, TRA_AREE
    return (tematiche or aree or ["Trasversale"])[0], None, "generali"


def colloca(e, cfg):
    """Restituisce (area, progetto, sezione) per un evento.
    1. se dal sito è stata scelta a mano un'area (ed eventualmente un progetto), vale quella;
    2. altrimenti, se il titolo corrisponde alle regole di un progetto (regole_progetti in
       config.yaml), l'evento va sotto quel progetto, nell'area del progetto;
    3. altrimenti, se i temi toccano più aree, va in Trasversale > "Eventi tra più aree";
    4. altrimenti tra gli eventi generali della sua area.
    sezione = "generali", TRA_AREE oppure il nome del progetto."""
    area_m = e.get("area_manuale")
    aree_cfg = {a["nome"]: a.get("progetti", []) for a in cfg["mail"]["aree"]}
    if area_m in aree_cfg:
        prog_m = e.get("progetto_manuale") or ""
        if prog_m in aree_cfg[area_m]:
            return area_m, prog_m, prog_m
        if prog_m == TRA_AREE and area_m == "Trasversale":
            return area_m, None, TRA_AREE
        return area_m, None, "generali"
    return colloca_automatica(e, cfg)


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

BLU = PatternFill("solid", fgColor="1F3864")
VERDE = PatternFill("solid", fgColor="E2EFDA")


def foglio(wb, titolo, intestazioni, righe, larghezze, col_link=None, col_nuovo=None):
    ws = wb.create_sheet(titolo)
    ws.append(intestazioni)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = BLU
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for r in righe:
        ws.append(list(r))
        n = ws.max_row
        if col_link is not None:
            cella = ws.cell(n, col_link + 1)
            if cella.value:
                cella.hyperlink = cella.value
                cella.font = Font(color="0563C1", underline="single")
        if col_nuovo is not None and r[col_nuovo] == "sì":
            for c in ws[n]:
                c.fill = VERDE
        for c in ws[n]:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for i, w in enumerate(larghezze, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


GRIGIO = PatternFill("solid", fgColor="D9E1F2")
AZZURRO = PatternFill("solid", fgColor="EEF3FA")
# colori delle aree (gli stessi del sito MeE): (colore pieno, colore chiaro)
COLORI_AREA = {"Digitale": ("C62828", "FDECEA"), "Sostenibilità": ("E67E22", "FDF0E2"),
               "Salute": ("4AA3DF", "E5F3FC"), "Trasversale": ("7B3FA0", "F2EAF7")}


def foglio_area(wb, area, sezioni, intest, larg, col_link, col_nuovo):
    """Foglio di un'area con la stessa struttura della mail:
    eventi generali, poi un blocco per ogni progetto; ogni blocco in ordine di data."""
    ws = wb.create_sheet(area)
    pieno, chiaro = COLORI_AREA.get(area, ("1F3864", "EEF3FA"))
    ws.sheet_properties.tabColor = pieno
    ws.append([f"MeE - Monitoraggio Eventi Esterni · Area {area}"])
    ws["A1"].font = Font(bold=True, size=14, color=pieno)
    ws.append(intest)
    for c in ws[2]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=pieno)
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for titolo, livello, righe in sezioni:
        ws.append([titolo])
        n = ws.max_row
        for c in ws[n][:len(intest)]:
            c.fill = PatternFill("solid", fgColor=chiaro)
        ws.cell(n, 1).font = Font(bold=True, size=12 if livello == 1 else 11, color=pieno)
        if righe is None:  # titolo senza eventi propri (es. "Progetti")
            continue
        if not righe:
            ws.append(["", "nessun evento al momento"])
            ws.cell(ws.max_row, 2).font = Font(italic=True, color="808080")
        for r in righe:
            ws.append(list(r))
            n = ws.max_row
            cella = ws.cell(n, col_link + 1)
            if cella.value:
                cella.hyperlink = cella.value
                cella.font = Font(color="0563C1", underline="single")
            if r[col_nuovo] == "sì":
                for c in ws[n]:
                    c.fill = VERDE
            for c in ws[n]:
                c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.append([])
    for i, w in enumerate(larg, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    return ws


def foglio_legenda(wb, cfg):
    ws = wb.create_sheet("Legenda")
    ws.append(["Area", "Progetto / sezione", "Descrizione", "Temi (aree) o parole nel titolo (progetti)"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = BLU
    descr = cfg.get("progetti") or {}
    temi = cfg["temi"]

    def temi_area(area):
        return "; ".join(t["nome"] for t in temi if not t.get("progetto_mail")
                         and [a.strip() for a in str(t.get("area")).split(";")] == [area])

    for a in cfg["mail"]["aree"]:
        area = a["nome"]
        ws.append([f"Area {area}", "Eventi generali dell'area", "", temi_area(area)])
        ws.cell(ws.max_row, 1).font = Font(bold=True)
        if area == "Trasversale":
            ws.append(["", TRA_AREE, "Eventi che riguardano insieme due o più aree "
                       "(es. Digitale e Sostenibilità) e non appartengono a un progetto", ""])
        regole = cfg.get("regole_progetti") or {}
        for p in a.get("progetti", []):
            r = regole.get(p) or {}
            parole = ", ".join(map(str, r.get("parole_chiave") or [])) or "solo a mano dal sito"
            if r.get("escludi"):
                parole += " (escluso se nel titolo: " + ", ".join(map(str, r["escludi"])) + ")"
            ws.append(["", p, descr.get(p, ""), parole])
    ws.append([])
    ws.append(["Come si legge: ogni evento compare una sola volta. Va sotto un progetto solo se il titolo "
               "contiene una parola del progetto (colonna D); altrimenti tra gli eventi generali dell'area. "
               "Area e progetto si possono cambiare a mano dal sito (menu accanto a ogni evento); "
               "le parole dei progetti si cambiano in config.yaml (regole_progetti)."])
    ws.cell(ws.max_row, 1).font = Font(italic=True)
    for col, w in zip("ABCD", (18, 44, 60, 80)):
        ws.column_dimensions[col].width = w
    for riga in ws.iter_rows(min_row=2):
        for c in riga:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"


GIALLO = PatternFill("solid", fgColor="BF8F00")


def foglio_storico(wb, con, oggi):
    presenti = {}
    for p in con.execute("""SELECT p.chiave_evento, COALESCE(NULLIF(p.persona,''), s.nome, s.azienda) AS chi,
                                   s.azienda FROM presenze_soggetti p JOIN soggetti s ON s.id=p.soggetto_id
                            WHERE p.chiave_evento IS NOT NULL"""):
        voce = p["chi"] + (f" ({p['azienda']})" if p["azienda"] and p["azienda"] not in p["chi"] else "")
        presenti.setdefault(p["chiave_evento"], []).append(voce)
    righe = []
    for r in con.execute("""SELECT e.*, s.mail, s.area AS area_mail, s.progetto AS progetto_mail,
                                   s.resoconto, s.link_materiali, s.partecipanti
                            FROM segnalati s JOIN eventi e ON e.chiave=s.chiave_evento
                            ORDER BY e.data DESC, e.ora"""):
        svolto = (r["data_fine"] or r["data"] or "") < oggi
        righe.append(("Svolto" if svolto else "In programma", periodo_it(r["data"], r["data_fine"]),
                      r["titolo"], r["area_mail"], (r["progetto_mail"] or "").replace(TRA_AREE, "tra più aree"),
                      r["organizzatore"], ", ".join(x for x in (r["sala"], r["via"]) if x) or None, r["citta"],
                      r["link"], r["note"], "; ".join(dict.fromkeys(presenti.get(r["chiave"], []))) or None,
                      ", ".join(data_it(d) for d in (r["mail"] or "").split("; ") if d),
                      r["resoconto"], r["link_materiali"], r["partecipanti"], r["chiave"]))
    intest = ["Stato", "Data", "Titolo", "Area", "Progetto", "Organizzatore", "Sede", "Città",
              "Link evento", "Note (relatori, streaming)", "Soggetti monitorati presenti",
              "Segnalato nella mail del"] + [nome for _, nome in COLONNE_MANUALI] + ["Codice"]
    ws = foglio(wb, "Storico", intest, righe,
                [12, 13, 50, 14, 18, 26, 32, 12, 40, 30, 30, 14, 45, 40, 24, 10], col_link=8)
    n_man = len(COLONNE_MANUALI)
    for c in ws[1][-1 - n_man:-1]:
        c.fill = GIALLO  # colonne da compilare a mano
    ws.cell(1, len(intest)).font = Font(color="FFFFFF", italic=True)
    ws.sheet_properties.tabColor = "BF8F00"
    return ws


def esporta_excel(con, cfg, con_target: bool):
    oggi = OGGI.isoformat()
    recupera_note_storico(con, BASE / cfg["impostazioni"]["file_excel"])
    wb = Workbook()
    wb.remove(wb.active)
    luoghi = cfg["luoghi"]

    def riga_base(e):
        return ("sì" if e["prima_vista"] == oggi else "", periodo_it(e["data"], e["data_fine"]),
                ora_mail(e["ora"]) or None, e["titolo"], e["sala"], e["via"], e["citta"],
                e["online"], e["organizzatore"])

    def coda(e):
        return (e["link"], e["iscrizione"], e["note"], e["verifica"], e["fonte"], data_it(e["prima_vista"]))

    futuri = [dict(e) for e in con.execute(
        "SELECT * FROM eventi WHERE COALESCE(data_fine, data)>=? ORDER BY data, ora", (oggi,))]
    for e in futuri:
        e["_area"], e["_progetto"], e["_sezione"] = colloca(e, cfg)

    # 1) un foglio per area, con la struttura della mail
    intest_area = ["Nuovo", "Data", "Ora", "Titolo", "Sala / sede", "Via", "Città", "Online", "Organizzatore",
                   "Tema", "Link (registrazione / programma)", "Iscrizione via email", "Note",
                   "Dati da verificare", "Fonte", "Trovato il"]
    larg_area = [7, 13, 11, 55, 30, 28, 14, 18, 26, 30, 45, 24, 30, 11, 16, 11]
    for a in cfg["mail"]["aree"]:
        area = a["nome"]
        della_area = [e for e in futuri if e["_area"] == area]

        def righe(sezione):
            # Roma e Milano prima, poi le altre città; dentro ciascun gruppo in ordine di data
            sel = [e for e in della_area if e["_sezione"] == sezione]
            sel.sort(key=lambda e: (livello_citta(e["citta"], luoghi) == 3, e["data"], e["ora"] or ""))
            return [riga_base(e) + (e["temi"],) + coda(e) for e in sel]

        sezioni = [("Eventi generali dell'area", 1, righe("generali"))]
        if area == "Trasversale":
            sezioni.append((TRA_AREE, 1, righe(TRA_AREE)))
        if a.get("progetti"):
            sezioni.append(("Progetti", 1, None))  # solo titolo
            sezioni += [(f"Progetto {p}", 2, righe(p)) for p in a["progetti"]]
        foglio_area(wb, area, sezioni, intest_area, larg_area, col_link=10, col_nuovo=0)

    # 2) tutti gli eventi in un unico elenco filtrabile
    intest = ["Nuovo", "Data", "Ora", "Titolo", "Sala / sede", "Via", "Città", "Online", "Organizzatore",
              "Area", "Sezione / progetto", "Tema", "Luogo", "Pertinenza",
              "Link (registrazione / programma)", "Iscrizione via email", "Note",
              "Dati da verificare", "Fonte", "Trovato il"]
    larg = [7, 13, 11, 50, 30, 28, 14, 18, 26, 14, 28, 30, 12, 11, 45, 24, 30, 11, 16, 11]

    def sezione_leggibile(e):
        return {"generali": "Eventi generali"}.get(e["_sezione"], e["_sezione"])

    foglio(wb, "Tutti gli eventi", intest,
           (riga_base(e) + (e["_area"], sezione_leggibile(e), e["temi"],
                            etichetta_luogo(e["citta"], luoghi), e["punteggio"]) + coda(e)
            for e in futuri),
           larg, col_link=14, col_nuovo=0)

    # 2b) storico degli eventi segnalati nella mail, con colonne da compilare a mano
    foglio_storico(wb, con, oggi)

    # 3) mercato: chi organizza eventi sui temi I-Com, in quale area e quando
    per_org = {}
    for e in futuri:
        org = (e["organizzatore"] or "").strip()
        if org:
            per_org.setdefault(org, []).append(e)
    righe_mercato = []
    for org, evs in sorted(per_org.items(), key=lambda x: (-len(x[1]), x[0].lower())):
        aree_org = "; ".join(dict.fromkeys(e["_area"] for e in evs))
        prossimi = "\n".join(f"{periodo_it(e['data'], e['data_fine'])} - {e['titolo']}" for e in evs[:8])
        righe_mercato.append((org, len(evs), aree_org, prossimi))
    foglio(wb, "Mercato", ["Organizzatore", "Eventi in programma", "Aree", "Prossimi eventi"],
           righe_mercato, [34, 12, 28, 100])

    # 4) soggetti monitorati e loro presenze a eventi futuri
    prepara_soggetti(con)
    righe_sog = []
    for p in con.execute("""SELECT s.nome, s.azienda, s.fino_al, p.* FROM presenze_soggetti p
                            JOIN soggetti s ON s.id=p.soggetto_id WHERE p.data>=? ORDER BY s.nome, p.tipo DESC, p.data""",
                         (oggi,)):
        if p["tipo"] == "azienda":
            chi = p["persona"] or "(azienda presente, relatore non indicato)"
            tipo = "Altro rappresentante" if p["persona"] else "Azienda"
        else:
            chi, tipo = p["nome"], "Soggetto"
        righe_sog.append(("sì" if p["trovato_il"] == oggi else "", p["nome"] or p["azienda"], p["azienda"], tipo, chi,
                          p["ruolo_persona"], data_it(p["data"]), p["titolo"], p["citta"], p["fonte"], p["evidenza"],
                          p["link"], data_it(p["fino_al"])))
    foglio(wb, "Soggetti monitorati", ["Nuovo", "Soggetto monitorato", "Azienda / ente", "Tipo", "Chi partecipa",
                                       "Ruolo", "Data", "Evento", "Luogo", "Fonte", "Dove compare", "Link",
                                       "Monitorato fino al"],
           righe_sog, [7, 22, 20, 18, 24, 28, 11, 45, 24, 16, 55, 36, 12], col_link=11, col_nuovo=0)

    foglio_legenda(wb, cfg)

    if con_target:
        r = con.execute(
            """SELECT p.*, e.data, e.titolo, e.citta, e.link FROM presenze p
               JOIN eventi e ON e.chiave=p.chiave_evento
               WHERE COALESCE(e.data_fine, e.data)>=? ORDER BY e.data""", (oggi,))
        foglio(wb, "Soggetti target",
               ["Nuovo", "Data evento", "Evento", "Città", "Soggetto target", "Persona",
                "Ruolo", "Tipo di presenza", "Evidenza", "Link"],
               (("sì" if p["trovato_il"] == oggi else "", data_it(p["data"]), p["titolo"],
                 p["citta"], p["target"], p["persona"], p["ruolo"], p["presenza"],
                 p["evidenza"], p["link"]) for p in r),
               [7, 11, 45, 14, 26, 24, 30, 16, 45, 45], col_link=9, col_nuovo=0)

    passati = [dict(e) for e in con.execute(
        "SELECT * FROM eventi WHERE COALESCE(data_fine, data)<? ORDER BY data DESC", (oggi,))]
    for e in passati:
        e["_area"], e["_progetto"], e["_sezione"] = colloca(e, cfg)
    foglio(wb, "Eventi passati", intest,
           (riga_base(e) + (e["_area"], sezione_leggibile(e), e["temi"],
                            etichetta_luogo(e["citta"], luoghi), e["punteggio"]) + coda(e)
            for e in passati),
           larg, col_link=14)

    percorso = BASE / cfg["impostazioni"]["file_excel"]
    try:
        wb.save(percorso)
    except PermissionError:  # file aperto in Excel
        percorso = percorso.with_name(f"{percorso.stem}_{OGGI.isoformat()}{percorso.suffix}")
        wb.save(percorso)
        log.warning("Il file Excel era aperto: salvato come %s", percorso.name)
    log.info("Excel aggiornato: %s", percorso)


# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="Monitoraggio eventi esterni I-Com")
    ap.add_argument("--config", default=str(BASE / "config.yaml"))
    ap.add_argument("--mail", action="store_true", help="prepara subito la bozza della mail settimanale")
    ap.add_argument("--ricerca-web", action="store_true", help="forza la ricerca web anche se oggi non è previsto")
    ap.add_argument("--tema", help="esegui la ricerca web solo per il tema indicato")
    ap.add_argument("--target", action="store_true", help="attiva il modulo target per questa esecuzione")
    ap.add_argument("--ricontrolla-target", action="store_true",
                    help="ricontrolla i target anche sugli eventi futuri già controllati")
    ap.add_argument("--solo-excel", action="store_true", help="rigenera l'Excel senza nuove ricerche")
    ap.add_argument("--rivaluta", action="store_true", help="riapre anche le pagine web già viste")
    ap.add_argument("--senza-ricerca-web", action="store_true", help="legge solo le fonti fisse, senza ricerca Google")
    ap.add_argument("--controlla-online", action="store_true",
                    help="ricontrolla su tutti gli eventi futuri se si possono seguire online")
    args = ap.parse_args()

    cfg = carica_config(Path(args.config))
    con = apri_db(BASE / cfg["impostazioni"]["database"])
    if args.rivaluta:
        con.execute("DELETE FROM web_visti")
        # toglie gli eventi presi da Google con la data del giorno in cui sono stati trovati
        # (di solito era la data di pubblicazione dell'articolo, non quella dell'evento)
        tolti = con.execute("DELETE FROM eventi WHERE fonte='Ricerca Google' AND data<=prima_vista").rowcount
        con.execute("CREATE TABLE IF NOT EXISTS fonti_visti (link TEXT PRIMARY KEY, fonte TEXT, "
                    "pertinente INTEGER, valutato_il TEXT)")
        con.execute("DELETE FROM fonti_visti")
        for f in cfg["fonti"]:
            tolti += con.execute("DELETE FROM eventi WHERE fonte=?", (f.get("nome"),)).rowcount
        con.commit()
        log.info("Rivalutazione: pagine già viste azzerate, %d eventi dubbi tolti dall'archivio.", tolti)
    con_target = args.target or args.ricontrolla_target or bool(cfg["impostazioni"]["modulo_target"])
    if args.ricontrolla_target:
        con.execute("UPDATE eventi SET target_controllato=0 WHERE COALESCE(data_fine, data)>=?",
                    (OGGI.isoformat(),))
        con.commit()

    client = None
    gratuito = cfg["impostazioni"]["motore"] == "gratuito"
    if not args.solo_excel and gratuito:
        nuovi = 0
        if args.tema:
            nuovi += cerca_per_temi_gratuito(con, cfg, args.tema)
        else:
            if args.senza_ricerca_web:
                pass
            elif args.ricerca_web or ricerca_web_oggi(con, cfg):    # 1) ricerca Google, se prevista
                nuovi += cerca_per_temi_gratuito(con, cfg)
            else:
                log.info("Ricerca web non prevista oggi (giorni: %s).",
                         ", ".join(cfg["impostazioni"]["giorni_ricerca_web"]))
            if cfg["fonti"]:
                nuovi += leggi_fonti_gratuito(con, cfg)              # 2) fonti fisse
        log.info("Nuovi eventi trovati oggi: %d", nuovi)
        if con_target:
            controlla_target_gratuito(con, cfg)
        if not args.tema:
            try:
                avvisa_presenze(controlla_soggetti(con, cfg))
            except Exception as e:  # il monitoraggio soggetti non deve mai bloccare il resto
                log.error("Errore nel monitoraggio soggetti: %s", e)
    elif not args.solo_excel:
        client = client_anthropic()
        nuovi = 0
        if args.tema:
            nuovi += cerca_per_temi(client, con, cfg, args.tema)
        else:
            if args.ricerca_web or ricerca_web_oggi(con, cfg):      # 2) nei giorni previsti
                nuovi += cerca_per_temi(client, con, cfg)
            else:
                log.info("Ricerca web non prevista oggi (giorni: %s).",
                         ", ".join(cfg["impostazioni"]["giorni_ricerca_web"]))
            nuovi += leggi_fonti(client, con, cfg)                  # 3) fonti fisse
        log.info("Nuovi eventi trovati oggi: %d", nuovi)
        if con_target:
            controlla_target(client, con, cfg)

    if not args.solo_excel or args.controlla_online:
        try:
            aggiorna_online(con, cfg, tutti=args.controlla_online)
        except Exception as e:  # il controllo online non deve mai bloccare il resto
            log.error("Errore nel controllo degli eventi online: %s", e)
    riclassifica_archivio(con, cfg)
    esporta_excel(con, cfg, con_target)

    if args.mail or (not args.solo_excel and not args.tema and mail_da_fare(con, cfg)):
        if client is None and not gratuito and os.environ.get("ANTHROPIC_API_KEY"):
            client = client_anthropic()
        genera_mail(client, con, cfg)
        esporta_excel(con, cfg, con_target)  # aggiorna il foglio Storico
    con.close()


if __name__ == "__main__":
    main()
