#!/usr/bin/env python3
"""
MeE - Monitoraggio Eventi Esterni I-Com: sito locale.

Avvio (dal Terminale):   cd ~/monitor_eventi && python3 sito.py
Si apre il browser su http://127.0.0.1:8765 . Per chiudere il sito: Ctrl+C nel Terminale.

Il sito è raggiungibile solo da questo Mac. Mostra gli eventi dell'archivio (monitor.db)
e permette di aggiungere i soggetti da monitorare: il controllo parte subito e poi
viene ripetuto ogni mattina dall'esecuzione automatica di monitor.py.
"""
import datetime as dt
import json
import re
import sqlite3
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import monitor as m

PORTA = 8765
BASE = Path(__file__).resolve().parent
PAGINA = BASE / "sito" / "index.html"
cfg = m.carica_config(BASE / "config.yaml")
DB = BASE / cfg["impostazioni"]["database"]
controlli_in_corso = set()
blocco = threading.Lock()


def connessione():
    con = sqlite3.connect(DB, timeout=60)
    con.row_factory = sqlite3.Row
    con.executescript(m.SCHEMA)
    m.prepara_soggetti(con)
    m.prepara_correzioni(con)
    return con


def ricarica_config():
    global cfg
    cfg = m.carica_config(BASE / "config.yaml")


def dati():
    con = connessione()
    oggi = dt.date.today().isoformat()
    eventi = []
    for r in con.execute("SELECT * FROM eventi WHERE COALESCE(data_fine, data)>=? ORDER BY data, ora", (oggi,)):
        e = dict(r)
        area, progetto, sezione = m.colloca(e, cfg)
        a_auto, p_auto, s_auto = m.colloca_automatica(e, cfg)
        eventi.append({
            "chiave": e["chiave"], "data": e["data"], "data_fine": e["data_fine"], "ora": m.ora_mail(e["ora"]) or "",
            "titolo": e["titolo"], "sala": e["sala"] or "", "via": e["via"] or "", "citta": e["citta"] or "",
            "organizzatore": e["organizzatore"] or "", "link": e["link"] or "", "iscrizione": e["iscrizione"] or "",
            "note": e["note"] or "", "online": e.get("online") or "", "temi": e["temi"] or "", "fonte": e["fonte"] or "",
            "area": area, "progetto": progetto or "", "sezione": "Eventi generali" if sezione == "generali" else sezione,
            "nuovo": e["prima_vista"] == oggi, "trovato_il": e["prima_vista"],
            "manuale": bool(e.get("area_manuale")),
            "automatica": a_auto + " › " + (p_auto or ("Eventi generali" if s_auto == "generali" else s_auto)),
        })
    # eventi già passati (ultimi 75 giorni), per le analisi sul mese passato
    storico = []
    dal = (dt.date.today() - dt.timedelta(days=75)).isoformat()
    for r in con.execute("SELECT * FROM eventi WHERE COALESCE(data_fine, data)<? AND data>=? ORDER BY data", (oggi, dal)):
        e = dict(r)
        area, progetto, sezione = m.colloca(e, cfg)
        storico.append({"data": e["data"], "data_fine": e["data_fine"], "titolo": e["titolo"], "citta": e["citta"] or "",
                        "temi": e["temi"] or "", "area": area, "progetto": progetto or "", "link": e["link"] or "",
                        "sezione": "Eventi generali" if sezione == "generali" else sezione})
    soggetti = []
    for s in con.execute("SELECT * FROM soggetti ORDER BY COALESCE(NULLIF(nome, ''), azienda)"):
        presenze = [dict(p) for p in con.execute(
            "SELECT rowid AS pid, * FROM presenze_soggetti WHERE soggetto_id=? ORDER BY data", (s["id"],))]
        soggetti.append({**dict(s), "presenze": presenze, "attivo": not s["fino_al"] or s["fino_al"] >= oggi,
                         "in_corso": s["id"] in controlli_in_corso})
    ultimo = m.leggi_stato(con, "ultima_ricerca_web")
    con.close()
    aggiunti = {x.get("nome") for x in m.leggi_progetti_aggiunti(BASE / m.FILE_PROGETTI_AGGIUNTI)}
    aree = [{"nome": a["nome"], "progetti": a.get("progetti", []),
             "aggiunti": [p for p in a.get("progetti", []) if p in aggiunti]} for a in cfg["mail"]["aree"]]
    agg = dt.datetime.fromtimestamp(DB.stat().st_mtime).strftime("%d/%m/%Y %H:%M") if DB.exists() else ""
    con2 = connessione()
    primo = con2.execute("SELECT MIN(prima_vista) FROM eventi").fetchone()[0]
    orizzonte = int(cfg["impostazioni"]["orizzonte_giorni"])
    con2.close()
    return {"eventi": eventi, "storico": storico, "soggetti": soggetti, "aree": aree, "aggiornato": agg,
            "archivio_dal": primo, "orizzonte_giorni": orizzonte,
            "ultima_ricerca_web": ultimo, "oggi": oggi,
            "ricerca_web_disponibile": bool(m.os.environ.get("APIFY_TOKEN"))}


def controlla_in_background(sid: int, forza_web: bool):
    def lavoro():
        with blocco:
            try:
                con = connessione()
                nuove = m.controlla_soggetti(con, cfg, solo_id=sid, forza_web=forza_web)
                con.close()
                m.avvisa_presenze(nuove)
            except Exception as e:
                m.log.error("Errore nel controllo del soggetto %s: %s", sid, e)
            finally:
                controlli_in_corso.discard(sid)
    controlli_in_corso.add(sid)
    threading.Thread(target=lavoro, daemon=True).start()


def escludi_link(con, link, motivo):
    if link:
        con.execute("INSERT OR IGNORE INTO link_esclusi VALUES (?,?,?)",
                    (link.strip(), motivo, dt.date.today().isoformat()))


def gestisci_link(con, percorso, corpo):
    """Togli o correggi il link di un evento o di una presenza. I link tolti finiscono tra gli esclusi,
    così la ricerca automatica non li ripropone."""
    nuovo = (corpo.get("link") or "").strip()
    if percorso.endswith("/link") and not re.match(r"^https?://\S+$", nuovo):
        return 400, {"errore": "Il link deve iniziare con http:// o https:// e non contenere spazi."}
    if percorso.startswith("/api/eventi/"):
        r = con.execute("SELECT chiave, link, titolo FROM eventi WHERE chiave=?", (corpo.get("chiave"),)).fetchone()
        if not r:
            return 404, {"errore": "evento non trovato"}
        if percorso.endswith("/togli"):
            escludi_link(con, r["link"], "evento tolto dal sito: " + (r["titolo"] or "")[:80])
            con.execute("DELETE FROM presenze_soggetti WHERE chiave_evento=?", (r["chiave"],))
            con.execute("DELETE FROM testi_eventi WHERE chiave=?", (r["chiave"],))
            con.execute("DELETE FROM eventi WHERE chiave=?", (r["chiave"],))
        else:
            if r["link"] and r["link"] != nuovo:
                escludi_link(con, r["link"], "link sostituito a mano")
            con.execute("DELETE FROM link_esclusi WHERE link=?", (nuovo,))
            con.execute("UPDATE eventi SET link=?, online_controllato=0 WHERE chiave=?", (nuovo, r["chiave"]))
            con.execute("DELETE FROM testi_eventi WHERE chiave=?", (r["chiave"],))
    else:
        pid = corpo.get("pid")
        r = con.execute("SELECT rowid AS pid, link, titolo FROM presenze_soggetti WHERE rowid=?", (pid,)).fetchone()
        if not r:
            return 404, {"errore": "presenza non trovata"}
        if percorso.endswith("/togli"):
            escludi_link(con, r["link"], "presenza tolta dal sito: " + (r["titolo"] or "")[:80])
            con.execute("DELETE FROM presenze_soggetti WHERE rowid=?", (pid,))
        else:
            con.execute("DELETE FROM link_esclusi WHERE link=?", (nuovo,))
            con.execute("UPDATE presenze_soggetti SET link=? WHERE rowid=?", (nuovo, pid))
    con.commit()
    return 200, {"ok": True}


def sposta_evento(con, corpo):
    """Area e progetto scelti a mano. {"automatico": true} torna alle regole."""
    r = con.execute("SELECT * FROM eventi WHERE chiave=?", (corpo.get("chiave"),)).fetchone()
    if not r:
        return 404, {"errore": "evento non trovato"}
    e = dict(r)
    prima = " › ".join(x for x in m.colloca(e, cfg)[::2])
    if corpo.get("automatico"):
        con.execute("UPDATE eventi SET area_manuale=NULL, progetto_manuale=NULL WHERE chiave=?", (e["chiave"],))
        dopo = "automatico"
    else:
        area, prog = corpo.get("area"), (corpo.get("progetto") or "")
        progetti = {a["nome"]: a.get("progetti", []) for a in cfg["mail"]["aree"]}
        if area not in progetti:
            return 400, {"errore": "Area sconosciuta."}
        if prog and prog not in progetti[area] and not (prog == m.TRA_AREE and area == "Trasversale"):
            return 400, {"errore": f"Il progetto {prog} non appartiene all'area {area}."}
        con.execute("UPDATE eventi SET area_manuale=?, progetto_manuale=? WHERE chiave=?", (area, prog, e["chiave"]))
        dopo = area + " › " + (prog or "generali")
    con.execute("INSERT INTO correzioni_collocazione VALUES (?,?,?,?,?)",
                (e["chiave"], e["titolo"], prima, dopo, dt.date.today().isoformat()))
    con.commit()
    return 200, {"ok": True}


def aggiungi_progetto(corpo):
    nome = re.sub(r"\s+", " ", corpo.get("nome") or "").strip()
    area = corpo.get("area")
    aree = {a["nome"]: a.get("progetti", []) for a in cfg["mail"]["aree"]}
    if len(nome) < 2 or len(nome) > 60:
        return 400, {"errore": "Scrivi un nome di progetto (da 2 a 60 caratteri)."}
    if area not in aree:
        return 400, {"errore": "Scegli una delle aree: " + ", ".join(aree)}
    if any(nome.lower() == p.lower() for ps in aree.values() for p in ps) or nome == m.TRA_AREE:
        return 400, {"errore": f"Esiste già un progetto chiamato {nome}."}
    parole = [x.strip() for x in str(corpo.get("parole_chiave") or "").split(",") if len(x.strip()) >= 2]
    percorso = BASE / m.FILE_PROGETTI_AGGIUNTI
    lista = m.leggi_progetti_aggiunti(percorso)
    lista.append({"nome": nome, "area": area, "parole_chiave": parole,
                  "descrizione": (corpo.get("descrizione") or "").strip(), "creato_il": dt.date.today().isoformat()})
    percorso.write_text(json.dumps(lista, ensure_ascii=False, indent=2), encoding="utf-8")
    ricarica_config()
    return 200, {"ok": True, "nome": nome, "area": area}


class Gestore(BaseHTTPRequestHandler):
    def log_message(self, *args):  # niente righe per ogni richiesta nel Terminale
        pass

    def rispondi(self, codice, corpo, tipo="application/json; charset=utf-8"):
        dati_b = corpo if isinstance(corpo, bytes) else json.dumps(corpo, ensure_ascii=False).encode("utf-8")
        self.send_response(codice)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(dati_b)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(dati_b)

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            self.rispondi(200, PAGINA.read_bytes(), "text/html; charset=utf-8")
        elif self.path == "/api/dati":
            self.rispondi(200, dati())
        else:
            self.rispondi(404, {"errore": "pagina non trovata"})

    def do_POST(self):
        # accetta richieste solo dalla pagina servita da questo Mac
        origine = self.headers.get("Origin", "")
        if origine and not origine.startswith((f"http://127.0.0.1:{PORTA}", f"http://localhost:{PORTA}")):
            return self.rispondi(403, {"errore": "richiesta non consentita"})
        lunghezza = int(self.headers.get("Content-Length") or 0)
        try:
            corpo = json.loads(self.rfile.read(lunghezza) or b"{}")
        except json.JSONDecodeError:
            return self.rispondi(400, {"errore": "dati non validi"})
        con = connessione()
        try:
            if self.path == "/api/soggetti":
                nome = (corpo.get("nome") or "").strip()
                azienda = (corpo.get("azienda") or "").strip()
                if len(nome) < 3 and len(azienda) < 2:
                    return self.rispondi(400, {"errore": "Scrivi almeno il nome e cognome oppure l'azienda da monitorare."})
                fino_al = corpo.get("fino_al") or (dt.date.today() + dt.timedelta(days=60)).isoformat()
                cur = con.execute("INSERT INTO soggetti (nome, alias, nota, fino_al, creato_il, ruolo, azienda, "
                                  "cerca_carica) VALUES (?,?,?,?,?,?,?,?)",
                                  (nome, (corpo.get("alias") or "").strip(), (corpo.get("nota") or "").strip(),
                                   fino_al, dt.date.today().isoformat(), (corpo.get("ruolo") or "").strip(), azienda,
                                   "1" if corpo.get("cerca_carica") else "0"))
                con.commit()
                controlla_in_background(cur.lastrowid, forza_web=True)
                return self.rispondi(200, {"ok": True, "id": cur.lastrowid})
            if self.path == "/api/eventi/colloca":
                return self.rispondi(*sposta_evento(con, corpo))
            if self.path == "/api/progetti":
                return self.rispondi(*aggiungi_progetto(corpo))
            if self.path in ("/api/eventi/togli", "/api/eventi/link", "/api/presenze/togli", "/api/presenze/link"):
                return self.rispondi(*gestisci_link(con, self.path, corpo))
            parti = self.path.strip("/").split("/")  # api/soggetti/<id>/<azione>
            if len(parti) == 4 and parti[0] == "api" and parti[1] == "soggetti" and parti[2].isdigit():
                sid, azione = int(parti[2]), parti[3]
                if azione == "controlla":
                    if sid not in controlli_in_corso:
                        controlla_in_background(sid, forza_web=bool(corpo.get("web")))
                elif azione == "proroga":
                    con.execute("UPDATE soggetti SET fino_al=? WHERE id=?", (corpo.get("fino_al"), sid))
                elif azione == "modifica":
                    prima = con.execute("SELECT * FROM soggetti WHERE id=?", (sid,)).fetchone()
                    if not prima:
                        return self.rispondi(404, {"errore": "soggetto non trovato"})
                    nuovo = {k: (corpo.get(k) if corpo.get(k) is not None else prima[k]) for k in
                             ("nome", "ruolo", "azienda", "alias", "nota", "fino_al")}
                    nuovo = {k: (v or "").strip() for k, v in nuovo.items()}
                    if len(nuovo["nome"]) < 3 and len(nuovo["azienda"]) < 2:
                        return self.rispondi(400, {"errore": "Serve almeno il nome e cognome oppure l'azienda."})
                    carica = "1" if corpo.get("cerca_carica") else "0"
                    con.execute("UPDATE soggetti SET nome=?, ruolo=?, azienda=?, alias=?, nota=?, fino_al=?, "
                                "cerca_carica=? WHERE id=?", (*nuovo.values(), carica, sid))
                    cambia_ricerca = any(nuovo[k] != (prima[k] or "") for k in ("nome", "azienda", "alias")) or \
                        carica != (prima["cerca_carica"] or "0") or (carica == "1" and nuovo["ruolo"] != (prima["ruolo"] or ""))
                    con.commit()
                    if cambia_ricerca:  # le presenze trovate con i dati vecchi non valgono più: si ricalcolano
                        con.execute("DELETE FROM presenze_soggetti WHERE soggetto_id=?", (sid,))
                        con.execute("UPDATE soggetti SET ultima_ricerca_web=NULL WHERE id=?", (sid,))
                        con.commit()
                        controlla_in_background(sid, forza_web=True)
                elif azione == "visto":
                    con.execute("UPDATE presenze_soggetti SET visto=1 WHERE soggetto_id=?", (sid,))
                elif azione == "elimina":
                    con.execute("DELETE FROM presenze_soggetti WHERE soggetto_id=?", (sid,))
                    con.execute("DELETE FROM soggetti WHERE id=?", (sid,))
                else:
                    return self.rispondi(404, {"errore": "azione sconosciuta"})
                con.commit()
                return self.rispondi(200, {"ok": True})
            self.rispondi(404, {"errore": "pagina non trovata"})
        finally:
            con.close()


def main():
    if not PAGINA.exists():
        print(f"Manca la pagina del sito: {PAGINA}")
        return
    indirizzo = f"http://127.0.0.1:{PORTA}"
    try:
        server = ThreadingHTTPServer(("127.0.0.1", PORTA), Gestore)
    except OSError:
        print("ATTENZIONE: il sito è già aperto in un'altra finestra del Terminale (con la versione precedente).")
        print("Vai su quella finestra, premi Ctrl+C per chiuderlo, poi rilancia questo comando.")
        return
    print(f"MeE - Monitoraggio Eventi Esterni attivo su {indirizzo}")
    print("Lascia aperta questa finestra del Terminale finché usi il sito. Per chiuderlo: Ctrl+C.")
    threading.Timer(1.0, lambda: webbrowser.open(indirizzo)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nMeE chiuso.")


if __name__ == "__main__":
    main()
