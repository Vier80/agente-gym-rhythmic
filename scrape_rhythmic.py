#!/usr/bin/env python3
"""Agente Gym Rhythmic – risultati della ginnastica ritmica (World Gymnastics/FIG -> Notion) (scheda 91)

Versione 0.2 (25/12/2026) · solo concorsi generali · derivata da scrape_gym.py 0.2 (ginnastica artistica, scheda 90)
---------------------------------------------------------------------------
Legge dal sito ufficiale (www.gymnastics.sport, pagina «Results») le classifiche di ginnastica
ritmica e le scrive nel database Notion «Agente Gym Rhythmic»:
UNA RIGA PER GINNASTA (o per gruppo) E PER GARA.

Scrive SOLO i due concorsi generali, le uniche prove con medaglia a LA28 (scelta di Gualtiero, 25/12/2026):
  Individual All-Around = concorso generale individuale · Group All-Around = concorso generale a squadre.
Gli attrezzi (cerchio, palla, clavette, nastro, esercizi di gruppo) li legge ma NON li scrive: servono a
calcolare il concorso generale delle Coppe e a controllare chi è davvero classificata.

Gare lette (campo TIER del workflow, numeri separati da virgola):
  TIER 1  Olimpiadi, Mondiali Senior e Junior, Europei Senior e Junior, Africani, Asiatici,
          Panamericani, Oceania
  TIER 2  Coppa del Mondo, World Challenge Cup, European Cup
  TIER 3  Grand Prix (Tartu, Marbella, Thiais, Brno) e tornei: Miss Valentine, Aphrodite Cup, Sofia Cup,
          AGF Trophy, Gymnastik International, Gdynia Rhythmic Stars
          (qui il sito ha quasi sempre solo il libro in PDF: vale integrazioni_rhythmic.csv)
  TIER 4  Giochi multisport e campionati regionali Senior (Sudamericani)
  Il TIER 5 (Serie A, Assoluti, Bundesliga) NON è sul sito FIG e qui non c'è (scheda 91 §3.3).

Due fonti, in quest'ordine:
  1. le chiamate JSON usate dalla pagina «Results» del sito (nessuna password);
  2. integrazioni_rhythmic.csv: righe trascritte dai «Results book» ufficiali in PDF, per le
     classifiche in cui il sito è vuoto, incompleto o sbagliato. Dove c'è, il libro VINCE sul sito.

Regole:
- scrive SOLO righe nuove: non modifica e non cancella mai (regola 10 del README);
- poiché una riga scritta non si corregge più, una classifica vuota, tagliata o incoerente NON viene
  scritta: il rapporto la elenca come «DA INTEGRARE», con il link al libro;
- «Posizione»: prima i finalisti, poi gli altri nell'ordine della qualificazione;
- concorso generale: nelle Coppe non c'è una finale, quindi la classifica unica è scritta come «Finale»;
  se il sito non la riporta, la calcolo sommando le qualificazioni degli attrezzi (scheda 91 §6);
- chi non ha fatto abbastanza attrezzi, o è fuori classifica (oltre il limite di ginnaste per nazione),
  non viene scritto;
- russe e bielorusse hanno sempre NOC RUS / BLR, anche dove il sito scrive AIN;
- «ID univoco» = FIG|<id gara>|<S o J>|<I o G>|<prova>|<ID FIG>   (gruppi: il NOC).

Variabili (Secrets del repository): NOTION_TOKEN, NOTION_DATABASE_ID.
    In prova (DRY_RUN = true) possono mancare: l'agente legge il sito e prepara solo il rapporto.
Variabili del workflow: DRY_RUN, TIER, SOLO_GARA (testo o numero), DATA_INIZIO (AAAA-MM-GG).
Risultati del lancio: rapporto_rhythmic.txt e prova_rhythmic.csv (punto e virgola, per Excel).
"""

import csv
import os
import re
import sys
import time
import unicodedata
from collections import Counter
from datetime import date, datetime, timezone
from pathlib import Path

import requests

# ====================================================================== IMPOSTAZIONI
VERSIONE = "0.2"
CARTELLA = Path(".")
SITO = "https://www.gymnastics.sport"
API = SITO + "/api"
FILE_INTEGRAZIONI = CARTELLA / "integrazioni_rhythmic.csv"
PAUSA = 1.0                 # secondi tra una richiesta e l'altra al sito (cortesia)
PAUSA_NOTION = 0.35         # secondi tra una scrittura e l'altra su Notion
TEMPO_MAX_MINUTI = float(os.getenv("TEMPO_MAX_MINUTI", "").strip() or 330)


def valore_campo(nome, predefinito=""):
    """Legge un campo del workflow. Nel campo va scritto solo il valore; tolgo comunque
    «solo_gara =» e le virgolette (errore già capitato con altri agenti, README §5)."""
    v = os.getenv(nome, "") or ""
    v = re.sub(rf"^\s*{nome}\s*[:=]\s*", "", v, flags=re.I).strip().strip("'\"").strip()
    return v or predefinito


NOTION_TOKEN = os.getenv("NOTION_TOKEN", "").strip()
_grezzo = os.getenv("NOTION_DATABASE_ID", "").strip().replace("-", "")
_trovato = re.search(r"[0-9a-fA-F]{32}", _grezzo)      # accetta anche il link completo
DATABASE_ID = _trovato.group(0) if _trovato else _grezzo
DRY_RUN = valore_campo("DRY_RUN", "true").lower() != "false"
DATA_INIZIO = valore_campo("DATA_INIZIO", "2025-01-01")
SOLO_GARA = valore_campo("SOLO_GARA")
TIER = set(re.findall(r"[1234]", valore_campo("TIER", "1,2,3,4")))

DISCIPLINA_RITMICA = 4      # «Rhythmic» nel filtro della pagina Results

# Prove del sito (codici verificati il 25/12/2026).
# (tipo, fascia) -> (categoria d'età, {numero prova: (sigla, «Specialità»)})   I = individuale, G = gruppo
# I due concorsi generali hanno lo stesso nome di «Disciplina» in Athletes.
INDIVIDUALE = {71: ("AA", "Individual All-Around"), 73: ("HO", "Individual Hoop"), 74: ("BA", "Individual Ball"),
               75: ("CL", "Individual Clubs"), 76: ("RI", "Individual Ribbon")}
PROVE = {
    ("I", "S"): (6, INDIVIDUALE),
    ("G", "S"): (8, {78: ("AA", "Group All-Around"), 79: ("5X", "Group 5 Apparatus"),
                     80: ("32", "Group 3+2 Apparatus")}),
    ("I", "J"): (7, INDIVIDUALE),
    # le Junior hanno due esercizi con 5 attrezzi uguali: il nome dell'attrezzo li distingue
    ("G", "J"): (9, {114: ("AA", "Group All-Around"), 115: ("5H", "Group 5 Hoops"), 130: ("5B", "Group 5 Balls"),
                     131: ("5C", "Group 5 Clubs"), 116: ("5R", "Group 5 Ribbons"), 129: ("5O", "Group 5 Ropes")}),
}
FASCE = {"S": "Senior", "J": "Junior"}

COPPE = ("Coppa del Mondo", "World Challenge Cup")
CIRCUITI = COPPE + ("European Cup", "Grand Prix", "Tornei internazionali")
LIVELLO_TIER = {
    "Giochi Olimpici": "1", "Campionati del Mondo": "1", "Mondiali Juniores": "1", "Campionati continentali": "1",
    "Coppa del Mondo": "2", "World Challenge Cup": "2", "European Cup": "2",
    "Grand Prix": "3", "Tornei internazionali": "3",
    "Giochi multisport": "4", "Campionati regionali": "4",
}
# Tornei a invito scelti da Gualtiero (TIER 3), con il Grand Prix di Brno.
# EuskalGym è un gala senza classifica: non c'è.
GRAND_PRIX = re.compile(r"grand prix|internationaux de thiais", re.I)
TORNEI_A_INVITO = re.compile(r"miss valentine|aphrodite cup|sofia cup|agf trophy|gymnastik international|"
                             r"gdynia rhythmic", re.I)

# Giorno vero dell'ultima gara di ritmica: nei Giochi il sito dà la fine di TUTTI i Giochi.
# Se un Gioco non è in questo elenco non viene scritto: la data sbagliata non si potrebbe correggere.
DATE_VERE = {
    17746: "2025-07-19",    # Universiadi Rhine-Ruhr (Essen)
    18370: "2025-10-26",    # Giochi centroamericani, Città del Guatemala (libro 20698, pag. 3)
    18468: "2025-12-04",    # Giochi bolivariani, Lima (libro 21612, pag. 91)
    18666: "2026-07-28",    # Giochi centroamericani e caraibici, Santo Domingo (libro 24402, pag. 111)
    17711: "2026-08-26",    # Giochi del Mediterraneo, Taranto (libro 23888, pag. 179-180)
    18708: "2026-09-21",    # Giochi sudamericani, Rosario (libro 24033, pag. 2)
    18608: "2026-10-03",    # Giochi asiatici, Nagoya
}

# Concorso generale con i «migliori 3 attrezzi su 4» ma SENZA finale: la qualificazione assegna le medaglie.
#   18139 Asiatici di Singapore 2025 (libro 19364, pag. 39: elenco delle medaglie)
SENZA_FINALE = {18139}
# Concorsi generali che non assegnano medaglie: (gara, I/G)
#   Mondiali Juniores 2025 ed Europei Juniores 2026, individuale: ogni nazione divide gli attrezzi tra più
#   ginnaste, quindi il «totale» del sito è una somma parziale · Sofia Cup 2025: gruppi solo Junior (libro 18575)
AA_NON_DISPUTATO = {(17678, "I"), (18392, "I"), (18013, "G")}

# Ginnaste neutrali (AIN): paese per codice FIG. Se ne compare una nuova, la sua classifica si ferma.
NEUTRALI = {
    # paese confermato dal sito stesso (RUS / BLR da maggio 2026) o dai libri ufficiali
    **dict.fromkeys(("79314", "80452", "82275", "82464", "103281", "103287", "104056", "104059", "108901",
                     "110682", "110792", "110857", "108900", "110496", "110497", "110498", "110569", "109454"),
                    "RUS"),
    # BORISOVA SOLONSKAIA NIKOLAEVA BAREKZAY KOVSHOVA ILTERIAKOVA ZAIKINA SAVINOVA LAVRENOVA CHEVTAEVA EREMEEVA
    # MELNIK SELIVERSTOVA ANDRONCHIK PROSHCHALYKINA REUTSKAIA REMCHUKOVA KONONOVA
    **dict.fromkeys(("40622", "62267", "69528", "69529", "75216", "98214", "98254", "103488", "103497", "108969",
                     "108971", "108973", "108981", "109040"), "BLR"),
    # HARNASKO TKATCHEVA KAMENSHCHYKAVA BARYSEVICH ALIAKSANDRAVA VIARENICH LIAUTA BABKEVICH ZHUROVICH MALKOVICH
    # YERCHAK SHAKUN SHEVTSOVA BANDARENKA
    # paese attribuito da Claude, da verificare (scheda 91, Q3)
    **dict.fromkeys(("76345", "78176", "80643", "81259", "81807", "108903", "81186"), "RUS"),
    # gruppo di Sofia 2026: IDRISOVA NIANINA FEDOROVTSEVA TIMOSHENKO BAIBURINA RUSANOVA · individuale: GROKHOTOVA
    **dict.fromkeys(("57849", "103495"), "BLR"),       # SALOS ILYENKA
}
# Gruppi neutrali senza elenco delle ginnaste sul sito: (gara, prova, posto) -> paese, dal libro ufficiale
# (libro 22343: AIN1 = Bielorussia, AIN2 = Russia, come nella Coppa del Mondo di Baku 2026)
GRUPPI_NEUTRALI = {
    (18492, "AA", 1): "BLR", (18492, "AA", 2): "RUS",
}

TAGLIO = 8          # fuori dai circuiti, una classifica di 8 righe esatte può essere tagliata (Panamericani)
MASSIMO_ESERCIZIO = 45      # un esercizio non arriva mai a questo punteggio (massimo visto: circa 31)
MASSIMO_AA = {"I": 180, "G": 90}

# Nomi delle colonne del database (scheda 91 §7.1): gli stessi dell'agente dell'artistica
COLONNE = {
    "titolo": "Riga", "ginnasta": "Ginnasta", "noc": "NOC", "idfig": "ID FIG", "componenti": "Componenti",
    "idcomponenti": "ID FIG componenti", "gender": "Gender", "fascia": "Fascia", "specialita": "Specialità",
    "posizione": "Posizione", "fase": "Fase raggiunta", "fin_pos": "Finale pos", "fin_punti": "Finale punti",
    "qual_pos": "Qualificazione pos", "qual_punti": "Qualificazione punti", "partenti": "Partenti",
    "torneo": "Torneo", "livello": "Livello", "data": "Data", "fonte": "Fonte", "uid": "ID univoco",
}
NUMERI = ("posizione", "fin_pos", "fin_punti", "qual_pos", "qual_punti", "partenti")
TESTI = ("ginnasta", "noc", "idfig", "componenti", "idcomponenti", "uid")
SCELTE = ("gender", "fascia", "specialita", "fase", "torneo", "livello")

NOTION_HEADERS = {
    "Authorization": f"Bearer {NOTION_TOKEN}",
    "Notion-Version": "2022-06-28",          # stessa versione degli altri agenti dei risultati
    "Content-Type": "application/json",
}

INIZIO_LANCIO = time.time()
righe_rapporto = []
sessione = requests.Session()
sessione.headers.update({
    # ci presentiamo per quello che siamo: un programma, con il link al progetto
    "User-Agent": f"agente-gym-rhythmic-LA28/{VERSIONE} (+https://github.com/vier80/agente-gym-rhythmic)",
    "Accept": "application/json",
})
richieste_fatte = 0
errori_sito = []


# ====================================================================== PICCOLI AIUTI
def log(testo=""):
    """Stampa nel log di GitHub e conserva la riga per il rapporto."""
    print(testo, flush=True)
    righe_rapporto.append(str(testo))


def minuti():
    return (time.time() - INIZIO_LANCIO) / 60


def pulisci(testo):
    """Toglie tabulazioni e spazi doppi."""
    return re.sub(r"\s+", " ", str(testo) if testo is not None else "").strip()


def chiave_nome(nome):
    """«LOFTY-EATON Noa» -> «EATON LOFTY NOA»: senza accenti, trattini e ordine delle parole."""
    s = unicodedata.normalize("NFKD", nome)
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    return " ".join(sorted(re.findall(r"[A-Z0-9']+", s)))


def intero(v):
    return int(v) if str(v).strip() not in ("", "None") else None


def decimale(v):
    return round(float(str(v).replace(",", ".")), 3) if str(v).strip() not in ("", "None") else None


def livello_di(etichetta, titolo):
    """«level» del sito -> (Livello di Notion, fascia S/J); None = gara da non leggere."""
    n = pulisci(etichetta).lower()
    t = pulisci(titolo)
    if n == "junior world championships":
        return "Mondiali Juniores", "J"
    if n == "junior continental championships":        # tra i continentali Junior, solo gli Europei (D3)
        return ("Campionati continentali", "J") if re.search(r"european", t, re.I) else None
    if "junior" in n or "youth" in n or n.startswith("test event"):
        return None
    if n == "olympic games":
        return "Giochi Olimpici", "S"
    if n == "world championships":
        return "Campionati del Mondo", "S"
    if n == "world challenge cup":
        return "World Challenge Cup", "S"
    if n.startswith("world") and " cup" in n:
        return "Coppa del Mondo", "S"
    if n == "continental championships":
        return "Campionati continentali", "S"
    if n in ("continental games", "commonwealth games", "mediterranean games",
             "fisu world universisty games", "fisu world university games",       # il primo è un refuso del sito
             "other multisport events / games", "multisport events / games"):
        return "Giochi multisport", "S"
    if n == "other regional championships / games":
        if re.search(r"juventud|junior|mediterranean championships", t, re.I):    # quest'ultimo è solo Junior
            return None
        giochi = re.search(r"\b(games|juegos|jeux|giochi)\b", t, re.I)
        return ("Giochi multisport" if giochi else "Campionati regionali"), "S"
    if n == "international tournaments":
        if re.match(r"(rg )?european cup\b", t, re.I):
            return "European Cup", "S"
        if GRAND_PRIX.search(t):
            return "Grand Prix", "S"
        if TORNEI_A_INVITO.search(t):
            return "Tornei internazionali", "S"
    return None


def libro_di(g):
    """Indirizzo del «Results book» ufficiale della gara, se il sito ce l'ha."""
    n = g.get("resultbook")
    return f"{SITO}/asset.php?id=fidb_{n}" if n else "non presente sul sito"


def nome_torneo(g):
    """Nome per il select «Torneo»: senza virgole, con anno, città e paese. Le tappe di Coppa hanno
    tutte lo stesso titolo: la città le distingue."""
    titolo = pulisci((g.get("title") or "").replace(",", " "))
    anno = g["endevent"][:4]
    if anno not in titolo:
        titolo = f"{titolo} {anno}"
    citta = g.get("city") or {}
    nome_citta = pulisci(str(citta.get("name") or "").replace(",", " ")).title()
    coda = f" - {nome_citta} ({(citta.get('country') or {}).get('code') or '?'})"
    return titolo[:100 - len(coda)].rstrip(" -") + coda    # un'opzione di Notion ha al massimo 100 caratteri


# ====================================================================== SITO FIG
def chiama(percorso, parametri=None):
    """Una chiamata al sito con 3 tentativi. Restituisce il contenuto di «data» (oppure None)."""
    global richieste_fatte
    errore = ""
    for tentativo in range(1, 4):
        try:
            r = sessione.get(API + percorso, params=parametri, timeout=60)
            richieste_fatte += 1
            time.sleep(PAUSA)
            if r.status_code == 200:
                try:
                    return r.json()["data"]
                except (ValueError, KeyError, TypeError):
                    errore = "risposta non JSON o senza «data»"
            else:
                errore = f"HTTP {r.status_code}"
                if r.status_code in (401, 403, 404):      # inutile insistere
                    break
        except requests.RequestException as e:
            errore = f"{type(e).__name__}: {e}"
        time.sleep(3 * tentativo)
    errori_sito.append(f"{percorso} {parametri or ''}: {errore}")
    return None


def elenco_gare(integrazioni):
    """Gare di ritmica già concluse dal DATA_INIZIO, dei TIER scelti."""
    oggi = date.today().isoformat()
    elenco = chiama("/sporteventswithresult/", {
        "from": DATA_INIZIO, "to": oggi, "level": "", "discipline": DISCIPLINA_RITMICA,
        "ageGroupType": "", "country": "", "title": "", "id": ""})
    if elenco is None:
        sys.exit(f"ERRORE: il sito non dà l'elenco delle gare ({errori_sito[-1]}).")
    gare, scartate = [], Counter()
    for g in elenco:
        if not g.get("endevent") or g["endevent"] < DATA_INIZIO or g["endevent"] >= oggi:
            continue                                       # in corso: si legge quando è finita
        if SOLO_GARA and SOLO_GARA != str(g["id"]) and SOLO_GARA.lower() not in nome_torneo(g).lower():
            continue
        dettaglio = chiama(f"/sportevents/{g['id']}/")     # il livello c'è solo nella scheda della gara
        if dettaglio is None:
            continue
        etichetta = (dettaglio.get("level") or {}).get("name") or "senza livello"
        trovato = livello_di(etichetta, g.get("title") or "")
        if trovato is None or LIVELLO_TIER[trovato[0]] not in TIER:
            scartate[etichetta] += 1
            continue
        g["_livello"], g["_fascia"] = trovato
        eta = {a["id"] for a in chiama(f"/sportevents/{g['id']}/agecategories/") or []}
        g["_tipi"] = [t for t in "IG" if PROVE[(t, g["_fascia"])][0] in eta      # individuale e/o gruppi
                      or (g["id"], t, "AA") in integrazioni]              # anche se c'è solo nel libro
        if not g["_tipi"]:
            scartate[f"{etichetta} senza ritmica {FASCE[g['_fascia']]}"] += 1
            continue
        g["_prove"] = set()                                # prove in programma, per tipo
        for sigla in {d["id"] for d in g.get("disciplines") or [] if str(d.get("code", "")).startswith("RG")}:
            g["_prove"] |= {c["id"] for c in chiama(f"/sportevents/{g['id']}/categories/",
                                                      {"idDiscipline": sigla}) or []}
        g["_data"] = DATE_VERE.get(g["id"], g["endevent"])
        gare.append(g)
    log(f"  elenco del sito: {len(elenco)} gare di ritmica, {len(gare)} da leggere")
    for k, v in scartate.most_common():
        log(f"    non lette: {v} · {k}")
    gare.sort(key=lambda g: (g["_data"], g["id"]))
    return gare


def leggi_integrazioni():
    """Righe dei libri ufficiali: {(id gara, tipo I/G, sigla prova): [righe]}. Colonne del file:
    id_gara;tipo;prova;id_fig;cognome;nome;noc;componenti;id_componenti;qual_pos;qual_punti;fin_pos;
    fin_punti;libro   (gruppi: nel cognome il NOC)
    «libro» = numero del libro sul sito FIG, oppure l'indirizzo completo di un altro PDF ufficiale."""
    gruppi = {}
    if not FILE_INTEGRAZIONI.exists():
        if not DRY_RUN:       # nel lancio vero il file è obbligatorio: senza, mancherebbero 40 classifiche
            sys.exit("ERRORE: manca integrazioni_rhythmic.csv nella cartella principale del repository.")
        log("integrazioni_rhythmic.csv non c'è: uso solo il sito; le classifiche dubbie restano «DA INTEGRARE».")
        return gruppi
    with open(FILE_INTEGRAZIONI, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f, delimiter=";"):
            gruppi.setdefault((int(r["id_gara"]), r["tipo"], r["prova"]), []).append({
                "id": pulisci(r["id_fig"]), "nome": pulisci(f"{r['cognome']} {r['nome']}"), "noc": r["noc"].strip(),
                "componenti": pulisci(r.get("componenti")), "idcomponenti": pulisci(r.get("id_componenti")),
                **{f"{k}_pos": intero(r[f"{k}_pos"]) for k in ("qual", "fin")},
                **{f"{k}_punti": decimale(r[f"{k}_punti"]) for k in ("qual", "fin")}, "libro": r["libro"].strip()})
    return gruppi


def dal_sito(risultati, tipo, note):
    """Righe dell'API -> stessa forma delle integrazioni. Toglie chi non ha nessun posto in classifica
    (iscritte, ritirate) e chi ha solo punteggi uguali a zero (esercizio non eseguito)."""
    righe, zeri = [], 0
    for x in risultati or []:
        persone = x.get("gymnasts") or []
        r = {"noc": pulisci(x.get("country")), "componenti": "", "idcomponenti": "",
             "qual_pos": intero(x.get("rankqualif")), "qual_punti": decimale(x.get("scorequalif")),
             "fin_pos": intero(x.get("rankfinal")), "fin_punti": decimale(x.get("scorefinal"))}
        if r["qual_pos"] is None and r["fin_pos"] is None:
            continue
        punti = [r[f"{f}_punti"] for f in ("qual", "fin") if r[f"{f}_pos"] is not None]
        if all(p == 0 for p in punti):
            zeri += 1
            continue
        nomi = [pulisci(f"{p.get('lastname')} {p.get('firstname')}") for p in persone]
        if tipo == "G":
            r.update(id="", nome=r["noc"], componenti=" / ".join(nomi),
                     idcomponenti=",".join(str(p.get("id") or "") for p in persone))
        elif len(persone) == 1:
            r.update(id=str(persone[0].get("id") or ""), nome=nomi[0])
        else:
            note.append(f"⚠ riga con {len(persone)} ginnaste, saltata")
            continue
        righe.append(r)
    if zeri:
        note.append(f"{zeri} con punteggio zero (non scritte)")
    return righe


def paese_neutrale(r, g, tipo, sigla):
    """Paese di una riga AIN: dal codice della ginnasta; per i gruppi, da quelli delle componenti."""
    if not r["noc"].startswith("AIN"):
        return r["noc"]
    if tipo == "I":
        return NEUTRALI.get(r["id"], r["noc"])
    paesi = {NEUTRALI[i] for i in r["idcomponenti"].split(",") if i in NEUTRALI}
    if len(paesi) == 1:
        return paesi.pop()
    posto = r["fin_pos"] if r["fin_pos"] is not None else r["qual_pos"]
    return GRUPPI_NEUTRALI.get((g["id"], sigla, posto), r["noc"])


def problemi(righe, g, tipo, sigla):
    """Perché una classifica del sito NON va scritta (elenco vuoto = va bene).
    Le fasi mancanti si guardano in leggi_gara, perché dipendono dalla prova."""
    trovati = []
    limite = MASSIMO_AA[tipo] if sigla == "AA" else MASSIMO_ESERCIZIO
    for f, nome in (("qual", "qualificazione"), ("fin", "finale")):
        fase = sorted((r for r in righe if r[f"{f}_pos"] is not None), key=lambda r: r[f"{f}_pos"])
        if not fase:
            continue
        posti = [r[f"{f}_pos"] for r in fase]
        if any(p > i + 1 and (i == 0 or p != posti[i - 1]) for i, p in enumerate(posti)):
            trovati.append(f"{nome}: posti mancanti ({len(fase)} righe, ultimo posto {posti[-1]})")
        punti = [r[f"{f}_punti"] for r in fase]
        if any(p is None or p > limite for p in punti):
            trovati.append(f"{nome}: punteggi mancanti o impossibili")
        elif any(b > a + 0.0005 for a, b in zip(punti, punti[1:])):
            trovati.append(f"{nome}: punteggi non in ordine con i posti")
    if g["_livello"] not in CIRCUITI and g.get("resultbook") and len(righe) == TAGLIO:
        trovati.append(f"solo {TAGLIO} righe: possibile elenco tagliato")
    return trovati


def chi_e(r, tipo):
    """Chiave per unire le classifiche dei vari attrezzi: codice FIG, oppure il paese per i gruppi."""
    return r["id"] or chiave_nome(r["nome"]) if tipo == "I" else r["noc"]


def concorso_calcolato(attrezzi, tipo):
    """Concorso generale come somma delle qualificazioni di tutti gli attrezzi (2 esercizi per i gruppi).
    Solo per le Coppe, dove la regola è verificata: 210 totali su 210 ritrovati nei libri ufficiali (scheda 91, R1)."""
    totali = {}
    for righe in attrezzi:
        for r in righe:
            if r["qual_pos"] is not None:
                totali.setdefault(chi_e(r, tipo), []).append(r)
    complete = [(round(sum(r["qual_punti"] for r in v), 3), v) for v in totali.values() if len(v) == len(attrezzi)]
    uscita = []
    for totale, v in sorted(complete, key=lambda x: -x[0]):
        # le ginnaste di un gruppo possono cambiare tra un esercizio e l'altro: le elenco tutte
        persone = dict(zip(sum((r["idcomponenti"].split(",") for r in v), []),
                           sum((r["componenti"].split(" / ") for r in v), [])))
        persone.pop("", None)
        uscita.append({**v[0], "componenti": " / ".join(persone.values()), "idcomponenti": ",".join(persone),
                       "qual_pos": None, "qual_punti": None, "fin_punti": totale,
                       "fin_pos": 1 + sum(t > totale + 0.0005 for t, _ in complete)})
    return uscita


def controlla_concorso(righe, attrezzi, note):
    """Concorso generale individuale letto dal sito. Restituisce (righe tenute, vale il «migliori 3»).
    - Nelle Coppe si sommano 4 attrezzi; a Mondiali, Europei e Asiatici di norma i migliori 3 su 4, e poi c'è una finale.
    - Il sito mette in classifica anche chi non ha fatto abbastanza attrezzi: per loro il concorso generale non vale."""
    punti = {}
    for blocco in attrezzi:
        for r in blocco:
            if r["qual_pos"] is not None:
                punti.setdefault(chi_e(r, "I"), []).append(r["qual_punti"])
    quattro = tre = 0
    for r in righe:
        v = punti.get(chi_e(r, "I"), [])
        totale = r["qual_punti"] if r["qual_punti"] is not None else r["fin_punti"]
        if len(v) == 4 and totale is not None:
            quattro += abs(sum(v) - totale) < 0.011
            tre += abs(sum(v) - min(v) - totale) < 0.011
    migliori3 = tre > quattro
    # posso giudicare gli attrezzi fatti solo se le classifiche degli attrezzi comprendono tutte
    if len(attrezzi) < 4 or any(chi_e(r, "I") not in punti for r in righe):
        return righe, migliori3
    minimo = 3 if migliori3 else 4
    tenute = [r for r in righe if len(punti[chi_e(r, "I")]) >= minimo
              or (r["fin_pos"] is not None and r["qual_pos"] is not None)]
    if len(tenute) < len(righe):
        note.append(f"{len(righe) - len(tenute)} con meno di {minimo} attrezzi, non classificate (non scritte)")
    return tenute, migliori3


def classifica(righe):
    """Calcola «Posizione»: prima le finaliste, poi le altre nell'ordine della qualificazione.
    Alla pari nella fase = stessa posizione. Scrive anche «Fase raggiunta»."""
    base, restanti = 0, list(righe)
    for f, nome in (("fin", "Finale"), ("qual", "Qualificazione")):
        gruppo = [r for r in restanti if r[f"{f}_pos"] is not None]
        for r in gruppo:
            r["posizione"] = base + 1 + sum(x[f"{f}_pos"] < r[f"{f}_pos"] for x in gruppo)
            r["fase"] = nome
        base += len(gruppo)
        restanti = [r for r in restanti if r[f"{f}_pos"] is None]
    return sorted(righe, key=lambda r: r["posizione"])


def prepara_prova(g, tipo, blocco, attrezzi, attrezzi_ok, note):
    """Applica le regole a un concorso generale del sito. Restituisce (righe, problemi)."""
    # 1. Concorso generale assente: nelle Coppe lo calcolo
    calcolato = False
    if not blocco and g["_livello"] in COPPE and attrezzi_ok:
        blocco = concorso_calcolato(attrezzi, tipo)
        calcolato = bool(blocco)
        if calcolato:
            note.append("assente sul sito: calcolato sommando le qualificazioni degli attrezzi")
    if not blocco:
        return [], []
    guai = problemi(blocco, g, tipo, "AA")
    ha_finale = any(r["fin_pos"] is not None for r in blocco)
    # 2. Chi è davvero classificata, e fasi mancanti
    if tipo == "I" and not calcolato:
        if not attrezzi_ok and g["_livello"] not in CIRCUITI:
            guai.append("anche gli attrezzi sono incompleti: non posso controllare chi è classificata")
        else:
            blocco, migliori3 = controlla_concorso(blocco, attrezzi, note)
            if migliori3 and not ha_finale and g["id"] not in SENZA_FINALE:
                guai.append("manca la finale")
    if not ha_finale and not guai:                         # gara unica: assegna le medaglie, è una finale
        for r in blocco:
            r["fin_pos"], r["fin_punti"] = r["qual_pos"], r["qual_punti"]
            r["qual_pos"] = r["qual_punti"] = None
    return blocco, guai


def leggi_gara(g, integrazioni):
    """Righe pronte per Notion di una gara, note per il rapporto, classifiche «da integrare»."""
    righe, note, da_integrare = [], [], []
    torneo, vuote = nome_torneo(g), []
    if g["_livello"] == "Giochi multisport" and g["id"] not in DATE_VERE:
        return [], [], [f"{torneo}: manca il giorno vero della ritmica in DATE_VERE (gara non scritta) · "
                        f"libro: {libro_di(g)}"]
    for tipo in g["_tipi"]:
        eta, prove = PROVE[(tipo, g["_fascia"])]
        aa = next(n for n, (sigla, _) in prove.items() if sigla == "AA")     # numero della prova sul sito
        specialita = prove[aa][1]
        mie = []
        libro = integrazioni.get((g["id"], tipo, "AA"))
        if libro:                                          # il libro ufficiale vince: il sito non serve
            blocco = [dict(r) for r in libro]
            n = libro[0]["libro"]
            fonte = n if n.startswith("http") else f"{SITO}/asset.php?id=fidb_{n}"
            mie.append(f"{len(libro)} righe dal libro ufficiale")
        elif aa not in g["_prove"] or (g["id"], tipo) in AA_NON_DISPUTATO:
            continue                                       # concorso generale non in programma o senza medaglie
        else:
            fonte = f"{SITO}/site/events/results.php?idEvent={g['id']}"
            # leggo prima tutte le prove: il concorso generale si controlla (o si calcola) con gli attrezzi
            letto, errore = {}, False
            for numero, (sigla, _) in prove.items():
                if numero not in g["_prove"]:
                    continue
                risposta = chiama(f"/sportevents/{g['id']}/results/",
                                  {"ageCategory": eta, "category": numero, "country": ""})
                letto[sigla] = dal_sito(risposta, tipo, mie if sigla == "AA" else [])
                errore |= sigla == "AA" and risposta is None
            attrezzi = [v for k, v in letto.items() if k != "AA" and v]
            attrezzi_ok = len(attrezzi) == (4 if tipo == "I" else 2) and all(
                not problemi(b, g, tipo, "attrezzo") and any(r["qual_pos"] is not None for r in b) for b in attrezzi)
            for r in [r for b in letto.values() for r in b]:
                r["noc"] = paese_neutrale(r, g, tipo, "AA")
            if errore:
                continue                                   # l'errore è già nel rapporto: si rilancia
            blocco, guai = prepara_prova(g, tipo, letto["AA"], attrezzi, attrezzi_ok, mie)
            if not blocco:
                vuote.append(specialita)
                continue
            if guai:
                da_integrare.append(f"{torneo} · {specialita}: {'; '.join(guai)} · libro: {libro_di(g)}")
                continue
        for r in blocco:
            r["noc"] = paese_neutrale(r, g, tipo, "AA")
            if tipo == "G" and r["nome"].startswith("AIN"):
                r["nome"] = r["noc"]
        sigla = "AA"
        blocco = classifica(blocco)
        ignoti = [f"{r['nome']} (ID FIG {r['id'] or r['idcomponenti'] or '?'})" for r in blocco
                  if not r["noc"] or r["noc"].startswith("AIN")]
        if ignoti:                                     # fermo tutta la classifica: entrerà completa
            da_integrare.append(f"{torneo} · {specialita}: paese sconosciuto per {', '.join(ignoti)}: "
                                "aggiungerlo all'elenco NEUTRALI (classifica non scritta)")
            continue
        gruppo = f"{g['id']}|{g['_fascia']}|{tipo}|{sigla}"
        for r in blocco:
            paese = r["noc"]
            if tipo == "G":
                # due gruppi della stessa nazione (tornei a invito): il nome della squadra li distingue
                chi = paese if r["nome"] == paese else r["nome"].upper()
            else:
                chi = r["id"] or f"{chiave_nome(r['nome'])} {paese}"
            valori = {
                "titolo": f"{r['nome']} · {specialita} · {torneo}", "ginnasta": r["nome"], "noc": paese,
                "idfig": r["id"], "componenti": r["componenti"], "idcomponenti": r["idcomponenti"],
                "gender": "Women", "fascia": FASCE[g["_fascia"]], "specialita": specialita,
                "posizione": r["posizione"], "fase": r["fase"], "fin_pos": r["fin_pos"],
                "fin_punti": r["fin_punti"], "qual_pos": r["qual_pos"], "qual_punti": r["qual_punti"],
                "partenti": len(blocco), "torneo": torneo, "livello": g["_livello"], "data": g["_data"],
                "fonte": fonte, "uid": f"FIG|{gruppo}|{chi}",      # NON va mai cambiato (creerebbe doppioni)
            }
            righe.append({**{COLONNE[k]: v for k, v in valori.items()},
                          "_gruppo": gruppo, "_nome": (gruppo, chiave_nome(r["nome"]))})
        note.extend(f"{specialita}: {n}" for n in mie)
    if vuote:
        elenco = "TUTTE le classifiche" if not righe and not da_integrare else ", ".join(vuote)
        da_integrare.append(f"{torneo} · {elenco}: nessun risultato sul sito · libro: {libro_di(g)}")
    return righe, note, da_integrare


# ====================================================================== NOTION
class ErroreServer(RuntimeError):
    """Notion non ha risposto bene a una scrittura: non si sa se la riga è stata creata."""


def notion(metodo, percorso, **kwargs):
    """Chiamata all'API di Notion; riprova se Notion è occupato (429) o in errore (5xx).
    Una scrittura finita in errore 5xx NON si ripete qui: la riga potrebbe esserci già (vedi crea_riga)."""
    scrittura = percorso == "/pages"
    r = None
    for tentativo in range(5):
        r = requests.request(metodo, "https://api.notion.com/v1" + percorso,
                             headers=NOTION_HEADERS, timeout=60, **kwargs)
        if r.status_code >= 500 and scrittura:
            raise ErroreServer(f"Notion ha risposto {r.status_code}")
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(float(r.headers.get("Retry-After", 2)) + tentativo)
            continue
        break
    if r.status_code == 404:
        raise RuntimeError("Notion non trova il database: aprilo, ••• → Connessioni, "
                           "aggiungi la connessione «Agente Squash».")
    if not r.ok:
        raise RuntimeError(f"Notion ha risposto {r.status_code}: {r.text[:400]}")
    return r.json()


def controlla_colonne():
    """Si ferma se nel database manca una colonna con il nome esatto della scheda 91."""
    props = notion("GET", f"/databases/{DATABASE_ID}")["properties"]
    mancanti = [c for c in COLONNE.values() if c not in props]
    if mancanti:
        sys.exit("ERRORE: nel database non trovo le colonne: " + ", ".join(mancanti)
                 + ". Colonne presenti: " + ", ".join(props))


# Se una classifica è già in Notion e le mancano al massimo tante righe così, quasi certamente Notion
# le sta nascondendo: non le scrivo e le segnalo (README, regola 12).
POCHE_MANCANTI = 5
LIMITE_NOTION = 10000   # una ricerca dell'API restituisce al massimo 10.000 righe (regola 11 del README)


def mesi(inizio, fine):
    """Coppie (primo giorno del mese, primo giorno del mese dopo) da «inizio» a «fine»."""
    anno, mese = int(inizio[:4]), int(inizio[5:7])
    while f"{anno}-{mese:02d}" <= fine[:7]:
        dopo = (anno + mese // 12, mese % 12 + 1)
        yield f"{anno}-{mese:02d}-01", f"{dopo[0]}-{dopo[1]:02d}-01"
        anno, mese = dopo


def testo_di(props, chiave):
    """Testo di una colonna di una riga letta da Notion."""
    parti = (props.get(COLONNE[chiave]) or {}).get("rich_text") or []
    return "".join(x.get("plain_text", "") for x in parti)


def righe_notion(filtro, ordine):
    """Tutte le righe di una ricerca, una alla volta. L'ordine fisso serve: senza, Notion può
    rimescolare le righe tra una pagina e l'altra (scheda 61 §12). Salta le righe nel cestino."""
    n, cursore = 0, None
    while True:
        corpo = {"page_size": 100, "filter": filtro, "sorts": [ordine]}
        if cursore:
            corpo["start_cursor"] = cursore
        dati = notion("POST", f"/databases/{DATABASE_ID}/query", json=corpo)
        for pagina in dati["results"]:
            n += 1
            if not (pagina.get("archived") or pagina.get("in_trash")):
                yield pagina["properties"]
        if not dati.get("has_more"):
            break
        cursore = dati["next_cursor"]
    if n >= LIMITE_NOTION:
        sys.exit(f"ERRORE: una lettura ha {n} righe, il limite di Notion. Va divisa ancora.")


PER_ID = {"property": COLONNE["uid"], "direction": "ascending"}
PER_CREAZIONE = {"timestamp": "created_time", "direction": "ascending"}


def ricorda(props, ids, nomi):
    """Aggiunge una riga di Notion ai due insiemi usati per non scrivere doppioni."""
    uid = testo_di(props, "uid")
    if uid:
        ids.add(uid)
        pezzi = uid.split("|")
        if len(pezzi) >= 6:            # stessa classifica e stesso nome = stesso ginnasta
            nomi.add(("|".join(pezzi[1:5]), chiave_nome(testo_di(props, "ginnasta"))))


def gia_in_notion():
    """Legge le righe già scritte, un mese alla volta (così nessuna lettura supera le
    10.000 righe). Ogni blocco si legge DUE volte, in due ordini diversi, e si uniscono le letture:
    Notion a volte nasconde qualche riga, e quali dipende dall'ordine (README, regola 12).
    Restituisce gli «ID univoco» e le coppie (classifica, nome), che riconoscono il ginnasta anche
    se il suo codice FIG arriva dopo."""
    ids, nomi = set(), set()
    for da, a in mesi(DATA_INIZIO, date.today().isoformat()):
        filtro = {"and": [{"property": COLONNE["data"], "date": {"on_or_after": da}},
                          {"property": COLONNE["data"], "date": {"before": a}}]}
        for ordine in (PER_ID, PER_CREAZIONE):
            for props in righe_notion(filtro, ordine):
                ricorda(props, ids, nomi)
    return ids, nomi


def crea_riga(r):
    """Scrive una riga nuova (non modifica e non cancella mai righe esistenti)."""
    props = {COLONNE["titolo"]: {"title": [{"text": {"content": r[COLONNE["titolo"]][:2000]}}]},
             COLONNE["data"]: {"date": {"start": r[COLONNE["data"]]}},
             COLONNE["fonte"]: {"url": r[COLONNE["fonte"]]}}
    for k in TESTI:
        v = r[COLONNE[k]]
        props[COLONNE[k]] = {"rich_text": [{"text": {"content": str(v)[:2000]}}] if v else []}
    for k in SCELTE:
        v = r[COLONNE[k]]
        props[COLONNE[k]] = {"select": {"name": str(v).replace(",", " ")[:100]} if v else None}
    for k in NUMERI:
        props[COLONNE[k]] = {"number": r[COLONNE[k]]}
    for tentativo in range(1, 5):
        try:
            notion("POST", "/pages", json={"parent": {"database_id": DATABASE_ID}, "properties": props})
            return
        except (ErroreServer, requests.ConnectionError, requests.Timeout) as e:
            time.sleep(5 * tentativo)
            filtro = {"property": COLONNE["uid"], "rich_text": {"equals": r["ID univoco"]}}
            if any(True for _ in righe_notion(filtro, PER_CREAZIONE)):
                return                                         # era stata scritta lo stesso
            if tentativo == 4:
                raise RuntimeError(f"riga non scritta dopo 4 tentativi: {e}") from e


# ====================================================================== GIRO COMPLETO
def main():
    log(f"Agente Gym Rhythmic {VERSIONE} · {datetime.now(timezone.utc):%d/%m/%Y %H:%M} UTC · "
        f"{'PROVA (non scrive su Notion)' if DRY_RUN else 'LANCIO VERO'} · dal {DATA_INIZIO} · "
        f"TIER {','.join(sorted(TIER))}" + (f" · solo gara «{SOLO_GARA}»" if SOLO_GARA else ""))
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", DATA_INIZIO):
        sys.exit(f"ERRORE: DATA_INIZIO deve essere AAAA-MM-GG (ho ricevuto «{DATA_INIZIO}»).")
    if not TIER:
        sys.exit("ERRORE: TIER deve contenere numeri da 1 a 4 (es. 1,2,3,4).")

    # 1. Notion: controllo delle colonne e lettura delle righe già scritte
    ids, nomi = set(), set()
    if NOTION_TOKEN and DATABASE_ID:
        controlla_colonne()
        ids, nomi = gia_in_notion()
        log(f"Righe già in Notion: {len(ids):,}")
    elif not DRY_RUN:
        sys.exit("ERRORE: mancano NOTION_TOKEN o NOTION_DATABASE_ID (Secrets del repository).")
    else:
        log("Notion non letto (prova senza Secrets): tutte le righe risultano nuove.")

    # 2. Libri ufficiali ed elenco delle gare
    integrazioni = leggi_integrazioni()
    gare = elenco_gare(integrazioni)
    log(f"Gare da leggere: {len(gare)}\n")
    if not gare:
        log("Nessuna gara scelta: controlla TIER, DATA_INIZIO e SOLO_GARA.")

    # 3. Lettura delle classifiche e scrittura delle righe nuove
    tutte, visti, scritte, errori_notion, fermato, aperte = [], Counter(), 0, 0, False, []
    pieno, ritrovate = bool(ids), 0
    for g in gare:
        if minuti() > TEMPO_MAX_MINUTI:
            log(f"\n⏱ Limite di {TEMPO_MAX_MINUTI:.0f} minuti: mi fermo, il prossimo lancio riprende da qui.")
            fermato = True
            break
        righe, note, da_integrare = leggi_gara(g, integrazioni)
        aperte.extend(da_integrare)
        # Ultimo controllo prima di scrivere: rileggo da Notion il torneo, se ha righe «nuove».
        # Notion a volte nasconde qualche riga (README, regola 12). Se era vuoto all'inizio non serve.
        if pieno and not DRY_RUN and any(r["ID univoco"] not in ids for r in righe):
            prima = len(ids)
            for props in righe_notion({"property": COLONNE["torneo"], "select": {"equals": nome_torneo(g)}},
                                      PER_CREAZIONE):
                ricorda(props, ids, nomi)
            ritrovate += len(ids) - prima
        # Classifica già in Notion a cui mancano pochissime righe: quasi certamente sono nascoste
        sospette = set()
        for gruppo in {r["_gruppo"] for r in righe}:
            blocco = [r["ID univoco"] for r in righe if r["_gruppo"] == gruppo]
            mancano = {u for u in blocco if u not in ids}
            if 0 < len(mancano) <= POCHE_MANCANTI and len(mancano) < len(blocco):
                sospette |= mancano
        for r in righe:
            uid = r["ID univoco"]
            visti[uid] += 1
            if visti[uid] > 1:
                r["Esito"] = "ripetuta nel lancio (non scritta)"
            elif uid in ids:
                r["Esito"] = "già in Notion"
            elif not r["ID FIG"] and r["_nome"] in nomi:
                r["Esito"] = "possibile doppione (non scritta)"
            elif uid in sospette:
                r["Esito"] = "da controllare (non scritta)"
                note.append(f"{r['Riga']}: manca in Notion ma la sua classifica c'è già: non scritta")
            else:
                r["Esito"] = "nuova"
                if not DRY_RUN:
                    try:
                        crea_riga(r)
                        scritte += 1
                        r["Esito"] = "scritta"
                        time.sleep(PAUSA_NOTION)
                    except (RuntimeError, requests.RequestException) as e:
                        errori_notion += 1
                        r["Esito"] = f"ERRORE: {e}"[:200]
                        log(f"      Errore Notion: {e}")
        tutte.extend(righe)
        log(f"· {g['_data']} {nome_torneo(g)} [{g['_livello']}, {g['id']}] · righe {len(righe)}, "
            f"nuove {sum(r['Esito'] in ('nuova', 'scritta') for r in righe)}")
        for gruppo in dict.fromkeys(r["_gruppo"] for r in righe):      # una riga per ogni classifica
            blocco = [r for r in righe if r["_gruppo"] == gruppo]
            log(f"    {blocco[0]['Specialità']}: {len(blocco)} · " + ", ".join(
                f"{r['Ginnasta']} {r['Finale punti'] or r['Qualificazione punti']}"
                for r in blocco if r["Posizione"] <= 3))
        for n in note:
            log(f"    nota: {n}")

    # 4. Rapporto
    with open(CARTELLA / "prova_rhythmic.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=[*COLONNE.values(), "Esito"], delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(tutte)

    def conta(chiave):
        return " · ".join(f"{k} {v:,}" for k, v in Counter(r[chiave] for r in tutte if r[chiave]).most_common())

    log("\n" + "=" * 70)
    log(f"Gare lette: {len(gare)} · con righe: {len({r['Torneo'] for r in tutte})} · righe: {len(tutte):,} · "
        f"ginnasti diversi: {len({r['ID FIG'] for r in tutte if r['ID FIG']}):,}"
        f" · nuove: {sum(r['Esito'] in ('nuova', 'scritta') for r in tutte):,} · scritte: {scritte:,}"
        f" · errori Notion: {errori_notion}")
    log(f"Per livello: {conta('Livello')}")
    log(f"Per fascia: {conta('Fascia')}")
    log(f"Per specialità: {conta('Specialità')}")
    log(f"Classifiche: {len({r['_gruppo'] for r in tutte})}"
        f" · righe con Posizione 1: {sum(r['Posizione'] == 1 for r in tutte)} (di norma uguali, salvo ex aequo)")
    log(f"NOC neutrali: RUS {sum(r['NOC'] == 'RUS' for r in tutte)}, BLR {sum(r['NOC'] == 'BLR' for r in tutte)}")
    log(f"ID univoci ripetuti nel lancio: {sum(v > 1 for v in visti.values())} (deve essere 0) · "
        f"possibili doppioni non scritti: {sum(r['Esito'].startswith('possibile') for r in tutte)} · "
        f"da controllare a mano: {sum(r['Esito'].startswith('da controllare') for r in tutte)}")
    log(f"Righe che Notion aveva nascosto, ritrovate al controllo prima di scrivere: {ritrovate}")
    italiani = [r for r in tutte if r["NOC"] == "ITA"]
    log(f"Italia: {len(italiani)} righe · migliori piazzamenti:")
    for r in sorted(italiani, key=lambda x: (x["Posizione"], x["Data"]))[:25]:
        log(f"  {r['Posizione']} · {r['Ginnasta']} · {r['Specialità']} · {r['Torneo']}")
    log(f"\nDA INTEGRARE (non scritte): {len(aperte)}")
    for a in aperte:
        log(f"  • {a}")
    log(f"\nRichieste al sito FIG: {richieste_fatte} · errori del sito: {len(errori_sito)}")
    for e in errori_sito[:20]:
        log(f"  ✗ {e}")
    log(f"Durata: {minuti():.1f} minuti" + (" (fermato per il limite di tempo)" if fermato else ""))


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if isinstance(e.code, str):      # errore spiegato a parole: lo metto anche nel rapporto
            log(e.code)
            e.code = 1
        raise
    finally:
        (CARTELLA / "rapporto_rhythmic.txt").write_text("\n".join(righe_rapporto) + "\n", encoding="utf-8")
    # lancio «rosso» su GitHub se c'è un errore da guardare nel rapporto
    if errori_sito or any("Errore Notion" in r for r in righe_rapporto):
        sys.exit(1)
