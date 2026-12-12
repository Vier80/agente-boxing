"""Agente Boxing risultati - versione 0.4.3 (12/12/2026)

Progetto LA28 di Gualtiero, scheda 65.

Che cosa fa
-----------
A differenza degli altri agenti, questo NON legge un sito: legge il file
`boxing_incontri.csv` che Gualtiero carica a mano nel repository ogni volta
che finisce un torneo. Per ogni riga (= un incontro):
  1. controlla che i dati siano completi e coerenti;
  2. li trasforma nel formato degli altri agenti dei risultati
     (vincitore sempre come Player 1, turni in italiano, ecc.);
  3. ricostruisce il turno dove il CSV lo lascia vuoto (NOVITÀ 0.2, vedi ricostruisci_turni);
  4. scrive tre file da scaricare dagli "Artifacts" di GitHub:
       - rapporto_boxing.txt : conteggi e anomalie trovate;
       - prova_boxing.csv    : le righe come andrebbero in Notion (punto e virgola, per Excel);
       - mancanti_boxing.csv : gli incontri che mancano nel CSV (indizi per i tabelloni);
  5. con DRY_RUN=false scrive su Notion (database «🥊 Agente Boxing») SOLO gli incontri
     nuovi: nessuna modifica e nessuna cancellazione delle righe già presenti.
Con DRY_RUN=true (predefinito) è solo una prova.

Variabili (Secrets del repository): NOTION_TOKEN, NOTION_DATABASE_ID.

Storia: 0.1 (02/12) controllo del CSV · 0.2 (02/12) turni ricostruiti dalle date ·
        0.3 (02/12) scrittura su Notion, incontri «quasi uguali», elenco degli incontri mancanti ·
        0.4 (02/12) CSV ricavato dai PDF (pdf_a_csv.py): categorie vere (IBA, Parigi 2024),
                    esiti WO, NC, KO-B, RSC-H, DQB, turni da 64 e 128 ·
        0.4.1 (02/12) lettura degli ID solo per le categorie già presenti in Notion
                    (correzione dell'errore 400 «select option not found») ·
        0.4.2 (07/12) IBA President Cup 2026: esiti KO-H e RSC-B, codici nazione IBP-XXX
                    (squadre IBA come IBA-XXX e IBN-XXX) ·
        0.4.3 (12/12) livelli «Campionati continentali U23» e «Tornei internazionali» tra quelli noti;
                    codici EUR / AME (squadre della Papp Cup, NOC vero non trovato) ammessi senza avviso.

Il file CSV atteso (separatore punto e virgola, intestazione obbligatoria):
  data;torneo;livello;gender;categoria;turno;vincitore;angolo_rosso;noc_rosso;id_rosso;
  angolo_blu;noc_blu;id_blu;risultato

Si usa solo la libreria standard di Python: non serve installare nulla.
"""
import csv
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import date

VERSIONE = "0.4.3"

# Nome del file da leggere (si può cambiare con la variabile FILE_CSV del workflow)
FILE_CSV = os.getenv("FILE_CSV", "").strip() or "boxing_incontri.csv"
FILE_RAPPORTO = "rapporto_boxing.txt"
FILE_PROVA = "prova_boxing.csv"
FILE_MANCANTI = "mancanti_boxing.csv"   # NOVITÀ 0.3: elenco degli incontri assenti dal CSV

# Colonne che il CSV DEVE avere (nomi esatti, in minuscolo)
COLONNE = ["data", "torneo", "livello", "gender", "categoria", "turno", "vincitore",
           "angolo_rosso", "noc_rosso", "id_rosso", "angolo_blu", "noc_blu", "id_blu",
           "risultato"]

# Valori ammessi (quelli trovati nel file del 02/12/2026). Un valore nuovo non blocca
# l'agente: viene solo segnalato nel rapporto, così ci accorgiamo delle novità.
# 0.4.2: aggiunti i due livelli creati in Notion per l'ELO (scheda 66): niente più avvisi «livello nuovo»
LIVELLI_NOTI = {"Olimpiadi", "Mondiali", "Finale di Coppa del Mondo", "Coppa del Mondo",
                "Campionati continentali", "Giochi continentali", "Altri tornei",
                # 0.4.3 (12/12/2026): Europei U23 (peso 0,6) e tornei come Papp Cup e Golden Gong (peso 0,5)
                "Campionati continentali U23", "Tornei internazionali"}
GENDER_NOTI = {"Men", "Women"}

# Turni: dal nome inglese del CSV al nome italiano usato negli altri database
# (stessa convenzione di scherma e taekwondo). La chiave è in minuscolo.
TURNI = {
    "preliminaries": "Preliminari",
    "round of 128": "Tabellone da 128",
    "round of 64": "Tabellone da 64",
    "round of 32": "Tabellone da 32",
    "round of 16": "Tabellone da 16",
    "quarter": "Quarti di finale",
    "quarterfinal": "Quarti di finale",
    "quarterfinals": "Quarti di finale",
    "semi": "Semifinale",
    "semifinal": "Semifinale",
    "semifinals": "Semifinale",
    "final": "Finale",
    "finals": "Finale",
}

# Esiti dell'incontro (sigle World Boxing / IBA)
#   WP    = vittoria ai punti dei giudici (es. "WP 5:0")
#   RSC   = l'arbitro ferma l'incontro       RSC-I = fermato per infortunio
#   KO    = knock-out                        ABD   = abbandono (l'angolo si ritira)
#   DSQ   = squalifica                     DQB   = squalifica per comportamento antisportivo
#   WO    = walkover (vittoria senza combattere: l'avversario non si presenta)
#   NC    = no contest (incontro senza esito)   KO-B / RSC-H = varianti IBA di KO e RSC
#           (corpo / colpo alla testa)
#   KO-H / RSC-B = altre varianti IBA (testa / corpo), dalla IBA President Cup 2026 (0.4.2)
DECISIONI = {"WP", "RSC", "RSC-I", "RSC-H", "RSC-B", "KO", "KO-B", "KO-H", "ABD", "DSQ", "DQB", "WO", "NC"}

# Espressione regolare che "smonta" la colonna risultato.
# Esempi gestiti: "WP 5:0", "WP", "WP R3", "RSC", "RSC (R2 02:56)", "RSC R3 2.55",
#                 "RSC-I R1 1:37", "KO (R1 01:47)", "ABD (R3 00:00)", "DSQ", "0:0", "",
#                 "WO", "WO (R1 03:00)", "NC (R1 03:00)", "KO-B (R1 02:14)", "DQB (R3 01:13)"
RE_RISULTATO = re.compile(
    r"^(?P<dec>WP|RSC-I|RSC-H|RSC-B|RSC|KO-B|KO-H|KO|ABD|DSQ|DQB|WO|NC)?\s*"   # sigla (può mancare)
    r"(?:(?P<g1>\d)\s*:\s*(?P<g2>\d))?\s*"          # voti dei giudici, es. 4:1
    r"\(?\s*(?P<round>R\d)?\s*"                     # ripresa, es. R2 (anche tra parentesi)
    r"(?P<tempo>\d{1,2}[:.]\d{2})?\s*\)?$",         # tempo, es. 02:56 oppure 2.55
    re.IGNORECASE)


def spazi(testo):
    """Toglie gli spazi all'inizio/fine e quelli doppi in mezzo."""
    return re.sub(r"\s+", " ", (testo or "")).strip()


def leggi_csv(percorso):
    """Legge il CSV e restituisce l'elenco delle righe come dizionari.

    - "utf-8-sig" toglie da solo l'eventuale carattere invisibile (BOM) che Excel
      mette all'inizio dei file;
    - newline="" lascia al modulo csv la gestione degli a capo Windows (CRLF).
    """
    if not os.path.exists(percorso):
        sys.exit(f"ERRORE: non trovo il file {percorso} nel repository.")
    with open(percorso, encoding="utf-8-sig", newline="") as f:
        lettore = csv.DictReader(f, delimiter=";")
        intestazione = [spazi(c).lower() for c in (lettore.fieldnames or [])]
        mancanti = [c for c in COLONNE if c not in intestazione]
        if mancanti:
            sys.exit("ERRORE: nel CSV mancano le colonne " + ", ".join(mancanti)
                     + ". Colonne trovate: " + ", ".join(intestazione))
        lettore.fieldnames = intestazione
        # n = numero di riga nel file (la riga 1 è l'intestazione)
        return [(n, {k: spazi(v) for k, v in riga.items() if k})
                for n, riga in enumerate(lettore, start=2)]


def leggi_risultato(testo, vince_rosso):
    """Trasforma la colonna risultato nei campi Decisione, Score e Round.

    Score: voti dei giudici con il VINCITORE PER PRIMO (es. "4-1").
    Nel CSV di solito è già così, ma in alcuni tornei (es. Mondiali IBA femminili
    di Niš) è scritto rosso:blu anche quando vince il blu (es. "WP 0:5"):
    per questo si mette sempre prima il numero più alto.
    Restituisce anche un eventuale messaggio di anomalia.
    """
    m = RE_RISULTATO.match(testo or "")
    if not testo:
        return {"dec": "", "score": "", "round": ""}, "risultato vuoto"
    if not m:
        return {"dec": "", "score": "", "round": ""}, f"risultato non riconosciuto: '{testo}'"
    dec = (m.group("dec") or "").upper()
    score, anomalia = "", None
    if m.group("g1") is not None:
        g1, g2 = int(m.group("g1")), int(m.group("g2"))
        if g1 == g2:
            anomalia = f"voti pari: '{testo}'"
        elif dec == "WP" and vince_rosso and g1 < g2:
            # caso strano: vince il rosso ma i voti dicono il contrario
            anomalia = f"vince il rosso ma i voti sono {g1}:{g2}"
        score = f"{max(g1, g2)}-{min(g1, g2)}"
    if not dec:
        anomalia = anomalia or f"manca la sigla della decisione: '{testo}'"
    rnd = m.group("round") or ""
    tempo = (m.group("tempo") or "").replace(".", ":")
    if tempo:
        minuti, secondi = tempo.split(":")
        tempo = f"{int(minuti):02d}:{secondi}"          # 2:55 -> 02:55
    return {"dec": dec, "score": score, "round": spazi(f"{rnd.upper()} {tempo}")}, anomalia


def trasforma(righe):
    """Controlla ogni riga e la trasforma nel formato "Notion".

    Restituisce (incontri, anomalie, errori):
      - errori   = righe inutilizzabili (scartate);
      - anomalie = righe tenute ma da guardare.
    """
    incontri, anomalie, errori = [], [], []
    for n, r in righe:
        dove = f"riga {n} ({r['torneo']}, {r['categoria']}): "
        # --- controlli che rendono la riga inutilizzabile
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", r["data"]):
            errori.append(dove + f"data non valida '{r['data']}'"); continue
        try:
            date.fromisoformat(r["data"])
        except ValueError:
            errori.append(dove + f"data impossibile '{r['data']}'"); continue
        if not (r["angolo_rosso"] and r["angolo_blu"] and r["vincitore"]):
            errori.append(dove + "manca un nome (rosso, blu o vincitore)"); continue
        if r["angolo_rosso"] == r["angolo_blu"]:
            errori.append(dove + "stesso pugile nei due angoli"); continue
        if r["vincitore"] == r["angolo_rosso"]:
            vince_rosso = True
        elif r["vincitore"] == r["angolo_blu"]:
            vince_rosso = False
        else:
            errori.append(dove + f"il vincitore '{r['vincitore']}' non è né il rosso né il blu"); continue

        # --- controlli che producono solo un avviso
        if r["livello"] not in LIVELLI_NOTI:
            anomalie.append(dove + f"livello nuovo '{r['livello']}'")
        if r["gender"] not in GENDER_NOTI:
            anomalie.append(dove + f"gender nuovo '{r['gender']}'")
        if not r["categoria"].startswith(f"{r['gender']}'s "):
            anomalie.append(dove + f"categoria '{r['categoria']}' non coerente con gender '{r['gender']}'")
        turno = TURNI.get(r["turno"].lower(), "")
        if r["turno"] and not turno:
            anomalie.append(dove + f"turno nuovo '{r['turno']}' (lasciato com'è)")
            turno = r["turno"]
        for lato in ("rosso", "blu"):
            # codici ammessi: 3 lettere (ITA) e squadre IBA (IBN-COL, IBA-PRO-2, IBP-RUS dalla 0.4.2)
            if not re.match(r"^([A-Z]{3}|(IBA|IBN|IBP)-[A-Z0-9-]{3,})$", r[f"noc_{lato}"]):
                anomalie.append(dove + f"NOC {lato} strano '{r[f'noc_{lato}']}'")
        ris, avviso = leggi_risultato(r["risultato"], vince_rosso)
        if avviso:
            anomalie.append(dove + avviso + f" [{r['angolo_rosso']} vs {r['angolo_blu']}]")

        # --- il vincitore va sempre come Player 1 (regola comune degli agenti)
        v, p = ("rosso", "blu") if vince_rosso else ("blu", "rosso")
        incontri.append({
            "Incontro": f"{r['angolo_' + v]} vs {r['angolo_' + p]}",
            "Player 1": r["angolo_" + v], "NOC 1": r["noc_" + v], "ID 1": r["id_" + v],
            "Player 2": r["angolo_" + p], "NOC 2": r["noc_" + p], "ID 2": r["id_" + p],
            "Angolo vincitore": "Rosso" if vince_rosso else "Blu",
            "Gender": r["gender"], "Categoria": r["categoria"],
            "Score": ris["score"], "Decisione": ris["dec"], "Round": ris["round"],
            "Turno": turno,
            "Turno ricostruito": "No",    # diventa "Sì" se il turno viene ricostruito dalle date
            "Riga CSV": n,                # numero di riga nel file (serve all'ordine degli incontri)
            "Torneo": r["torneo"].replace(",", " "),   # le virgole non sono ammesse nei select
            "Livello": r["livello"], "Data": r["data"],
            "Risultato originale": r["risultato"],
            "Fonte": os.path.basename(FILE_CSV),     # il CSV non ha link (decisione D6)
            # chiave anti-doppioni: torneo, categoria, giorno e i due angoli
            "ID univoco": "|".join([r["torneo"], r["categoria"], r["data"],
                                    r["angolo_rosso"], r["angolo_blu"]]),
        })
    return incontri, anomalie, errori


# Profondità dal fondo del tabellone -> nome del turno (1 = finale, 2 = semifinale, ...)
NOME_PROFONDITA = {1: "Finale", 2: "Semifinale", 3: "Quarti di finale"}
# Come il CSV chiama i turni -> profondità ammesse (serve per il collaudo del metodo)
PROFONDITA_CSV = {"Finale": {1}, "Semifinale": {2}, "Quarti di finale": {3},
                  "Tabellone da 16": {4}, "Tabellone da 32": {5}, "Tabellone da 64": {6},
                  "Tabellone da 128": {7}, "Preliminari": {4, 5, 6, 7, 8}}


def nome_turno(profondita):
    """1 -> Finale, 2 -> Semifinale, 3 -> Quarti, 4 -> Tabellone da 16, 5 -> da 32, ..."""
    return NOME_PROFONDITA.get(profondita, f"Tabellone da {2 ** profondita}")


def _catena(lista, fine):
    """Turno di ogni incontro seguendo il vincitore (1 = finale, 2 = semifinale, ...).

    Turno di un incontro = turno del prossimo incontro del vincitore + 1.
    Se il vincitore non combatte più, il valore è dato da fine(k): k è la posizione
    dell'incontro. fine(k) può restituire None (= non so) e allora restano None anche
    gli incontri che portano lì.
    """
    n = len(lista)
    catena = [None] * n
    for k in range(n - 1, -1, -1):
        vincitore = lista[k]["Player 1"]
        dopo = next((m for m in range(k + 1, n)
                     if vincitore in (lista[m]["Player 1"], lista[m]["Player 2"])), None)
        if dopo is None:
            catena[k] = fine(k)
        elif catena[dopo]:
            catena[k] = catena[dopo] + 1
    return catena


def _per_data(lista, catena):
    """Un valore per giorno: il più frequente; i giorni senza valore si stimano dai vicini."""
    date = sorted({i["Data"] for i in lista})
    conta = defaultdict(Counter)
    for k, i in enumerate(lista):
        if catena[k]:
            conta[i["Data"]][catena[k]] += 1
    per_data = {d: (conta[d].most_common(1)[0][0] if conta[d] else None) for d in date}
    for j in range(len(date) - 1, -1, -1):          # giorni senza valore
        if per_data[date[j]] is None:
            dopo = next((per_data[d] for d in date[j + 1:] if per_data[d]), 0)
            prima = next((per_data[d] for d in reversed(date[:j]) if per_data[d]), None)
            per_data[date[j]] = min(dopo + 1, prima) if prima else dopo + 1
    return per_data, conta


def ricostruisci_turni(incontri):
    """Ricostruisce il turno dove nel CSV è vuoto (decisione di Gualtiero del 02/12/2026).

    Si lavora una categoria di un torneo alla volta, con gli incontri in ordine di data
    (a parità di data, nell'ordine del file).

    1. PRIMO GIRO - CATENA DEL VINCITORE: chi vince combatte al turno dopo, quindi
       turno di un incontro = turno del prossimo incontro del vincitore + 1.
       L'ultimo incontro della categoria vale 1 (finale). Se un vincitore non combatte
       più ma non è l'ultimo incontro, per ora il valore resta sconosciuto.
    2. UN TURNO AL GIORNO: per ogni data si prende il valore più frequente; i giorni
       senza valore si stimano dai giorni vicini.
    3. SECONDO GIRO: si rifà la catena; ora un vincitore che non combatte più (finale
       assente dal CSV, sconfitta a tavolino non scritta) prende il valore stimato del
       suo giorno, così il resto del tabellone non resta senza valore.
       Poi di nuovo il valore più frequente per giorno (un turno al giorno: è il
       caso di tutti i tornei del CSV del 02/12/2026).
    4. CONTROLLO DEI POSTI: in finale c'è 1 incontro, in semifinale al massimo 2.
       Se ce ne sono di più (la finale manca nel CSV), la categoria si sposta indietro
       di un turno.
    5. Se un incontro va oltre il tabellone possibile (es. 27 pugili -> tabellone da 32),
       lo si mette al primo turno.

    I turni già scritti nel CSV NON si cambiano: servono a collaudare il metodo
    (quante volte il turno ricostruito coincide con quello vero).
    Restituisce le righe di testo per il rapporto.
    """
    gruppi = defaultdict(list)
    for i in incontri:
        gruppi[(i["Torneo"], i["Categoria"])].append(i)

    coincide, diverso, ricostruiti = 0, [], 0
    oltre = Counter()            # incontri messi d'ufficio al primo turno, per categoria
    senza_finale = []            # categorie in cui la finale non è nel CSV
    for (torneo, cat), lista in gruppi.items():
        lista.sort(key=lambda i: (i["Data"], i["Riga CSV"]))
        n = len(lista)

        # --- passaggi 1 e 2: primo giro
        catena = _catena(lista, lambda k: 1 if k == n - 1 else None)
        stima, _ = _per_data(lista, catena)
        # --- passaggio 3: secondo giro con la stima del giorno per i percorsi interrotti
        catena = _catena(lista, lambda k: 1 if k == n - 1 else stima[lista[k]["Data"]])
        per_data, _ = _per_data(lista, catena)
        valori = [per_data[i["Data"]] for i in lista]

        # --- passaggio 4: controllo dei posti (solo finale e semifinali)
        quanti = Counter(valori)
        spost = 0
        while any(c > 2 ** (p + spost - 1) for p, c in quanti.items() if p + spost <= 2):
            spost += 1
        # la finale (e forse altro) manca nel CSV; se il CSV ha già i turni vale il CSV
        # (le finali mancanti di quei tornei le segnala controlli_globali)
        if spost and not any(i["Turno"] for i in lista):
            senza_finale.append(f"   - {torneo} · {cat}: ultimo turno nel CSV = {nome_turno(1 + spost)}")

        # --- passaggio 5: profondità massima possibile con questi pugili
        pugili = {i["Player 1"] for i in lista} | {i["Player 2"] for i in lista}
        massimo = max(1, (len(pugili) - 1).bit_length())   # es. 40 pugili -> tabellone da 64 -> 6

        for i, p in zip(lista, valori):
            p += spost
            if p > massimo:
                oltre[(torneo, cat, 2 ** massimo)] += 1
                p = massimo
            i["_prof"] = p                          # profondità numerica (serve a incontri_mancanti)
            if i["Turno"]:                          # turno già nel CSV: solo collaudo
                if p in PROFONDITA_CSV.get(i["Turno"], {p}):
                    coincide += 1
                else:
                    diverso.append(f"   - {torneo} · {cat} · {i['Data']}: CSV «{i['Turno']}», "
                                   f"ricostruito «{nome_turno(p)}» ({i['Incontro']})")
            else:
                i["Turno"] = nome_turno(p)
                i["Turno ricostruito"] = "Sì"
                ricostruiti += 1

    out = [f"Turni ricostruiti dove il CSV è vuoto: {ricostruiti}",
           f"Collaudo sui turni già nel CSV: coincidono {coincide}, diversi {len(diverso)}"]
    out += diverso
    out.append(f"Categorie senza la finale nel CSV: {len(senza_finale)}")
    out += senza_finale
    out.append(f"Incontri messi al primo turno perché la ricostruzione andava oltre il tabellone: "
               f"{sum(oltre.values())}")
    out += [f"   - {t} · {c} (tabellone da {d}): {n}" for (t, c, d), n in sorted(oltre.items())]
    return out


def incontri_mancanti(incontri):
    """Elenca, uno per uno, gli incontri che mancano nel CSV (NOVITÀ 0.3).

    Si guarda il percorso di ogni pugile nel tabellone (turni ricostruiti):
    - BUCO IN MEZZO: un pugile vince ai quarti e il suo incontro dopo è la finale
      -> manca la sua semifinale (che ha vinto);
    - PERCORSO INTERROTTO: un pugile vince la semifinale e poi non compare più
      -> manca il suo incontro dopo (la finale, oppure una sconfitta a tavolino).
    Se in un turno c'è un solo pugile con il percorso interrotto e uno solo con il buco,
    i due si sono affrontati: l'avversario è noto. Altrimenti resta «?».
    Il primo turno non conta: chi entra più tardi ha avuto un bye (nessun incontro).
    Le categorie in cui il conteggio N pugili -> N-1 incontri torna non si guardano.
    Le righe sono INDIZI per cercare il tabellone: se una categoria ha più righe che
    incontri mancanti, una stessa sfida compare da tutte e due le parti (es. «X vince
    contro ?» e «? vince contro Y» possono essere lo stesso incontro).
    Restituisce un elenco di dizionari (uno per incontro mancante).
    """
    gruppi = defaultdict(list)
    for i in incontri:
        gruppi[(i["Torneo"], i["Categoria"])].append(i)
    mancanti = []
    for (torneo, cat), lista in sorted(gruppi.items()):
        # quanti ne mancano DAVVERO: con N pugili gli incontri sono N-1
        pugili = {i["Player 1"] for i in lista} | {i["Player 2"] for i in lista}
        quanti = len(pugili) - 1 - len(lista)
        if quanti <= 0:
            continue      # niente manca: eventuali "buchi" sarebbero solo effetti della ricostruzione
        prima = len(mancanti)
        lista.sort(key=lambda i: (i["Data"], i["Riga CSV"]))
        percorso = defaultdict(list)          # pugile -> [(profondità, ha vinto, data)]
        for i in lista:
            percorso[i["Player 1"]].append((i["_prof"], True, i["Data"]))
            percorso[i["Player 2"]].append((i["_prof"], False, i["Data"]))
        vincitore_buco = defaultdict(list)    # profondità -> pugili che hanno vinto un incontro assente
        interrotti = defaultdict(list)        # profondità -> pugili che dovevano combattere e non compaiono
        for pugile, tappe in percorso.items():
            for (p1, _, _), (p2, _, _) in zip(tappe, tappe[1:]):
                for p in range(p1 - 1, p2, -1):          # turni saltati in mezzo
                    vincitore_buco[p].append(pugile)
            ultima_p, ha_vinto, _ = tappe[-1]
            if ha_vinto and ultima_p > 1:
                interrotti[ultima_p - 1].append(pugile)
        for p in sorted(set(vincitore_buco) | set(interrotti)):
            a, b = vincitore_buco.get(p, []), interrotti.get(p, [])
            if len(a) == 1 and len(b) == 1:               # coppia sicura
                mancanti.append({"Torneo": torneo, "Categoria": cat, "Turno": nome_turno(p),
                                 "Vincitore": a[0], "Sconfitto": b[0]})
                continue
            for x in a:
                mancanti.append({"Torneo": torneo, "Categoria": cat, "Turno": nome_turno(p),
                                 "Vincitore": x, "Sconfitto": "?"})
            # chi si è fermato: se nessuno ha il buco a questo turno, l'avversario è ignoto
            resto = b if len(b) != len(a) or not a else []
            for k in range(0, len(resto), 2):              # finale mancante: i due semifinalisti
                coppia = resto[k:k + 2]
                if p == 1 and len(coppia) == 2:
                    mancanti.append({"Torneo": torneo, "Categoria": cat, "Turno": "Finale",
                                     "Vincitore": "?", "Sconfitto": f"{coppia[0]} vs {coppia[1]}"})
                else:
                    for y in coppia:
                        mancanti.append({"Torneo": torneo, "Categoria": cat, "Turno": nome_turno(p),
                                         "Vincitore": "?", "Sconfitto": y})
        for x in mancanti[prima:]:
            x["Mancano nella categoria"] = quanti
    with open(FILE_MANCANTI, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["Torneo", "Categoria", "Mancano nella categoria", "Turno",
                                           "Vincitore", "Sconfitto"],
                           delimiter=";")
        w.writeheader()
        w.writerows(mancanti)
    return mancanti


def controlli_globali(incontri):
    """Controlli che guardano più righe insieme. Restituisce un elenco di righe di testo."""
    out = []
    # 1) ID univoci ripetuti (stesso incontro scritto due volte)
    ripetuti = [k for k, c in Counter(i["ID univoco"] for i in incontri).items() if c > 1]
    out.append(f"ID univoci ripetuti: {len(ripetuti)}")
    out += [f"   - {k}" for k in ripetuti[:20]]

    # 2) Tabellone completo? In un'eliminazione diretta con N pugili gli incontri sono N-1
    #    (nel pugilato non c'è la finale per il bronzo). Se sono meno, mancano incontri
    #    (vittorie a tavolino non scritte nel CSV, oppure righe perse) [DA VERIFICARE].
    gruppi = defaultdict(list)
    for i in incontri:
        gruppi[(i["Torneo"], i["Categoria"])].append(i)
    incompleti, mancano_tot = [], 0
    for (torneo, cat), lista in sorted(gruppi.items()):
        pugili = {i["Player 1"] for i in lista} | {i["Player 2"] for i in lista}
        mancano = (len(pugili) - 1) - len(lista)
        finali = sum(1 for i in lista if i["Turno"] == "Finale")
        if mancano:
            incompleti.append(f"   - {torneo} · {cat}: {len(lista)} incontri, "
                              f"{len(pugili)} pugili -> ne mancano {mancano}")
            mancano_tot += mancano
        if lista[0]["Turno"] or finali:          # solo se il torneo ha i turni
            if finali != 1 and any(x["Turno"] for x in lista):
                incompleti.append(f"   - {torneo} · {cat}: finali trovate {finali} (attesa 1)")
    out.append(f"Categorie con incontri mancanti (N pugili -> N-1 incontri): "
               f"{sum(1 for x in incompleti if 'mancano' in x)}, incontri mancanti in tutto: {mancano_tot}")
    out += incompleti

    # 3) Stesso nome con NOC diversi (es. GBR/WAL ai Giochi del Commonwealth, EOR/BRT)
    noc_per_nome = defaultdict(set)
    for i in incontri:
        noc_per_nome[i["Player 1"]].add(i["NOC 1"])
        noc_per_nome[i["Player 2"]].add(i["NOC 2"])
    doppi = {n: s for n, s in noc_per_nome.items() if len(s) > 1}
    out.append(f"Pugili con più NOC: {len(doppi)}")
    out += [f"   - {n}: {', '.join(sorted(s))}" for n, s in sorted(doppi.items())]

    # 4) Come sono scritti i nomi (servirà per riconoscere gli atleti nell'ELO)
    def stile(nome):
        parole = [p for p in nome.split() if any(ch.isalpha() for ch in p)]
        if all(p.isupper() for p in parole):
            return "TUTTO MAIUSCOLO"
        if parole[0].isupper() and len(parole[0]) > 1:
            return "COGNOME Nome"
        if parole[-1].isupper() and len(parole[-1]) > 1:
            return "Nome COGNOME"
        return "Nome Cognome (senza maiuscolo)"
    stili = Counter(stile(n) for n in noc_per_nome)
    out.append(f"Pugili diversi: {len(noc_per_nome)} · come sono scritti i nomi: "
               + " · ".join(f"{k} {v}" for k, v in stili.most_common()))
    return out


def scrivi_rapporto(righe, incontri, anomalie, errori, globali):
    def conta(campo, lista=incontri):
        return " · ".join(f"{k or '(vuoto)'} {v}" for k, v in Counter(i[campo] for i in lista).most_common())
    testo = [
        f"AGENTE BOXING {VERSIONE} - rapporto della prova ({date.today().isoformat()})",
        f"File letto: {FILE_CSV} · righe: {len(righe)} · incontri validi: {len(incontri)} · "
        f"righe scartate: {len(errori)} · avvisi: {len(anomalie)}",
        "",
        "TORNEI (incontri, prima e ultima data, turni vuoti)",
    ]
    per_torneo = defaultdict(list)
    for i in incontri:
        per_torneo[i["Torneo"]].append(i)
    for t, lista in sorted(per_torneo.items(), key=lambda x: min(i["Data"] for i in x[1])):
        vuoti = sum(1 for i in lista if not i["Turno"])
        testo.append(f"   {t} [{lista[0]['Livello']}]: {len(lista)} · "
                     f"{min(i['Data'] for i in lista)} -> {max(i['Data'] for i in lista)} · "
                     f"turno vuoto {vuoti}")
    testo += ["",
              "Livello:   " + conta("Livello"),
              "Gender:    " + conta("Gender"),
              "Categoria: " + conta("Categoria"),
              "Turno:     " + conta("Turno"),
              "Decisione: " + conta("Decisione"),
              "Vincitore nell'angolo: " + conta("Angolo vincitore"),
              f"Righe con ID federale (id_rosso/id_blu): "
              f"{sum(1 for i in incontri if i['ID 1'] or i['ID 2'])}",
              "", "CONTROLLI SU PIÙ RIGHE"] + globali
    testo += ["", f"RIGHE SCARTATE ({len(errori)})"] + [f"   {e}" for e in errori]
    testo += ["", f"AVVISI ({len(anomalie)})"] + [f"   {a}" for a in anomalie]
    with open(FILE_RAPPORTO, "w", encoding="utf-8") as f:
        f.write("\n".join(testo) + "\n")
    return testo


def scrivi_prova(incontri):
    if not incontri:
        return
    # "utf-8-sig" fa aprire correttamente gli accenti a Excel
    with open(FILE_PROVA, "w", encoding="utf-8-sig", newline="") as f:
        campi = [k for k in incontri[0] if not k.startswith("_")]     # niente campi interni
        w = csv.DictWriter(f, fieldnames=campi, delimiter=";", extrasaction="ignore")
        w.writeheader()
        w.writerows(incontri)


# ======================================================================= NOTION (NOVITÀ 0.3)
# Il token e l'ID del database arrivano dai Secrets del repository (mai scritti nel codice).
NOTION_TOKEN = os.getenv("NOTION_TOKEN", "").strip()
_grezzo = os.getenv("NOTION_DATABASE_ID", "").strip().replace("-", "")
_trovato = re.search(r"[0-9a-fA-F]{32}", _grezzo)
DATABASE_ID = _trovato.group(0) if _trovato else _grezzo     # accetta anche il link intero
# DRY_RUN=true (predefinito) = solo prova; false = scrive su Notion
DRY_RUN = os.getenv("DRY_RUN", "true").strip().lower() != "false"
PAUSA_SCRITTURA = 0.35          # secondi tra una scrittura e l'altra (limite di Notion: 3 al secondo)
LIMITE_MINUTI = 100             # oltre, lo script si ferma; il lancio dopo riprende da dove era

# Colonne del database «🥊 Agente Boxing» (nomi ESATTI, scheda 65 §6) e tipo atteso.
# La chiave a sinistra è il nome usato dentro lo script per ogni incontro.
COLONNE_NOTION = {
    "Incontro": "title",
    "Player 1": "rich_text", "NOC 1": "rich_text",
    "Player 2": "rich_text", "NOC 2": "rich_text",
    "Angolo vincitore": "select", "Gender": "select", "Categoria": "select",
    "Score": "rich_text", "Decisione": "select", "Round": "rich_text",
    "Turno": "select", "Torneo": "select", "Livello": "select",
    "Data": "date", "Fonte": "rich_text", "ID univoco": "rich_text",
}
INTESTAZIONI_NOTION = {
    "Notion-Version": "2022-06-28",
    "Content-Type": "application/json",
}


def notion(metodo, percorso, corpo=None):
    """Una chiamata all'API di Notion, con nuovi tentativi se Notion è occupato (429/5xx)."""
    import json
    import time
    import urllib.error
    import urllib.request
    dati = json.dumps(corpo).encode("utf-8") if corpo is not None else None
    for tentativo in range(5):
        richiesta = urllib.request.Request(
            "https://api.notion.com/v1" + percorso, data=dati, method=metodo,
            headers={**INTESTAZIONI_NOTION, "Authorization": f"Bearer {NOTION_TOKEN}"})
        try:
            with urllib.request.urlopen(richiesta, timeout=60) as risposta:
                return json.loads(risposta.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            testo = e.read().decode("utf-8", "replace")[:400]
            if e.code == 429 or e.code >= 500:
                attesa = float(e.headers.get("Retry-After") or 2) + tentativo * 2
                time.sleep(attesa)
                continue
            raise RuntimeError(f"Notion ha risposto {e.code}: {testo}")
        except urllib.error.URLError:
            time.sleep(3 + tentativo * 3)
    raise RuntimeError(f"Notion non risponde dopo 5 tentativi ({percorso})")


def controlla_schema():
    """Verifica che il database abbia tutte le colonne con il tipo giusto."""
    proprieta = notion("GET", f"/databases/{DATABASE_ID}")["properties"]
    problemi = []
    for nome, tipo in COLONNE_NOTION.items():
        if nome not in proprieta:
            problemi.append(f"manca la colonna «{nome}»")
        elif proprieta[nome]["type"] != tipo:
            problemi.append(f"la colonna «{nome}» è {proprieta[nome]['type']}, attesa {tipo}")
    if problemi:
        sys.exit("ERRORE nel database Notion: " + "; ".join(problemi)
                 + ". Colonne presenti: " + ", ".join(proprieta))
    # opzioni di Categoria già presenti in Notion (servono a id_gia_presenti, versione 0.4.1)
    return {o["name"] for o in proprieta["Categoria"].get("select", {}).get("options", [])}


def id_gia_presenti(categorie, opzioni):
    """Legge tutti gli «ID univoco» già in Notion.

    Per il limite delle 10.000 righe di una ricerca (regola 11 del README) si legge
    una Categoria alla volta (circa 150-300 righe l'una) più le righe senza Categoria.
    Si cercano solo le categorie che esistono già come opzione in Notion: filtrare su
    un'opzione che non c'è dà l'errore 400 «select option ... not found» (02/12/2026),
    e se l'opzione non c'è non ci sono nemmeno righe con quella categoria.
    """
    ids = set()
    filtri = [{"property": "Categoria", "select": {"equals": c}}
              for c in sorted(categorie) if c in opzioni]
    filtri.append({"property": "Categoria", "select": {"is_empty": True}})
    for filtro in filtri:
        cursore, lette = None, 0
        while True:
            corpo = {"page_size": 100, "filter": filtro}
            if cursore:
                corpo["start_cursor"] = cursore
            dati = notion("POST", f"/databases/{DATABASE_ID}/query", corpo)
            for pagina in dati["results"]:
                parti = pagina["properties"]["ID univoco"]["rich_text"]
                testo = "".join(p.get("plain_text", "") for p in parti)
                if testo:
                    ids.add(testo)
                lette += 1
            if not dati.get("has_more"):
                break
            if lette >= 9900:
                sys.exit("ERRORE: una ricerca è arrivata al limite di 10.000 righe di Notion: "
                         "serve dividere la lettura in blocchi più piccoli (scheda 65).")
            cursore = dati["next_cursor"]
    return ids


def quasi_uguali(nuovi, presenti):
    """Decisione D3: un incontro nuovo che ha lo stesso torneo, categoria e giorno di un
    incontro già in Notion e un pugile in comune è probabilmente lo STESSO incontro
    con un nome corretto nel CSV (un pugile combatte al massimo una volta al giorno).
    Questi incontri NON si scrivono: si elencano nel rapporto per un controllo a mano.

    L'ID univoco è torneo|categoria|data|rosso|blu: i nomi si ricavano dall'ID stesso.
    """
    gia = defaultdict(list)                  # (torneo, categoria, data) -> [(rosso, blu)]
    for i in presenti:
        parti = i.split("|")
        if len(parti) == 5:
            gia[tuple(parti[:3])].append((parti[3], parti[4]))
    sospetti = []
    for m in nuovi:
        t, c, d, rosso, blu = m["ID univoco"].split("|")
        for vecchio in gia.get((t, c, d), []):
            if {rosso, blu} & set(vecchio):
                sospetti.append((m, vecchio))
                break
    return sospetti


def valore_notion(tipo, valore):
    """Trasforma un valore di testo nel formato che vuole l'API di Notion."""
    valore = "" if valore is None else str(valore)
    if tipo == "title":
        return {"title": [{"text": {"content": valore[:2000]}}]}
    if tipo == "rich_text":
        return {"rich_text": [{"text": {"content": valore[:2000]}}] if valore else []}
    if tipo == "select":
        return {"select": {"name": valore.replace(",", " ")[:100]} if valore else None}
    if tipo == "date":
        return {"date": {"start": valore} if valore else None}
    raise RuntimeError(f"tipo di colonna non previsto: {tipo}")


def scrivi_riga(m):
    proprieta = {nome: valore_notion(tipo, m.get(nome, "")) for nome, tipo in COLONNE_NOTION.items()}
    notion("POST", "/pages", {"parent": {"database_id": DATABASE_ID}, "properties": proprieta})


def scrivi_su_notion(incontri):
    """Scrive in Notion solo gli incontri NUOVI. Nessuna modifica, nessuna cancellazione
    (regola 10 del README). Restituisce le righe di testo per il rapporto."""
    import time
    if not NOTION_TOKEN or not DATABASE_ID:
        sys.exit("ERRORE: mancano NOTION_TOKEN o NOTION_DATABASE_ID (Secrets del repository).")
    opzioni = controlla_schema()
    presenti = id_gia_presenti({i["Categoria"] for i in incontri}, opzioni)
    print(f"Righe già presenti in Notion: {len(presenti)}")
    nuovi = [i for i in incontri if i["ID univoco"] not in presenti]
    sospetti = quasi_uguali(nuovi, presenti)
    da_saltare = {id(m) for m, _ in sospetti}
    da_scrivere = [m for m in nuovi if id(m) not in da_saltare]
    print(f"Incontri nuovi: {len(nuovi)} · quasi uguali (non scritti): {len(sospetti)} · "
          f"da scrivere: {len(da_scrivere)}")

    inizio, scritte, errori = time.time(), 0, []
    for m in da_scrivere:
        if time.time() - inizio > LIMITE_MINUTI * 60:
            print(f"Limite di {LIMITE_MINUTI} minuti raggiunto: il prossimo lancio riprende da qui.")
            break
        try:
            scrivi_riga(m)
            scritte += 1
            if scritte % 200 == 0:
                print(f"   ... scritte {scritte} righe")
            time.sleep(PAUSA_SCRITTURA)
        except RuntimeError as e:
            errori.append(f"   - {m['Incontro']} ({m['Torneo']}, {m['Data']}): {e}")
    out = ["", "SCRITTURA SU NOTION",
           f"Righe già presenti: {len(presenti)} · incontri nuovi: {len(nuovi)} · "
           f"scritte: {scritte} · errori: {len(errori)} · da scrivere ancora: "
           f"{len(da_scrivere) - scritte - len(errori)}",
           f"Incontri «quasi uguali» a righe già in Notion, NON scritti (D3): {len(sospetti)}"]
    out += [f"   - {m['ID univoco']}  <->  già in Notion: {v[0]} vs {v[1]}" for m, v in sospetti]
    out += errori
    return out, bool(errori)


def main():
    modo = "MODALITÀ PROVA: non scrivo nulla su Notion" if DRY_RUN else "LANCIO VERO: scrivo su Notion"
    print(f"Agente Boxing {VERSIONE} - {modo}.")
    righe = leggi_csv(FILE_CSV)
    incontri, anomalie, errori = trasforma(righe)
    turni = ricostruisci_turni(incontri)          # 0.2: turni vuoti ricostruiti
    mancanti = incontri_mancanti(incontri)        # 0.3: elenco degli incontri assenti dal CSV
    globali = turni + controlli_globali(incontri)
    globali.append(f"Elenco degli incontri mancanti (indizi per i tabelloni): {len(mancanti)} righe "
                   f"in {len({(m['Torneo'], m['Categoria']) for m in mancanti})} categorie, "
                   f"file {FILE_MANCANTI}")
    for m in mancanti:
        if m["Vincitore"] == "?" and " vs " in m["Sconfitto"]:      # finale assente
            cosa = f"finale tra {m['Sconfitto'].replace(' vs ', ' e ')}"
        else:
            cosa = f"{m['Vincitore']} batte {m['Sconfitto']}"
        globali.append(f"   - {m['Torneo']} · {m['Categoria']} · {m['Turno']}: {cosa}")

    errori_notion = False
    if errori:
        # con righe da correggere nel CSV non si scrive nulla: prima si sistema il file
        globali += ["", "SCRITTURA SU NOTION: saltata, ci sono righe scartate da correggere nel CSV."]
    elif not DRY_RUN:
        testo_notion, errori_notion = scrivi_su_notion(incontri)
        globali += testo_notion

    testo = scrivi_rapporto(righe, incontri, anomalie, errori, globali)
    scrivi_prova(incontri)
    # nel log di GitHub si stampa la prima parte del rapporto (tutto il resto è negli Artifacts)
    print("\n".join(testo[:40]))
    if not DRY_RUN:
        print("\n".join(t for t in testo if t.startswith(("SCRITTURA", "Righe già", "Incontri «"))))
    print(f"\nRapporto completo in {FILE_RAPPORTO}, righe trasformate in {FILE_PROVA}, "
          f"incontri mancanti in {FILE_MANCANTI}.")
    for i in incontri[:10]:
        print(f"   [{i['Turno'] or '-'}] {i['Incontro']} ({i['NOC 1']}-{i['NOC 2']}) "
              f"{i['Decisione']} {i['Score']} {i['Round']} | {i['Categoria']} | {i['Data']}")
    if errori or errori_notion:
        sys.exit(1)      # il workflow diventa rosso: guarda il rapporto


if __name__ == "__main__":
    main()
