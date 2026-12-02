"""Agente Boxing risultati - versione 0.2 (02/12/2026) - SOLO PROVA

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
  4. scrive due file da scaricare dagli "Artifacts" di GitHub:
       - rapporto_boxing.txt : conteggi e anomalie trovate;
       - prova_boxing.csv    : le righe come andrebbero in Notion (punto e virgola, per Excel).

In questa versione NON scrive nulla su Notion: la scrittura arriva nella
versione 0.3, quando creeremo il database (scheda 65, §6-§7).

Storia: 0.1 (02/12) controllo del CSV · 0.2 (02/12) turni ricostruiti dalle date.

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

VERSIONE = "0.2"

# Nome del file da leggere (si può cambiare con la variabile FILE_CSV del workflow)
FILE_CSV = os.getenv("FILE_CSV", "").strip() or "boxing_incontri.csv"
FILE_RAPPORTO = "rapporto_boxing.txt"
FILE_PROVA = "prova_boxing.csv"

# Colonne che il CSV DEVE avere (nomi esatti, in minuscolo)
COLONNE = ["data", "torneo", "livello", "gender", "categoria", "turno", "vincitore",
           "angolo_rosso", "noc_rosso", "id_rosso", "angolo_blu", "noc_blu", "id_blu",
           "risultato"]

# Valori ammessi (quelli trovati nel file del 02/12/2026). Un valore nuovo non blocca
# l'agente: viene solo segnalato nel rapporto, così ci accorgiamo delle novità.
LIVELLI_NOTI = {"Olimpiadi", "Mondiali", "Coppa del Mondo",
                "Campionati continentali", "Giochi continentali"}
GENDER_NOTI = {"Men", "Women"}

# Turni: dal nome inglese del CSV al nome italiano usato negli altri database
# (stessa convenzione di scherma e taekwondo). La chiave è in minuscolo.
TURNI = {
    "preliminaries": "Preliminari",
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
#   DSQ   = squalifica
DECISIONI = {"WP", "RSC", "RSC-I", "KO", "ABD", "DSQ"}

# Espressione regolare che "smonta" la colonna risultato.
# Esempi gestiti: "WP 5:0", "WP", "WP R3", "RSC", "RSC (R2 02:56)", "RSC R3 2.55",
#                 "RSC-I R1 1:37", "KO (R1 01:47)", "ABD (R3 00:00)", "DSQ", "0:0", ""
RE_RISULTATO = re.compile(
    r"^(?P<dec>WP|RSC-I|RSC|KO|ABD|DSQ)?\s*"      # sigla (può mancare)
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
            if not re.match(r"^[A-Z]{3}$", r[f"noc_{lato}"]):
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
            # chiave anti-doppioni: torneo, categoria, giorno e i due angoli
            "ID univoco": "|".join([r["torneo"], r["categoria"], r["data"],
                                    r["angolo_rosso"], r["angolo_blu"]]),
        })
    return incontri, anomalie, errori


# Profondità dal fondo del tabellone -> nome del turno (1 = finale, 2 = semifinale, ...)
NOME_PROFONDITA = {1: "Finale", 2: "Semifinale", 3: "Quarti di finale"}
# Come il CSV chiama i turni -> profondità ammesse (serve per il collaudo del metodo)
PROFONDITA_CSV = {"Finale": {1}, "Semifinale": {2}, "Quarti di finale": {3},
                  "Tabellone da 16": {4}, "Tabellone da 32": {5}, "Preliminari": {4, 5, 6, 7, 8}}


def nome_turno(profondita):
    """1 -> Finale, 2 -> Semifinale, 3 -> Quarti, 4 -> Tabellone da 16, 5 -> da 32, ..."""
    return NOME_PROFONDITA.get(profondita, f"Tabellone da {2 ** profondita}")


def ricostruisci_turni(incontri):
    """Ricostruisce il turno dove nel CSV è vuoto (decisione di Gualtiero del 02/12/2026).

    Si lavora una categoria di un torneo alla volta, con gli incontri in ordine di data
    (a parità di data, nell'ordine del file). Quattro passaggi:

    1. CATENA DEL VINCITORE: chi vince un incontro combatte di nuovo al turno dopo.
       Quindi: turno di un incontro = turno del prossimo incontro del vincitore + 1.
       L'ultimo incontro della categoria è la finale (profondità 1); chi vince la finale
       non combatte più. Esempio: vinco il 20/10 e ricombatto in finale il 24/10 ->
       l'incontro del 20/10 è una semifinale (profondità 2).
    2. UN TURNO PER GIORNO: in una categoria si combatte di solito un turno al giorno.
       Per ogni data si prende il valore più frequente: così si corregge chi ha saltato
       un turno perché l'avversario non si è presentato (incontro assente dal CSV).
    3. GIORNI SENZA VALORE (catena interrotta): turno del giorno dopo + 1,
       senza superare quello del giorno prima.
    4. CONTROLLO DEI POSTI: in finale c'è 1 incontro, in semifinale al massimo 2, nei quarti 4...
       Se un turno ha troppi incontri (succede se manca proprio la finale nel CSV),
       tutta la categoria si sposta indietro di un turno.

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

        # --- passaggio 1: catena del vincitore (dal fondo verso l'inizio)
        catena = [None] * n
        for k in range(n - 1, -1, -1):
            vincitore = lista[k]["Player 1"]
            dopo = next((m for m in range(k + 1, n)
                         if vincitore in (lista[m]["Player 1"], lista[m]["Player 2"])), None)
            if dopo is None:
                catena[k] = 1 if k == n - 1 else None   # None = non so (catena interrotta)
            elif catena[dopo]:
                catena[k] = catena[dopo] + 1

        # --- passaggio 2: valore più frequente per ogni data
        date = sorted({i["Data"] for i in lista})
        conta = defaultdict(Counter)
        for k, i in enumerate(lista):
            if catena[k]:
                conta[i["Data"]][catena[k]] += 1
        per_data = {d: (conta[d].most_common(1)[0][0] if conta[d] else None) for d in date}

        # --- passaggio 3: date senza valore
        for j in range(len(date) - 1, -1, -1):
            if per_data[date[j]] is None:
                dopo = next((per_data[d] for d in date[j + 1:] if per_data[d]), 0)
                prima = next((per_data[d] for d in reversed(date[:j]) if per_data[d]), None)
                per_data[date[j]] = min(dopo + 1, prima) if prima else dopo + 1

        # --- passaggio 4: non più di 2^(profondità-1) incontri per turno
        quanti = Counter(per_data[i["Data"]] for i in lista)
        spost = 0
        while any(c > 2 ** (p + spost - 1) for p, c in quanti.items()):
            spost += 1

        # profondità massima possibile con questi pugili (es. 40 pugili -> tabellone da 64 -> 6)
        pugili = {i["Player 1"] for i in lista} | {i["Player 2"] for i in lista}
        massimo = max(1, (len(pugili) - 1).bit_length())

        # la finale (e forse altro) manca nel CSV; se il CSV ha già i turni vale il CSV
        # (le finali mancanti di quei tornei le segnala controlli_globali)
        if spost and not any(i["Turno"] for i in lista):
            senza_finale.append(f"   - {torneo} · {cat}: ultimo turno nel CSV = {nome_turno(1 + spost)}")

        for i in lista:
            p = per_data[i["Data"]] + spost
            if p > massimo:          # più turni di quanti ne permette il numero di pugili:
                oltre[(torneo, cat, 2 ** massimo)] += 1     # lo metto al primo turno e lo conto
                p = massimo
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
        w = csv.DictWriter(f, fieldnames=list(incontri[0].keys()), delimiter=";")
        w.writeheader()
        w.writerows(incontri)


def main():
    print(f"Agente Boxing {VERSIONE} - MODALITÀ PROVA: non scrivo nulla su Notion.")
    righe = leggi_csv(FILE_CSV)
    incontri, anomalie, errori = trasforma(righe)
    turni = ricostruisci_turni(incontri)          # NOVITÀ 0.2
    globali = turni + controlli_globali(incontri)
    testo = scrivi_rapporto(righe, incontri, anomalie, errori, globali)
    scrivi_prova(incontri)
    # nel log di GitHub si stampa solo la prima parte del rapporto (il resto è negli Artifacts)
    print("\n".join(testo[:40]))
    print(f"\nRapporto completo in {FILE_RAPPORTO}, righe trasformate in {FILE_PROVA}.")
    for i in incontri[:10]:
        print(f"   [{i['Turno'] or '-'}] {i['Incontro']} ({i['NOC 1']}-{i['NOC 2']}) "
              f"{i['Decisione']} {i['Score']} {i['Round']} | {i['Categoria']} | {i['Data']}")
    if errori:
        sys.exit(1)      # il workflow diventa rosso: c'è almeno una riga da correggere nel CSV


if __name__ == "__main__":
    main()
