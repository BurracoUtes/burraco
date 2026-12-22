# -*- coding: utf-8 -*-
"""
classifica_burraco.py - Classifica del burraco "Mitchell" (UTES)

Legge dal foglio "partite effettuate" i punteggi di ogni tavolo (coppia fissa
contro coppia mobile), trasforma la differenza punti in Victory Points (VP)
con la tabella a 3 o 4 smazzate e riempie il foglio "classifica": una riga per
giocatore, una colonna per data, poi Totale VP, Diff. punti e Posizione.

REGOLE APPLICATE
  * Il punteggio di partenza del foglio "score iniziale" (colonna A nome,
    colonna B punti) si somma al Totale VP e vale quindi per la Posizione.
    Non modifica la differenza punti. Se un nome e' scritto in modo leggermente
    diverso viene abbinato lo stesso, con un avviso.
  * La differenza e' punteggio coppia fissa - punteggio coppia mobile.
    Si usa il valore assoluto per cercare la fascia, e i VP piu' alti vanno
    alla coppia che ha fatto piu' punti (a differenza 0: 10-10).
  * Entrambi i giocatori di una coppia ricevono gli stessi VP.
  * Le differenze si arrotondano al multiple di 5 piu' vicino prima di cercare
    la fascia (i punteggi del burraco sono multipli di 5, e cosi' non restano
    "buchi" tra 100 e 105, 300 e 305, ...).
  * I nomi vengono confrontati senza maiuscole/minuscole e senza spazi
    doppi o finali ("Mora Erminia " = "Mora Erminia").
  * In una stessa data si possono giocare piu' partite (es. due): i VP delle
    partite della data si sommano nella colonna della data.
  * Per ogni partita della data che un giocatore non gioca riceve comunque
    8 VP (VP_ASSENTE). Il numero di partite di una data e' il massimo di volte
    in cui compare un giocatore quel giorno. Quelle celle sono in grigio
    corsivo e le partite non giocate non contano nella differenza punti.

USO DA RIGA DI COMANDO
    python classifica_burraco.py Burraco_Italiano_Utes.xlsx
    python classifica_burraco.py file.xlsx -o risultato.xlsx --smazzate 4

USO DALLA WEB APP (la logica non dipende da Excel)
    from classifica_burraco import Partita, calcola_classifica, elabora_bytes
    cl = calcola_classifica(lista_di_Partita, elenco_nomi=[...])
    intestazione, righe = cl.tabella()          # per mostrarla in HTML/JSON
    xlsx_bytes, cl = elabora_bytes(file_caricato.read())   # file in -> file out

Dipendenza: openpyxl
"""
from __future__ import annotations

import argparse
import datetime as dt
import difflib
import io
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# ════════════════════════════════════════════════════════════════════════════
#  TABELLE VICTORY POINTS
#  (limite superiore INCLUSO della differenza, (VP a chi ha piu' punti, VP all'altra coppia))
# ════════════════════════════════════════════════════════════════════════════
TABELLE_VP = {
    4: [(100, (10, 10)), (300, (11, 9)), (500, (12, 8)), (700, (13, 7)), (900, (14, 6)),
        (1100, (15, 5)), (1300, (16, 4)), (1500, (17, 3)), (1700, (18, 2)), (2000, (19, 1))],
    3: [(50, (10, 10)), (150, (11, 9)), (250, (12, 8)), (350, (13, 7)), (500, (14, 6)),
        (650, (15, 5)), (800, (16, 4)), (1000, (17, 3)), (1250, (18, 2)), (1500, (19, 1))],
}
OLTRE_L_ULTIMA_FASCIA = (20, 0)

VP_ASSENTE = 8                      # VP assegnati a chi non gioca in una data

FOGLIO_PARTITE = "partite effettuate"
FOGLIO_CLASSIFICA = "classifica"
FOGLIO_SCORE = "score iniziale"


def vp_da_differenza(differenza: float, smazzate: int = 4) -> tuple[int, int]:
    """(VP di chi ha fatto piu' punti, VP dell'altra coppia) per una data differenza."""
    if smazzate not in TABELLE_VP:
        raise ValueError("smazzate deve essere 3 oppure 4")
    d = 5 * round(abs(differenza) / 5)          # multiplo di 5 piu' vicino
    for limite, vp in TABELLE_VP[smazzate]:
        if d <= limite:
            return vp
    return OLTRE_L_ULTIMA_FASCIA


# ════════════════════════════════════════════════════════════════════════════
#  MODELLO DATI E CALCOLO (indipendenti da Excel)
# ════════════════════════════════════════════════════════════════════════════
@dataclass
class Partita:
    data: dt.date
    fissa: tuple[str, str]          # i due giocatori della coppia fissa
    mobile: tuple[str, str]         # i due giocatori della coppia mobile
    punti_fissa: float
    punti_mobile: float
    riga: int | None = None         # riga nel foglio (solo per i messaggi)


@dataclass
class RigaClassifica:
    nome: str
    vp: dict = field(default_factory=dict)      # data -> VP
    diff: dict = field(default_factory=dict)    # data -> differenza punti (con segno)
    totale_vp: int = 0
    totale_diff: float = 0
    posizione: int | None = None                # None = non ha mai giocato
    assenze: dict = field(default_factory=dict)  # data -> partite non giocate (VP assegnati)
    giocate: dict = field(default_factory=dict)  # data -> partite giocate
    iniziale: float | None = None               # punteggio di partenza


@dataclass
class Classifica:
    date: list
    righe: list
    avvisi: list
    smazzate: int = 4
    spareggio: str = "nessuno"
    vp_assenti: int | None = None
    assenza_per_partita: bool = True
    con_score: bool = False                     # c'e' la colonna "Score iniziale"

    def tabella(self):
        """(intestazione, righe) pronte da mostrare o scrivere; None = cella vuota."""
        score = ["Score iniziale"] if self.con_score else []
        intestazione = ["Nomi", *score, *self.date, "Totale VP", "Diff. punti", "Posizione"]
        righe = []
        for r in self.righe:
            giocato = bool(r.vp) or r.iniziale is not None
            righe.append([
                r.nome,
                *([r.iniziale] if self.con_score else []),
                *[r.vp.get(d) for d in self.date],
                r.totale_vp if giocato else None,
                r.totale_diff if giocato else None,
                r.posizione,
            ])
        return intestazione, righe


def _pulisci(nome) -> str:
    return " ".join(str(nome).split())


def _chiave(nome) -> str:
    return _pulisci(nome).casefold()


def _abbina_score(score, nomi, avvisi) -> dict:
    """
    score : lista di (nome, punti) dal foglio "score iniziale"
    nomi  : dict chiave -> nome usato nelle partite / in classifica
    Restituisce chiave -> punti. Prima i nomi identici, poi quelli simili
    (nome mancante o un errore di battitura), solo se il candidato e' uno solo.
    """
    trovati, da_cercare = {}, []
    for nome, punti in score:
        k = _chiave(nome)
        if k in nomi:
            if k in trovati:
                avvisi.append(f"'{_pulisci(nome)}' compare due volte in '{FOGLIO_SCORE}': "
                              "uso il primo valore.")
            else:
                trovati[k] = punti
        else:
            da_cercare.append((k, nome, punti))

    def simile(a, b):
        pa, pb = set(a.split()), set(b.split())
        if min(len(pa), len(pb)) >= 2 and (pa <= pb or pb <= pa):
            return True                          # "giorgi anna" / "giorgi anna maria"
        return difflib.SequenceMatcher(None, a, b).ratio() >= 0.93      # "gabriela"

    liberi = [k for k in nomi if k not in trovati]
    for k, nome, punti in da_cercare:
        candidati = [c for c in liberi if simile(k, c)]
        if len(candidati) == 1:
            trovati[candidati[0]] = punti
            liberi.remove(candidati[0])
            avvisi.append(f"Score iniziale: '{_pulisci(nome)}' abbinato a '{nomi[candidati[0]]}'.")
        else:
            nomi[k] = _pulisci(nome)
            trovati[k] = punti
            avvisi.append(f"Score iniziale: '{_pulisci(nome)}' non corrisponde a nessun giocatore: "
                          "aggiunto in classifica.")
    return trovati


def calcola_classifica(partite, elenco_nomi=(), smazzate: int = 4,
                       spareggio: str = "nessuno", ordina: bool = True,
                       vp_assenti: int | None = VP_ASSENTE,
                       assenza_per_partita: bool = True,
                       score_iniziale=()) -> Classifica:
    """
    score_iniziale : lista di (nome, punti di partenza), sommati al totale VP
    partite      : lista di Partita
    elenco_nomi  : nomi gia' noti (colonna A del foglio classifica). Serve a
                   riconoscere il nome "ufficiale" e a segnalare errori di battitura.
    smazzate     : 3 o 4 (tabella VP da usare)
    spareggio    : "nessuno"    -> stessi VP = stessa posizione (pari merito)
                   "differenza" -> a parita' di VP decide la differenza punti totale
    ordina       : True = dal primo all'ultimo; False = ordine dell'elenco nomi
    vp_assenti   : VP per una partita non giocata (default 8); None = cella vuota
    assenza_per_partita : True  -> vp_assenti per ogni partita saltata della data
                          False -> vp_assenti una sola volta, solo se manca tutta la data
    """
    if spareggio not in ("nessuno", "differenza"):
        raise ValueError('spareggio deve essere "nessuno" oppure "differenza"')

    avvisi: list[str] = []
    canonico: dict[str, str] = {}               # chiave -> nome da mostrare
    ordine_arrivo: list[str] = []
    for n in elenco_nomi:
        if n and _chiave(n) and _chiave(n) not in canonico:
            canonico[_chiave(n)] = _pulisci(n)
            ordine_arrivo.append(_chiave(n))
    ha_elenco = bool(canonico)

    righe: dict[str, RigaClassifica] = {}

    def riga_di(chiave: str) -> RigaClassifica:
        if chiave not in righe:
            righe[chiave] = RigaClassifica(nome=canonico[chiave])
        return righe[chiave]

    for p in sorted(partite, key=lambda x: x.data):
        dove = f"riga {p.riga}" if p.riga else p.data.strftime("%d/%m/%Y")
        giocatori = [*p.fissa, *p.mobile]
        chiavi = [_chiave(g) for g in giocatori]
        if len(set(chiavi)) != 4:
            avvisi.append(f"Partita ({dove}): servono 4 giocatori diversi, partita ignorata.")
            continue

        diff = p.punti_fissa - p.punti_mobile
        alto, basso = vp_da_differenza(diff, smazzate)
        vp_fissa, vp_mobile = (alto, basso) if diff >= 0 else (basso, alto)

        for g, k in zip(giocatori, chiavi):
            if k not in canonico:
                canonico[k] = _pulisci(g)
                ordine_arrivo.append(k)
                if ha_elenco:
                    avvisi.append(f"'{_pulisci(g)}' ({dove}) non e' nell'elenco della classifica: "
                                  "aggiunto. Controlla che non sia un errore di battitura.")

        for k in chiavi[:2]:
            _assegna(riga_di(k), p.data, vp_fissa, diff)
        for k in chiavi[2:]:
            _assegna(riga_di(k), p.data, vp_mobile, -diff)

    for k in ordine_arrivo:                      # chi e' in elenco ma non ha giocato
        riga_di(k)

    if score_iniziale:
        nomi = {k: r.nome for k, r in righe.items()}
        punti = _abbina_score(score_iniziale, nomi, avvisi)
        for k, v in punti.items():
            if k not in righe:                   # ha uno score ma non e' altrove
                canonico[k] = nomi[k]
                ordine_arrivo.append(k)
            riga_di(k).iniziale = v
        for k, r in righe.items():
            if k not in punti:
                avvisi.append(f"{r.nome} non ha uno score iniziale: parte da 0.")
                r.iniziale = 0

    date = sorted({d for r in righe.values() for d in r.vp})
    # partite giocate in ciascuna data = massimo numero di volte in cui compare un giocatore
    n_partite = {d: max(r.giocate.get(d, 0) for r in righe.values()) for d in date}
    for r in righe.values():
        for d in date:
            giocate = r.giocate.get(d, 0)
            mancate = n_partite[d] - giocate
            if mancate <= 0:
                continue
            if giocate > 0:
                avvisi.append(f"{r.nome} ha giocato {giocate} partita su {n_partite[d]} il "
                              f"{d.strftime('%d/%m/%Y')}: controlla che il nome non sia sbagliato.")
            if vp_assenti is None:
                continue
            if assenza_per_partita:
                r.vp[d] = r.vp.get(d, 0) + vp_assenti * mancate
            elif giocate == 0:
                r.vp[d] = vp_assenti
            else:
                continue
            r.diff.setdefault(d, 0)              # assenza: nessuna differenza punti
            r.assenze[d] = mancate
        if date and not r.giocate:
            avvisi.append(f"{r.nome} non compare in nessuna partita"
                          + (f": riceve {vp_assenti} VP per ogni partita." if vp_assenti is not None else ".")
                          + " Se non e' un giocatore, toglilo dall'elenco o controlla il nome.")
    for r in righe.values():
        r.totale_vp = sum(r.vp.values()) + (r.iniziale or 0)
        r.totale_diff = sum(r.diff.values())

    hanno_giocato = [r for r in righe.values() if r.vp or r.iniziale is not None]
    non_giocato = [r for r in righe.values() if not r.vp and r.iniziale is None]
    hanno_giocato.sort(key=lambda r: (-r.totale_vp, -r.totale_diff, _chiave(r.nome)))

    def chiave_posizione(r):
        return (r.totale_vp, r.totale_diff) if spareggio == "differenza" else (r.totale_vp,)
    precedente, pos = None, 0
    for i, r in enumerate(hanno_giocato, start=1):
        if chiave_posizione(r) != precedente:
            pos, precedente = i, chiave_posizione(r)
        r.posizione = pos

    if ordina:
        elenco_finale = hanno_giocato + non_giocato
    else:
        ordine = {k: i for i, k in enumerate(ordine_arrivo)}
        elenco_finale = sorted(righe.values(), key=lambda r: ordine[_chiave(r.nome)])
    return Classifica(date=date, righe=elenco_finale, avvisi=avvisi,
                      smazzate=smazzate, spareggio=spareggio, vp_assenti=vp_assenti,
                      assenza_per_partita=assenza_per_partita,
                      con_score=bool(score_iniziale))


def _assegna(riga: RigaClassifica, data, vp, diff):
    """Somma una partita alla data (piu' partite nello stesso giorno si sommano)."""
    riga.vp[data] = riga.vp.get(data, 0) + vp
    riga.diff[data] = riga.diff.get(data, 0) + diff
    riga.giocate[data] = riga.giocate.get(data, 0) + 1


# ════════════════════════════════════════════════════════════════════════════
#  LETTURA / SCRITTURA EXCEL
# ════════════════════════════════════════════════════════════════════════════
def _trova_foglio(wb, nome, obbligatorio=True):
    for ws in wb.worksheets:
        if ws.title.strip().casefold() == nome.casefold():
            return ws
    if obbligatorio:
        raise KeyError(f"Nel file manca il foglio '{nome}' (fogli presenti: "
                       f"{', '.join(w.title for w in wb.worksheets)})")
    return None


def _come_data(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        for formato in ("%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%Y-%m-%d"):
            try:
                return dt.datetime.strptime(v.strip(), formato).date()
            except ValueError:
                pass
    return None


def _come_numero(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        try:
            return float(v.strip().replace(".", "").replace(",", "."))
        except ValueError:
            return None
    return None


def leggi_partite(wb):
    """Restituisce (partite, elenco_nomi, avvisi) dal workbook."""
    avvisi, partite = [], []
    ws = _trova_foglio(wb, FOGLIO_PARTITE)
    for n_riga, r in enumerate(ws.iter_rows(min_row=2, max_col=7, values_only=True), start=2):
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        data = _come_data(r[0])
        nomi = [c for c in r[1:5]]
        pf, pm = _come_numero(r[5]), _come_numero(r[6])
        if (data is None or any(n is None or not str(n).strip() for n in nomi)
                or pf is None or pm is None):
            avvisi.append(f"Riga {n_riga} del foglio '{ws.title}' incompleta o non valida: ignorata.")
            continue
        partite.append(Partita(data, (nomi[0], nomi[1]), (nomi[2], nomi[3]), pf, pm, n_riga))

    elenco = []
    wc = _trova_foglio(wb, FOGLIO_CLASSIFICA, obbligatorio=False)
    if wc is not None:
        for (v,) in wc.iter_rows(min_row=2, max_col=1, values_only=True):
            if v is None or not str(v).strip():
                break                            # sotto c'e' la legenda
            if isinstance(v, str):
                elenco.append(v)
    return partite, elenco, avvisi


def leggi_score_iniziale(wb):
    """Restituisce (lista di (nome, punti), avvisi). Lista vuota se il foglio non c'e'."""
    score, avvisi = [], []
    ws = _trova_foglio(wb, FOGLIO_SCORE, obbligatorio=False)
    if ws is None:
        return score, [f"Manca il foglio '{FOGLIO_SCORE}': classifica senza punteggio di partenza."]
    for n_riga, r in enumerate(ws.iter_rows(max_col=2, values_only=True), start=1):
        nome, punti = (*r, None, None)[:2]
        if nome is None or not str(nome).strip():
            continue
        valore = _come_numero(punti)
        if valore is None:
            if n_riga > 1:                       # la riga 1 puo' essere un'intestazione
                avvisi.append(f"Riga {n_riga} del foglio '{ws.title}' senza punteggio valido: ignorata.")
            continue
        score.append((str(nome), valore))
    return score, avvisi


def scrivi_classifica(wb, cl: Classifica):
    """Riscrive il foglio 'classifica' (lo crea se manca). Gli altri fogli non si toccano."""
    ws = _trova_foglio(wb, FOGLIO_CLASSIFICA, obbligatorio=False) or wb.create_sheet(FOGLIO_CLASSIFICA, 0)
    if ws.max_row:
        ws.delete_rows(1, ws.max_row + 1)

    intestazione, righe = cl.tabella()
    n_col = len(intestazione)
    sottile = Side(style="thin", color="A6A6A6")
    bordo = Border(left=sottile, right=sottile, top=sottile, bottom=sottile)
    f_base = Font(name="Calibri", size=11)
    f_bold = Font(name="Calibri", size=11, bold=True)
    riempi = PatternFill("solid", fgColor="E2EFDA")

    for c, v in enumerate(intestazione, start=1):
        cella = ws.cell(row=1, column=c, value=v)
        cella.font, cella.fill, cella.border = f_bold, riempi, bordo
        cella.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center")
        if isinstance(v, dt.date):
            cella.number_format = "dd/mm/yyyy"
    f_assente = Font(name="Calibri", size=11, italic=True, color="808080")
    prima_data = 3 if cl.con_score else 2       # colonna della prima data
    for i, riga in enumerate(righe, start=2):
        assenze = cl.righe[i - 2].assenze
        for c, v in enumerate(riga, start=1):
            cella = ws.cell(row=i, column=c, value=v)
            cella.font = f_bold if c in (1, n_col - 2, n_col) else f_base
            cella.border = bordo
            cella.alignment = Alignment(horizontal="left" if c == 1 else "center")
            if prima_data <= c <= n_col - 3 and cl.date[c - prima_data] in assenze:
                cella.font = f_assente
                cella.fill = PatternFill("solid", fgColor="F2F2F2")

    ultima = len(righe) + 1
    legenda = (f"Tabella VP a {cl.smazzate} smazzate. In grigio corsivo: comprende "
               + (f"{cl.vp_assenti} VP per ogni partita non giocata." if cl.assenza_per_partita
                  else f"{cl.vp_assenti} VP per la data in cui e' assente.")
               if cl.vp_assenti is not None
               else f"Tabella VP a {cl.smazzate} smazzate. Cella vuota = non ha giocato.")
    ws.cell(row=ultima + 2, column=1, value=legenda).font = Font(name="Calibri", size=9, italic=True)
    ws.cell(row=ultima + 3, column=1, value=(
        "Posizione: solo VP totali (pari merito se uguali)." if cl.spareggio == "nessuno"
        else "Posizione: VP totali, poi differenza punti.")).font = Font(name="Calibri", size=9, italic=True)

    ws.column_dimensions["A"].width = 26
    for c in range(2, n_col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    ws.freeze_panes = "B2"
    # stampa: orizzontale e tutte le colonne in una pagina
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def elabora_workbook(wb, smazzate=4, spareggio="nessuno", ordina=True,
                     vp_assenti=VP_ASSENTE, assenza_per_partita=True, progresso=None) -> Classifica:
    """progresso(fase, info) e' opzionale: fase = "lettura" (info = n. partite) oppure
    "calcolo" (info = Classifica). Serve alla finestra grafica per mostrare l'avanzamento."""
    partite, elenco, avvisi = leggi_partite(wb)
    if progresso:
        progresso("lettura", len(partite))
    score, avvisi_score = leggi_score_iniziale(wb)
    cl = calcola_classifica(partite, elenco, smazzate, spareggio, ordina, vp_assenti,
                            assenza_per_partita, score)
    cl.avvisi = avvisi + avvisi_score + cl.avvisi
    if progresso:
        progresso("calcolo", cl)
    scrivi_classifica(wb, cl)
    return cl


def elabora_file(origine, destinazione=None, smazzate=4, spareggio="nessuno", ordina=True,
                 vp_assenti=VP_ASSENTE, assenza_per_partita=True) -> Classifica:
    """
    origine / destinazione: percorso (str, Path) oppure file in memoria (BytesIO).
    Se destinazione manca e origine e' un percorso: <nome>_classifica.xlsx accanto all'originale.
    L'originale non viene mai modificato.
    """
    if destinazione is None:
        if not isinstance(origine, (str, Path)):
            raise ValueError("Indica la destinazione quando l'origine non e' un percorso")
        origine = Path(origine)
        destinazione = origine.with_name(origine.stem + "_classifica.xlsx")
    wb = openpyxl.load_workbook(origine)         # le formule dei fogli restano formule
    cl = elabora_workbook(wb, smazzate, spareggio, ordina, vp_assenti, assenza_per_partita)
    wb.save(destinazione)
    return cl


def elabora_bytes(contenuto: bytes, **opzioni):
    """Per la web app: bytes del file caricato -> (bytes del file con classifica, Classifica)."""
    uscita = io.BytesIO()
    cl = elabora_file(io.BytesIO(contenuto), uscita, **opzioni)
    return uscita.getvalue(), cl


# ════════════════════════════════════════════════════════════════════════════
#  RIGA DI COMANDO
# ════════════════════════════════════════════════════════════════════════════
def _stampa(cl: Classifica):
    intestazione, righe = cl.tabella()
    testa = ["Nomi"] + (["Iniz."] if cl.con_score else []) + [d.strftime("%d/%m") for d in cl.date] + ["Tot VP", "Diff", "Pos"]
    print("\n" + "".join(f"{t:<24}" if i == 0 else f"{t:>8}" for i, t in enumerate(testa)))
    for r in righe:
        celle = ["" if v is None else (f"{v:g}" if isinstance(v, float) else str(v)) for v in r]
        for j, d in enumerate(cl.date, start=2 if cl.con_score else 1):   # * = assente
            if d in cl.righe[righe.index(r)].assenze:
                celle[j] += "*"
        print("".join(f"{c:<24}" if i == 0 else f"{c:>8}" for i, c in enumerate(celle)))
    for a in cl.avvisi:
        print("ATTENZIONE:", a)


def _scegli_file() -> str:
    """Finestra di selezione file; se tkinter non c'e', chiede il percorso a terminale."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        radice = tk.Tk()
        radice.withdraw()
        radice.attributes("-topmost", True)
        percorso = filedialog.askopenfilename(
            title="Scegli il file Excel del burraco",
            filetypes=[("File Excel", "*.xlsx *.xlsm"), ("Tutti i file", "*.*")])
        radice.destroy()
        return percorso
    except Exception:
        return input("Trascina qui il file Excel (o scrivi il percorso) e premi INVIO: ").strip().strip('"')


def main(argv=None):
    ap = argparse.ArgumentParser(description="Classifica burraco Mitchell (UTES)")
    ap.add_argument("file", nargs="?",
                    help="file Excel con i fogli 'partite effettuate' e 'classifica' "
                         "(se omesso si apre la finestra di scelta del file)")
    ap.add_argument("-o", "--output", help="file di uscita (default: <nome>_classifica.xlsx)")
    ap.add_argument("--smazzate", type=int, choices=(3, 4), default=4, help="tabella VP (default 4)")
    ap.add_argument("--spareggio", choices=("nessuno", "differenza"), default="nessuno",
                    help="a pari VP: pari merito (default) oppure differenza punti")
    ap.add_argument("--vp-assenti", type=int, default=VP_ASSENTE,
                    help="VP per chi non gioca in una data (default %d)" % VP_ASSENTE)
    ap.add_argument("--assenza-per", choices=("partita", "data"), default="partita",
                    help="8 VP per ogni partita saltata (default) o una sola volta per data")
    ap.add_argument("--testo", action="store_true",
                    help="senza file indicato: usa il terminale invece della finestra grafica")
    ap.add_argument("--non-ordinare", action="store_true", help="mantieni l'ordine dell'elenco nomi")
    a = ap.parse_args(argv)
    if a.file is None and not a.testo:           # avviato senza argomenti: finestra grafica
        try:
            import classifica_burraco_gui
        except Exception:                        # tkinter non disponibile: si ripiega sul testo
            pass
        else:
            classifica_burraco_gui.main()
            return
    interattivo = a.file is None                 # avviato senza argomenti (es. doppio clic)
    if interattivo:
        a.file = _scegli_file()
        if not a.file:
            print("Nessun file scelto.")
            return
    destinazione = Path(a.output) if a.output else None
    try:
        cl = elabora_file(a.file, destinazione, a.smazzate, a.spareggio, not a.non_ordinare,
                         a.vp_assenti, a.assenza_per == "partita")
        _stampa(cl)
        print("\nFile scritto:", destinazione or Path(a.file).with_name(Path(a.file).stem + "_classifica.xlsx"))
    except Exception as e:
        if not interattivo:
            raise
        print("\nERRORE:", e)                    # in doppio clic la finestra si chiuderebbe subito
    if interattivo:
        input("\nPremi INVIO per chiudere...")


if __name__ == "__main__":
    sys.exit(main())
