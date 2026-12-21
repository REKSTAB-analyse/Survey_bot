import argparse
import csv
import datetime
import fnmatch
import io
import json
import math
import os
import re
import statistics
import textwrap
import urllib.request
from collections import Counter
import sys


import matplotlib.colors as mcolors
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, Patch
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.chart.data import BubbleChartData, CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION

# --- INDSTILLINGER ---

# Skabelonen hentes fra GitHub (REKSTAB-analyse/KU_skabeloner) første gang
# og gemmes ved siden af dette script. OPDATER = True henter den igen.
SCRIPT_MAPPE = os.path.dirname(os.path.abspath(__file__))
SKABELON = "ku_skabelon.pptx"
BRANCH = "main"   # skift til "dev", hvis I tester
OPDATER = "--opdater-skabelon" in sys.argv
TEMPLATE = os.path.join(SCRIPT_MAPPE, SKABELON)

if OPDATER or not os.path.exists(TEMPLATE):
    os.environ["QUARTO_DOCUMENT_PATH"] = SCRIPT_MAPPE
    base_url = (
        "https://raw.githubusercontent.com/REKSTAB-analyse/KU_skabeloner/"
        f"{BRANCH}"
    )
    try:
        exec(urllib.request.urlopen(f"{base_url}/hent_skabelon.py",
                                    timeout=15).read())
    except OSError as e:
        print(f"Kunne ikke hente fra GitHub ({e}).")

PPTX_LAYOUT_NAVN = "2_Title and Content"

FIL_DATA = "dataset.csv"
FIL_LABELS = "labels.csv"
FIL_STRUKTUR = "structure.csv"

def find_data_mappe():
    """Første mappe med dataset.csv: den aktuelle mappe, en undermappe 'csv'
    dér, eller en mappe 'csv' ved siden af scriptets mappe."""
    script = os.path.dirname(os.path.abspath(__file__))
    kandidater = [
        os.getcwd(),
        os.path.join(os.getcwd(), "csv"),
        os.path.join(script, "..", "csv"),
    ]
    for mappe in kandidater:
        if os.path.exists(os.path.join(mappe, FIL_DATA)):
            return os.path.abspath(mappe)
    return os.getcwd()

DATA_MAPPE = find_data_mappe()

STANDARD_CONFIG = {
    "titler": {},
    "label_rettelser": {},
    "ved_ikke_koder": [99],
    "ekskluder": [],
    "maks_citater": 3,
    "temakort": True
}

# SurveyXacts egne systemvariabler (findes i alle eksporter) og deres statusser
SYSTEM_VARIABEL = re.compile(r"^(statoverall(_\d+)?|e-?mail)$", re.I)
STATUS_VARIABEL = re.compile(r"^statoverall_\d+$", re.I)
STATUS_DA = {
    "New": "Ny, ikke udsendt",
    "Distributed": "Udsendt, ikke besvaret",
    "Partially Complete": "Delvist gennemført",
    "Complete": "Gennemført",
    "Rejected": "Afvist",
}

# Genkendelse af svarkategorier og skalaretning ud fra labeltekst
VED_IKKE_TEKST = re.compile(
    r"ved ikke|ikke relevant|ikke aktuel|\bn/?a\b|don'?t know|not applicable"
    r"|no opinion", re.I)
NEGATIV = re.compile(
    r"\b(uenig|utilfreds|dårlig|ringe|aldrig|negativ|slet ikke|disagree"
    r"|dissatisfied|poor|never|not at all)", re.I)
POSITIV = re.compile(
    r"\b(enig|tilfreds|god|positiv|altid|agree|satisfied|good|always)", re.I)
TAL_SUBTYPER = {"integer", "int", "float", "decimal", "double", "number",
                "numeric"}

MIN_STAMME = 20          # tegn i fælles indledning, før spørgsmål er en matrix
MAKS_UDSAGN = 10         # udsagn pr. matrix-slide
MAKS_SOEJLER = 12        # søjler pr. enkelt-diagram (resten samles i "Øvrige")

# Farver: KU-rød og KU-blå som yderpunkter, grå i midten (divergerende skala)
KU_ROED = "#901A1E"
KU_BLAA = "#3C5C8E"
FARVER_5 = ["#901A1E", "#D08A8C", "#D9D8D3", "#7F9CC4", "#3C5C8E"]
INK = "#0b0b0b"
MUTED = "#898781"

DPI = 300
EMBED_SVG = True         # læg figurerne ind som SVG (redigerbar i PowerPoint)
SEGMENT_GAP = 0.4        # luft mellem segmenter (procentpoint)
MIN_LABEL_PCT = 6        # mindste segment, der får procenttal indeni

MAANEDER = [
    "januar", "februar", "marts", "april", "maj", "juni", "juli", "august",
    "september", "oktober", "november", "december",
]

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Arial", "Liberation Sans", "DejaVu Sans"]
plt.rcParams["svg.fonttype"] = "none"   # tekst i SVG forbliver tekst

_ADVARSLER = set()
_DUBLETTER = {}

def advar(tekst):
    if tekst not in _ADVARSLER:
        _ADVARSLER.add(tekst)
        print(f"ADVARSEL {tekst}")

def laes_config(fil):
    cfg = json.loads(json.dumps(STANDARD_CONFIG))
    if fil:
        with open(fil, encoding="utf-8-sig") as f:
            cfg.update(json.load(f))
    return cfg


# --- INDLÆSNING ---

def laes_tekst(fil):
    """SurveyXact leverer typisk UTF-16 med BOM; falder tilbage til utf-8."""
    with open(fil, "rb") as f:
        raa = f.read()
    if raa[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raa.decode("utf-16")
    if raa[:3] == b"\xef\xbb\xbf":
        return raa.decode("utf-8-sig")
    try:
        return raa.decode("utf-8")
    except UnicodeDecodeError:
        return raa.decode("cp1252")

def laes_raekker(fil):
    """Tab-separeret fil -> liste af lister (tomme linjer springes over)."""
    laeser = csv.reader(io.StringIO(laes_tekst(fil), newline=""), delimiter="\t")
    return [r for r in laeser if r]

def laes_tabel(fil):
    """Tab-separeret fil med overskrifter -> liste af dicts."""
    raekker = laes_raekker(fil)
    navne = [c.strip() for c in raekker[0]]
    return [dict(zip(navne, r + [""] * (len(navne) - len(r))))
            for r in raekker[1:]]

def laes_labels(fil):
    """labels.csv (uden overskrifter) -> {variabel: {kode: tekst}}."""
    if not os.path.exists(fil):
        advar(f"{fil} findes ikke; svarkategorier vises som koder.")
        return {}
    labels = {}
    for r in laes_raekker(fil):
        if len(r) < 3 or not r[1].strip():
            continue
        labels.setdefault(r[0].strip(), {})[int(r[1])] = r[2]
    return labels

def _til_tal(v):
    try:
        t = float(v.strip().replace(",", "."))
    except ValueError:
        return None
    return t if math.isfinite(t) else None

def _kode(v):
    t = _til_tal(v)
    return int(t) if t is not None and t == int(t) else None

def _nyt_spoergsmaal(typ, navn, tekst, var, udsagn, labels=None, tekster=None):
    """Et spørgsmål er en dict; 'variabler' er de datakolonner, det dækker."""
    return {
        "type": typ,            # matrix | enkelt | flere | tal | fritekst
        "navn": navn,           # questionName
        "tekst": tekst,         # spørgsmålstekst (fælles indledning ved matrix)
        "variabler": [var],
        "udsagn": [udsagn],     # én label pr. variabel
        "labels": labels or {},  # kode -> tekst
        "tekster": tekster or [],  # rå tekster (til matrix)
    }

def _faelles_stamme(tekster):
    """(indledning, position) hvis tekster har form 'indledning - udsagn'."""
    prefix = os.path.commonprefix(tekster)
    snit = prefix.rfind(" - ")
    if snit < MIN_STAMME:
        return None
    return prefix[:snit].strip(), snit

def ret_labels(var, labels, cfg):
    """Anvender config-rettelser og gør dublerede labels entydige."""
    labels = dict(labels)
    for moenster, rettelser in cfg["label_rettelser"].items():
        if fnmatch.fnmatch(var, moenster):
            for kode, tekst in rettelser.items():
                if int(kode) in labels:
                    labels[int(kode)] = tekst
    dubletter = {t for t, a in Counter(labels.values()).items() if a > 1}
    for kode, tekst in list(labels.items()):
        if tekst in dubletter:
            labels[kode] = f"{tekst} ({kode})"
            _DUBLETTER.setdefault(tekst, set()).add(var)
    return labels

def meld_dubletter():
    for tekst, variabler in _DUBLETTER.items():
        advar(f"Flere koder hedder '{tekst}' i labels.csv ({len(variabler)} "
              f"variabler, fx {sorted(variabler)[0]}). Koden er tilføjet i "
              f"parentes. Ret med 'label_rettelser' i config, hvis det er en "
              f"fejl.")

def labels_fra_data(rows, var):
    koder = {_kode(r.get(var, "")) for r in rows} - {None}
    return {k: str(k) for k in sorted(koder)}

def byg_spoergsmaal(struktur, labels_pr_var, rows, cfg):
    kolonner = set(rows[0]) if rows else set()
    spm = []
    for r in struktur:
        var = r["variableName"].strip()
        if SYSTEM_VARIABEL.match(var) or var in cfg["ekskluder"]:
            continue
        typ = r["questionType"].strip()
        sub = r["subType"].strip().lower()
        tekst = r["questionText"].strip()
        navn = r["questionName"].strip()
        sidste = spm[-1] if spm else None

        if typ == "Closed" and sub == "multiple":
            valg = r["choiceText"].strip() or var
            if sidste and sidste["type"] == "flere" and sidste["navn"] == navn:
                sidste["variabler"].append(var)
                sidste["udsagn"].append(valg)
            else:
                spm.append(_nyt_spoergsmaal("flere", navn, tekst, var, valg))
        elif typ == "Closed":
            labels = labels_pr_var.get(var)
            if not labels and var in kolonner: 
                advar(f"{var}: ingen labels; bruger koderne som tekst.")
                labels = labels_fra_data(rows, var)
            if not labels:
                continue
            labels = ret_labels(var, labels, cfg)
            if (sidste and sidste["type"] in ("enkelt", "matrix")
                    and sidste["labels"] == labels
                    and _faelles_stamme(sidste["tekster"] + [tekst])):
                sidste["variabler"].append(var)
                sidste["tekster"].append(tekst)
                sidste["type"] = "matrix"
            else:
                spm.append(_nyt_spoergsmaal(
                    "enkelt", navn, tekst, var, tekst,
                    labels, [tekst]    
                ))
        else:
            ny = "tal" if sub in TAL_SUBTYPER else "fritekst"
            spm.append(_nyt_spoergsmaal(ny, navn, tekst, var, tekst))
    
    for s in spm:
        if s["type"] == "matrix":
            stamme, snit = _faelles_stamme(s["tekster"])
            s["tekst"] = stamme
            s["udsagn"] = [t[snit + 3:].strip() for t in s["tekster"]]
    return spm

def laes_status(struktur, rows):
    """SurveyXacts statusvariabler -> [(navn, antal, er_gennemfoert, var)]."""
    kolonner = set(rows[0]) if rows else set()
    status = []
    for r in struktur:
        var = r["variableName"].strip()
        if not STATUS_VARIABEL.match(var) or var not in kolonner:
            continue
        tekst = r["choiceText"].strip()
        antal = sum(1 for x in rows if x[var].strip() == "1")
        status.append((STATUS_DA.get(tekst, tekst), antal, tekst == "Complete", var))
    return sorted(status, key=lambda s: -s[1])


# --- BEREGNING ---

def besvaret_raekke(r, s):
    """Har rækken besvaret spørgsmålet?"""
    vaerdier = [r.get(v, "") for v in s["variabler"]]
    if s["type"] == "flere":
        return any(v.strip() == "1" for v in vaerdier)
    if s["type"] in ("matrix", "enkelt", "tal"):
        return any(_til_tal(v) is not None for v in vaerdier)
    return any(v.strip() for v in vaerdier)

def vaelg_respondenter(rows, spm, status, kun_fuldfoerte):
    """Rækker med mindst ét besvaret spørgsmål (evt. kun status Gennemført)."""
    udvalg = [r for r in rows if any(besvaret_raekke(r, s) for s in spm)]
    if kun_fuldfoerte:
        var = next((v for _, _, komplet, v in status if komplet), None)
        if var:
            udvalg = [r for r in udvalg if r[var].strip() == "1"]
        else:
            advar("Ingen statusvariabel for 'Gennemført'; --kun-fuldfoerte "
                  "ignoreres.")
    return udvalg

def ved_ikke_koder(labels, cfg):
    return set(cfg["ved_ikke_koder"]) | {
        k for k, t in labels.items() if VED_IKKE_TEKST.search(t)
    }

def fordeling(vaerdier, navn, labels, cfg):
    """Svarfordeling for én variabel. 'Ved ikke' holdes uden for procenterne."""
    vi = ved_ikke_koder(labels, cfg)
    koder = sorted(k for k in labels if k not in vi)
    pr_kode = Counter(_kode(v) for v in vaerdier)
    antal = [pr_kode[k] for k in koder]
    n = sum(antal)
    ukendt = sum(a for k, a in pr_kode.items()
                 if k is not None and k not in koder and k not in vi)
    if ukendt:
        advar(f"{navn}: {ukendt} svar har koder uden label (udeladt).")
    return {
        "kategorier": [labels[k] for k in koder],
        "antal": antal,
        "pct": [100 * a / n if n else 0.0 for a in antal],
        "n": n,
        "n_vi": sum(pr_kode[k] for k in vi),
    }

def skala_retning(kategorier):
    """+1: laveste kode er negativ, -1: laveste kode er positiv, 0: ukendt."""
    def vurder(tekst):
        pos, neg = bool(POSITIV.search(tekst)), bool(NEGATIV.search(tekst))
        return 1 if pos and not neg else -1 if neg and not pos else 0
    foerst, sidst = vurder(kategorier[0]), vurder(kategorier[-1])
    if foerst < 0 and sidst > 0:
        return 1
    if foerst > 0 and sidst < 0:
        return -1
    return 0

def _ramp(stop, k):
    cmap = mcolors.LinearSegmentedColormap.from_list("ku", stop)
    return [mcolors.to_hex(cmap(0.5 if k == 1 else i / (k - 1)))
            for i in range(k)]

def skala_farver(kategorier, matrix):
    """Divergerende hvis skalaens retning er kendt, ellers neutral/sekventiel.
    Rød = negativ ende, uanset om skalaen løber 1->5 eller 5->1."""
    k = len(kategorier)
    retning = skala_retning(kategorier)
    if retning:
        farver = FARVER_5 if k == 5 else _ramp([KU_ROED, "#D9D8D3", KU_BLAA], k)
        return farver[::-1] if retning < 0 else list(farver)
    if matrix:
        return _ramp(["#9DB3D1", "#24406B"], k)
    return [KU_ROED] * k

def lav_titel(tekst, maks=100):
    tekst = re.sub(r"\s+", " ", tekst).strip()
    foerste = re.split(r"(?<=[.?!:])\s", tekst, maxsplit=1)[0].rstrip(".:")
    if not foerste:
        return "Spørgsmål"
    return textwrap.shorten(foerste, width=maks, placeholder="…")

def _dk(x):
    if float(x).is_integer():
        return str(int(x))
    return f"{x:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")

# --- FRITEKST ---

def fritekst_temaer(var, svar, spoergsmaal, cfg):
    """Emner og ordrette citater til ét fritekstspørgsmål, som liste af
    {"titel": str, "antal": int, "citater": [str, ...]}.
    Kun med --fritekst. Resultatet gemmes som fritekst_<variabel>.json;
    findes filen, bruges den i stedet for en ny analyse. Ret i filen for at
    ændre titler eller citater, og slet den for at køre analysen igen."""
    if not cfg.get("_fritekst_aktiv"):
        return []
    navn = re.sub(r"[^\w-]", "_", var)
    fil = os.path.join(cfg["_fritekst_mappe"], f"fritekst_{navn}.json")
    if os.path.exists(fil):
        print(f"Fritekst {var}: bruger {fil}")
        with open(fil, encoding="utf-8") as f:
            return json.load(f)
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from fritekst_llm import fritekst_temaer as analyser
    temaer = analyser(svar, spoergsmaal, cfg.get("fritekst"))
    if temaer:
        os.makedirs(cfg["_fritekst_mappe"], exist_ok=True)
        with open(fil, "w", encoding="utf-8") as f:
            json.dump(temaer, f, ensure_ascii=False, indent=2)
        print(f"Fritekst {var}: gemt {fil} (kan rettes før næste kørsel)")
    return temaer

# --- PLOTS ---


def _label_farve(hex_farve):
    r, g, b = mcolors.to_rgb(hex_farve)
    return "#ffffff" if 0.2126 * r + 0.7152 * g + 0.0722 * b < 0.45 else INK

def _gem_figur(fig):
    """Gemmer figuren som PNG (visning) og SVG (redigering). Begge bruger
    samme beskæring, så de har præcis samme format."""
    fig.canvas.draw()
    bbox = fig.get_tightbbox(fig.canvas.get_renderer()).padded(0.15)
    png, svg = io.BytesIO(), io.BytesIO()
    fig.savefig(png, format="png", transparent=True, bbox_inches=bbox, dpi=DPI)
    fig.savefig(svg, format="svg", transparent=True, bbox_inches=bbox)
    plt.close(fig)
    png.seek(0)
    return png, svg.getvalue()

def _stil_akser(ax):
    for side in ("top", "right", "left", "bottom"):
        ax.spines[side].set_visible(False)
    ax.set_xticks([])
    ax.tick_params(axis="y", length=0, labelsize=9.5, labelcolor=INK)


def likert_diagram(raekker, kategorier, farver, width_in=11.0):
    """100 %-stablet vandret søjle pr. udsagn, i skalaens rækkefølge."""
    n = len(raekker)
    fig, ax = plt.subplots(figsize=(width_in, max(2.8, 0.7 * n + 1.1)))
    for i, r in enumerate(raekker):
        venstre = 0.0
        for p, farve in zip(r["pct"], farver):
            if p > SEGMENT_GAP:
                ax.barh(i, p - SEGMENT_GAP, left=venstre + SEGMENT_GAP / 2,
                        height=0.55, color=farve, linewidth=0)
                if p >= MIN_LABEL_PCT:
                    ax.text(venstre + p / 2, i, f"{p:.0f} %", ha="center",
                            va="center", fontsize=8.5, color=_label_farve(farve))
            venstre += p
        tekst = f"n = {r['n']}"
        if r["n_vi"]:
            tekst += f"  (+{r['n_vi']} ved ikke)"
        ax.text(101.5, i, tekst, va="center", ha="left", fontsize=8.5, color=MUTED)

    ax.set_yticks(range(n))
    ax.set_yticklabels([textwrap.fill(r["label"], 48) for r in raekker])
    ax.set_ylim(n - 0.5, -0.5)
    ax.set_xlim(0, 100)
    _stil_akser(ax)
    ax.legend(
        handles=[Patch(facecolor=f, label=k) for f, k in zip(farver, kategorier)],
        loc="lower left", bbox_to_anchor=(0, 1.0), ncol=min(len(kategorier), 5),
        frameon=False, fontsize=9, handlelength=1, handleheight=1,
        columnspacing=1.4, labelcolor=INK,
    )
    return _gem_figur(fig)

def soejle_diagram(raekker, farver, note, width_in=9.0):
    """Vandret søjle pr. kategori. raekker: label, pct, antal."""
    k = len(raekker)
    fig, ax = plt.subplots(figsize=(width_in, 0.5 * k + 0.9))
    pct = [r["pct"] for r in raekker]
    ax.barh(range(k), pct, height=0.55, color=farver, linewidth=0)
    for i, r in enumerate(raekker):
        ax.text(r["pct"] + 0.8, i, f"{r['pct']:.0f} %  (n = {r['antal']})",
                va="center", fontsize=9, color=INK)
    ax.set_yticks(range(k))
    ax.set_yticklabels([textwrap.fill(r["label"], 42) for r in raekker])
    ax.set_ylim(k - 0.5, -0.5)
    ax.set_xlim(0, max(max(pct) * 1.35, 10))
    _stil_akser(ax)
    ax.set_title(note, loc="left", fontsize=9, color=MUTED)
    return _gem_figur(fig)

def _forbered_soejler(raekker, sorter):
    """Evt. rangering efter antal, og de mindste samles i 'Øvrige'."""
    if sorter:
        raekker = sorted(raekker, key=lambda r: -r["antal"])
        if len(raekker) > MAKS_SOEJLER:
            rest = raekker[MAKS_SOEJLER - 1:]
            raekker = raekker[:MAKS_SOEJLER - 1] + [{
                "label": f"Øvrige ({len(rest)} kategorier)",
                "antal": sum(r["antal"] for r in rest),
                "pct": sum(r["pct"] for r in rest),
            }]
    return raekker

def tema_soejle_diagram(temaer, n_resp, spoergsmaal):
    """Vandret søjle pr. emne: andel af respondenterne (samme stil som
    de øvrige søjlediagrammer). Et svar kan høre til flere emner."""
    raekker = [{"label": t["titel"], "antal": t["antal"],
                "pct": 100 * t["antal"] / n_resp} for t in temaer]
    note = (f"{spoergsmaal}\nAntal respondenter: {n_resp}  "
            "(et svar kan høre til flere emner)")
    return soejle_diagram(raekker, [KU_ROED] * len(raekker), note)

def tema_boble_diagram(temaer, spoergsmaal, width_in=10.0):
    """Én boble pr. emne, nummereret som i søjlediagrammet. Areal og farve =
    antal respondenter (størst = mørkest rød). Placering = emnernes nærhed i
    betydning; boblerne skubbes lidt fra hinanden, så ingen dækker en anden."""
    antal = [t["antal"] for t in temaer]
    lav, hoej = min(antal), max(antal)
    cmap = mcolors.LinearSegmentedColormap.from_list(
        "ku_roed", ["#E6B8BA", KU_ROED])
    bredde, hoejde, rmax = 2.0, 1.1, 0.30     # halve akselængder, største radius
    sx = max(abs(t["x"]) for t in temaer) or 1
    sy = max(abs(t["y"]) for t in temaer) or 1
    pos = [[t["x"] / sx * (bredde - rmax), t["y"] / sy * (hoejde - rmax)]
           for t in temaer]
    radier = [rmax * math.sqrt(a / hoej) for a in antal]
    for _ in range(300):                      # skub overlappende bobler væk
        flyttet = False
        for i in range(len(pos)):
            for j in range(i + 1, len(pos)):
                dx, dy = pos[j][0] - pos[i][0], pos[j][1] - pos[i][1]
                d = math.hypot(dx, dy) or 1e-6
                krav = radier[i] + radier[j] + 0.04
                if d < krav:
                    skub = (krav - d) / 2 / d
                    pos[i][0] -= dx * skub; pos[i][1] -= dy * skub
                    pos[j][0] += dx * skub; pos[j][1] += dy * skub
                    flyttet = True
        for k, r in enumerate(radier):
            pos[k][0] = min(max(pos[k][0], -bredde + r), bredde - r)
            pos[k][1] = min(max(pos[k][1], -hoejde + r), hoejde - r)
        if not flyttet:
            break

    fig, ax = plt.subplots(figsize=(width_in, 5.2))
    ax.set_xlim(-bredde, bredde)
    ax.set_ylim(-hoejde, hoejde)
    ax.set_aspect("equal", adjustable="box")
    for nr, (t, (x, y), r) in enumerate(zip(temaer, pos, radier), 1):
        andel = (t["antal"] - lav) / (hoej - lav) if hoej > lav else 0.6
        farve = mcolors.to_hex(cmap(andel))
        ax.add_patch(Circle((x, y), r, facecolor=farve, edgecolor="white",
                            linewidth=1.5, zorder=3))
        ax.text(x, y, str(nr), ha="center", va="center", fontsize=11,
                color=_label_farve(farve), zorder=4)
        ax.text(1.04, 1 - (nr - 0.5) / max(len(temaer), 8),
                f"{nr}  {textwrap.shorten(t['titel'], 42, placeholder='…')}"
                f"  (n = {t['antal']})", transform=ax.transAxes, va="center",
                ha="left", fontsize=9.5, color=INK)
    for side in ax.spines.values():
        side.set_visible(False)
    ax.set_xticks([])
    ax.set_yticks([])
    spoergsmaal = re.sub(r"\s+", " ", spoergsmaal).strip()
    ax.set_title(textwrap.fill(f"Spørgsmål: {spoergsmaal}", 110), loc="left",
                 fontsize=9, color=MUTED, pad=12)
    ax.text(0, -0.06, "Boblens størrelse og farve viser antal respondenter. "
            "Emner tæt på hinanden ligner hinanden i indhold; placeringen er "
            "omtrentlig.", transform=ax.transAxes, va="top", ha="left",
            fontsize=9, color=MUTED)
    return _gem_figur(fig)

# --- POWERPOINT ---

def hent_presentation(skabelon):
    if skabelon and os.path.exists(skabelon):
        return Presentation(skabelon), True
    print("Fandt ikke skabelonen :( - bruger tom præsentation")
    return Presentation(), False

def _find_layout(prs, navn, fallback_index):
    for layout in prs.slide_layouts:
        if layout.name == navn:
            return layout
    print("Fandt ikke layoutet :(")
    return prs.slide_layouts[fallback_index]

def delete_slide(prs, index):
    sldIdLst = prs.slides._sldIdLst
    el = sldIdLst[index]
    rId = el.get(qn("r:id"))
    sldIdLst.remove(el)
    prs.part.drop_rel(rId)

def _saet_titel(slide, tekst, font_size=None):
    if slide.shapes.title is not None:
        slide.shapes.title.text = tekst
        if font_size is not None:
            for para in slide.shapes.title.text_frame.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(font_size)
        return
    tb = slide.shapes.add_textbox(Emu(457200), Emu(228600), Emu(8229600), Emu(800100))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = tekst
    run.font.size = Pt(28)
    run.font.bold = True

def _saet_noter(slide, tekst):
    if tekst:
        slide.notes_slide.notes_text_frame.text = tekst
    
def _content_layout(prs, brug_skabelon):
    return (_find_layout(prs, PPTX_LAYOUT_NAVN, fallback_index=1)
            if brug_skabelon else prs.slide_layouts[1])

def _content_placeholder(slide):
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 1:
            return ph
    return None

def tilfoej_titelslide(prs, titel, undertitel, brug_skabelon):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    _saet_titel(slide, titel, font_size=None if brug_skabelon else 40)
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 1:
            ph.text = undertitel
            break


NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_SVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"

def _tilfoej_svg(slide, pic, svg_bytes):
    """Knytter en SVG til billedet. PNG'en bliver liggende som reserve til
    programmer, der ikke kan vise SVG."""
    pakke = slide.part.package
    svg_part = Part(pakke.next_partname("/ppt/media/image%d.svg"),
                    "image/svg+xml", pakke, svg_bytes)
    rid = slide.part.relate_to(svg_part, RT.IMAGE)
    blip = pic._element.xpath(".//a:blip")[0]
    blip.append(parse_xml(
        f'<a:extLst xmlns:a="{NS_A}" xmlns:r="{NS_R}">'
        f'<a:ext uri="{SVG_EXT_URI}">'
        f'<asvg:svgBlip xmlns:asvg="{NS_SVG}" r:embed="{rid}"/>'
        f'</a:ext></a:extLst>'))

def _indsaet_billede_i_boks(slide, billede, boks):
    left, top, width, height = boks
    png, svg = billede
    png.seek(0)
    pic = slide.shapes.add_picture(png, left, top, width=width)
    if pic.height > height:
        skala = height / pic.height
        pic.width = int(pic.width * skala)
        pic.height = int(pic.height * skala)
    pic.left = int(left + (width - pic.width) / 2)
    pic.top = int(top + (height - pic.height) / 2)
    if EMBED_SVG:
        _tilfoej_svg(slide, pic, svg)

def tilfoej_diagram_slide(prs, brug_skabelon, titel, billede, noter=""):
    slide = prs.slides.add_slide(_content_layout(prs, brug_skabelon))
    _saet_titel(slide, titel, font_size=None if brug_skabelon else 28)
    ph = _content_placeholder(slide)
    if ph is not None:
        boks = (ph.left, ph.top, ph.width, ph.height)
        ph._element.getparent().remove(ph._element)
    else:
        top, side = Emu(1350000), Emu(350000)
        boks = (side, top, prs.slide_width - 2 * side,
                prs.slide_height - top - Emu(250000))
    _indsaet_billede_i_boks(slide, billede, boks)
    _saet_noter(slide, noter)

def tilfoej_tekst_slide(prs, brug_skabelon, titel, linjer, noter=""):
    slide = prs.slides.add_slide(_content_layout(prs, brug_skabelon))
    _saet_titel(slide, titel, font_size=None if brug_skabelon else 28)
    ph = _content_placeholder(slide)
    if ph is None:
        ph = slide.shapes.add_textbox(Emu(457200), Emu(1350000),
                                      prs.slide_width - Emu(914400), Emu(4000000))
    tf = ph.text_frame
    tf.word_wrap = True
    tf.text = linjer[0] if linjer else ""
    for linje in linjer[1:]:
        tf.add_paragraph().text = linje
    _saet_noter(slide, noter)

def _uden_punkttegn(afsnit):
    ppr = afsnit._p.get_or_add_pPr()
    ppr.set("marL", "0")
    ppr.set("indent", "0")
    ppr.append(ppr.makeelement(qn("a:buNone"), {}))

def tilfoej_tema_slide(prs, brug_skabelon, tema, antal, spoergsmaal, citater,
                       noter=""):
    """Titel = emnet. Første linje (grå, uden punkttegn) = spørgsmålet,
    derefter citaterne i mørk tekst med rødt anførselstegn."""
    slide = prs.slides.add_slide(_content_layout(prs, brug_skabelon))
    _saet_titel(slide, f"{tema} (n = {antal})",
                font_size=None if brug_skabelon else 28)
    ph = _content_placeholder(slide)
    if ph is None:
        ph = slide.shapes.add_textbox(Emu(457200), Emu(1350000),
                                      prs.slide_width - Emu(914400), Emu(4000000))
    tf = ph.text_frame
    tf.word_wrap = True
    tf.text = spoergsmaal
    foerste = tf.paragraphs[0]
    _uden_punkttegn(foerste)
    foerste.space_after = Pt(18)
    for run in foerste.runs:
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor.from_string(MUTED.lstrip("#"))
    for citat in citater:
        afsnit = tf.add_paragraph()
        _uden_punkttegn(afsnit)
        afsnit.space_after = Pt(24)
        for tekst, farve in (("\u201c", KU_ROED), (citat, INK),
                             ("\u201d", KU_ROED)):
            run = afsnit.add_run()
            run.text = tekst
            run.font.size = Pt(20)
            run.font.italic = True
            run.font.color.rgb = RGBColor.from_string(farve.lstrip("#"))
    _saet_noter(slide, noter)

def _chart_boks(prs, brug_skabelon, titel):
    """Tom slide med titel. Returnerer slide og (left, top, bredde, hoejde)."""
    slide = prs.slides.add_slide(_content_layout(prs, brug_skabelon))
    _saet_titel(slide, titel, font_size=None if brug_skabelon else 28)
    ph = _content_placeholder(slide)
    if ph is not None:
        boks = (ph.left, ph.top, ph.width, ph.height)
        ph._element.getparent().remove(ph._element)
    else:
        top, side = Emu(1350000), Emu(350000)
        boks = (side, top, prs.slide_width - 2 * side,
                prs.slide_height - top - Emu(250000))
    return slide, boks

def _chart_overskrift(chart, tekst):
    chart.has_title = True
    chart.chart_title.text_frame.text = tekst
    font = chart.chart_title.text_frame.paragraphs[0].runs[0].font
    font.size = Pt(11)
    font.bold = False
    font.color.rgb = RGBColor.from_string(MUTED.lstrip("#"))

# --- BYG DECKET ---

def _dansk_dato(d):
    return f"{d.day}. {MAANEDER[d.month - 1]} {d.year}"

def _udtraeksdato(fil):
    """Dato for udtrækket = filens dato. Tidligste af oprettelses- og
    ændringstid: kopiering på Windows giver ny oprettelsestid, men bevarer
    ændringstiden."""
    stat = os.stat(fil)
    return datetime.date.fromtimestamp(min(stat.st_ctime, stat.st_mtime))

def _noter(s):
    tekst = f"Spørgsmål: {s['tekst']}\nVariabler: {', '.join(s['variabler'])}"
    if s["type"] == "matrix":
        tekst += f"\nUdsagn: {' | '.join(s['udsagn'])}"
    return tekst

def _slides_for_spoergsmaal(prs, brug_skabelon, s, resp, cfg):
    var = s["variabler"][0]
    titel = cfg["titler"].get(var) or lav_titel(s["tekst"])
    noter = _noter(s)

    if s["type"] == "matrix":
        raekker = [{"label": u,
                    **fordeling([r.get(v, "") for r in resp], v, s["labels"], cfg)}
                   for v, u in zip(s["variabler"], s["udsagn"])]
        kategorier = raekker[0]["kategorier"]
        farver = skala_farver(kategorier, matrix=True)
        dele = [raekker[i:i + MAKS_UDSAGN]
                for i in range(0, len(raekker), MAKS_UDSAGN)]
        for i, del_ in enumerate(dele, 1):
            suffix = f" ({i}/{len(dele)})" if len(dele) > 1 else ""
            tilfoej_diagram_slide(
                prs, brug_skabelon, titel + suffix,
                likert_diagram(del_, kategorier, farver), noter)

    elif s["type"] == "enkelt":
        f = fordeling([r.get(var, "") for r in resp], var, s["labels"], cfg)
        if not f["n"]:
            return
        kat = f["kategorier"]
        retning = skala_retning(kat)
        raekker = [{"label": k, "pct": p, "antal": a}
                   for k, p, a in zip(kat, f["pct"], f["antal"])]
        raekker = _forbered_soejler(raekker, sorter=not retning and len(kat) > 7)
        farver = (skala_farver(kat, matrix=False) if retning
                  else [KU_ROED] * len(raekker))
        note = f"Antal besvarelser: {f['n']}" + (
            f"  (+{f['n_vi']} ved ikke)" if f["n_vi"] else "")
        tilfoej_diagram_slide(prs, brug_skabelon, titel,
                              soejle_diagram(raekker, farver, note), noter)

    elif s["type"] == "flere":
        n = sum(1 for r in resp if besvaret_raekke(r, s))
        if not n:
            return
        raekker = []
        for v, u in zip(s["variabler"], s["udsagn"]):
            a = sum(1 for r in resp if r.get(v, "").strip() == "1")
            raekker.append({"label": u, "antal": a, "pct": 100 * a / n})
        raekker = _forbered_soejler(raekker, sorter=True)
        note = f"Antal besvarelser: {n}  (flere svar mulige)"
        tilfoej_diagram_slide(
            prs, brug_skabelon, titel,
            soejle_diagram(raekker, [KU_ROED] * len(raekker), note), noter)

    elif s["type"] == "tal":
        tal = [t for t in (_til_tal(r.get(var, "")) for r in resp)
               if t is not None]
        if not tal:
            return
        linjer = [f"Antal besvarelser: {len(tal)}",
                  f"Gennemsnit: {_dk(statistics.mean(tal))}",
                  f"Median: {_dk(statistics.median(tal))}",
                  f"Mindste og største værdi: {_dk(min(tal))} og {_dk(max(tal))}"]
        tilfoej_tekst_slide(prs, brug_skabelon, titel, linjer, noter)

    elif s["type"] == "fritekst":
        svar = [r.get(var, "").strip() for r in resp if r.get(var, "").strip()]
        temaer = fritekst_temaer(var, svar, s["tekst"], cfg)
        print(f"Fritekst {var}: {len(svar)} besvarelser, {len(temaer)} temaer")

        if len(temaer) >= 3:
            tilfoej_diagram_slide(
                prs, brug_skabelon, "Emner i besvarelserne",
                tema_soejle_diagram(temaer, len(svar), titel), noter)
            kort = [t for t in temaer if t["titel"] != "Øvrige svar"]
            if cfg["temakort"] and len(kort) >= 3:
                if all("x" in t for t in kort):
                    tilfoej_diagram_slide(
                        prs, brug_skabelon, "Emnernes placering",
                        tema_boble_diagram(kort, s["tekst"]), noter)
                else:
                    advar(f"{var}: JSON-filen mangler koordinater til "
                          f"emnekortet; slet den og kør analysen igen.")

        for t in temaer:
            tilfoej_tema_slide(
                prs, brug_skabelon, t["titel"], t["antal"], titel,
                t["citater"][:cfg["maks_citater"]], noter)

def byg_slidedaek(input_mappe, output_fil, titel, undertitel, skabelon,
                  kun_fuldfoerte, cfg):
    for fil in (FIL_DATA, FIL_STRUKTUR):
        if not os.path.exists(os.path.join(input_mappe, fil)):
            raise SystemExit(
                f"Fandt ikke {fil} i {os.path.abspath(input_mappe)}. Læg filerne i en "
                f"mappe kaldet csv ved siden af Survey_bot-mappen, kør scriptet fra "
                f"mappen med filerne, eller angiv mappen med --input.")
    struktur = laes_tabel(os.path.join(input_mappe, FIL_STRUKTUR))
    labels = laes_labels(os.path.join(input_mappe, FIL_LABELS))
    rows = laes_tabel(os.path.join(input_mappe, FIL_DATA))
    if not rows:
        raise SystemExit(f"Ingen besvarelser i {FIL_DATA}")

    spm = byg_spoergsmaal(struktur, labels, rows, cfg)
    meld_dubletter()
    mangler = [s for s in spm if not set(s["variabler"]) <= set(rows[0])]
    for s in mangler:
        advar(f"{s['variabler'][0]}: variabler findes ikke i {FIL_DATA}; "
              f"spørgsmålet springes over.")
    spm = [s for s in spm if s not in mangler]

    status = laes_status(struktur, rows)
    resp = vaelg_respondenter(rows, spm, status, kun_fuldfoerte)

    prs, brug_skabelon = hent_presentation(skabelon)
    if brug_skabelon:
        while len(prs.slides._sldIdLst) > 0:
            delete_slide(prs, 0)

    dato = _dansk_dato(_udtraeksdato(os.path.join(input_mappe, FIL_DATA)))
    tilfoej_titelslide(
        prs, titel, undertitel or f"Udtræk fra SurveyXact, {dato}",
        brug_skabelon,
    )

    linjer = [f"Antal respondenter i alt: {len(rows)}"]
    linjer += [f"{navn}: {a} ({100 * a / len(rows):.0f} %)"
               for navn, a, _, _ in status if a]
    linjer.append(
        f"Medtaget i resultaterne: {len(resp)} besvarelser"
        + (" (kun gennemførte)" if kun_fuldfoerte
           else " (alle med mindst ét svar)"))
    if any(s["type"] in ("matrix", "enkelt") for s in spm):
        linjer.append("Svar som “ved ikke” / “ikke relevant” indgår ikke i "
                      "procentberegningerne; antallet vises ved hvert udsagn.")
    tilfoej_tekst_slide(prs, brug_skabelon, "Om besvarelserne", linjer)

    for s in spm:
        _slides_for_spoergsmaal(prs, brug_skabelon, s, resp, cfg)

    prs.save(output_fil)
    print(f"Gemt: {output_fil} ({len(prs.slides._sldIdLst)} slides)")

if __name__ == "__main__":
    ap = argparse.ArgumentParser(
        description="Første overblik over en SurveyXact-survey")
    ap.add_argument("--input", default=DATA_MAPPE,
                    help="mappe med SurveyXact-filerne")
    ap.add_argument("--output", default=None,
                help="standard: Survey_resultater.pptx i --input-mappen")
    ap.add_argument("--titel", default="Survey: første overblik")
    ap.add_argument("--undertitel", default="")
    ap.add_argument("--skabelon", default=TEMPLATE)
    ap.add_argument("--opdater-skabelon", action="store_true",
                help="hent seneste skabelon fra GitHub (overskriver den lokale)")
    ap.add_argument("--config", default=None, help="JSON med survey-rettelser")
    ap.add_argument("--kun-fuldfoerte", action="store_true",
                    help="medtag kun status 'Gennemført'")
    ap.add_argument("--fritekst", action="store_true",
                    help="analysér fritekst lokalt med Ollama (Gemma)")
    ap.add_argument("--fritekst-mappe", default=None,
                    help="hvor fritekst_*.json gemmes (standard: ved output)")
    a, ukendte = ap.parse_known_args()
    if ukendte and not hasattr(sys, "ps1") and "ipykernel" not in sys.modules:
        advar(f"Ignorerer ukendte valg: {' '.join(ukendte)}")
    a.output = a.output or os.path.join(
    os.path.dirname(a.input) if os.path.basename(a.input) == "csv" else a.input,
    "Survey_resultater.pptx")
    cfg = laes_config(a.config)
    cfg["_fritekst_aktiv"] = a.fritekst
    cfg["_fritekst_mappe"] = (a.fritekst_mappe
                              or os.path.dirname(os.path.abspath(a.output)))
    byg_slidedaek(a.input, a.output, a.titel, a.undertitel, a.skabelon,
                  a.kun_fuldfoerte, cfg)