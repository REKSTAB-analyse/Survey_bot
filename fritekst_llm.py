import json
import re
import urllib.request
from urllib.parse import urlparse

FRITEKST_STANDARD = {
    "ollama_url": "http://localhost:11434",
    "llm_model": "gemma4:e4b",
    "embed_model": "embeddinggemma",
    "min_svar": 30,          # færre udsagn end dette: ingen emneinddeling
    "min_klynge": 3,         # emner med færre udsagn samles i "Øvrige"
    "maks_temaer": 8,
    "antal_temaer": None,    # fast antal emner; None = vælges automatisk
    "citater_pr_tema": 3,
    "tillad_ekstern": False,
}

MIN_ORD = 4              # kortere sætninger bruges ikke som citater
CITAT_ORD = (5, 45)      # foretrukket længde på et citat
LOKALE_VAERTER = {"localhost", "127.0.0.1", "::1"}

# --- OLLAMA ---

def _post(url, nyttelast, timeout=300):
    forespoergsel = urllib.request.Request(
        url, data=json.dumps(nyttelast).encode("utf-8"),
        headers={"Content-Type": "application/json"}
    )
    with urllib.request.urlopen(forespoergsel, timeout=timeout) as svar:
        return json.loads(svar.read().decode("utf-8"))

def _embeddings(tekster, cfg):
    vektorer = []
    for i in range(0, len(tekster), 32):
        svar = _post(cfg["ollama_url"] + "/api/embed",
            {"model": cfg["embed_model"], "input": tekster[i:i + 32]})
        vektorer += svar["embeddings"]
    return vektorer

def _titel_fra_llm(spoergsmaal, citater, cfg, blandet=False):
    """Kort titel til et emne. blandet=True: svarene er ikke sorteret efter
    emne (for få svar), så titlen skal sige det ærligt."""
    udvalg = "\n".join(f"- {c}" for c in citater)
    if blandet:
        opgave = (
            "Svarene her er et udvalg og er ikke sorteret efter emne. Skriv en "
            "kort dansk titel, højst fem ord, der beskriver, hvad de handler "
            "om. Handler de om forskellige ting, så skriv 'Blandede "
            "kommentarer'.")
        overskrift = "Udvalgte svar"
    else:
        opgave = ("Skriv en kort dansk titel på emnet, højst fem ord.")
        overskrift = "Typiske svar inden for ét emne"
    prompt = (
        "Du hjælper med at opsummere svar fra en spørgeskemaundersøgelse.\n"
        f"Spørgsmål: {spoergsmaal}\n\n"
        f"{overskrift}:\n{udvalg}\n\n"
        f"{opgave} Svar kun med titlen, uden anførselstegn og uden "
        "forklaring.")
    svar = _post(cfg["ollama_url"] + "/api/chat", {
        "model": cfg["llm_model"], "stream": False,
        "messages": [{"role": "user", "content": prompt}],
        "options": {"temperature": 0, "seed": 0}}) # seed for en sikkerheds skyld
    tekst = svar["message"]["content"]
    linjer = [l.strip() for l in tekst.splitlines() if l.strip()]
    if not linjer:
        return ""
    titel = re.sub(r"^[#*\-\s\"\u201c'\xab]+|[*\s\"\u201d'\xbb.:]+$", "", linjer[0])
    return titel[:60]


# --- SÆTNINGER ---

def _normaliser_versaler(ud):
    """Sætninger skrevet helt med STORE BOGSTAVER skrives med små bogstaver
    (stort begyndelsesbogstav). Forkortelser, der står med versaler i andre
    sætninger (fx ØKO), bevares. Øvrige sætninger røres ikke."""
    ord_re = r"\b[^\W\d_]{2,}\b"
    forkortelser = {}
    for tekst, _ in ud:
        if not tekst.isupper():
            for ord_ in re.findall(ord_re, tekst):
                if ord_.isupper():
                    forkortelser[ord_.lower()] = ord_
    nye = []
    for tekst, nr in ud:
        if tekst.isupper():
            tekst = re.sub(ord_re, lambda m: forkortelser.get(m.group(0), m.group(0)),
                           tekst.lower())
            tekst = re.sub(r"[^\W\d_]", lambda m: m.group(0).upper(), tekst,
                           count=1)
        nye.append((tekst, nr))
    return nye


def _udsagn(svar):
    """Liste af (sætning, svarnummer). Korte sætninger udelades."""
    ud = []
    for nr, tekst in enumerate(svar):
        for del_ in re.split(r"(?<=[.!?])\s+|\n+", tekst):
            del_ = del_.strip()
            if len(del_.split()) >= MIN_ORD:
                ud.append((del_, nr))
    return _normaliser_versaler(ud)

# -- KLYNGER (numpy) ---

def _kmeans(X, k, rng, maks_iter=60):
    """k-means på enhedsvektorer (cosinus). Returnerer (labels, centre)."""
    import numpy as np
    centre = [X[rng.integers(len(X))]]
    for _ in range(k - 1):
        afstand = 1 - np.max(X @ np.array(centre).T, axis=1)
        afstand = np.clip(afstand, 0, None) ** 2
        if afstand.sum() == 0:
            centre.append(X[rng.integers(len(X))])
        else:
            centre.append(X[rng.choice(len(X), p=afstand / afstand.sum())])
    centre = np.array(centre)
    labels = np.full(len(X), -1)
    for _ in range(maks_iter):
        nye = np.argmax(X @ centre.T, axis=1)
        if np.array_equal(nye, labels):
            break
        labels = nye
        for j in range(k):
            medlemmer = X[labels == j]
            if len(medlemmer):
                m = medlemmer.mean(axis=0)
                centre[j] = m / (np.linalg.norm(m) or 1)
    return labels, centre
 
 
def _silhuet(X, labels, k):
    """Gennemsnitlig silhouette-score med cosinusafstand."""
    import numpy as np
    D = np.clip(1 - X @ X.T, 0, None)
    onehot = np.eye(k)[labels]
    antal = onehot.sum(axis=0)
    gns = (D @ onehot) / np.maximum(antal, 1)      # n x k
    egen = antal[labels]
    a = gns[np.arange(len(X)), labels] * egen / np.maximum(egen - 1, 1)
    gns[np.arange(len(X)), labels] = np.inf
    gns[:, antal == 0] = np.inf
    b = gns.min(axis=1)
    s = (b - a) / np.maximum(np.maximum(a, b), 1e-12)
    s[egen <= 1] = 0
    return float(s.mean())
 
 
def _vaelg_klynger(X, cfg):
    import numpy as np
    rng = np.random.default_rng(0)
    kmax = min(cfg["maks_temaer"], len(X) // cfg["min_klynge"])
    if cfg["antal_temaer"]:
        kandidater = [min(cfg["antal_temaer"], kmax)]
    else:
        kandidater = list(range(min(3, kmax), kmax + 1))
    bedste = None
    for k in kandidater:
        proever = [_kmeans(X, k, rng) for _ in range(5)]
        labels, centre = max(
            proever, key=lambda p: float((X * p[1][p[0]]).sum()))
        score = _silhuet(X, labels, k) if k > 1 else 0
        if bedste is None or score > bedste[0]:
            bedste = (score, labels, centre)
    return bedste[1], bedste[2]

# --- CITATER ---

def _vaelg_citater(medlemmer, X, centrum, udsagn, antal):
    """De sætninger, der ligger nærmest emnets midte. Højst ét pr. svar."""
    rang = sorted(medlemmer, key=lambda i: -float(X[i] @ centrum))
    passende = [i for i in rang
                if CITAT_ORD[0] <= len(udsagn[i][0].split()) <= CITAT_ORD[1]]
    kilde = passende if len(passende) >= antal else rang
    valgte, brugte_svar = [], set()
    for i in kilde:
        tekst, nr = udsagn[i]
        if nr in brugte_svar:
            continue
        if any(float(X[i] @ X[j]) > 0.95 for j in valgte):
            continue
        valgte.append(i)
        brugte_svar.add(nr)
        if len(valgte) == antal:
            break
    return [udsagn[i][0] for i in valgte]

# --- PLACERING (til emnekortet) ---

def _placering(X, centre):
    """Todimensionel placering af emnernes midtpunkter (PCA), skaleret til
    -1..1. Emner, der ligger tæt på hinanden i betydning, kommer tæt på
    hinanden."""
    import numpy as np
    gns = X.mean(axis=0)
    _, _, vt = np.linalg.svd(X - gns, full_matrices=False)
    pos = (np.array(centre) - gns) @ vt[:2].T
    if pos.shape[1] < 2:
        pos = np.hstack([pos, np.zeros((len(pos), 2 - pos.shape[1]))])
    maks = np.abs(pos).max() or 1
    return (pos / maks).round(3).tolist()

# --- HOVEDFUNKTION --- 
def fritekst_temaer(svar, spoergsmaal, brugercfg=None):
    """Tag liste af fritekstsvar og spørgsmålets tekst. Returnér liste af
    {"titel": str, "antal": int (respondenter), "citater": [str, ...]},
    største emne først. Returnerer [] hvis Ollama eller numpy mangler."""
    cfg = {**FRITEKST_STANDARD, **(brugercfg or {})}
    vaert = urlparse(cfg["ollama_url"]).hostname
    if vaert not in LOKALE_VAERTER and not cfg["tillad_ekstern"]:
        print(f"ADVARSEL fritekst: {cfg['ollama_url']} er ikke lokal; "
              "fritekstsvar sendes ikke væk fra maskinen.")
        return []
    try:
        import numpy as np
    except ImportError:
        print("ADVARSEL fritekst: numpy mangler (pip install numpy).")
        return []
 
    udsagn = _udsagn(svar)
    if not udsagn:
        return []
    try:
        X = np.array(_embeddings([u[0] for u in udsagn], cfg), dtype=float)
        X = X / np.maximum(np.linalg.norm(X, axis=1, keepdims=True), 1e-12)
 
        if len(udsagn) < cfg["min_svar"]:
            # for få udsagn til at finde emner: de mest typiske samlet
            centrum = X.mean(axis=0)
            centrum = centrum / (np.linalg.norm(centrum) or 1)
            grupper = [(list(range(len(udsagn))), centrum, None)]
        else:
            labels, centre = _vaelg_klynger(X, cfg)
            grupper, oevrige = [], []
            for j in range(len(centre)):
                med = [i for i in range(len(udsagn)) if labels[i] == j]
                if len(med) >= cfg["min_klynge"]:
                    grupper.append((med, centre[j], j))
                else:
                    oevrige += med
            if oevrige:
                c = X[oevrige].mean(axis=0)
                grupper.append((oevrige, c / (np.linalg.norm(c) or 1), "ovr"))
 
        placering = _placering(X, [g[1] for g in grupper])
        temaer = []
        for (medlemmer, centrum, j), (px, py) in zip(grupper, placering):
            citater = _vaelg_citater(medlemmer, X, centrum, udsagn,
                                     cfg["citater_pr_tema"])
            antal = len({udsagn[i][1] for i in medlemmer})
            if j is None:
                titel = (_titel_fra_llm(spoergsmaal, citater, cfg, blandet=True)
                         or "Udvalgte besvarelser")
            elif j == "ovr":
                titel = "Øvrige svar"
            else:
                titel = _titel_fra_llm(spoergsmaal, citater, cfg) or f"Emne {j + 1}"
            temaer.append({"titel": titel, "antal": antal, "citater": citater,
                           "x": px, "y": py})
    except OSError as fejl:
        print(f"ADVARSEL fritekst: kunne ikke nå Ollama på "
              f"{cfg['ollama_url']} ({fejl}). Er 'ollama serve' startet, og "
              f"er modellerne hentet?")
        return []
 
    kendte = [t for t in temaer if t["titel"] != "Øvrige svar"]
    kendte.sort(key=lambda t: -t["antal"])
    return kendte + [t for t in temaer if t["titel"] == "Øvrige svar"]

