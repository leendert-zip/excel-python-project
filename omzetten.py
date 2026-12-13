"""Omzetscript: oud klantenbestand (1 tabblad, 252 kolommen) -> gestructureerde data.
Gebruik: from omzetten import convert; data = convert('oud-bestand.xlsx')
"""
import re
import openpyxl
from datetime import date
from collections import OrderedDict, Counter

# ---------- hulpfuncties (zuiver, module-niveau) ----------

def s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()

KLEIN = {"aan", "de", "den", "der", "het", "op", "van", "in", "bij", "en", "ter", "te", "a/d"}

def plaatsnaam(p):
    p = s(p)
    if not p:
        return ""
    if p != p.upper() and p != p.lower():
        return p  # al netjes geschreven
    woorden = re.split(r"(\s+|-)", p.lower())
    out = []
    for i, w in enumerate(woorden):
        if w in KLEIN and i > 0:
            out.append(w)
        elif w.startswith("'s") or w.startswith("'t"):
            out.append(w[:2] + w[2:].capitalize())
        else:
            out.append(w[:1].upper() + w[1:])
    return re.sub(r"\s*-\s*", "-", "".join(out)) if " - " in p else "".join(out)

def postcode(pc):
    raw = s(pc).upper()
    if not raw:
        return "", "Nederland", False
    m = re.fullmatch(r"(\d{4})\s*([A-Z]{2})", raw)
    if m:
        return f"{m.group(1)} {m.group(2)}", "Nederland", True
    m = re.fullmatch(r"(?:B)?\s*-?\s*(\d{4})", raw)
    if m:
        return m.group(1), "België", True
    return raw, "Nederland", False

NET3 = {"010", "013", "015", "020", "023", "024", "026", "030", "033", "035", "036", "038", "040", "043", "045", "046", "050",
        "053", "055", "058", "070", "071", "072", "073", "074", "075", "076", "077", "078", "079"}

def nummers(tekst, land="Nederland"):
    """Haal telefoonnummers uit een cel; geeft lijst (genormaliseerd, ok)."""
    t = s(tekst)
    if not t:
        return []
    t = re.sub(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", " ", t)  # e-mail eruit
    delen = re.split(r"\s*(?:[;,/]|\ben\b)\s*", t)
    res = []
    for d in delen:
        digits = re.sub(r"\D", "", d)
        if len(digits) < 6:
            continue
        res.append(telnorm(digits, land))
    return res

def telnorm(d, land="Nederland"):
    if land == "België" and not d.startswith("32") and not d.startswith("00"):
        return ("+32 " + d.lstrip("0"), len(d.lstrip("0")) in (8, 9))
    if d.startswith("0032") or (d.startswith("32") and len(d) == 10):
        d = d[2:] if d.startswith("32") else d[4:]
        return ("+32 " + d.lstrip("0"), True)
    if d.startswith("0031"):
        d = "0" + d[4:]
    if len(d) == 9 and not d.startswith("0"):
        if d.startswith("4"):          # Belgisch mobiel zonder 0
            return ("+32 " + d, True)
        d = "0" + d                    # voorloopnul vergeten (Excel haalt die weg)
    if len(d) == 10 and d.startswith("06"):
        return (f"06-{d[2:]}", True)
    if len(d) == 10 and d.startswith("0"):
        k = 3 if d[:3] in NET3 else 4
        return (f"{d[:k]}-{d[k:]}", True)
    return (d, False)

EMAIL = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
ALGEMEEN = {"info", "mail", "post", "contact", "communicatie", "administratie", "verkoop", "office", "receptie", "algemeen"}

def emails(tekst):
    return [e.lower() for e in EMAIL.findall(s(tekst))]

RECHTSVORM = [(r"\bmts\.?", "Maatschap"), (r"\bv\.?o\.?f\.?", "VOF"), (r"\bb\.?v\.?(?=\W|$)", "B.V."), (r"\bstg\.?", "Stichting"),
              (r"\bu\.a\.?", "Coöperatie"), (r"\bn\.v\.?", "Overig"), (r"\bfa\.", "Overig")]

def rechtsvorm(*teksten):
    for t in teksten:
        for pat, rv in RECHTSVORM:
            if re.search(pat, t, re.I):
                return rv
    return ""

TYPE = {"teler": "Teler", "plantenkweker": "Plantenkweker", "afzet": "Afzet", "toeleverancier": "Toeleverancier",
        "mechanisatie": "Mechanisatie", "advies": "Advies", "accountant": "Accountant", "bank": "Bank", "verzekering": "Verzekering",
        "onderwijs": "Onderwijs", "scholing": "Onderwijs", "uitzendbureau": "Uitzendbureau", "diensten": "Overig"}
GEWAS = {"pootaardappelen": "Pootaardappel", "pootaardappel": "Pootaardappel", "wortel": "Peen", "peen": "Peen", "peen!": "Peen",
         "aardbei": "Aardbei", "aardbeien": "Aardbei", "asperge": "Asperge", "bloemkool": "Bloemkool", "broccoli": "Broccoli",
         "witlof": "Witlof", "prei": "Prei", "kleine gewassen": "Kleine gewassen", "ijsbergsla": "IJsbergsla", "sluitkool": "Sluitkool",
         "spruiten": "Spruiten", "kool": "Kool", "ui": "Ui", "pioen": "Pioen", "kleine en nieuwe gewassen": "Kleine gewassen"}
LTO_ORG = {"zlto": "ZLTO", "lto noord": "LTO Noord", "lltb": "LLTB"}
MAAND = {"jan": 1, "feb": 2, "mrt": 3, "maart": 3, "apr": 4, "mei": 5, "jun": 6, "juni": 6, "jul": 7, "juli": 7, "aug": 8,
         "sep": 9, "sept": 9, "okt": 10, "nov": 11, "dec": 12}

def datum_uit(t):
    """Zoek een datum in de wijzigingskolom. Geeft (datum, initialen)."""
    t = s(t)
    m = re.match(r"^(\d{8}|\d{6})\s*([a-zA-Z]{2,4})?\b", t)
    if m:
        d = m.group(1)
        try:
            dt = date(int(d[:4]), int(d[4:6]), int(d[6:])) if len(d) == 8 else date(2000 + int(d[:2]), int(d[2:4]), int(d[4:]))
            return dt, (m.group(2) or "").upper()
        except ValueError:
            pass
    vond = re.findall(r"\b(" + "|".join(MAAND) + r")\.?\s*'?(\d{2}|\d{4})\b", t.lower())
    if vond:
        mnd, jr = vond[-1]
        jr = int(jr)
        jr = jr + 2000 if jr < 100 else jr
        return date(jr, MAAND[mnd], 1), ""
    return None, ""

GEEN_PERSOON = re.compile(r"^(de directie|directie|afd\.?.*|t\.?a\.?v\.?\s*(mediatheek|directie|administratie).*|leestafel|administratie)$", re.I)

def personen_uit(row):
    """Maak contactpersonen uit L (volledig) en M/N/O/P (gesplitst). Geeft lijst dicts + tav-tekst."""
    L, M, N, O, P = (s(row[i]) for i in (12, 13, 14, 15, 16))
    aanhef_m = {"man": "Dhr.", "vrouw": "Mevr."}.get(M.lower(), "")
    tav = ""
    if not L and not P:
        return [], tav
    if GEEN_PERSOON.match(L) or GEEN_PERSOON.match(f"{N} {P}".strip()):
        return [], (L or f"{N} {P}").strip()
    # meerdere personen in één cel?
    stukken = [x for x in re.split(r"\s*/\s*|\s+en\s+(?=[A-Z])", L) if x.strip()] if L else []
    lijst = []
    if P and len(stukken) <= 1 and not re.match(r"^[A-Z]\.", P.strip()):
        lijst.append({"Voornaam": N.rstrip() or None, "Tussenvoegsel": O.lower() or None, "Achternaam": P.strip()})
        if stukken:
            ah = aanhef_tekst(stukken[0])
            if ah and not aanhef_m:
                aanhef_m = ah
        lijst[0]["Aanhef"] = aanhef_m or None
        return lijst, tav
    for st in stukken or [f"{N} {O} {P}"]:
        ah = aanhef_tekst(st)
        st = re.sub(r"^(t\.?a\.?v\.?|mevrouw|mevr\.?|mw\.?|de heer|dhr\.?)\s+", "", st.strip(), flags=re.I)
        st = re.sub(r"\(.*?\)", "", st).strip()
        m = re.match(r"^((?:[A-Z]\.\s*)+)?\s*([A-Z][a-zé]+(?=\s))?\s*((?:van|de|der|den|het|ter|te|in 't|op)\s+(?:(?:van|de|der|den|het)\s+)*)?(.+)$", st)
        if not m:
            continue
        vl, vn, tv, ach = m.groups()
        if ach.lstrip().startswith("-") and vn:
            ach = vn + "-" + ach.lstrip("- ").strip(); vn = None
        voor = (vl or "").replace(" ", "") or vn or None
        if vl and vn:
            voor = vn
        lijst.append({"Voornaam": voor, "Tussenvoegsel": (tv or "").strip().lower() or None, "Achternaam": ach.strip(),
                      "Aanhef": ah or (aanhef_m if len(stukken) <= 1 else None) or None})
    return lijst, tav

def aanhef_tekst(t):
    t = t.lower().strip()
    if re.match(r"^(mevr|mevrouw|mw)\b", t):
        return "Mevr."
    if re.match(r"^(dhr|de heer)\b", t):
        return "Dhr."
    return ""

def _samen(rows, keyf, merge):
    d = OrderedDict()
    for x in rows:
        d.setdefault(keyf(x), []).append(x)
    return [merge(v) for v in d.values()]

def _opm(v, i):
    parts = []
    for x in v:
        for q in re.split(r"\s*;\s*", x[i] or ""):
            if q and q not in parts:
                parts.append(q)
    return "; ".join(parts)


# ---------- conversie ----------

def convert(input_path):
    """Lees het oude klantenbestand en geef een dict met alle geconverteerde data."""
    _wb = openpyxl.load_workbook(input_path, data_only=True)
    # Zoek het tabblad met de oude kopregel (kolom C = klantnummer, kolom H = Naam), ook als een ander tabblad actief is.
    _ws, KOP = None, None
    _info = ", ".join(f"{w.title} ({w.max_column} kolommen)" for w in _wb.worksheets)
    for _kand in _wb.worksheets:
        for _r in range(1, 6):
            if str(_kand.cell(_r, 3).value or "").strip().lower() == "klantnummer" and str(_kand.cell(_r, 8).value or "").strip().lower() == "naam":
                _ws, KOP = _kand, _r
                break
        if _ws:
            break
    if _ws is None:
        raise ValueError("Geen tabblad gevonden met 'klantnummer' in kolom C en 'Naam' in kolom H (in de eerste 5 rijen).\n"
                         "Gebruik je het OUDE klantenbestand? Tabbladen in dit bestand: " +
                         _info +
                         "\nZijn er kolommen verwijderd of verschoven? Het script verwacht de originele kolomvolgorde.")
    print(f"Tabblad '{_ws.title}' gebruikt, kopregel in rij {KOP}.")

    big_bedrijven, big_personen, big_cm, big_gw, big_acts, big_archief = [], [], [], [], [], []
    nakijken = []          # (klantnummer, bedrijfsnaam, oude rij(en), onderwerp, toelichting)
    stats = Counter()

    # ---------- koppen (rij 1 groepen doorvullen, rij 2 subkop) ----------
    NC = max(_ws.max_column, 40)
    groep, sub = {}, {}
    _g = ""
    for c in range(1, NC + 1):
        v = s(_ws.cell(KOP - 1, c).value if KOP > 1 else None)
        if v:
            _g = v
        groep[c] = _g if c >= 34 else ""
        sub[c] = s(_ws.cell(KOP, c).value)

    # ---------- stap 1: rijen inlezen en groeperen per bedrijf ----------
    rijen = []
    for r in range(KOP + 1, _ws.max_row + 1):
        row = [None] + [_ws.cell(r, c).value for c in range(1, NC + 1)]
        if not any(s(v) for v in row[1:]):
            continue
        rijen.append((r, row))
    stats["rijen"] = len(rijen)

    def sleutel(row):
        naam = re.sub(r"[^a-z0-9]", "", (s(row[7]) + s(row[8])).lower())
        pc, _, _ = postcode(row[23])
        return (naam, pc.replace(" ", ""))

    groepen = OrderedDict()
    for r, row in rijen:
        groepen.setdefault(sleutel(row), []).append((r, row))

    # naam -> klantnummers (om mogelijke dubbele bedrijven te melden)
    naam_nrs = {}
    nr = 1000
    for key, leden in groepen.items():
        nr += 1
        r0, row = leden[0]
        oude_rijen = ", ".join(str(x[0]) for x in leden)
        G, H = s(row[7]), s(row[8])
        rv = rechtsvorm(G, H)
        prefix = re.sub(r"(?i)\b(mts\.?|v\.?o\.?f\.?|stg\.?|fa\.)\s*", "", G).strip()
        if prefix and H.lower().startswith(prefix.lower()):
            prefix = ""
        if prefix and re.search(r"(?i)\b(b\.?v\.?|v\.?o\.?f\.?)(\W|$)", H):
            prefix = re.sub(r"^(?:[A-Z]\.\s*)+", "", prefix).strip()
        naam = (prefix + " " + H).strip() if prefix else H
        if not naam:
            naam = "(naam onbekend)"
        def meld(onderwerp, tekst, _nr=nr, _naam=naam, _oude=oude_rijen):
            nakijken.append((_nr, _naam, _oude, onderwerp, tekst))
        pc, land, pc_ok = postcode(row[23])
        plaats_raw = s(row[24]) or s(row[9])
        if re.search(r"\(belgi[eë]\)", plaats_raw, re.I):
            land = "België"
            plaats_raw = re.sub(r"\s*\(belgi[eë]\)", "", plaats_raw, flags=re.I)
        plaats = plaatsnaam(plaats_raw)
        b = {"Klantnummer": nr, "Bedrijfsnaam": naam, "Rechtsvorm": rv or None, "Land": land, "Plaats": plaats or None,
             "Postcode": pc or None, "Adres": s(row[20]) or None}
        opm = []
        if not pc_ok and pc:
            meld("Postcode", f"Postcode '{pc}' heeft geen geldige vorm.")
        if s(row[9]) and s(row[24]) and plaatsnaam(row[9]).lower() != plaats.lower():
            opm.append(f"Plaats in oude kolom I: {plaatsnaam(row[9])}")
        if re.match(r"(?i)postbus", s(row[20])):
            meld("Postbus", "Adres is een postbus. Bezoekadres aanvullen als dat nodig is.")
        # type, gewas
        typ = TYPE.get(s(row[6]).lower(), "")
        if s(row[6]) and not typ:
            typ = "Overig"; opm.append(f"Oud type: {s(row[6])}")
        if s(row[6]).lower() == "diensten":
            opm.append("Oud type: Diensten")
        b["Type"] = typ or None
        if not typ:
            meld("Type", "Geen type ingevuld.")
        gewassen = OrderedDict()
        for _, rw in leden:
            g = GEWAS.get(s(rw[5]).lower())
            if g:
                gewassen.setdefault(g, [None, None, ""])
            elif s(rw[5]):
                gewassen.setdefault("Divers", [None, None, f"oud: {s(rw[5])}"])
        b["Hoofdgewas"] = next(iter(gewassen), None)
        # oude klantnummers, LTO
        oud_nr = []
        for _, rw in leden:
            k = s(rw[3])
            if k and k not in ("0", "99999999") and k not in oud_nr:
                oud_nr.append(k)
            if k == "99999999":
                stats["nr99999999"] += 1
        b["Oud klantnummer"] = ", ".join(oud_nr) or None
        lto_nr = s(row[4]) if s(row[4]) not in ("", "0") else ""
        lto_z, aa = s(row[26]), s(row[27])
        if lto_z.isdigit():
            lto_nr = lto_nr or lto_z; lto_z = ""
        b["LTO-nummer"] = lto_nr or None
        b["LTO-afdeling"] = lto_z or None
        if aa.lower() in LTO_ORG:
            b["LTO-organisatie"] = LTO_ORG[aa.lower()]
        elif aa.lower() in ("toeleverancier", "relatie vollegrond", "relatie financiele administratie"):
            opm.append(f"Relatie: {aa}")
        elif aa:
            if not b["LTO-afdeling"]:
                b["LTO-afdeling"] = aa
            else:
                opm.append(f"Oud 'Intern contactpers': {aa}")
        b["Intern contact"] = s(row[28]).upper() or None
        afz = s(row[29])
        if afz.lower() == "digitaal":
            b["Verzendwijze"] = "Digitaal"
        elif afz in ("101", "500"):
            opm.append(f"Afzetcode {afz}")
            stats["afzetcode"] += 1
        elif afz:
            opm.append(f"Afzet: {afz}")
        if s(row[30]):
            opm.append(f"Afzetkanaal: {s(row[30])}")
        if s(row[31]):
            opm.append(f"Abonnee: {s(row[31])}")
        if s(row[32]):
            opm.append(f"Historie: {s(row[32])}")
        b["Bron"] = s(row[33]) or None
        # KvK of rekeningnummer
        kvk = s(row[25])
        if kvk:
            if re.match(r"(?i)^nl\d{2}\s*[a-z]{4}", kvk):
                stats["rekeningnummers_weggelaten"] += 1
                meld("Rekeningnummer", "In de kolom KVK stond een rekeningnummer. Dat is bewust NIET overgenomen (AVG).")
            else:
                b["KvK-nummer"] = kvk
        # wijzigingsnotities -> status, laatst gewijzigd
        status = "Actief"
        for _, rw in leden:
            A_, B_ = s(rw[1]), s(rw[2])
            t = f"{A_} {B_}".lower()
            dt, wie = datum_uit(A_)
            if dt and (not b.get("Laatst gewijzigd") or dt > b["Laatst gewijzigd"]):
                b["Laatst gewijzigd"], b["Gewijzigd door"] = dt, wie or None
            postbus_nu = re.match(r"(?i)postbus", s(rw[20]))
            if re.search(r"opgeheven|verdwen", t) and "postbus" not in t:
                status = "Opgeheven"
            elif status == "Actief" and (re.search(r"retour|onjuist adres|niet op dit adres", t) or ("postbus" in t and postbus_nu)):
                status = "Adres onjuist"
            elif status == "Actief" and re.search(r"\bopzeg", t):
                status = "Gestopt"
            if re.search(r"uit dienst|vertrokken|vervangt|vervangen", t):
                meld("Contactpersonen", "Oude notitie zegt dat iemand vertrokken of vervangen is. Status contactpersoon controleren.")
            if A_ or B_:
                opm.append("Oude notitie: " + " / ".join(x for x in (A_, B_) if x))
        b["Status"] = status
        if status != "Actief":
            meld("Status", f"Status '{status}' is afgeleid uit de oude notitie. Controleren.")
        # telefoon bedrijf (K, anders J), algemeen e-mail
        tel_k = nummers(row[11], land)
        tel_j = nummers(row[10], land)
        for _, rw in leden[1:]:
            tel_k += [t for t in nummers(rw[11], land) if t not in tel_k]
        if tel_k:
            b["Telefoon"] = tel_k[0][0]
            if not tel_k[0][1]:
                meld("Telefoon", f"Telefoonnummer '{tel_k[0][0]}' heeft een vreemde lengte (netnummer kwijt?).")
            if len(tel_k) > 1:
                opm.append("Ander nummer: " + ", ".join(t for t, _ in tel_k[1:]))
        elif tel_j:
            b["Telefoon"] = tel_j[0][0]
            meld("Telefoon", "Nummer komt uit de oude kolom Fax (er stond geen ander nummer). Controleren of het geen faxnummer is.")
        if s(row[10]):
            stats["fax_weggelaten"] += 1
        # personen
        gezien = set()
        pers_bedrijf = []
        mails_vrij = []
        for _, rw in leden:
            lijst, tav = personen_uit(rw)
            if tav:
                opm.append(f"T.a.v.: {tav}")
            mob = nummers(rw[17], land)
            direct = nummers(rw[18], land)
            if not mob and direct and direct[0][0].startswith("06-"):
                mob, direct = direct[:1], direct[1:]
            ml = emails(rw[19]) + [e for e in emails(rw[18]) if e not in emails(rw[19])]
            if s(rw[19]) and not emails(rw[19]):
                meld("E-mail", f"E-mailadres '{s(rw[19])}' is ongeldig en niet overgenomen.")
            if not s(rw[19]) and s(rw[18]) and emails(rw[18]):
                pass
            if s(rw[18]) and re.search(r"[A-Za-z]{3,}", re.sub(EMAIL, "", s(rw[18]))) and not emails(rw[18]):
                meld("Telefoon", f"Tekst in de kolom 'Telefoon contact' niet herkend: '{s(rw[18])}'.")
            alg = [e for e in ml if e.split("@")[0] in ALGEMEEN]
            prs = [e for e in ml if e not in alg]
            if not lijst:
                mails_vrij += ml
                if mob or direct:
                    opm.append("Nummer zonder persoon: " + ", ".join(t for t, _ in mob + direct))
                continue
            mails_vrij += alg
            for i, p in enumerate(lijst):
                k = (p["Achternaam"] or "").lower(), (p["Voornaam"] or "").lower()[:1]
                if k in gezien:
                    continue
                gezien.add(k)
                p.update({"Klantnummer": nr, "Status": "Actief"})
                if i < len(mob):
                    p["Mobiel"] = mob[i][0]
                if i < len(direct):
                    p["Telefoon direct"] = direct[i][0]
                for veld in ("Mobiel", "Telefoon direct"):
                    if p.get(veld) and not any(ok for n_, ok in mob + direct if n_ == p[veld]):
                        meld("Telefoon", f"{veld} '{p[veld]}' heeft een vreemde lengte (cijfer kwijt?).")
                pers_bedrijf.append(p)
            # e-mail koppelen: eerst op achternaam in het adres, dan op volgorde (alleen adressen zonder andere naam)
            nieuw = pers_bedrijf[-len(lijst):] if lijst else []
            over = []
            for e in prs:
                lokaal = e.split("@")[0].replace("-", "")
                hit = [p for p in nieuw if not p.get("E-mail") and len(re.sub(r"\W", "", p["Achternaam"].lower())) > 2
                       and re.sub(r"\W", "", p["Achternaam"].lower()) in lokaal]
                if hit:
                    hit[0]["E-mail"] = e
                else:
                    over.append(e)
            for e in over:
                vrij = [p for p in nieuw if not p.get("E-mail")]
                if vrij and "." not in e.split("@")[0]:
                    vrij[0]["E-mail"] = e
                else:
                    mails_vrij.append(e)
                    if vrij:
                        meld("E-mail", f"E-mailadres '{e}' lijkt van iemand anders dan de contactpersoon. Bij het bedrijf gezet; controleren.")
            if len(mob) > len(lijst):
                pers_bedrijf[-1]["Opmerkingen"] = "Tweede mobiel: " + ", ".join(t for t, _ in mob[len(lijst):])
            if len(lijst) > 1:
                meld("Contactpersonen", f"In één cel stonden {len(lijst)} personen; gesplitst. Controleren of nummers/e-mail bij de juiste persoon staan.")
        for i, p in enumerate(pers_bedrijf):
            p["Hoofdcontact"] = "Ja" if i == 0 else "Nee"
            if p.get("Tussenvoegsel") and p["Achternaam"].lower().startswith(p["Tussenvoegsel"] + " "):
                p["Achternaam"] = p["Achternaam"][len(p["Tussenvoegsel"]) + 1:]
        big_personen.extend(pers_bedrijf)
        mails_vrij = list(OrderedDict.fromkeys(mails_vrij))
        if mails_vrij:
            b["E-mail algemeen"] = mails_vrij[0]
            if len(mails_vrij) > 1:
                opm.append("Andere e-mail: " + ", ".join(mails_vrij[1:]))
        if not b.get("Telefoon") and not any(p.get("Mobiel") or p.get("E-mail") or p.get("Telefoon direct") for p in pers_bedrijf) and not b.get("E-mail algemeen"):
            stats["onbereikbaar"] += 1
        if len(leden) > 1:
            meld("Samengevoegd", f"{len(leden)} oude rijen met dezelfde naam en postcode zijn samengevoegd tot één bedrijf.")
        # overige kolommen AH..: gewassen / activiteiten / archief
        for _, rw in leden:
            for c in range(34, NC + 1):
                v = s(rw[c])
                if not v:
                    continue
                gr, sb = groep[c], sub[c]
                grl = gr.lower()
                stats["oude_cellen_rest"] += 1
                g = GEWAS.get(grl) or ("Kleine gewassen" if grl.startswith("kleine en nieuwe") else None)
                if g:
                    e = gewassen.setdefault(g, [None, None, ""])
                    if re.fullmatch(r"\d+([.,]\d+)?", v) and sb.lower().startswith("areaal"):
                        e[0] = float(v.replace(",", "."))
                    elif re.search(r"glas|belicht", v, re.I):
                        e[1] = "Glas"; e[2] = (e[2] + " " + v).strip()
                    elif v.lower() not in ("ja", "x"):
                        e[2] = (e[2] + f" {sb}: {v}").strip()
                    if sb.lower().startswith("basis"):
                        big_acts.append((nr, "Lidmaatschap/pakket", f"Basispakket {g.lower()}", None, None, "Lid",
                                         "uit oud bestand, controleren of dit nog loopt" + ("" if v.lower() in ("ja", "x") else f" (oud: {v})")))
                    continue
                jaar = re.search(r"\b(20\d{2})\b", gr)
                jaar = int(jaar.group(1)) if jaar else None
                rol = "Potentieel" if re.search(r"pot", v + sb, re.I) else ("Standhouder" if "standhouder" in sb.lower() else
                      "Adverteerder" if "adverteerder" in sb.lower() else "Sponsor" if "sponsor" in sb.lower() else
                      "Uitgenodigd" if "uitn" in sb.lower() else "Deelnemer")
                if grl.startswith("werving"):
                    big_archief.append((nr, naam, "Werving", gr, None, "Potentieel", f"{sb}: {v}" if sb else v))
                elif re.search(r"v/?d grond|van de grond|chain magazine|gbm abo", grl):
                    stop = re.search(r"stop\s*(\d{2})(\d{2})(\d{4})", v)
                    einde = date(int(stop.group(3)), int(stop.group(2)), int(stop.group(1))) if stop else None
                    rol_a = "Potentieel" if rol == "Potentieel" else "Abonnee"
                    big_acts.append((nr, "Vakblad/abonnement", gr, None, einde, rol_a,
                                     "uit oud bestand, controleren of dit nog loopt" + ("" if v.lower() in ("ja", "x") else f"; oud: {sb} = {v}")))
                elif re.search(r"basiscontributie|basisabonnement|top pakket", v.lower() + " " + grl):
                    big_acts.append((nr, "Lidmaatschap/pakket", v if len(v) > 3 else gr, None, None, "Lid", "uit oud bestand, controleren"))
                else:
                    soort = ("Factuur" if grl.startswith("factuur") else "Spuitlicentie" if "spuitlicentie" in grl else
                             "Klantenkaart" if "klantenkaart" in grl else "Mailing" if re.search(r"mailing|verzendlijst|adres voor", grl) else
                             "Werkgroep" if re.search(r"groep|werkgroep|studieclub|studeiclub", grl) else "Evenement")
                    if soort in ("Factuur", "Klantenkaart", "Mailing", "Spuitlicentie") and rol != "Potentieel":
                        rol = ""
                    big_archief.append((nr, naam, soort, gr, jaar, rol, f"{sb}: {v}" if sb else v))
        for g, (ar, teelt, o) in gewassen.items():
            big_gw.append((nr, g, ar, teelt or "Vollegrond", o.strip()))
        b["Opmerkingen"] = "; ".join(OrderedDict.fromkeys(opm)) or None
        if not pers_bedrijf:
            stats["zonder_persoon"] += 1
        big_bedrijven.append(b)
        naam_nrs.setdefault(re.sub(r"[^a-z0-9]", "", naam.lower()), []).append(nr)

    # mogelijke dubbele bedrijven (zelfde naam, ander adres)
    bnaam = {b["Klantnummer"]: b["Bedrijfsnaam"] for b in big_bedrijven}
    for k, nrs in naam_nrs.items():
        if len(nrs) > 1:
            for n_ in nrs:
                nakijken.append((n_, bnaam[n_], "", "Mogelijk dubbel",
                                 "Zelfde naam als klantnummer(s) " + ", ".join(str(x) for x in nrs if x != n_) +
                                 " maar ander adres. Vestiging, verhuizing of dubbele invoer? Samenvoegen of laten staan."))
    oud = {}
    for b in big_bedrijven:
        for k in (b.get("Oud klantnummer") or "").split(", "):
            if k:
                oud.setdefault(re.sub(r"[a-z]$", "", k.lower()), []).append(b["Klantnummer"])
    for k, nrs in oud.items():
        if len(set(nrs)) > 1 and len({re.sub(r"[^a-z0-9]", "", bnaam[x].lower()) for x in nrs}) > 1:
            for n_ in nrs:
                nakijken.append((n_, bnaam[n_], "", "Zelfde oud klantnummer",
                                 f"Oud klantnummer {k} hoort ook bij klantnummer(s) " + ", ".join(str(x) for x in nrs if x != n_) + ". Zelfde bedrijf?"))
    # per bedrijf één regel per activiteit (oude kolomparen zoals 'div' + 'Klant' samenvoegen)
    big_acts = _samen(big_acts, lambda x: (x[0], x[1], x[2]),
                      lambda v: (v[0][0], v[0][1], v[0][2], None, next((x[4] for x in v if x[4]), None),
                                 "Abonnee" if any(x[5] == "Abonnee" for x in v) else v[0][5], _opm(v, 6)))
    big_archief = _samen(big_archief, lambda x: (x[0], x[2], x[3]),
                         lambda v: (v[0][0], v[0][1], v[0][2], v[0][3], v[0][4],
                                    "Potentieel" if all(x[5] == "Potentieel" for x in v) else next((x[5] for x in v if x[5] not in ("Potentieel", "")), ""), _opm(v, 6)))
    stats["bedrijven"] = len(big_bedrijven)
    stats["personen"] = len(big_personen)
    stats["gewassen"] = len(big_gw)
    stats["activiteiten"] = len(big_acts)
    stats["archief"] = len(big_archief)
    stats["nakijkpunten"] = len(nakijken)
    nakijken.sort(key=lambda x: (x[0], x[3]))
    print(dict(stats))
    if not big_cm:
        big_cm = [()]   # Excel-tabel moet minstens één (lege) rij hebben; de knoppen vullen die eerst

    return {
        "bedrijven": big_bedrijven,
        "personen": big_personen,
        "contactmomenten": big_cm,
        "gewassen": big_gw,
        "activiteiten": big_acts,
        "archief": big_archief,
        "nakijken": nakijken,
        "stats": dict(stats),
    }
