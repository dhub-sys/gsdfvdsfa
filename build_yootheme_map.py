#!/usr/bin/env python3
"""Excel συνεργατών -> στοιχείο Map για YOOtheme Pro (αρχείο .json για Upload στη Library του Builder).

Χρήση:  python3 build_yootheme_map.py synergates.xlsx out/
Συντεταγμένες: Google Places API (New). Το κλειδί είτε στο GOOGLE_API_KEY,
είτε το προσθέτει το network proxy (header X-Goog-Api-Key).

Για κάθε συνεργάτη: 1) αναζήτηση επιχείρησης (επωνυμία+διεύθυνση+πόλη), 2) μόνο διεύθυνση,
3) κέντρο πόλης. Κάθε αποτέλεσμα πρέπει να πέφτει κοντά στην πόλη του Excel.
Αν η στήλη «Χάρτης Google» έχει "lat,lng", χρησιμοποιείται αυτούσια (χειροκίνητη διόρθωση).

Έξοδος:
  out/yootheme-partners-layout-el.json -> YOOtheme Builder: Library → My Layouts → Upload (ελληνικά)
  out/yootheme-partners-layout-en.json -> το ίδιο, στα αγγλικά (στήλες (EN) του Excel ή μεταγραφή ΕΛΟΤ)
  out/partners-search-map-el.html      -> χάρτης Leaflet με αναζήτηση: YOOtheme Builder → στοιχείο HTML → επικόλληση
  out/partners-search-map-en.html      -> το ίδιο στα αγγλικά
  out/synergates-geocoded.xlsx     -> το Excel με Lat/Lng και στήλη «Έλεγχος» (ΕΛΕΓΞΤΕ = προσεγγιστικό)
"""
import html, json, math, os, re, sys, time, unicodedata, urllib.request, urllib.error
import openpyxl

KEY = os.environ.get("GOOGLE_API_KEY", "proxy")
URL = "https://places.googleapis.com/v1/places:searchText"
FIELDS = "places.displayName,places.formattedAddress,places.location"

def norm(s):
    s = unicodedata.normalize("NFD", str(s or "")).upper()
    return "".join(c for c in s if unicodedata.category(c) != "Mn").strip()

def km(a, b):
    la1, lo1, la2, lo2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((la2-la1)/2)**2 + math.cos(la1)*math.cos(la2)*math.sin((lo2-lo1)/2)**2
    return 12742 * math.asin(math.sqrt(h))


# --- Έλεγχος ότι το αποτέλεσμα του Google είναι πράγματι ο συνεργάτης -----------------
_GR = [("ΕΥ","ev"),("ΑΥ","av"),("ΜΠ","b"),("ΝΤ","d"),("ΓΚ","g"),("ΓΓ","g"),("ΟΥ","u"),("ΑΙ","e"),("ΕΙ","i"),("ΟΙ","i"),("ΥΙ","i"),
       ("ΘΘ","th"),("Θ","th"),("Χ","ch"),("Ψ","ps"),("Ξ","x"),("Α","a"),("Β","v"),("Γ","g"),("Δ","d"),("Ε","e"),
       ("Ζ","z"),("Η","i"),("Ι","i"),("Κ","k"),("Λ","l"),("Μ","m"),("Ν","n"),("Ο","o"),("Π","p"),("Ρ","r"),
       ("Σ","s"),("Σ","s"),("Τ","t"),("Υ","i"),("Φ","f"),("Ω","o")]
_NAME_STOP = ("kai","sia","oe","ee","ike","ae","epe","monopros","etair","anonim","afoi","iii","ii","group","grup",
              "idravl","ydravl","therm","klima","clima","idi","eidi","igiin","empor","techn","texn","ipires",
              "michan","mixan","katask","kentr","energ","ilektr","electr","shop","pro","service","servis")
_FIRST_NAMES = ("georg","ioan","giann","konst","kost","nikol","dimit","vasil","panag","panai","chris","andre",
                "spiri","emman","manol","anton","athan","thano","theod","micha","stavr","evag","eleft","ilia","petr",
                "sotir","apost","sofi","mari","zoi","agel","kiria","alex","stef","stil","stel","fot","char","kosm",
                "evan","mich","leon","kasi","athin","ermi","klean","efthi","efti","evthi","evti","sava","pavl","gerasim")
_STREET_STOP = ("leof","odos","chlm","klm","thes","plat","agi","agio","agia","nea","neo","par","parodos","anonim")

def tr(s):
    s = norm(s)
    for a, b in _GR:
        s = s.replace(a, b)
    s = s.lower().replace("y", "i").replace("ph", "f").replace("w", "v").replace("c", "k").replace("kh", "ch")
    s = re.sub(r"(.)\1+", r"\1", s)            # διπλά γράμματα -> ένα
    return s

def toks(s, stop, minlen):
    out = set()
    for w in re.findall(r"[a-z]+", tr(s)):
        if len(w) >= minlen and not any(w.startswith(x) for x in stop):
            out.add(w[:5])
    return out

def nums(s):
    return set(re.findall(r"(?<![\d])(\d{1,4})(?![\d]|ο|η|ος)", str(s or "")))

def name_ok(excel_name, google_name):
    """Κάποια λέξη του ονόματος (όχι κοινό μικρό όνομα/γενική λέξη) υπάρχει στο όνομα του Google,
    και σε λατινικά/κολλημένη (ΒΛΑΜΗΣ -> ElectroVlamis)."""
    g = "".join(re.findall(r"[a-z]+", tr(google_name)))
    mine = toks(excel_name, _NAME_STOP + _FIRST_NAMES, 4)
    return any(t in g for t in mine)

def street_ok(excel_addr, google_addr, need_number=True):
    if re.search(r"χλμ|χιλ", str(excel_addr), re.I):
        return False          # «28ο χλμ …»: ο δρόμος μόνος του δεν λέει πού ακριβώς
    st = toks(excel_addr, _STREET_STOP, 4)
    if not st or not (st & toks(google_addr, _STREET_STOP, 4)):
        return False
    n = nums(excel_addr)
    return (not n) or bool(n & nums(google_addr)) if need_number else True

# --- Αγγλικά ---------------------------------------------------------------------------
NOMOS_EN = {
    "Αττική": "Attica", "Δωδεκάνησα": "Dodecanese", "Ηλεία": "Elis", "Κυκλάδες": "Cyclades", "Βοιωτία": "Boeotia",
    "Εύβοια": "Euboea", "Αιτωλοακαρνανία": "Aetolia-Acarnania", "Ηράκλειο": "Heraklion", "Λέσβος": "Lesbos",
    "Μαγνησία": "Magnesia", "Αρκαδία": "Arcadia", "Θεσσαλονίκη": "Thessaloniki", "Ιωάννινα": "Ioannina",
    "Καρδίτσα": "Karditsa", "Κοζάνη": "Kozani", "Λασίθι": "Lasithi", "Μεσσηνία": "Messinia", "Σάμος": "Samos",
    "Τρίκαλα": "Trikala", "Φωκίδα": "Phocis", "Χανιά": "Chania", "Άρτα": "Arta", "Αχαΐα": "Achaea",
    "Δράμα": "Drama", "Θεσπρωτία": "Thesprotia", "Καβάλα": "Kavala", "Κορινθία": "Corinthia",
    "Λακωνία": "Laconia", "Πρέβεζα": "Preveza", "Ρέθυμνο": "Rethymno", "Φθιώτιδα": "Phthiotis", "Χίος": "Chios",
    "Λάρισα": "Larissa", "Πιερία": "Pieria", "Ημαθία": "Imathia", "Πέλλα": "Pella", "Σέρρες": "Serres",
    "Κιλκίς": "Kilkis", "Χαλκιδική": "Chalkidiki", "Έβρος": "Evros", "Ξάνθη": "Xanthi", "Ροδόπη": "Rhodope",
    "Φλώρινα": "Florina", "Καστοριά": "Kastoria", "Γρεβενά": "Grevena", "Κέρκυρα": "Corfu", "Λευκάδα": "Lefkada",
    "Κεφαλληνία": "Kefalonia", "Ζάκυνθος": "Zakynthos", "Αργολίδα": "Argolis", "Ευρυτανία": "Evrytania",
}
CITY_EN = {"Ηράκλειο": "Heraklion", "Ρέθυμνο": "Rethymno", "Μυτιληνιοί": "Mytilinioi", "Χαλκίδα": "Chalkida",
           "Αιγάλεω": "Aigaleo", "Ελευσίνα": "Elefsina", "Χαϊδάρι": "Chaidari", "Σαλαμίνα": "Salamina",
           "Αλμυρός": "Almyros", "Καλαμπάκα": "Kalambaka", "Θήβα": "Thiva", "Κόρινθος": "Korinthos"}
COUNTRY_EN = {"Ελλάδα": "Greece", "Αλβανία": "Albania", "Κύπρος": "Cyprus"}
_ELOT = [("ΑΥ", "AV"), ("ΕΥ", "EV"), ("ΟΥ", "OU"), ("ΜΠ", "MP"), ("ΝΤ", "NT"), ("ΓΚ", "GK"), ("ΓΓ", "NG"),
         ("ΓΧ", "NCH"), ("ΓΞ", "NX"), ("ΑΙ", "AI"), ("ΕΙ", "EI"), ("ΟΙ", "OI"), ("ΥΙ", "YI"),
         ("Α", "A"), ("Β", "V"), ("Γ", "G"), ("Δ", "D"), ("Ε", "E"), ("Ζ", "Z"), ("Η", "I"), ("Θ", "TH"),
         ("Ι", "I"), ("Κ", "K"), ("Λ", "L"), ("Μ", "M"), ("Ν", "N"), ("Ξ", "X"), ("Ο", "O"), ("Π", "P"),
         ("Ρ", "R"), ("Σ", "S"), ("Τ", "T"), ("Υ", "Y"), ("Φ", "F"), ("Χ", "CH"), ("Ψ", "PS"), ("Ω", "O")]
_ABBR_EN = [(r"\bΛεωφ(όρος|\.)?", "Leof."), (r"\bχλμ\.?", "km"), (r"\bΘέση\b", "Location"), (r"\bΟδός\b", "Odos"),
            (r"(\d+)(ο|η|ος)\b", r"\1")]

_COMPANY_EN = [(r"(\bΚΑΙ|&)\s*ΣΙΑ\b", "& CO"), (r"\b(ΑΝΩΝΥΜΗ\s+ΕΤΑΙΡΕΙΑ|Α\.?\s?Ε\.?)$", "S.A."), (r"\bΑΦΟΙ\b", "BROS"),
               (r"\bΥΙΟΙ\b", "SONS"), (r"\bΟΜΟΡΡΥΘΜΗ\s+ΕΤΑΙΡΕΙΑ\b", "O.E."), (r"\b(ΚΑΙ|KAI)\b", "&"), (r"\bΟ\s?Ε\b\.?", "O.E."), (r"\bΕ\s?Ε\b\.?", "E.E."),
               (r"\bΙ\s?Κ\s?Ε\b\.?", "I.K.E."), (r"\bΕΠΕ\b", "E.P.E."), (r"\bΜΟΝΟΠΡΟΣΩΠΗ\b", "")]

def company_en(name):
    n = str(name)
    for pat, rep in _COMPANY_EN:
        n = re.sub(pat, rep, n)
    return re.sub(r"\s+", " ", greeklish(n)).strip()

def greeklish(text, title_case=True):
    """ΕΛΟΤ 743: Πατησίων 270 -> Patision 270 (λατινικά μένουν ως έχουν)."""
    if not text:
        return ""
    t = str(text)
    for pat, rep in _ABBR_EN:
        t = re.sub(pat, rep, t, flags=re.I)
    def word(m):
        w = m.group(0)
        if not re.search("[Α-Ωα-ωΆ-Ώά-ώ]", w):
            return w
        up = norm(w)
        out = up
        for a, b in _ELOT:
            out = out.replace(a, b)
        if title_case and not w.isupper():
            return out.capitalize()
        return out if w.isupper() else out.capitalize()
    return re.sub(r"[^\W\d_]+", word, t)

city_en_cache = {}
def city_en(city, nomos, country):
    key = (city, nomos, country)
    if city in CITY_EN:
        return CITY_EN[city]
    if key not in city_en_cache:
        name = ""
        if city:
            region = "al" if norm(country) == norm("Αλβανία") else "gr"
            body = q(city, nomos, country)
            try:
                res = search_lang(body, region, "en")
                cand = res[0].get("displayName", {}).get("text", "") if res else ""
                # δεχόμαστε μόνο αν είναι λατινικά και μοιάζει με τη μεταγραφή
                if cand and not re.search("[Α-Ωα-ω]", cand) and tr(cand)[:3] in tr(city) + tr(greeklish(city)):
                    name = cand
            except SystemExit:
                pass
        city_en_cache[key] = name or greeklish(city)
    return city_en_cache[key]

def search_lang(text, region, lang):
    k = f"{lang}|{text}"
    if k in cache:
        return cache[k]
    body = json.dumps({"textQuery": text, "languageCode": lang, "regionCode": region, "maxResultCount": 1}).encode()
    req = urllib.request.Request(URL, data=body, headers={
        "Content-Type": "application/json", "X-Goog-Api-Key": KEY, "X-Goog-FieldMask": FIELDS})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            res = json.load(r).get("places", [])
    except urllib.error.HTTPError:
        res = []
    cache[k] = res
    return res

# --- YOOtheme ---------------------------------------------------------------------------
def make_item(p, lang):
    e = lambda s: html.escape(str(s))
    en = lang == "en"
    name = (p["name_en"] or company_en(p["name"])) if en else p["name"]
    city = (p["city_en"] or city_en(p["city"], p["nomos"], p["country"])) if en else p["city"]
    nomos = NOMOS_EN.get(p["nomos"], greeklish(p["nomos"])) if en else p["nomos"]
    addr = (p["addr_en"] or greeklish(p["addr"])) if en else p["addr"]
    note = (p["note_en"] or "") if en else p["note"]
    tels = [t.strip() for t in re.split(r"[,;/]", p["phone"]) if t.strip()]
    lines = [e(", ".join(x for x in [addr, f"{p['zip']} {city}".strip()] if x))]
    if tels:
        lines.append(", ".join(f'<a href="tel:{re.sub(r"[^0-9+]", "", t)}">{e(t)}</a>' for t in tels))
    if p["email"]:
        lines.append(f'<a href="mailto:{e(p["email"])}">{e(p["email"])}</a>')
    if p["web"]:
        href = p["web"] if p["web"].startswith("http") else "https://" + p["web"]
        lines.append(f'<a href="{e(href)}" target="_blank" rel="noopener">{e(p["web"])}</a>')
    if note:
        lines.append(f"<em>{e(note)}</em>")
    meta = city if city == nomos or not nomos else f"{city}, {nomos}"
    return {"type": "map_item", "props": {
        "location": f"{p['lat']:.6f},{p['lng']:.6f}",
        "title": name,
        "meta": meta,
        "content": "<br>".join(lines),
        "link": f"https://www.google.com/maps/dir/?api=1&destination={p['lat']:.6f},{p['lng']:.6f}",
    }}

TEXTS = {
    "el": {"placeholder": "Πόλη, περιοχή, Τ.Κ. ή όνομα…", "search": "Αναζήτηση", "near": "Κοντά μου",
           "partners": "συνεργάτες", "partner": "συνεργάτης", "directions": "Οδηγίες",
           "noneHint": "Κανένας συνεργάτης με αυτό το όνομα — πατήστε «Αναζήτηση» για τους πλησιέστερους.",
           "searching": "Αναζήτηση…", "nearestTo": "Πλησιέστεροι συνεργάτες σε: %s",
           "notFound": "Δεν βρέθηκε η τοποθεσία «%s».", "locating": "Εντοπισμός θέσης…",
           "noGeo": "Δεν ήταν δυνατός ο εντοπισμός της θέσης σας.", "yourLocation": "τη θέση σας",
           "twoFingers": "Χρησιμοποιήστε δύο δάχτυλα για να μετακινήσετε τον χάρτη", "mapTab": "Χάρτης",
           "listTab": "Λίστα"},
    "en": {"placeholder": "City, area, postcode or name…", "search": "Search", "near": "Near me",
           "partners": "partners", "partner": "partner", "directions": "Directions",
           "noneHint": "No partner matches — press “Search” to see the nearest ones.",
           "searching": "Searching…", "nearestTo": "Nearest partners to: %s",
           "notFound": "Location “%s” not found.", "locating": "Locating…",
           "noGeo": "Your location could not be determined.", "yourLocation": "your location",
           "twoFingers": "Use two fingers to move the map", "mapTab": "Map", "listTab": "List"},
}

def zip_of(p):
    if p["zip"]:
        return re.sub(r"\D", "", p["zip"])
    m = re.search(r"\b(\d{3}) ?(\d{2})\b(?!.*\b\d{3} ?\d{2}\b)", p["gaddr"])
    return (m.group(1) + m.group(2)) if m else ""

def write_html(lang, partners, outdir):
    data = []
    for p in partners:
        data.append({
            "lat": round(p["lat"], 6), "lng": round(p["lng"], 6),
            "n": p["name"], "ne": p["name_en"] or company_en(p["name"]),
            "c": p["city"], "ce": p["city_en"] or city_en(p["city"], p["nomos"], p["country"]),
            "r": p["nomos"], "re": NOMOS_EN.get(p["nomos"], greeklish(p["nomos"])),
            "a": p["addr"], "ae": p["addr_en"] or greeklish(p["addr"]),
            "z": zip_of(p), "p": p["phone"], "e": p["email"], "w": p["web"],
        })
    cfg = {"lang": lang, "t": TEXTS[lang], "partners": data, "nearestCount": 5, "countries": "gr,al"}
    tpl = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "partners-search-map.template.html"), encoding="utf-8").read()
    out = tpl.replace("/*__CONFIG__*/{}", json.dumps(cfg, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/"))
    open(os.path.join(outdir, f"partners-search-map-{lang}.html"), "w", encoding="utf-8").write(out)

def write_layout(lang, items, outdir):
    en = lang == "en"
    title = "Partners map" if en else "Χάρτης συνεργατών"
    element = {"name": title, "type": "map", "children": items, "props": {
        "clustering": True, "content_margin": "small", "content_style": "text-meta", "controls": True,
        "dragging": True, "height": "600", "link_size": "small", "link_style": "primary",
        "link_text": "Directions" if en else "Οδηγίες", "link_target": True,
        "margin_bottom": "default", "margin_top": "default", "max_zoom": "18", "meta_align": "above-title",
        "meta_color": "primary", "meta_element": "div", "meta_style": "h6", "min_zoom": "5", "poi": False,
        "popup_max_width": "300", "show_content": True, "show_image": False, "show_link": True,
        "show_meta": True, "show_title": True, "title_element": "h3", "title_hover_style": "reset",
        "title_margin": "remove", "title_style": "h5", "type": "roadmap", "zoom": "6", "zooming": True}}
    layout = {"type": "layout", "children": [
        {"type": "section", "props": {"image_position": "center-center", "style": "default",
                                      "title_breakpoint": "xl", "title_position": "top-left",
                                      "title_rotation": "left", "vertical_align": "middle", "width": "default"},
         "children": [{"type": "row", "children": [
             {"type": "column", "props": {"image_position": "center-center", "position_sticky_breakpoint": "m"},
              "children": [element]}]}]}],
        "version": "5.0.56", "modified": time.strftime("%Y-%m-%dT%H:%M:%S.000Z", time.gmtime()), "name": title}
    path = os.path.join(outdir, f"yootheme-partners-layout-{lang}.json")
    json.dump(layout, open(path, "w", encoding="utf-8"), ensure_ascii=False, separators=(",", ":"))

cache = {}
def search(q, region):
    if q in cache:
        return cache[q]
    body = json.dumps({"textQuery": q, "languageCode": "el", "regionCode": region, "maxResultCount": 3}).encode()
    req = urllib.request.Request(URL, data=body, headers={
        "Content-Type": "application/json", "X-Goog-Api-Key": KEY, "X-Goog-FieldMask": FIELDS})
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                res = json.load(r).get("places", [])
            break
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 503):
                time.sleep(2 ** attempt); continue
            sys.exit(f"Google API error {e.code}: {e.read().decode()[:300]}")
    else:
        res = []
    cache[q] = res
    return res

def coords(v):
    m = re.search(r"(-?\d{1,2}\.\d{3,})\s*,\s*(-?\d{1,3}\.\d{3,})", str(v or ""))
    return (float(m.group(1)), float(m.group(2))) if m else None

def q(*parts):
    return ", ".join(str(p).strip() for p in parts if p and str(p).strip())

def main(xlsx, outdir):
    os.makedirs(outdir, exist_ok=True)
    cpath = os.path.join(outdir, "geocode_cache.json")
    global cache
    if os.path.exists(cpath):
        cache = json.load(open(cpath, encoding="utf-8"))
    wb = openpyxl.load_workbook(xlsx)
    ws = wb.active
    hdr = [c.value for c in ws[1]]
    col = {h: i for i, h in enumerate(hdr)}
    for h in ["Lat", "Lng", "Βρέθηκε ως", "Διεύθυνση Google", "Έλεγχος"]:
        if h not in col:
            ws.cell(1, len(hdr) + 1, h); hdr.append(h); col[h] = len(hdr) - 1

    centers, partners, n_check = {}, [], 0
    for ri, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        g = lambda h: row[col[h]] if h in col and col[h] < len(row) and row[col[h]] is not None else ""
        name = str(g("Επωνυμία")).strip()
        if not name:
            continue
        country, nomos, city = g("Χώρα") or "Ελλάδα", g("Νομός / Περιφέρεια"), g("Περιοχή / Πόλη")
        addr, tk = g("Διεύθυνση"), str(g("Τ.Κ."))
        region = "al" if norm(country) == norm("Αλβανία") else "gr"

        found = None
        manual = coords(g("Χάρτης Google"))
        if manual:
            found = (manual, "Χειροκίνητο", "Από τη στήλη «Χάρτης Google»", "OK")
        else:
            ck = (city, nomos, country)
            if ck not in centers:
                r = search(q(city, nomos, country), region)
                centers[ck] = (r[0]["location"]["latitude"], r[0]["location"]["longitude"]) if r else None
            center = centers[ck]
            big = norm(nomos) == norm("Αττική") or norm(city) in map(norm, ["Αθήνα", "Θεσσαλονίκη", "Πειραιάς", "Πάτρα", "Ηράκλειο"])
            limit = 6 if big else 15
            def near(p):
                loc = (p["location"]["latitude"], p["location"]["longitude"])
                fa = norm(p.get("formattedAddress")).replace(" ", "")
                return loc, (center and km(loc, center) <= limit) or (tk and tk.replace(" ", "") in fa)

            by_name = by_street = None
            for text in (q(name, addr, f"{tk} {city}", nomos, country), q(name, city, nomos)):
                for p in search(text, region):
                    loc, ok_near = near(p)
                    if not ok_near:
                        continue
                    gname, gaddr = p.get("displayName", {}).get("text", ""), p.get("formattedAddress", "")
                    n_ok, s_ok = name_ok(name, gname), addr and street_ok(addr, gaddr)
                    if n_ok and (s_ok or not addr):
                        found = (loc, "Επιχείρηση", f"{gname} — {gaddr}", "OK"); break
                    if n_ok and not by_name:
                        by_name = (loc, "Επιχείρηση", f"{gname} — {gaddr}", "OK")
                    if s_ok and not by_street:
                        by_street = (loc, "Διεύθυνση", gaddr, "OK")
                if found:
                    break
            addr_guess = None
            if not found and addr:
                for p in search(q(addr, f"{tk} {city}", nomos, country), region):
                    loc, ok_near = near(p)
                    if not ok_near:
                        continue
                    if street_ok(addr, p.get("formattedAddress", "")):
                        found = (loc, "Διεύθυνση", p.get("formattedAddress", ""), "OK"); break
                    addr_guess = addr_guess or (loc, "Διεύθυνση (περίπου)", p.get("formattedAddress", ""), "ΕΛΕΓΞΤΕ")
            found = found or by_name or by_street or addr_guess
            if not found and center:
                found = (center, "Κέντρο πόλης", f"Κέντρο: {city}", "ΕΛΕΓΞΤΕ")

        check = found[3] if found else "ΕΛΕΓΞΤΕ"
        n_check += check != "OK"
        vals = [found[0][0], found[0][1], found[1], found[2], check] if found else [None, None, "Δεν βρέθηκε", "", check]
        for h, v in zip(["Lat", "Lng", "Βρέθηκε ως", "Διεύθυνση Google", "Έλεγχος"], vals):
            ws.cell(ri, col[h] + 1, v)
        print(f"{check:8} {vals[2]:20} {name[:40]:40} {city:16} -> {vals[3]}")

        if not found or norm(g("Ενεργός") or "Ναι") == norm("Όχι"):
            continue
        partners.append({
            "lat": found[0][0], "lng": found[0][1], "name": name, "nomos": str(nomos), "city": str(city),
            "addr": str(addr), "zip": tk, "country": str(country), "phone": str(g("Τηλέφωνο")),
            "email": str(g("Email")), "web": str(g("Ιστότοπος")), "note": str(g("Σημείωση")),
            "name_en": str(g("Επωνυμία (EN)")), "city_en": str(g("Περιοχή (EN)")),
            "addr_en": str(g("Διεύθυνση (EN)")), "note_en": str(g("Σημείωση (EN)")),
            "gaddr": str(found[2] or ""),
        })

    for lang in ("el", "en"):
        write_layout(lang, [make_item(p, lang) for p in partners], outdir)
        write_html(lang, partners, outdir)
    json.dump(cache, open(cpath, "w", encoding="utf-8"), ensure_ascii=False)
    out_x = os.path.join(outdir, "synergates-geocoded.xlsx")
    wb.save(out_x)
    print(f"\n{len(partners)} pins -> {outdir}/yootheme-partners-layout-el.json / -en.json\n{n_check} για έλεγχο -> {out_x}")

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else "out")
