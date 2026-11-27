#!/usr/bin/env python3
"""Excel συνεργατών -> στοιχείο Map για YOOtheme Pro (αρχείο .json για Upload στη Library του Builder).

Χρήση:  python3 build_yootheme_map.py synergates.xlsx out/
Συντεταγμένες: Google Places API (New). Το κλειδί είτε στο GOOGLE_API_KEY,
είτε το προσθέτει το network proxy (header X-Goog-Api-Key).

Για κάθε συνεργάτη: 1) αναζήτηση επιχείρησης (επωνυμία+διεύθυνση+πόλη), 2) μόνο διεύθυνση,
3) κέντρο πόλης. Κάθε αποτέλεσμα πρέπει να πέφτει κοντά στην πόλη του Excel.
Αν η στήλη «Χάρτης Google» έχει "lat,lng", χρησιμοποιείται αυτούσια (χειροκίνητη διόρθωση).

Έξοδος:
  out/yootheme-partners-map.json   -> YOOtheme Builder: + → Library → Upload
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

    centers, items, n_check = {}, [], 0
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
            found = (manual, "Χειροκίνητο", "Από τη στήλη «Χάρτης Google»")
        else:
            ck = (city, nomos, country)
            if ck not in centers:
                r = search(q(city, nomos, country), region)
                centers[ck] = (r[0]["location"]["latitude"], r[0]["location"]["longitude"]) if r else None
            center = centers[ck]
            big = norm(nomos) == norm("Αττική") or norm(city) in map(norm, ["Αθήνα", "Θεσσαλονίκη", "Πειραιάς", "Πάτρα", "Ηράκλειο"])
            limit = 6 if big else 15
            tries = [("Επιχείρηση", q(name, addr, f"{tk} {city}", nomos, country)), ("Επιχείρηση", q(name, city, nomos))]
            if addr:
                tries.append(("Διεύθυνση", q(addr, f"{tk} {city}", nomos, country)))
            for kind, text in tries:
                for p in search(text, region):
                    loc = (p["location"]["latitude"], p["location"]["longitude"])
                    fa = norm(p.get("formattedAddress")).replace(" ", "")
                    if (center and km(loc, center) <= limit) or (tk and tk.replace(" ", "") in fa):
                        found = (loc, kind, p.get("formattedAddress", "")); break
                if found:
                    break
            if not found and center:
                found = (center, "Κέντρο πόλης", f"Κέντρο: {city}")

        check = "OK" if found and found[1] in ("Επιχείρηση", "Χειροκίνητο") else "ΕΛΕΓΞΤΕ"
        n_check += check != "OK"
        vals = [found[0][0], found[0][1], found[1], found[2], check] if found else [None, None, "Δεν βρέθηκε", "", check]
        for h, v in zip(["Lat", "Lng", "Βρέθηκε ως", "Διεύθυνση Google", "Έλεγχος"], vals):
            ws.cell(ri, col[h] + 1, v)
        print(f"{check:8} {vals[2]:13} {name[:45]:45} {city}")

        if not found or norm(g("Ενεργός") or "Ναι") == norm("Όχι"):
            continue
        lat, lng = found[0]
        e = lambda s: html.escape(str(s))
        tels = [t.strip() for t in re.split(r"[,;/]", str(g("Τηλέφωνο"))) if t.strip()]
        lines = [e(", ".join(x for x in [str(addr), f"{tk} {city}".strip()] if x))]
        if tels:
            lines.append(", ".join(f'<a href="tel:{re.sub(r"[^0-9+]", "", t)}">{e(t)}</a>' for t in tels))
        if g("Email"):
            lines.append(f'<a href="mailto:{e(g("Email"))}">{e(g("Email"))}</a>')
        if g("Ιστότοπος"):
            w = str(g("Ιστότοπος")); href = w if w.startswith("http") else "https://" + w
            lines.append(f'<a href="{e(href)}" target="_blank" rel="noopener">{e(w)}</a>')
        if g("Σημείωση"):
            lines.append(f"<em>{e(g('Σημείωση'))}</em>")
        if norm(g("Εξουσιοδοτημένο Service")) == norm("Ναι"):
            lines.append("✔ Εξουσιοδοτημένο service")
        lines.append(f'<a href="https://www.google.com/maps/dir/?api=1&destination={lat},{lng}" target="_blank" rel="noopener">Οδηγίες →</a>')
        items.append({"type": "map_item", "props": {
            "location": f"{lat:.6f},{lng:.6f}",
            "title": name,
            "meta": f"{city}, {nomos}".strip(", "),
            "content": "<p>" + "<br>".join(lines) + "</p>",
        }})

    element = {
        "name": "Χάρτης συνεργατών",
        "type": "map",
        "props": {
            "type": "roadmap", "zoom": "7", "height": "600", "controls": True, "zooming": True, "dragging": True,
            "clustering": True, "popup_max_width": "300", "show_title": True, "show_meta": True, "show_content": True,
        },
        "children": items,
    }
    json.dump(cache, open(cpath, "w", encoding="utf-8"), ensure_ascii=False)
    out_json = os.path.join(outdir, "yootheme-partners-map.json")
    json.dump(element, open(out_json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    out_x = os.path.join(outdir, "synergates-geocoded.xlsx")
    wb.save(out_x)
    print(f"\n{len(items)} pins -> {out_json}\n{n_check} για έλεγχο -> {out_x}")

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else "out")
