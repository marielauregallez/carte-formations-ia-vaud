# Lit catalogue.csv et régénère catalogue.js, utilisé par la carte et le guide.
# Lancement : python build_catalogue.py
# Surveillance : python build_catalogue.py --watch
import csv
import io
import json
import os
import re
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CSV_PATH = ROOT / "catalogue.csv"
JS_PATH = ROOT / "catalogue.js"
XLSX_PATH = ROOT / "Inventaire IA formations_syllabus.xlsx"
MAP_PATH = ROOT / "carte-formations-ia" / "index.html"
GUIDE_PATH = ROOT / "guide-formations-entreprises.html"
OVERLAP_PATH = ROOT / "Carte overlaps formations IA.html"
LOCK_PATH = Path(os.environ.get("TEMP", ".")) / "catalogue-formations-ia-watch.lock"

COLUMNS = [
    "id", "nom", "organisme", "cle_organisme", "categorie", "niveau", "duree",
    "public", "langue", "lien", "description", "themes", "x", "y", "connexe",
    "couleur", "groupe", "parcours_parent", "syllabus", "certifiant", "format",
    "eligibilite", "statut", "notes", "etiquettes", "source",
]

THEMES = [
    {"id": "initiation", "label": "Initiation GenAI"},
    {"id": "decideurs", "label": "Décideurs / stratégie"},
    {"id": "gouvernance", "label": "Gouvernance / éthique"},
    {"id": "mlops", "label": "MLOps / production"},
    {"id": "llm", "label": "LLM / agents"},
    {"id": "technique", "label": "Technique avancée"},
    {"id": "praticien", "label": "Praticien métier"},
    {"id": "vertical", "label": "Vertical métier"},
]

ORG_ORDER = [
    "EPFL LEARN", "UNIL/EPFL", "SDSC", "IMD", "HEIG-VD", "Swiss AI Center",
    "Romandie Formation", "SAWI", "CEFCO", "Innovaud", "ISIT-CH", "Trust Valley", "CVCI",
]
ORG_COLORS = {
    "EPFL LEARN": "#38BDF8",
    "UNIL/EPFL": "#0D9488",
    "SDSC": "#16A34A",
    "IMD": "#7C3AED",
    "HEIG-VD": "#EA580C",
    "Swiss AI Center": "#CA8A04",
    "Romandie Formation": "#E11D48",
    "SAWI": "#DB2777",
    "CEFCO": "#9A3412",
    "Innovaud": "#14532D",
    "ISIT-CH": "#64748B",
    "Trust Valley": "#1C1917",
    "CVCI": "#0369A1",
}
EXTRA_COLORS = ["#0F766E", "#1D4ED8", "#B45309", "#BE185D", "#4338CA", "#047857", "#B91C1C", "#7C2D12"]


def parse_duree(duree):
    text = (duree or "").strip()
    low = text.lower()
    if not text:
        return "à confirmer", None
    if text.startswith("½") or re.match(r"½\s*jour", text):
        return "½ j.", 0.5
    if re.match(r"1\s*heure\b", text, re.I):
        return "1 h", 0.125
    if re.search(r"semaine", low):
        return "1 sem.", None
    if "autorythme" in low:
        return "autorythme", None
    hours = re.match(r"(\d+(?:[.,]\d+)?)\s*h\b", text, re.I)
    if hours:
        h = float(hours.group(1).replace(",", "."))
        if h == 15:
            return "≈ 2 j.", 2
        if h <= 4:
            return f"{int(h) if h == int(h) else h} h", 0.5 if h == 4 else h / 8
        jours = int(round(h / 8))
        hi = int(h) if h == int(h) else h
        if "2 mois" in low:
            return f"{hi} h / 2 mois", jours
        return f"{hi} h", jours
    days = re.match(r"(\d+(?:[.,]\d+)?)\s*jours?\b", text, re.I)
    if days:
        n = float(days.group(1).replace(",", "."))
        shown = int(n) if n == int(n) else n
        return f"{shown} j.", n
    span = re.search(r"(\d+)\s*[–—-]\s*(\d+)\s*mois", text)
    if span:
        return f"{span.group(1)}–{span.group(2)} mois", None
    months = re.search(r"~\s*(\d+)\s*mois", text)
    if months:
        return f"{months.group(1)} mois", None
    if "sprint" in low:
        return "sprint", None
    if "certificat" in low:
        return "certificat", None
    return "à confirmer", None


def parse_langue(langue):
    text = langue or ""
    codes = []
    if re.search(r"fran[cç]ais", text, re.I):
        codes.append("FR")
    if re.search(r"anglais", text, re.I):
        codes.append("EN")
    return (" / ".join(codes), codes)


def parse_public(public):
    text = (public or "").lower()
    return ("individu" in text, "entreprise" in text or "ong" in text)


def split_list(value):
    return [part.strip() for part in (value or "").replace(",", "|").split("|") if part.strip()]


def as_bool(value):
    return (value or "").strip().lower() in {"oui", "yes", "true", "1", "x"}


def num_or_blank(value):
    if value is None or value == "":
        return ""
    number = float(value)
    if abs(number - round(number)) < 1e-9:
        return str(int(round(number)))
    return f"{number:.4f}".rstrip("0").rstrip(".")


def load_html_data(path):
    html = path.read_text(encoding="utf-8")
    match = re.search(r"const DATA = (\{.*?\});\s*const X_LABELS", html, re.S)
    if not match:
        match = re.search(r'id="catalog"[^>]*>(\{.*?\})</script>', html, re.S)
    if not match:
        raise SystemExit(f"Données introuvables dans {path.name}")
    return json.loads(match.group(1))


def load_xlsx_by_name():
    if not XLSX_PATH.exists():
        return {}
    import openpyxl
    book = openpyxl.load_workbook(XLSX_PATH, read_only=True, data_only=True)
    sheet = book["Inventaire"]
    rows = list(sheet.iter_rows(values_only=True))
    book.close()
    header = rows[0]
    index = {name: i for i, name in enumerate(header)}
    found = {}
    for row in rows[1:]:
        nom = row[index["Nom de la formation"]]
        if not nom:
            continue
        found[norm_name(nom)] = {
            "groupe": row[index["Groupe"]] or "",
            "parcours_parent": row[index["Parcours parent"]] or "",
            "syllabus": row[index["Syllabus"]] or "",
            "certifiant": row[index["Certifiant"]] or "",
            "format": row[index["Format"]] or "",
            "eligibilite": row[index["Critère éligibilité"]] or "",
            "statut": row[index["Statut"]] or "",
            "notes": row[index["Notes"]] or "",
            "source": row[index["Source"]] or "",
        }
    return found


def norm_name(value):
    text = (value or "").lower().replace("·", "")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def xlsx_for(nom, table):
    key = norm_name(nom)
    if key in table:
        return table[key]
    if "référencer son site" in key or "referencer son site" in key:
        for other, row in table.items():
            if "référencer son site" in other or "referencer son site" in other:
                return row
    return {}


def groupe_for(offer, extra):
    if extra.get("groupe"):
        return extra["groupe"]
    cat = offer.get("cat") or ""
    if cat.startswith("Certificat"):
        return "1. Certificat / Diplôme"
    if cat == "Formation courte":
        return "2. Formation courte"
    if cat == "Programme collectif":
        return "4. Programme collectif"
    if cat == "Parcours libre":
        return "5. Parcours libre"
    return "3. Workshop"


def export_csv(data):
    extras = load_xlsx_by_name()
    with CSV_PATH.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=COLUMNS, delimiter=";", quoting=csv.QUOTE_MINIMAL)
        writer.writeheader()
        for offer in data["offers"]:
            extra = xlsx_for(offer["nom"], extras)
            writer.writerow({
                "id": offer["id"],
                "nom": offer["nom"],
                "organisme": offer["org"],
                "cle_organisme": offer["org_key"],
                "categorie": offer["cat"],
                "niveau": offer.get("niveau") or "",
                "duree": offer.get("duree") or "",
                "public": offer.get("public") or "",
                "langue": offer.get("langue") or "",
                "lien": offer.get("lien") or "",
                "description": offer.get("desc") or "",
                "themes": "|".join(offer.get("themes") or []),
                "x": num_or_blank(offer.get("x")),
                "y": num_or_blank(offer.get("y")),
                "connexe": "oui" if offer.get("connexe") else "non",
                "couleur": offer.get("color") or "",
                "groupe": groupe_for(offer, extra),
                "parcours_parent": extra.get("parcours_parent", ""),
                "syllabus": extra.get("syllabus", ""),
                "certifiant": extra.get("certifiant", ""),
                "format": extra.get("format", ""),
                "eligibilite": extra.get("eligibilite", ""),
                "statut": extra.get("statut", ""),
                "notes": extra.get("notes", ""),
                "etiquettes": "|".join(offer.get("fiche_tags") or []),
                "source": extra.get("source", ""),
            })


def read_csv():
    last_error = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            text = CSV_PATH.read_text(encoding=encoding)
            break
        except UnicodeDecodeError as error:
            last_error = error
    else:
        raise last_error
    if text.startswith("sep="):
        text = text.split("\n", 1)[1]
    rows = list(csv.DictReader(io.StringIO(text), delimiter=";"))
    if rows and "nom" not in rows[0]:
        raise SystemExit("catalogue.csv : la colonne « nom » est absente. Le séparateur attendu est le point-virgule.")
    return rows


def next_color(used):
    for color in list(ORG_COLORS.values()) + EXTRA_COLORS:
        if color not in used:
            used.add(color)
            return color
    return "#57534e"


def auto_position(row):
    themes = split_list(row.get("themes"))
    tag, days = parse_duree(row.get("duree"))
    cat = row.get("categorie") or ""
    if "technique" in themes or "mlops" in themes:
        x = 5.0
    elif "decideurs" in themes:
        x = 4.1
    elif "praticien" in themes:
        x = 3.2
    elif "gouvernance" in themes:
        x = 3.4
    else:
        x = 2.2
    if cat.startswith("Certificat") or (days is not None and days > 5) or (tag and "mois" in tag):
        y = 3.7
    elif days is not None and days <= 1:
        y = 1.35
    elif days is not None:
        y = 2.3
    else:
        y = 2.1
    return x, y


def build_data(rows):
    offers = []
    used_colors = set(ORG_COLORS.values())
    next_id = 0
    for raw in rows:
        nom = (raw.get("nom") or "").strip()
        if not nom or nom.startswith("#"):
            continue
        ident = (raw.get("id") or "").strip()
        if ident == "":
            ident = next_id
        else:
            ident = int(float(ident))
        next_id = max(next_id, int(ident) + 1)
        org_key = (raw.get("cle_organisme") or "").strip() or (raw.get("organisme") or "").strip() or "Autre"
        color = (raw.get("couleur") or "").strip() or ORG_COLORS.get(org_key)
        if not color:
            color = next_color(used_colors)
        x_raw = (raw.get("x") or "").strip()
        y_raw = (raw.get("y") or "").strip()
        if x_raw and y_raw:
            x, y = float(x_raw.replace(",", ".")), float(y_raw.replace(",", "."))
        else:
            x, y = auto_position(raw)
        langue_label, lang_codes = parse_langue(raw.get("langue"))
        duree_tag, duree_jours = parse_duree(raw.get("duree"))
        audience_individu, audience_entreprise = parse_public(raw.get("public"))
        offers.append({
            "id": ident,
            "nom": nom,
            "org": (raw.get("organisme") or "").strip(),
            "org_key": org_key,
            "cat": (raw.get("categorie") or "").strip(),
            "niveau": (raw.get("niveau") or "").strip(),
            "duree": (raw.get("duree") or "").strip(),
            "public": (raw.get("public") or "").strip(),
            "lien": (raw.get("lien") or "").strip(),
            "desc": (raw.get("description") or "").strip(),
            "x": x,
            "y": y,
            "themes": split_list(raw.get("themes")),
            "connexe": as_bool(raw.get("connexe")),
            "color": color,
            "langue": (raw.get("langue") or "").strip(),
            "langue_label": langue_label,
            "lang_codes": lang_codes,
            "duree_tag": duree_tag,
            "duree_jours": duree_jours,
            "audience_individu": audience_individu,
            "audience_entreprise": audience_entreprise,
            "fiche_tags": split_list(raw.get("etiquettes")),
            "groupe": (raw.get("groupe") or "").strip(),
            "parcours_parent": (raw.get("parcours_parent") or "").strip(),
            "syllabus": (raw.get("syllabus") or "").strip(),
            "certifiant": (raw.get("certifiant") or "").strip(),
            "format": (raw.get("format") or "").strip(),
            "eligibilite": (raw.get("eligibilite") or "").strip(),
            "statut": (raw.get("statut") or "").strip(),
            "notes": (raw.get("notes") or "").strip(),
            "source": (raw.get("source") or "").strip(),
        })

    theme_ids = [theme["id"] for theme in THEMES]
    for offer in offers:
        for theme in offer["themes"]:
            if theme not in theme_ids:
                theme_ids.append(theme)
                THEMES.append({"id": theme, "label": theme})

    seen = []
    for key in ORG_ORDER:
        if any(offer["org_key"] == key for offer in offers) and key not in seen:
            seen.append(key)
    for offer in offers:
        if offer["org_key"] not in seen:
            seen.append(offer["org_key"])
    orgs = [{"id": key, "color": next((o["color"] for o in offers if o["org_key"] == key), "#57534e")} for key in seen]

    matrix = {}
    for org in orgs:
        matrix[org["id"]] = {theme: [] for theme in theme_ids}
    for offer in offers:
        for theme in offer["themes"]:
            bucket = matrix.setdefault(offer["org_key"], {}).setdefault(theme, [])
            if offer["nom"] not in bucket:
                bucket.append(offer["nom"])

    return {"offers": offers, "themes": THEMES[:], "orgs": orgs, "matrix": matrix}


def write_js(data):
    stamp = int(CSV_PATH.stat().st_mtime)
    payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    JS_PATH.write_text(
        f"window.CATALOGUE_STAMP={stamp};\nwindow.CATALOGUE={payload};\n",
        encoding="utf-8",
    )
    return stamp


def replace_data_block(html, src):
    updated, count = re.subn(
        r"<script>\s*const DATA = .*?;\s*const X_LABELS",
        f'<script src="{src}" data-catalog></script>\n<script>\nlet DATA = window.CATALOGUE;\n\nconst X_LABELS',
        html,
        count=1,
        flags=re.S,
    )
    if count != 1 and "window.CATALOGUE" not in html:
        raise SystemExit("Bloc de données introuvable dans une page carte.")
    return updated


def wire_pages():
    map_html = MAP_PATH.read_text(encoding="utf-8")
    MAP_PATH.write_text(replace_data_block(map_html, "../catalogue.js"), encoding="utf-8")

    if OVERLAP_PATH.exists():
        overlap = replace_data_block(OVERLAP_PATH.read_text(encoding="utf-8"), "catalogue.js")
        overlap = overlap.replace('src="assets/flag-fr.png"', 'src="carte-formations-ia/assets/flag-fr.png"')
        overlap = overlap.replace('src="assets/flag-en.png"', 'src="carte-formations-ia/assets/flag-en.png"')
        overlap = overlap.replace('const src = { FR: "assets/flag-fr.png", EN: "assets/flag-en.png" }',
                                  'const src = { FR: "carte-formations-ia/assets/flag-fr.png", EN: "carte-formations-ia/assets/flag-en.png" }')
        OVERLAP_PATH.write_text(overlap, encoding="utf-8")

    guide = GUIDE_PATH.read_text(encoding="utf-8")
    guide = re.sub(
        r'<script id="catalog" type="application/json">.*?</script>\s*<script>\s*const DATA = JSON\.parse\(document\.getElementById\("catalog"\)\.textContent\);',
        '<script src="catalogue.js" data-catalog></script>\n<script>\nlet DATA = window.CATALOGUE;',
        guide,
        count=1,
        flags=re.S,
    )
    GUIDE_PATH.write_text(guide, encoding="utf-8")
    ensure_poll(MAP_PATH, "map")
    ensure_poll(GUIDE_PATH, "guide")
    if OVERLAP_PATH.exists():
        ensure_poll(OVERLAP_PATH, "map")


def ensure_poll(path, kind):
    html = path.read_text(encoding="utf-8")
    if "catalogStamp" in html:
        return
    if kind == "guide":
        call = "render();"
    else:
        call = "renderOrgFilters(); renderAudienceFilters(); renderThemeFilters(); renderMap(); renderMatrix();"
    snippet = f"""
let catalogStamp = window.CATALOGUE_STAMP;
setInterval(() => {{
  const current = document.querySelector("script[data-catalog]");
  if (!current) return;
  const next = document.createElement("script");
  next.src = current.getAttribute("src").split("?")[0] + "?t=" + Date.now();
  next.onload = () => {{
    if (window.CATALOGUE_STAMP !== catalogStamp) {{
      catalogStamp = window.CATALOGUE_STAMP;
      DATA = window.CATALOGUE;
      {call}
    }}
    next.remove();
  }};
  next.onerror = () => next.remove();
  document.body.appendChild(next);
}}, 2000);
"""
    if "</script>\r\n</body>" in html:
        html = html.replace("</script>\r\n</body>", snippet + "</script>\r\n</body>", 1)
    elif "</script>\n</body>" in html:
        html = html.replace("</script>\n</body>", snippet + "</script>\n</body>", 1)
    else:
        raise SystemExit(f"Fin de fichier inattendue : {path.name}")
    path.write_text(html, encoding="utf-8")


def fix_filter_buttons(path):
    html = path.read_text(encoding="utf-8")
    html = html.replace(
        'aria-pressed="${i === 0 ? "true" : "false"}"',
        'aria-pressed="${(id || "") === (activeAudience || "") ? "true" : "false"}"',
    )
    html = html.replace(
        '<button type="button" data-theme="" aria-pressed="true">Tous les thèmes</button>',
        '<button type="button" data-theme="" aria-pressed="${activeTheme ? "false" : "true"}">Tous les thèmes</button>',
    )
    html = html.replace(
        'aria-pressed="false">${t.label}</button>',
        'aria-pressed="${activeTheme === t.id ? "true" : "false"}">${t.label}</button>',
    )
    path.write_text(html, encoding="utf-8")


def build():
    if not CSV_PATH.exists():
        if not MAP_PATH.exists():
            raise SystemExit("catalogue.csv est absent, et la carte d'origine aussi.")
        export_csv(load_html_data(MAP_PATH))
        print(f"CSV créé : {CSV_PATH.name}")
    data = build_data(read_csv())
    stamp = write_js(data)
    print(f"{len(data['offers'])} formations -> {JS_PATH.name} ({stamp})")
    return data


def watch():
    if LOCK_PATH.exists():
        try:
            pid = int(LOCK_PATH.read_text().strip())
            os.kill(pid, 0)
            print(f"Surveillance déjà active (pid {pid}).")
            return
        except (OSError, ValueError):
            pass
    LOCK_PATH.write_text(str(os.getpid()), encoding="utf-8")
    print(f"Surveillance de {CSV_PATH.name}. Enregistrer le CSV met à jour la carte et le guide.")
    last = None
    try:
        while True:
            try:
                mtime = CSV_PATH.stat().st_mtime
            except OSError:
                time.sleep(1)
                continue
            if mtime != last:
                time.sleep(0.4)
                try:
                    build()
                    last = CSV_PATH.stat().st_mtime
                except Exception as error:
                    print("Lecture impossible, nouvel essai :", error)
                    last = None
            time.sleep(1)
    finally:
        if LOCK_PATH.exists() and LOCK_PATH.read_text().strip() == str(os.getpid()):
            LOCK_PATH.unlink()


def compare_to_original(data, original):
    mismatches = []
    by_id = {offer["id"]: offer for offer in data["offers"]}
    fields = [
        "nom", "org", "org_key", "cat", "niveau", "duree", "public", "lien", "desc",
        "themes", "connexe", "color", "langue", "langue_label", "lang_codes",
        "duree_tag", "duree_jours", "audience_individu", "audience_entreprise", "fiche_tags",
    ]
    if len(data["offers"]) != len(original["offers"]):
        mismatches.append(f"nombre {len(data['offers'])} != {len(original['offers'])}")
    for old in original["offers"]:
        new = by_id.get(old["id"])
        if not new:
            mismatches.append(f"id manquant {old['id']} {old['nom']}")
            continue
        for field in fields:
            left = new.get(field)
            right = old.get(field)
            if field == "fiche_tags":
                right = right or []
                left = left or []
            if field == "duree_jours" and left is not None and right is not None:
                if abs(float(left) - float(right)) > 1e-6:
                    mismatches.append(f"{old['nom']} {field}: {left!r} != {right!r}")
                continue
            if field in {"x", "y"}:
                continue
            if left != right:
                mismatches.append(f"{old['nom']} {field}: {left!r} != {right!r}")
        if abs(float(new["x"]) - float(old["x"])) > 1e-6 or abs(float(new["y"]) - float(old["y"])) > 1e-6:
            mismatches.append(f"{old['nom']} position {new['x']},{new['y']} != {old['x']},{old['y']}")
    return mismatches


def main():
    original = None
    if MAP_PATH.exists() and "const DATA = " in MAP_PATH.read_text(encoding="utf-8"):
        original = load_html_data(MAP_PATH)
    data = build()
    if original:
        mismatches = compare_to_original(data, original)
        if mismatches:
            print("Écarts avec la carte actuelle :")
            print("\n".join(mismatches[:30]))
            raise SystemExit(1)
        print("Le CSV reproduit la carte actuelle.")
    wire_pages()
    fix_filter_buttons(MAP_PATH)
    if OVERLAP_PATH.exists():
        fix_filter_buttons(OVERLAP_PATH)
    if "--watch" in sys.argv:
        watch()


if __name__ == "__main__":
    main()
