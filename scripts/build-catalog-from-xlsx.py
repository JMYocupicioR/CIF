"""
Genera data/cif_catalog.json desde data/CIF.xlsx (catálogo oficial Salud Gob.Mx).
Incluye 2.º, 3.º y 4.º nivel agrupados por capítulo CIF.
"""
import json
import re
from collections import defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "data" / "CIF.xlsx"
OUT = ROOT / "data" / "cif_catalog.json"

COMPONENT_NAMES = {
    "b": "Funciones Corporales",
    "s": "Estructuras Corporales",
    "d": "Actividades y Participación",
    "e": "Factores Ambientales",
}


def parse_sheet(ws):
    items = []
    started = False
    for row in ws.iter_rows(values_only=True):
        code = row[0] if len(row) > 0 else None
        desc = row[1] if len(row) > 1 else None
        if str(code).strip() == "Código":
            started = True
            continue
        if not started or not code:
            continue
        code = str(code).strip().replace(" ", "").lower()
        desc = str(desc).strip() if desc else ""
        if not re.match(r"^[bsde]\d", code):
            continue
        items.append({"code": code, "name": desc})
    return items


def chapter_key(code):
    m = re.match(r"^([bsde])(\d)", code)
    return m.group(1) + m.group(2) if m else None


def parent_code(code):
    """Inferir padre: b1100 -> b110, b11420 -> b1142 (si existe lógica CIF)."""
    comp = code[0]
    digits = code[1:]
    if len(digits) <= 3:
        return None
    return comp + digits[:-1]


def level_of(code):
    n = len(code) - 1
    if n == 2:
        return 2
    if n == 4:
        return 3
    if n >= 5:
        return 4
    return 2


def build_catalog():
    wb = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)

    chapters_meta = {}
    for item in parse_sheet(wb["Primer nivel "]):
        key = chapter_key(item["code"])
        if key:
            chapters_meta[key] = item["name"].strip()

    all_items = []
    for sheet in ["Segundo nivel ", "Tercer nivel ", "Cuarto nivel "]:
        if sheet in wb.sheetnames:
            for item in parse_sheet(wb[sheet]):
                item["level"] = level_of(item["code"])
                item["parent"] = parent_code(item["code"])
                all_items.append(item)

    wb.close()

    by_comp = defaultdict(lambda: defaultdict(list))
    for item in all_items:
        ch = chapter_key(item["code"])
        if not ch:
            continue
        entry = {"code": item["code"], "name": item["name"]}
        if item.get("level", 2) > 2:
            entry["level"] = item["level"]
        if item.get("parent"):
            entry["parent"] = item["parent"]
        by_comp[ch[0]][ch].append(entry)

    catalog = []
    for comp in "bsde":
        chapter_keys = sorted(by_comp[comp].keys(), key=lambda x: (len(x), x))
        chapters = []
        for ch_code in chapter_keys:
            cats = sorted(by_comp[comp][ch_code], key=lambda x: (x.get("level", 2), x["code"]))
            chapters.append({
                "code": ch_code,
                "name": chapters_meta.get(ch_code, ch_code),
                "categories": cats,
            })
        catalog.append({
            "component": COMPONENT_NAMES[comp],
            "code": comp,
            "chapters": chapters,
        })

    return catalog, all_items


def main():
    catalog, all_items = build_catalog()
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(catalog, f, ensure_ascii=False, indent=2)
        f.write("\n")

    by_comp = defaultdict(int)
    by_level = defaultdict(int)
    for item in all_items:
        by_comp[item["code"][0]] += 1
        by_level[item["level"]] += 1

    print(f"Catálogo generado: {OUT}")
    print(f"Total códigos: {len(all_items)}")
    print(f"  b={by_comp['b']} s={by_comp['s']} d={by_comp['d']} e={by_comp['e']}")
    print(f"  nivel 2={by_level[2]} nivel 3={by_level[3]} nivel 4={by_level[4]}")


if __name__ == "__main__":
    main()
