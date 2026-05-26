"""Analiza CIF.xlsx y compara con cif_catalog.json."""
import json
import re
from collections import defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "data" / "CIF.xlsx"
JSON = ROOT / "data" / "cif_catalog.json"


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


def chapter_code(code):
    """b110 -> b1, s73011 -> s7 (primer dígito tras letra)."""
    m = re.match(r"^([bsde])(\d)", code)
    if not m:
        return None
    return m.group(1) + m.group(2)


def load_current_catalog():
    with open(JSON, encoding="utf-8") as f:
        data = json.load(f)
    codes = []
    for comp in data:
        for ch in comp.get("chapters", []):
            for c in ch.get("categories") or []:
                codes.append(c["code"])
    return data, set(codes)


def main():
    wb = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)
    sheet_names = {
        "primer": "Primer nivel ",
        "segundo": "Segundo nivel ",
        "tercer": "Tercer nivel ",
        "cuarto": "Cuarto nivel ",
        "todas": "Todas las categorías",
    }
    sheets = {}
    for key, name in sheet_names.items():
        if name in wb.sheetnames:
            sheets[key] = parse_sheet(wb[name])

    print("=" * 60)
    print("RESUMEN POR HOJA Y COMPONENTE")
    print("=" * 60)
    for key in ["primer", "segundo", "tercer", "cuarto", "todas"]:
        items = sheets.get(key, [])
        by = defaultdict(int)
        for it in items:
            by[it["code"][0]] += 1
        print(
            f"{key:8} total={len(items):4}  "
            f"b={by['b']:3} s={by['s']:3} d={by['d']:3} e={by['e']:3}"
        )

    _, cur_set = load_current_catalog()
    segundo = sheets.get("segundo", [])

    print("\n" + "=" * 60)
    print("ESTRUCTURAS (s) — SEGUNDO NIVEL EN EXCEL")
    print("=" * 60)
    s_segundo = [x for x in segundo if x["code"].startswith("s")]
    print(f"Total en Excel: {len(s_segundo)}")
    for x in s_segundo:
        mark = "OK" if x["code"] in cur_set else "FALTA"
        print(f"  [{mark}] {x['code']:6} {x['name'][:65]}")

    print("\n" + "=" * 60)
    print("CAPÍTULOS s EN EXCEL (PRIMER NIVEL)")
    print("=" * 60)
    for x in sheets.get("primer", []):
        if x["code"].startswith("s"):
            print(f"  {x['code']:4} {x['name']}")

    for comp in "bsde":
        comp_seg = [x for x in segundo if x["code"].startswith(comp)]
        missing = [x for x in comp_seg if x["code"] not in cur_set]
        print(f"\n{comp.upper()}: Excel 2do nivel={len(comp_seg)}, en catálogo={len(comp_seg)-len(missing)}, faltan={len(missing)}")

    # Tercer y cuarto nivel para s
    s_tercer = [x for x in sheets.get("tercer", []) if x["code"].startswith("s")]
    s_cuarto = [x for x in sheets.get("cuarto", []) if x["code"].startswith("s")]
    print(f"\nSubdiagnósticos s — tercer nivel: {len(s_tercer)}, cuarto nivel: {len(s_cuarto)}")

    wb.close()


if __name__ == "__main__":
    main()
