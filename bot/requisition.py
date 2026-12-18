#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Разбор и проверка заявки на закупку (.docx). Stdlib only."""
import zipfile, re
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _cell_text(tc):
    return "".join(t.text or "" for t in tc.iter(W + "t")).strip()


def read_tables(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    root = ET.fromstring(xml)
    tables = []
    for tbl in root.iter(W + "tbl"):
        rows = [[_cell_text(tc) for tc in tr.findall(W + "tc")] for tr in tbl.findall(W + "tr")]
        tables.append(rows)
    return tables


PLATE_WORDS = ["пластин", "кремн", "wafer", "подложк", "диаметр", "монокристалл"]
PACKAGE_WORDS = ["корпус", "вывод", "qfn", "dfn", "bga", "lga", "qfp", "cerpak", "cerdip",
                 "to-254", "to-257", "to-66", "mcm", "lcc", "sip", "форм-фактор", "формфактор"]
CHEM_WORDS = ["кислот", "спирт", "растворител", "перекис", "аммиак", "реагент", "химикат",
              "изопропил", "ацетон", "щелоч", "гидроксид", "трав", "сольвент", "h2so4", "h2o2",
              "hno3", "hcl", "hf", "ipa", "pgmea", "tmah", "boe", "салфетк", "дезинфекц"]
TRANS_WORDS = ["транзистор", "mosfet", "igbt", "sic", "gan", "диод", "тиристор",
               "электропрочность", "теплопроводность"]

PURITY_WORDS = [("ppb", "PPB / PPT"), ("ppt", "PPB / PPT"), ("ulsi", "ULSI"),
                ("vlsi", "VLSI"), ("slsi", "VLSI"), ("semi", "SEMI Grade"),
                ("electronic", "Electronic grade"), ("semiconductor", "Semiconductor grade"),
                ("cleanroom", "Чистые помещения")]


def parse_tz(text, name=""):
    """Свободный текст ТЗ + наименование -> параметры поиска."""
    tz = (text or "").lower().replace(",", ".")
    nm = (name or "").lower()
    both = nm + " " + tz
    res = {"kind": None, "diameter": None, "thickness": None, "form": None, "pins": None,
           "material": None, "voltage": None, "tc": None, "purity": None}

    if any(w in both for w in TRANS_WORDS):
        res["kind"] = "transistor"
    elif any(w in both for w in PACKAGE_WORDS):
        res["kind"] = "package"
    elif any(w in both for w in CHEM_WORDS):
        res["kind"] = "chemical"
    elif any(w in both for w in PLATE_WORDS):
        res["kind"] = "plate"

    forms = {"qfn": "QFN", "dfn": "DFN", "to-254": "TO-254", "to-257": "TO-257",
             "to-66": "TO-66", "mcm": "MCM/Hybrid", "cerpak": "CERPAK (DIP)",
             "cerdip": "CERPAK (DIP)", "bga": "BGA", "lga": "LGA", "qfp": "CQFP", "lcc": "LCC"}
    for k, v in forms.items():
        if k in both:
            res["form"] = v
            break

    if "sic" in both or "карбид кремния" in both:
        res["material"] = "SiC"
    elif "gan" in both or "нитрид галлия" in both:
        res["material"] = "GaN"
    elif re.search(r"\bsi\b", both):
        res["material"] = "Si"

    mv = re.search(r"(\d{2,5})\s*(?:в|v)\b", tz)
    if mv:
        res["voltage"] = f"{mv.group(1)} В"
    mtc = re.search(r"(\d{2,3})\s*(?:вт|w)\s*/\s*м", tz)
    if mtc:
        res["tc"] = f"~{mtc.group(1)}"

    for key, label in PURITY_WORDS:
        if key in both:
            res["purity"] = label
            break

    m = re.search(r"(\d{2,3})\s*(?:мм|mm\b)", tz) or re.search(r"диаметр[^\d]{0,8}(\d{2,3})", tz)
    if m:
        res["diameter"] = int(m.group(1))
    m2 = re.search(r'(\d+(?:\.\d+)?)\s*(?:"|дюйм|inch|\bin\b)', tz)
    if not m and m2:
        res["diameter"] = round(float(m2.group(1)) * 25.4)

    mt = re.search(r"толщ[^\d]{0,12}(\d+(?:\.\d+)?)\s*(мм|mm|мкм|um|µm)", tz)
    if mt:
        v = float(mt.group(1))
        res["thickness"] = round(v / 1000, 3) if mt.group(2) in ("мкм", "um", "µm") else v
    if res["thickness"] is None:
        mc = re.search(r"(\d{2,4})\s*(?:мкм|um|µm)", tz)
        if mc:
            res["thickness"] = round(float(mc.group(1)) / 1000, 3)
    if res["thickness"] is None and res["kind"] == "plate":
        for mm in re.finditer(r"(\d+(?:\.\d+)?)\s*(?:мм|mm\b)", tz):
            v = float(mm.group(1))
            if res["diameter"] and abs(v - res["diameter"]) < 0.01:
                continue
            if 0 < v < 5:
                res["thickness"] = v
                break

    mp = (re.search(r"(\d{1,3})\s*вывод", tz) or re.search(r"вывод\w*[^\d]{0,5}(\d{1,3})", tz)
          or re.search(r"(\d{1,3})\s*pins?\b", tz))
    if mp:
        res["pins"] = int(mp.group(1))
    return res


REQ_LABELS = [("подраздел", "dept"), ("заявител", "applicant"), ("дата заявк", "date"),
              ("срок поставк", "due"), ("требуемый срок", "due"), ("контакт", "contact")]


def parse_header(tables):
    """Реквизиты заявки: подразделение, заявитель, дата, срок, контакт."""
    out = {"dept": "", "applicant": "", "date": "", "due": "", "contact": ""}
    for rows in tables:
        for row in rows:
            if len(row) < 2:
                continue
            key = (row[0] or "").lower().strip()
            val = (row[1] or "").strip()
            if not val:
                continue
            for pat, field in REQ_LABELS:
                if pat in key and not out[field]:
                    out[field] = val
                    break
    return out


def _find_items_table(tables):
    """Возвращает строки таблицы позиций (без шапки) или None."""
    for rows in tables:
        for ri, row in enumerate(rows):
            low = [c.lower() for c in row]
            if any("наимен" in c for c in low) and any("характер" in c for c in low):
                # index of columns
                def col(*keys):
                    for i, c in enumerate(low):
                        if any(k in c for k in keys):
                            return i
                    return None
                ci_name = col("наимен")
                ci_qty = col("кол-во", "кол - во", "количество", "кол.")
                ci_tz = col("характер", "тз")
                items = []
                for r in rows[ri + 1:]:
                    def cell(idx):
                        return r[idx].strip() if idx is not None and idx < len(r) else ""
                    items.append({"name": cell(ci_name), "qty": cell(ci_qty),
                                  "tz": cell(ci_tz), "row": r})
                return items
    return None


def parse_requisition_full(path):
    """Возвращает (items, errors, header)."""
    tables = read_tables(path)
    header = parse_header(tables)
    items, errors = _parse_items(tables)
    return items, errors, header


def parse_requisition(path):
    """Возвращает (items, errors). items — список непустых позиций."""
    items, errors, _h = parse_requisition_full(path)
    return items, errors


def _parse_items(tables):
    rows = _find_items_table(tables)
    if rows is None:
        return [], ["Не найдена таблица позиций (нужны столбцы «Наименование», «Кол-во», «Характеристики»)."]
    items = []
    errors = []
    for i, it in enumerate(rows, start=1):
        name, qty, tz = it["name"], it["qty"], it["tz"]
        if not any([name, qty, tz]):
            continue  # пустая строка
        row_errors = []
        if not name:
            row_errors.append("не указано наименование")
        if not qty:
            row_errors.append("не указано количество")
        elif not re.fullmatch(r"\d+([.,]\d+)?\s*(шт|pcs|штук|л|литр\w*|кг|кг\.|г|гр|упак\w*|рул\w*|м)?",
                              qty.lower().strip()):
            row_errors.append(f"количество «{qty}» не число")
        if not tz:
            row_errors.append("не заполнены характеристики")
        if row_errors:
            errors.append(f"Позиция {i} ({name or 'без названия'}): " + "; ".join(row_errors))
        else:
            parsed = parse_tz(tz, name)
            if parsed["kind"] is None:
                parsed["kind"] = "unknown"
            items.append({"name": name, "qty": qty, "tz": tz, "parsed": parsed})
    # реквизиты (необязательно)
    return items, errors
