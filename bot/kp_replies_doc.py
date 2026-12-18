# -*- coding: utf-8 -*-
"""Word-файлы с ответами поставщиков по заявкам (только стандартная библиотека).

Один файл на заявку: «Ответы поставщиков/Заявка N — имя заявки — дата.docx».
Внутри — по разделу на поставщика с историей переписки.
"""
import os
import re
import zipfile
from xml.sax.saxutils import escape

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOC_HEAD = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>"""

DOC_TAIL = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1134"/>'
            '</w:sectPr></w:body></w:document>')

FOLDER_NAME = "Ответы поставщиков"


def _run(text, bold=False, size=None, color=None):
    rpr = []
    if bold:
        rpr.append("<w:b/>")
    if size:
        rpr.append(f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>')
    if color:
        rpr.append(f'<w:color w:val="{color}"/>')
    rpr_xml = f"<w:rPr>{''.join(rpr)}</w:rPr>" if rpr else ""
    return f'<w:r>{rpr_xml}<w:t xml:space="preserve">{escape(str(text))}</w:t></w:r>'


def _para(text="", bold=False, size=None, color=None, space_before=0, space_after=120,
          indent=None):
    ppr = [f'<w:spacing w:before="{space_before}" w:after="{space_after}"/>']
    if indent:
        ppr.append(f'<w:ind w:left="{indent}"/>')
    return f'<w:p><w:pPr>{"".join(ppr)}</w:pPr>{_run(text, bold=bold, size=size, color=color)}</w:p>'


def safe_name(s, limit=60):
    s = re.sub(r"[^\w\dа-яА-ЯёЁ .\-–—]+", "_", str(s or "")).strip(" ._")
    s = re.sub(r"\s+", " ", s)
    return s[:limit] or "без_имени"


def folder(base):
    path = os.path.join(base, FOLDER_NAME)
    os.makedirs(path, exist_ok=True)
    return path


def doc_path(base, req_num, file_name, created):
    """Существующий файл заявки или новый путь (без номера заявки в названии)."""
    d = folder(base)
    stem = os.path.splitext(safe_name(file_name))[0]
    prefix = f"{stem} — ответы поставщиков"
    try:
        for f in sorted(os.listdir(d)):
            if f.startswith(prefix) and f.lower().endswith(".docx"):
                return os.path.join(d, f)
    except Exception:
        pass
    return os.path.join(d, f"{prefix} — {created}.docx")


def _msg_block(m):
    head = (f"[{m.get('date_h') or ''}] {m.get('from') or ''}"
            f" — {m.get('subject') or ''}")
    body = (m.get("body") or "").strip()
    body = re.sub(r"\n{3,}", "\n\n", body)
    lines = [_para(head, bold=True, size=20)]
    for chunk in body.split("\n")[:80]:
        lines.append(_para(chunk[:400], size=18, space_after=0, indent=360))
    if not body:
        lines.append(_para("(текст письма пуст)", size=18, indent=360))
    return "".join(lines)


def build(base, req_num, file_name, created, rows, threads):
    """rows — строки «ЗапросыКП» по заявке, threads — {thread_id: [сообщения]}."""
    path = doc_path(base, req_num, file_name, created)
    parts = [DOC_HEAD]
    parts.append(_para("Ответы поставщиков", bold=True, size=36, space_after=160))
    parts.append(_para(f"Заявка: {file_name}", size=22))
    parts.append(_para(f"Файл ответов создан: {created}", size=22, space_after=240))

    answered = sum(1 for r in rows if r.get("status") == "Получен ответ")
    parts.append(_para(f"Запросов КП отправлено: {len(rows)} · ответили: {answered}",
                       size=22, space_after=240))

    for r in sorted(rows, key=lambda x: x.get("num") or 0):
        parts.append(_para(f"Поставщик: {r.get('supplier') or '—'}", bold=True, size=28,
                           space_before=240, space_after=100))
        parts.append(_para(f"Позиция: {r.get('position') or '—'}", size=22))
        parts.append(_para(f"Запрос КП отправлен: {r.get('sent') or '—'}", size=22))
        parts.append(_para(f"Статус: {r.get('status') or '—'}", size=22))
        if r.get("status") == "Получен ответ":
            parts.append(_para(f"Ответ получен: {r.get('replied') or '—'} от "
                               f"{r.get('from') or '—'}", size=22))
        msgs = threads.get(r.get("thread") or "", [])
        parts.append(_para("История переписки:", bold=True, size=22, space_before=120,
                           space_after=80))
        if msgs:
            for m in msgs:
                parts.append(_msg_block(m))
        else:
            parts.append(_para("— переписка не найдена в почте —", size=18, indent=360))
        parts.append(_para("", space_after=60))

    parts.append(DOC_TAIL)
    xml = "".join(parts)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/document.xml", xml)
    return path
