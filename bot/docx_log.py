# -*- coding: utf-8 -*-
"""Генерация журнала изменений в .docx только стандартной библиотекой.

python-docx в окружении бота нет, поэтому собираем минимальный OOXML вручную:
docx = zip([Content_Types].xml, _rels/.rels, word/document.xml).
"""
import os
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

DOC_TAIL = """<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1134"/></w:sectPr></w:body></w:document>"""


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
          indent=None, bullet=False):
    ppr = [f'<w:spacing w:before="{space_before}" w:after="{space_after}"/>']
    if indent:
        ppr.append(f'<w:ind w:left="{indent}"/>')
    if bullet:
        ppr.append('<w:pStyle w:val="ListParagraph"/>')
    prefix = "• " if bullet else ""
    return (f'<w:p><w:pPr>{"".join(ppr)}</w:pPr>'
            f'{_run(prefix + str(text), bold=bold, size=size, color=color)}</w:p>')


def build_document(records, title="Журнал изменений по поставщикам"):
    """records: список прогонов проверки, новые первыми."""
    parts = [DOC_HEAD]
    parts.append(_para(title, bold=True, size=36, space_after=200))
    parts.append(_para(
        "Документ ведётся автоматически: при каждой плановой проверке каталогов "
        "поставщиков (раз в месяц) сюда записываются найденные изменения. "
        "Контрольной точкой считается предыдущая проверка.",
        size=20, space_after=200))
    parts.append(_para(f"Всего проверок в журнале: {len(records)}", size=20, space_after=300))

    if not records:
        parts.append(_para("Записей пока нет — первая проверка ещё не выполнялась.", size=20))
        parts.append(DOC_TAIL)
        return "".join(parts)

    for rec in records:
        parts.append(_para(f"Проверка {rec.get('date', '')}", bold=True, size=28,
                           space_before=240, space_after=120))
        summary = (f"Проверено поставщиков: {rec.get('checked', 0)} · "
                   f"недоступны: {rec.get('unreachable', 0)} · "
                   f"без веб-каталога: {rec.get('no_link', 0)} · "
                   f"с изменениями: {len(rec.get('changed', []))}")
        parts.append(_para(summary, size=20, space_after=140))

        changed = rec.get("changed") or []
        if rec.get("first_run"):
            parts.append(_para("Контрольная точка зафиксирована. Изменения будут "
                               "отслеживаться со следующей проверки.", size=20, indent=240))
        elif not changed:
            parts.append(_para("Изменений не обнаружено.", size=20, indent=240))
        else:
            for ch in changed:
                kinds = ", ".join(ch.get("kinds") or [])
                head = ch.get("supplier", "")
                if kinds:
                    head += f" ({kinds})"
                parts.append(_para(head, bold=True, size=22, indent=240, space_after=60))
                for d in ch.get("details", []):
                    parts.append(_para(d, size=20, indent=480, space_after=40, bullet=True))

    parts.append(DOC_TAIL)
    return "".join(parts)


def write_journal(path, records, title="Журнал изменений по поставщикам"):
    """Атомарно пишет .docx. Возвращает путь."""
    xml = build_document(records, title)
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", RELS)
        z.writestr("word/document.xml", xml)
    os.replace(tmp, path)
    return path
