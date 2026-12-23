import streamlit as st
import re
from io import BytesIO
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import csv


def parse_ranges(range_str):
    parts = re.split(r",\s*", range_str)
    result = []
    for part in parts:
        if "-" in part:
            try:
                start, end = map(int, part.split("-"))
                result.extend([n for n in range(start, end + 1) if n > 0])
            except ValueError:
                pass
        else:
            try:
                n = int(part)
                if n > 0:
                    result.append(n)
            except ValueError:
                pass
    return result


def set_cell_spacing(paragraph, afstand_voor=None):
    p = paragraph._element
    pPr = p.get_or_add_pPr()

    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:before'), str(afstand_voor) if afstand_voor is not None else "0")
    spacing.set(qn('w:after'), "0")
    spacing.set(qn('w:line'), "240")
    spacing.set(qn('w:lineRule'), "auto")
    pPr.append(spacing)

    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), "0")
    ind.set(qn('w:firstLine'), "0")
    pPr.append(ind)


def create_docx_table(labels):
