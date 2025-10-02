from docx import Document
from docx.shared import Pt, Cm, Inches
from docx.oxml.shared import OxmlElement, qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import json, os, re
from typing import List, Dict, Any
from pathlib import Path

EXPORTER_VERSION = "SC-Exporter-2025-10-02-05"

# ---------------- Config ----------------
SPECIAL_SHADE_TERMS = [
    "VO", "TITLES", "ASTON", "TITLE ASTON",
    "START OF PART", "END OF PART", "CREDITS START"
]

# ---------------- Timecode helpers ----------------
_TC_RE = re.compile(r"^(\d{2}):(\d{2}):(\d{2})(?::(\d{2}))?$")

def _tc_to_seconds(tc: str) -> int | None:
    if not tc:
        return None
    m = _TC_RE.match(tc.strip())
    if not m:
        return None
    hh, mm, ss, _ff = m.groups()
    try:
        h = int(hh); m_ = int(mm); s = int(ss)
    except ValueError:
        return None
    return h*3600 + m_*60 + s

def _seconds_to_tc(total: int) -> str:
    if total < 0:
        total = 0
    h = total // 3600
    rem = total % 3600
    m = rem // 60
    s = rem % 60
    return f"{h:02d}:{m:02d}:{s:02d}"

def _tc_minus_one_second(tc: str) -> str | None:
    secs = _tc_to_seconds(tc)
    if secs is None:
        return None
    return _seconds_to_tc(secs - 1)

# ---------------- Text helpers ----------------
def _clean_line(s: str) -> str:
    if not s:
        return ""
    s = str(s)
    s = s.replace("\u2018", "'").replace("\u2019", "'").replace("\u00A0", " ")
    return " ".join(s.lstrip(" '\"“”\t").split())

def _ensure_tblPr(table):
    tblPr = table._tbl.tblPr
    if tblPr is None:
        tblPr = table._tbl.get_or_add_tblPr()
    return tblPr

def _apply_cell_defaults(cell, font="Calibri", size_pt=11, bold=False):
    for p in cell.paragraphs:
        try:
            p.paragraph_format.line_spacing = Pt(size_pt + 2)
        except Exception:
            pass
        for r in p.runs:
            r.font.name = font
            r.font.size = Pt(size_pt)

def _set_table_borders(table, color_hex="#000000", size_eighths_pt=8):
    tblPr = _ensure_tblPr(table)
    tblBorders = tblPr.find(qn('w:tblBorders'))
    if tblBorders is None:
        tblBorders = OxmlElement('w:tblBorders')
        tblPr.append(tblBorders)
    for edge_local in ('top','left','bottom','right','insideH','insideV'):
        edge = 'w:' + edge_local
        el = tblBorders.find(qn(edge))
        if el is None:
            el = OxmlElement(edge)
            tblBorders.append(el)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(size_eighths_pt))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color_hex.replace('#',''))

def _set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex.replace('#',''))

def _apply_paragraph_spacing(p, body_size_pt=11, extra_pt=2):
    try:
        p.paragraph_format.line_spacing = Pt(body_size_pt + extra_pt)
    except Exception:
        pass

def _set_run_font(run, font_family="Calibri", size_pt=11, bold=False, underline=False):
    run.font.name = font_family
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    for k in ('w:ascii','w:hAnsi','w:cs'):
        rFonts.set(qn(k), font_family)
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if underline:
        run.font.underline = True

def _clear_to_single_paragraph(cell):
    while len(cell.paragraphs) > 1:
        p = cell.paragraphs[-1]
        p._element.getparent().remove(p._element)
    if not cell.paragraphs:
        p = cell.add_paragraph()
    else:
        p = cell.paragraphs[0]
        for r in list(p.runs):
            r.clear()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return p

def _add_text(cell, text, font_family="Calibri", size_pt=11, bold=False, caps=False, center=False, underline=False):
    p = _clear_to_single_paragraph(cell)
    _apply_paragraph_spacing(p, body_size_pt=size_pt if isinstance(size_pt,(int,float)) else 11, extra_pt=2)
    text = _clean_line(text)
    if caps: text = (text or "").upper()
    if center: p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text or "")
    _set_run_font(r, font_family, size_pt, bold, underline)

def _add_script_with_bold_speakers(cell, multi_line_text, font_family="Calibri", size_pt=11, bold_row=False, force_caps=False):
    p = _clear_to_single_paragraph(cell)
    _apply_paragraph_spacing(p, body_size_pt=size_pt if isinstance(size_pt,(int,float)) else 11, extra_pt=2)
    lines = (multi_line_text or "").splitlines() or [""]
    for i, line in enumerate(lines):
        line_eff = _clean_line(line or "")
        if force_caps:
            line_eff = line_eff.upper()
        parts = line_eff.split(":", 1)
        if len(parts) == 2 and 1 <= len(parts[0].strip()) <= 60:
            name = parts[0].strip()
            rest = parts[1].lstrip()
            r1 = p.add_run(f"{name}: "); _set_run_font(r1, font_family, size_pt, bold=True)
            r2 = p.add_run(rest);        _set_run_font(r2, font_family, size_pt, bold=bold_row)
        else:
            r = p.add_run(line_eff);     _set_run_font(r,  font_family, size_pt, bold=bold_row)
        if i != len(lines) - 1:
            p.add_run("\n")
    return p

def _shade_for(desc: str, rules: List[Dict[str,Any]]):
    d = (desc or "").strip().upper()
    for rule in rules:
        match = rule.get("match", {})
        if "description_equals" in match and d == match["description_equals"].upper():
            return rule["fill_hex"]
        if "description_contains" in match and match["description_contains"].upper() in d:
            return rule["fill_hex"]
    return None

def _is_special_row(description: str, script_text: str = "") -> bool:
    blob = f"{(description or '').strip()} {(script_text or '').strip()}".upper()
    return any(term in blob for term in SPECIAL_SHADE_TERMS)

def _is_titles_boundary(desc: str, script_text: str) -> bool:
    blob = re.sub(r'[^A-Z0-9\s]', ' ', f"{desc or ''} {script_text or ''}".upper())
    candidates = [
        r"\bTITLES?\b", r"\bTITLE\s+ASTON\b", r"\bTITLE\s+CARD\b",
        r"\bOPENING\s+TITLES?\b", r"\bCLOSING\s+TITLES?\b"
    ]
    return any(re.search(pat, blob) for pat in candidates)

def _modernize_settings(doc):
    try:
        NS = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        settings = doc._part.document._element.xpath('w:settings', namespaces=NS)
        if settings:
            compat_nodes = settings[0].xpath('w:compat', namespaces=NS)
            for c in compat_nodes:
                c.getparent().remove(c)
            rPrDefault = settings[0].xpath('w:docDefaults/w:rPrDefault/w:rPr', namespaces=NS)
            if rPrDefault:
                rPr = rPrDefault[0]
                rFonts = rPr.xpath('w:rFonts', namespaces=NS)
                if not rFonts:
                    rFonts_el = OxmlElement('w:rFonts'); rPr.append(rFonts_el)
                else:
                    rFonts_el = rFonts[0]
                for k in ('w:ascii','w:hAnsi','w:cs'):
                    rFonts_el.set(qn(k), 'Calibri')
    except Exception:
        pass

def _set_page(document, style):
    section = document.sections[0]
    m = style.get("page", {}).get("margins_twips", None)
    if not m:
        m = {"top":720,"right":720,"bottom":720,"left":720}
    section.top_margin    = Pt(m["top"]/20)
    section.right_margin  = Pt(m["right"]/20)
    section.bottom_margin = Pt(m["bottom"]/20)
    section.left_margin   = Pt(m["left"]/20)

def _add_word_header(doc, header_cfg, style):
    sec = doc.sections[0]
    hdr = sec.header
    for p in list(hdr.paragraphs)[1:]:
        p._element.getparent().remove(p._element)

    p = hdr.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    logo = (header_cfg or {}).get("logo_path")
    if logo and os.path.exists(logo):
        try:
            run = p.add_run()
            run.add_picture(logo, width=Inches(1.8))
        except Exception:
            pass

    addr = (header_cfg or {}).get("address_line","")
    if addr:
        p2 = hdr.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_paragraph_spacing(p2, body_size_pt=9, extra_pt=1)
        r = p2.add_run(addr)
        _set_run_font(r, style.get("font",{}).get("family","Calibri"), 8, bold=False)

def _add_top_merged_row(table, style, topcell_cfg, out_docx_path):
    row = table.add_row()
    a,b,c = row.cells[0], row.cells[1], row.cells[2]
    a.merge(b).merge(c)
    cell = row.cells[0]
    p = _clear_to_single_paragraph(cell)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _apply_paragraph_spacing(p, body_size_pt=12, extra_pt=2)
    fam = style.get("font_name", style.get("font", {}).get("family", "Calibri"))

    p.add_run("\n")

    title = (topcell_cfg or {}).get("programme_title") or ""
    if title:
        r = p.add_run(title + "\n"); _set_run_font(r, fam, 14, bold=True)

    series = (topcell_cfg or {}).get("series_line") or (topcell_cfg or {}).get("series_tx") or ""
    if not series:
        try:
            stem = Path(out_docx_path).stem
            series = stem.replace(" - Post Production Script","")
        except Exception:
            series = ""
    if series:
        r = p.add_run(_clean_line(series) + "\n"); _set_run_font(r, fam, 12, bold=True)

    sctype = (topcell_cfg or {}).get("script_type") or "POST PRODUCTION SCRIPT"
    if sctype:
        r = p.add_run(sctype + "\n"); _set_run_font(r, fam, 12, bold=True)

    prod = (topcell_cfg or {}).get("production_code") or ""
    if prod:
        r = p.add_run("Production Code – " + prod + "\n"); _set_run_font(r, fam, 11, bold=True)

    ep = (topcell_cfg or {}).get("executive_producer") or ""
    if ep:
        r = p.add_run("EP – " + ep + "\n"); _set_run_font(r, fam, 11, bold=True)

    eds = (topcell_cfg or {}).get("editors") or ""
    if eds:
        r = p.add_run("Editor – " + eds + "\n"); _set_run_font(r, fam, 11, bold=True)

def _group_segments(segments: List[Dict[str,Any]]):
    grouped, buf = [], None
    def flush():
        nonlocal buf
        if buf:
            grouped.append({"timecode": buf["timecode"], "description":"", "script":"\n".join(buf["lines"])})
            buf=None
    for seg in segments:
        tc = (seg.get("timecode") or "").strip()
        desc = (seg.get("description") or "").strip()
        text = (seg.get("script") or "").strip()
        if _is_special_row(desc, text):
            flush()
            grouped.append({"timecode": tc, "description": desc, "script": text})
            continue
        line = f"{desc}: {text}" if desc else text
        if buf and buf.get("key")==tc:
            buf["lines"].append(line)
        else:
            flush(); buf={"timecode":tc,"key":tc,"lines":[line]}
    flush()
    return grouped

# -------- Column sizing helpers (fit-to-page) --------
def _emu_to_twips(emu: int) -> int:
    return int(round(emu * (1440.0 / 914400.0)))

def _fit_columns_to_page(section, left_twips:int, right_twips:int, raw_cols_twips:List[int]) -> List[int]:
    page_twips = _emu_to_twips(section.page_width)
    avail = page_twips - left_twips - right_twips
    total = sum(raw_cols_twips)
    if total <= 0 or avail <= 0:
        return raw_cols_twips
    if total <= avail:
        return raw_cols_twips
    scale = avail / float(total)
    scaled = [max(200, int(round(w * scale))) for w in raw_cols_twips]
    diff = avail - sum(scaled)
    scaled[-1] += diff
    return scaled

# ---------------- Main export ----------------
def export_docx_table(segments, out_docx, style_json_path, header_cfg=None, topcell_cfg=None):
    if header_cfg is None and isinstance(style_json_path, dict):
        style = style_json_path
    else:
        with open(style_json_path, 'r') as f:
            style = json.load(f)

    doc = Document()
    _modernize_settings(doc)
    _set_page(doc, style)

    _add_word_header(doc, header_cfg or {}, style)
    doc.add_paragraph("")

    font_family = style.get("font",{}).get("family","Calibri")
    size_pt = style.get("font",{}).get("size_pt", 11)
    desc_caps = style.get("text_conventions",{}).get("description_caps", True)
    vo_caps = style.get("text_conventions",{}).get("vo_script_caps", False)

    table = doc.add_table(rows=0, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    borders = style.get("table",{}).get("borders", {"color_hex":"#000000","size_eighths_pt":8})
    _set_table_borders(table, color_hex=borders.get("color_hex","#000000"),
                       size_eighths_pt=borders.get("size_eighths_pt",8))

    col_twips = style.get("table",{}).get("columns_twips")
    if not col_twips:
        cols_cm = style.get("table",{}).get("columns_cm", [3.0, 7.0, 10.0])
        col_twips = [int(round(cm * 567.0)) for cm in cols_cm]

    section = doc.sections[0]
    left_tw = int(round(section.left_margin.pt * 20))
    right_tw = int(round(section.right_margin.pt * 20))
    fitted_twips = _fit_columns_to_page(section, left_tw, right_tw, col_twips)

    def twips_to_cm(tw): return (tw/20.0)/72.0*2.54
    col_widths_cm = [twips_to_cm(tw) for tw in fitted_twips]

    # Top merged row
    _add_top_merged_row(table, style, topcell_cfg or {}, out_docx)

    # Header row
    hdr = table.add_row().cells
    for i in range(3):
        hdr[i].width = Cm(col_widths_cm[i])
    _add_text(hdr[0], "Timecode", font_family, size_pt, bold=True)
    _add_text(hdr[1], "Description", font_family, size_pt, bold=True)
    _add_text(hdr[2], "Script", font_family, size_pt, bold=True)

    rules = style.get("row_shading_rules", [])
    grouped = _group_segments(segments)

    def _next_dialogue_tc(start_idx: int) -> str | None:
        for j in range(start_idx + 1, len(grouped)):
            sj = grouped[j]
            descj = (sj.get("description", "") or "")
            textj = (sj.get("script", "") or "")
            if _is_titles_boundary(descj, textj):
                continue
            if _is_special_row(descj, textj):
                continue
            if textj.strip():
                return _clean_line(sj.get("timecode", ""))
        return None

    titles_seen = 0
    part_idx = 1
    last_tc_seen = ""  # track last non-empty TC to use for final END/CREDITS rows

    for i, seg in enumerate(grouped):
        is_titles = _is_titles_boundary(seg.get("description",""), seg.get("script",""))
        if is_titles:
            titles_seen += 1
            if titles_seen >= 2:
                end_tc = _tc_minus_one_second(_clean_line(seg.get("timecode", ""))) or ""
                cellsM = table.add_row().cells
                for k in range(3): cellsM[k].width = Cm(col_widths_cm[k])
                _add_text(cellsM[0], end_tc, font_family, size_pt, bold=False)
                _add_text(cellsM[1], f"END OF PART {part_idx}", font_family, size_pt, bold=True, caps=True)
                _add_text(cellsM[2], "", font_family, size_pt, bold=False)
                for c in cellsM: _set_cell_shading(c, "FFD8B0"); _apply_cell_defaults(c, font_family, size_pt, bold=False)
                part_idx += 1

        cells = table.add_row().cells
        for k in range(3): cells[k].width = Cm(col_widths_cm[k])

        tc = _clean_line(seg.get("timecode",""))
        desc = _clean_line(seg.get("description",""))
        text = _clean_line(seg.get("script",""))

        if tc:
            last_tc_seen = tc

        is_special = _is_special_row(desc, text)
        is_vo = (desc or "").strip().upper() == "VO"

        _add_text(cells[0], tc, font_family, size_pt, bold=False)
        _add_text(cells[1], desc, font_family, size_pt, bold=is_special, caps=desc_caps)

        force_caps = vo_caps and is_vo
        _add_script_with_bold_speakers(
            cells[2], text, font_family, size_pt,
            bold_row=is_vo, force_caps=force_caps
        )

        for c in cells: _apply_cell_defaults(c, font_family, size_pt, bold=False)

        fill_hex = _shade_for(desc, rules)
        if fill_hex:
            for c in cells: _set_cell_shading(c, fill_hex)

        if is_titles and titles_seen >= 2:
            nd_tc = _next_dialogue_tc(i)
            start_tc = _tc_minus_one_second(nd_tc) if nd_tc else ""
            cellsM2 = table.add_row().cells
            for k in range(3): cellsM2[k].width = Cm(col_widths_cm[k])
            _add_text(cellsM2[0], start_tc or "", font_family, size_pt, bold=False)
            _add_text(cellsM2[1], f"START OF PART {part_idx}", font_family, size_pt, bold=True, caps=True)
            _add_text(cellsM2[2], "", font_family, size_pt, bold=False)
            for c in cellsM2: _set_cell_shading(c, "FFD8B0"); _apply_cell_defaults(c, font_family, size_pt, bold=False)

    # ---- FINAL PART MARKERS (always append two rows) ----
    def _add_part_marker(label: str, tc: str):
        row = table.add_row().cells
        for k in range(3): row[k].width = Cm(col_widths_cm[k])
        _add_text(row[0], tc or "", font_family, size_pt, bold=False)
        _add_text(row[1], label, font_family, size_pt, bold=True, caps=True)
        _add_text(row[2], "", font_family, size_pt, bold=False)
        for c in row: _set_cell_shading(c, "FFD8B0"); _apply_cell_defaults(c, font_family, size_pt, bold=False)

    # Use the last seen timecode for both rows (matches your example)
    _add_part_marker(f"END OF PART {part_idx}", last_tc_seen)
    _add_part_marker("CREDITS START", last_tc_seen)

    os.makedirs(os.path.dirname(out_docx), exist_ok=True)
    doc.save(out_docx)