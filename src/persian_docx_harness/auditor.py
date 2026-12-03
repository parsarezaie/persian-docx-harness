# -*- coding: utf-8 -*-
"""Pre-flight XML/typography auditor and PyMuPDF layout auditor for Persian DOCX/PDF files."""

import json
import os
import re
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

import docx
from docx.oxml.ns import qn

from .config import AuditConfig


def load_learned_forbidden_terms(docx_path: str, guards_path: Optional[Path] = None) -> List[str]:
    """
    Optionally loads domain-specific forbidden terms from an external JSON guards file.
    Matches entries whose `project_pattern` is empty or matches the target document path.
    """
    if guards_path is None:
        return []
    guards_file = Path(guards_path)
    forbidden: List[str] = []
    if guards_file.exists():
        try:
            with open(guards_file, "r", encoding="utf-8") as f:
                guards = json.load(f)
            norm_doc = str(Path(docx_path).resolve()).replace("/", "\\").lower()
            for g in guards:
                terms = g.get("forbidden_terms", [])
                pat = g.get("project_pattern", "").lower()
                if terms and (not pat or pat in norm_doc):
                    for t in terms:
                        if t not in forbidden:
                            forbidden.append(t)
        except Exception:
            pass
    return forbidden


def audit_docx_text_and_xml(
    docx_path: str,
    forbidden_terms: Optional[Iterable[str]] = None,
    config: Optional[AuditConfig] = None,
) -> List[Dict[str, Any]]:
    """Audits a .docx file for BiDi XML flags, typography, table geometry, and punctuation defects."""
    cfg = config or AuditConfig()
    doc = docx.Document(docx_path)
    issues: List[Dict[str, Any]] = []

    resolved_forbidden: List[str] = list(cfg.forbidden_terms)
    if forbidden_terms is not None:
        for t in forbidden_terms:
            if t not in resolved_forbidden:
                resolved_forbidden.append(t)
    else:
        for t in load_learned_forbidden_terms(docx_path, cfg.guards_path):
            if t not in resolved_forbidden:
                resolved_forbidden.append(t)

    # 0. Forbidden terms
    for p_idx, p in enumerate(doc.paragraphs):
        for term in resolved_forbidden:
            if re.search(r"\b" + re.escape(term) + r"\b", p.text, re.IGNORECASE):
                issues.append({
                    "type": "FORBIDDEN_TERM_DETECTED",
                    "location": f"Paragraph {p_idx + 1}",
                    "text": p.text[:80],
                    "detail": f'Detected forbidden term: "{term}".',
                })

    for t_idx, table in enumerate(doc.tables):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                for term in resolved_forbidden:
                    if re.search(r"\b" + re.escape(term) + r"\b", cell.text, re.IGNORECASE):
                        issues.append({
                            "type": "FORBIDDEN_TERM_IN_TABLE",
                            "location": f"Table {t_idx + 1}, R{r_idx + 1}C{c_idx + 1}",
                            "text": cell.text.strip()[:60],
                            "detail": f'Detected forbidden term "{term}" inside table cell.',
                        })

    # 1. Manual bullet characters
    bullet_chars = ["•", "▪", "●", "■", "◆", "►", "★", "✓", "○"]
    for p_idx, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        for b in bullet_chars:
            if b in text:
                issues.append({
                    "type": "MANUAL_BULLET",
                    "location": f"Paragraph {p_idx + 1}",
                    "text": text[:80],
                    "detail": f"Found forbidden manual bullet character: {b}",
                })

    # 2. Mixed BiDi & attached Latin parentheses
    mixed_paren_regex = re.compile(
        r"\(([^)]*[a-zA-Z0-9]+[^)]*[\u0600-\u06FF]+[^)]*)\)|\(([^)]*[\u0600-\u06FF]+[^)]*[a-zA-Z0-9]+[^)]*)\)"
    )
    latin_attached_paren_regex = re.compile(r"([\u0600-\u06FF]+)\s*\(([A-Za-z\s_-]+)\)")
    for p_idx, p in enumerate(doc.paragraphs):
        for m in mixed_paren_regex.findall(p.text):
            matched_txt = m[0] or m[1]
            issues.append({
                "type": "MIXED_PARENTHESIS",
                "location": f"Paragraph {p_idx + 1}",
                "text": matched_txt[:80],
                "detail": "Found mixed Persian-English phrase inside parentheses causing BiDi inversion.",
            })
        for fa_word, en_label in latin_attached_paren_regex.findall(p.text):
            if en_label.strip() not in cfg.allowed_english_terms:
                issues.append({
                    "type": "LATIN_LABEL_PARENTHESIS",
                    "location": f"Paragraph {p_idx + 1}",
                    "text": f"{fa_word} ({en_label})",
                    "detail": f'Found English label "({en_label})" attached in parentheses to Persian text.',
                })

    for t_idx, table in enumerate(doc.tables):
        for r_idx, row in enumerate(table.rows):
            for c_idx, cell in enumerate(row.cells):
                for m in mixed_paren_regex.findall(cell.text):
                    matched_txt = m[0] or m[1]
                    issues.append({
                        "type": "MIXED_PARENTHESIS_IN_TABLE",
                        "location": f"Table {t_idx + 1}, R{r_idx + 1}C{c_idx + 1}",
                        "text": matched_txt[:80],
                        "detail": "Found mixed Persian-English phrase inside table parentheses.",
                    })
                for fa_word, en_label in latin_attached_paren_regex.findall(cell.text):
                    if en_label.strip() not in cfg.allowed_english_terms:
                        issues.append({
                            "type": "LATIN_LABEL_PARENTHESIS_IN_TABLE",
                            "location": f"Table {t_idx + 1}, R{r_idx + 1}C{c_idx + 1}",
                            "text": f"{fa_word} ({en_label})",
                            "detail": f'Found English label "({en_label})" attached in table cell parentheses.',
                        })

    # 3. Raw slashes between numbers
    slash_num_regex = re.compile(r"(?<!/)(?<!\d/)\b\d+\s*/\s*\d+\b(?!/\d)(?!/)")
    for p_idx, p in enumerate(doc.paragraphs):
        for m in slash_num_regex.findall(p.text):
            issues.append({
                "type": "NUMBER_SLASH",
                "location": f"Paragraph {p_idx + 1}",
                "text": m,
                "detail": f"Found raw slash between numbers ({m}) causing BiDi inversion in Word.",
            })

    # 4. Tables inspection (RTL, cantSplit, tblHeader, padding, height clipping)
    for t_idx, table in enumerate(doc.tables):
        tblPr = table._tbl.tblPr
        bidi_vis = tblPr.find(qn("w:bidiVisual")) if tblPr is not None else None
        if bidi_vis is None:
            issues.append({
                "type": "TABLE_NOT_RTL",
                "location": f"Table {t_idx + 1}",
                "text": f"Table {t_idx + 1}",
                "detail": "Table lacks <w:bidiVisual/> (TableDirection is not RTL).",
            })

        if len(table.rows) >= 3:
            first_row_trPr = table.rows[0]._tr.get_or_add_trPr()
            if first_row_trPr.find(qn("w:tblHeader")) is None:
                issues.append({
                    "type": "TABLE_NO_HEADER_REPEAT",
                    "location": f"Table {t_idx + 1}, Header Row",
                    "text": table.rows[0].cells[0].text.strip()[:40],
                    "detail": "Multi-row table lacks <w:tblHeader/> on row 0.",
                })

        for r_idx, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            if trPr.find(qn("w:cantSplit")) is None:
                issues.append({
                    "type": "TABLE_ROW_NO_CANTSPLIT",
                    "location": f"Table {t_idx + 1}, Row {r_idx + 1}",
                    "text": row.cells[0].text.strip()[:40],
                    "detail": f"Row {r_idx + 1} lacks <w:cantSplit/>, risking row splitting across page breaks.",
                })
            trHeight = trPr.find(qn("w:trHeight"))
            if trHeight is not None:
                h_rule = trHeight.get(qn("w:hRule"))
                h_val = trHeight.get(qn("w:val"))
                if h_rule == "exact" and h_val and int(h_val) < cfg.min_exact_row_height_dxa:
                    issues.append({
                        "type": "ROW_HEIGHT_EXACT_CLIPPING",
                        "location": f"Table {t_idx + 1}, Row {r_idx + 1}",
                        "text": row.cells[0].text.strip()[:30],
                        "detail": f"Row {r_idx + 1} has exact height {h_val} dxa which clips multi-line Persian text.",
                    })

            for c_idx, cell in enumerate(row.cells):
                tcPr = cell._tc.get_or_add_tcPr()
                tcMar = tcPr.find(qn("w:tcMar"))
                if tcMar is not None:
                    for side in ("w:top", "w:bottom"):
                        el = tcMar.find(qn(side))
                        if el is not None:
                            w_val = el.get(qn("w:w"))
                            if w_val and int(w_val) < cfg.min_cell_margin_dxa:
                                issues.append({
                                    "type": "CELL_PADDING_TOO_SMALL",
                                    "location": f"Table {t_idx + 1}, R{r_idx + 1}C{c_idx + 1}",
                                    "text": cell.text.strip()[:30],
                                    "detail": f"Cell {side} margin ({w_val} dxa) is below {cfg.min_cell_margin_dxa} dxa.",
                                })
                for p in cell.paragraphs:
                    text = p.text.strip()
                    for b in bullet_chars:
                        if b in text:
                            issues.append({
                                "type": "TABLE_MANUAL_BULLET",
                                "location": f"Table {t_idx + 1}, R{r_idx + 1}C{c_idx + 1}",
                                "text": text[:50],
                                "detail": f"Found manual bullet {b} inside table cell.",
                            })

    # 5. Paragraph BiDi & justification
    persian_regex = re.compile(r"[\u0600-\u06FF]")
    mixed_digit_latin_regex = re.compile(r"[\u06F0-\u06F9]+[a-zA-Z]|[a-zA-Z]+[\u06F0-\u06F9]+")
    for p_idx, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if persian_regex.search(text):
            pPr = p._p.pPr
            bidi = pPr.find(qn("w:bidi")) if pPr is not None else None
            jc = pPr.find(qn("w:jc")) if pPr is not None else None
            jc_val = jc.get(qn("w:val")) if jc is not None else ""

            if bidi is None:
                issues.append({
                    "type": "PARAGRAPH_NO_BIDI",
                    "location": f"Paragraph {p_idx + 1}",
                    "text": text[:60],
                    "detail": "Persian paragraph lacks <w:bidi/> (not set to RTL reading order).",
                })
            if jc_val == "left":
                issues.append({
                    "type": "PARAGRAPH_LEFT_ALIGNED",
                    "location": f"Paragraph {p_idx + 1}",
                    "text": text[:60],
                    "detail": 'Persian paragraph is explicitly left-aligned (jc="left").',
                })
            if len(text) > 100 and not text.startswith(("شکل", "نمودار", "جدول", "با احترام")):
                if jc_val not in ("both", "distribute"):
                    issues.append({
                        "type": "PARAGRAPH_NOT_JUSTIFIED",
                        "location": f"Paragraph {p_idx + 1}",
                        "text": text[:60],
                        "detail": f'Body paragraph has length {len(text)} but jc="{jc_val}" instead of "both".',
                    })

        if mixed_digit_latin_regex.search(text):
            issues.append({
                "type": "PERSIAN_DIGIT_ADJACENT_LATIN",
                "location": f"Paragraph {p_idx + 1}",
                "text": text[:60],
                "detail": "Found Persian digits directly adjacent to Latin characters (e.g. ۳۰۰DPI).",
            })

    # 6. English digits in Jalali date patterns
    eng_date_regex = re.compile(r"\b14\d{2}[/-]\d{1,2}[/-]\d{1,2}\b|\b\d{1,2}[/-]\d{1,2}[/-]14\d{2}\b")
    for p_idx, p in enumerate(doc.paragraphs):
        if eng_date_regex.search(p.text):
            issues.append({
                "type": "ENGLISH_DATE_DEFECT",
                "location": f"Paragraph {p_idx + 1}",
                "text": p.text[:60],
                "detail": "Found English digits in date pattern. Use Persian digits (e.g. ۱۴۰۵/۰۸/۲۳).",
            })
    for t_idx, t in enumerate(doc.tables):
        for r_idx, r in enumerate(t.rows):
            for c_idx, c in enumerate(r.cells):
                if eng_date_regex.search(c.text):
                    issues.append({
                        "type": "ENGLISH_DATE_DEFECT",
                        "location": f"Table {t_idx + 1}, R{r_idx + 1}C{c_idx + 1}",
                        "text": c.text[:60],
                        "detail": "Found English digits in date pattern inside table cell.",
                    })

    # 7, 9, 10. Metadata bar checks (optional)
    if cfg.enforce_metadata_bar_rules and doc.tables:
        t0 = doc.tables[0]
        if len(t0.rows) == 1 and len(t0.rows[0].cells) >= 6:
            for c_idx, c in enumerate(t0.rows[0].cells):
                if "کد سند" in c.text:
                    issues.append({
                        "type": "DOC_CODE_LABEL_FORBIDDEN",
                        "location": f"Table 1 (Metadata Bar), Cell {c_idx + 1}",
                        "text": c.text.strip(),
                        "detail": 'Metadata bar should contain the raw document code without "کد سند" prefix.',
                    })
                if "عنوان سند" in c.text:
                    issues.append({
                        "type": "METADATA_BAR_TITLE_LABEL_OBSOLETE",
                        "location": f"Table 1 (Metadata Bar), Cell {c_idx + 1}",
                        "text": c.text.strip(),
                        "detail": 'Metadata bar column label should be "عنوان:" rather than "عنوان سند:".',
                    })
                for p in c.paragraphs:
                    for r_idx, r in enumerate(p.runs):
                        if r.bold:
                            issues.append({
                                "type": "METADATA_BAR_BOLD_DEFECT",
                                "location": f"Table 1 (Metadata Bar), Cell {c_idx + 1}, Run {r_idx + 1}",
                                "text": r.text[:30],
                                "detail": "Metadata bar cells should be 9pt regular (non-bold).",
                            })

            t0_title = t0.rows[0].cells[5].text.strip()
            if len(t0_title) > 5:
                for p_idx in range(min(5, len(doc.paragraphs))):
                    p_text = doc.paragraphs[p_idx].text.strip()
                    if p_text and (t0_title in p_text or (len(p_text) > 10 and p_text in t0_title)):
                        if not re.match(r"^[۰-۹0-9]+[\.\-]", p_text):
                            issues.append({
                                "type": "DUPLICATE_TITLE_AFTER_METADATA_BAR",
                                "location": f"Paragraph {p_idx + 1}",
                                "text": p_text[:60],
                                "detail": "Document title is already in the metadata bar; avoid repeating it below.",
                            })

    # 8. Complex script font enforcement
    allowed_cs = {"B Nazanin", "B Nazanin Bold", "Calibri"}
    for p_idx, p in enumerate(doc.paragraphs):
        for r_idx, run in enumerate(p.runs):
            rPr = run._r.rPr
            if rPr is not None:
                rFonts = rPr.find(qn("w:rFonts"))
                if rFonts is not None:
                    cs_font = rFonts.get(qn("w:cs"))
                    if cs_font and cs_font not in allowed_cs:
                        issues.append({
                            "type": "NON_NAZANIN_FONT",
                            "location": f"Paragraph {p_idx + 1}, Run {r_idx + 1}",
                            "text": run.text[:40],
                            "detail": f'Found non-standard complex script font "{cs_font}".',
                        })

    # 11. Heading typography
    heading_regex = re.compile(r"^[۰-۹0-9]+[\.\-]\s+[\u0600-\u06FF]")
    for p_idx, p in enumerate(doc.paragraphs):
        t_strip = p.text.strip()
        if heading_regex.match(t_strip):
            for r_idx, r in enumerate(p.runs):
                sz = r.font.size.pt if r.font.size else None
                if sz and sz > 13.0:
                    issues.append({
                        "type": "HEADING_SIZE_TOO_LARGE",
                        "location": f"Paragraph {p_idx + 1}, Run {r_idx + 1}",
                        "text": r.text[:30],
                        "detail": f"Heading has font size {sz} pt (expected <= 13 pt).",
                    })
                rPr = r._r.rPr
                rFonts = rPr.find(qn("w:rFonts")) if rPr is not None else None
                cs_font = rFonts.get(qn("w:cs")) if rFonts is not None else None
                if cs_font != "B Nazanin":
                    issues.append({
                        "type": "HEADING_FONT_NOT_NAZANIN",
                        "location": f"Paragraph {p_idx + 1}, Run {r_idx + 1}",
                        "text": r.text[:30],
                        "detail": f'Heading lacks explicit B Nazanin complex script font (found cs="{cs_font}").',
                    })
                b_elem = rPr.find(qn("w:b")) if rPr is not None else None
                bcs_elem = rPr.find(qn("w:bCs")) if rPr is not None else None
                if b_elem is None and bcs_elem is None and not r.bold:
                    issues.append({
                        "type": "HEADING_NOT_BOLD",
                        "location": f"Paragraph {p_idx + 1}, Run {r_idx + 1}",
                        "text": r.text[:30],
                        "detail": "Heading run lacks bold formatting (w:b / w:bCs).",
                    })

    # 12. Callout box placeholder check
    if cfg.enforce_callout_placeholder_only:
        for t_idx, table in enumerate(doc.tables):
            if len(table.columns) == 1 and len(table.rows) <= 3:
                first_cell_text = table.rows[0].cells[0].text.strip()
                if not any(kw in first_cell_text for kw in ("[محل درج تصویر", "محل درج تصویر", "شکل")):
                    issues.append({
                        "type": "FORBIDDEN_CALLOUT_BOX",
                        "location": f"Table {t_idx + 1}",
                        "text": first_cell_text[:50],
                        "detail": "Found 1-column callout box not used as an image placeholder.",
                    })

    # 13. English buzzwords in quotes/parentheses
    buzzword_regex = re.compile(r"[\(«]([A-Za-z]+(?:[- ][A-Za-z]+){1,3})[\)»]")
    for p_idx, p in enumerate(doc.paragraphs):
        for term in buzzword_regex.findall(p.text):
            cleaned = term.strip()
            if cleaned not in cfg.allowed_english_terms and not re.match(r"^[A-Z0-9\.-]+$", cleaned):
                issues.append({
                    "type": "FORBIDDEN_ENGLISH_BUZZWORD",
                    "location": f"Paragraph {p_idx + 1}",
                    "text": term,
                    "detail": f'Found multi-word English phrase in quotes/parentheses: "{term}".',
                })

    # 14. Body paragraph all-bold defect
    for p_idx, p in enumerate(doc.paragraphs):
        t_clean = p.text.strip()
        if len(t_clean) > 80 and not heading_regex.match(t_clean) and not t_clean.startswith(("با احترام", "شکل", "جدول", "نمودار")):
            runs = [r for r in p.runs if r.text.strip()]
            if runs and all(r.bold for r in runs):
                issues.append({
                    "type": "BODY_PARAGRAPH_ALL_BOLD",
                    "location": f"Paragraph {p_idx + 1}",
                    "text": t_clean[:50],
                    "detail": "Body narrative paragraph is 100% bold.",
                })

    return issues


def audit_pdf_layout(pdf_path: str, config: Optional[AuditConfig] = None) -> List[Dict[str, Any]]:
    """Audits exported PDF layout for blank trailing pages, orphan headings, overlaps, and margin overflow."""
    import pymupdf

    cfg = config or AuditConfig()
    pdf_file = Path(pdf_path)
    if not pdf_file.exists():
        return [{"type": "PDF_NOT_FOUND", "detail": f"PDF file {pdf_file} not found."}]

    doc = pymupdf.open(str(pdf_file))
    issues: List[Dict[str, Any]] = []
    total_pages = len(doc)

    if total_pages > 1:
        last_page = doc[total_pages - 1]
        last_text = last_page.get_text().strip()
        if len(last_text) < 15:
            issues.append({
                "type": "ACCIDENTAL_BLANK_PAGE",
                "location": f"Page {total_pages}",
                "detail": f"Trailing page has almost no content ({len(last_text)} chars).",
            })
        else:
            last_blocks = last_page.get_text("blocks")
            body_blocks = [
                b
                for b in last_blocks
                if b[1] > 95
                and b[3] < (last_page.rect.height - 60)
                and not any(m in b[4] for m in cfg.ignore_header_footer_markers)
            ]
            body_lines = sum(len(b[4].strip().split("\n")) for b in body_blocks if b[4].strip())
            h_ratio = (
                (max(b[3] for b in body_blocks) - min(b[1] for b in body_blocks)) / last_page.rect.height
                if body_blocks
                else 0.0
            )
            if body_lines < cfg.orphan_last_page_min_lines or h_ratio < cfg.orphan_last_page_min_height_ratio:
                issues.append({
                    "type": "ORPHAN_LAST_PAGE",
                    "location": f"Page {total_pages}",
                    "text": f"{body_lines} body lines, {h_ratio * 100:.1f}% height",
                    "detail": f"Last page ({total_pages}) has only {body_lines} body lines / {h_ratio * 100:.1f}% height.",
                })

    for p_idx in range(total_pages):
        page = doc[p_idx]
        page_height = page.rect.height
        for b in page.get_text("blocks"):
            b_text = b[4].strip()
            b_y1 = b[3]
            if (
                re.match(r"^(?:[۰-۹\d]+[\.\-]|[فف]صل|[بب]خش|[مف]قدمه|[نپ]تیجه|[خح]لاصه|[جح]دول|[شس]کل)", b_text)
                and len(b_text) < 100
                and b_y1 > cfg.orphan_heading_y_ratio * page_height
            ):
                issues.append({
                    "type": "ORPHAN_HEADING",
                    "location": f"Page {p_idx + 1}",
                    "text": b_text[:60],
                    "detail": f"Heading located near bottom ({int(b_y1)}/{int(page_height)} pt).",
                })

        words = page.get_text("words")
        lines_dict: Dict[tuple, list] = {}
        for w in words:
            key = (w[5], w[6])
            if key not in lines_dict:
                lines_dict[key] = [w[0], w[1], w[2], w[3], w[4]]
            else:
                lines_dict[key][0] = min(lines_dict[key][0], w[0])
                lines_dict[key][1] = min(lines_dict[key][1], w[1])
                lines_dict[key][2] = max(lines_dict[key][2], w[2])
                lines_dict[key][3] = max(lines_dict[key][3], w[3])
                lines_dict[key][4] += " " + w[4]

        sorted_lines = sorted(lines_dict.values(), key=lambda l: (l[1], l[0]))
        for i in range(len(sorted_lines) - 1):
            l1, l2 = sorted_lines[i], sorted_lines[i + 1]
            h_overlap = not (l1[2] < l2[0] or l2[2] < l1[0])
            if h_overlap and (l2[1] < l1[3] - 3.0) and (abs(l1[1] - l2[1]) > 2.0):
                issues.append({
                    "type": "TEXT_OVERLAP_DETECTED",
                    "location": f"Page {p_idx + 1}",
                    "text": f'"{l1[4][:30]}" collides with "{l2[4][:30]}"',
                    "detail": f"Vertical bounding box overlap detected on page {p_idx + 1}.",
                })
                break

        page_width = page.rect.width
        left_margin_bound = 34.0
        right_margin_bound = page_width - 34.0
        body_rects = [
            d["rect"]
            for d in page.get_drawings()
            if d.get("rect")
            and d["rect"].y0 > 32.0
            and d["rect"].y1 < page_height - 32.0
            and d["rect"].height < 0.85 * page_height
        ]
        if body_rects:
            min_x = min(r.x0 for r in body_rects)
            max_x = max(r.x1 for r in body_rects)
            if min_x < left_margin_bound:
                issues.append({
                    "type": "TABLE_OVERFLOW_LEFT",
                    "location": f"Page {p_idx + 1}",
                    "detail": f"Graphic/table extends outside left margin: x0={min_x:.1f} pt.",
                })
            if max_x > right_margin_bound:
                issues.append({
                    "type": "TABLE_OVERFLOW_RIGHT",
                    "location": f"Page {p_idx + 1}",
                    "detail": f"Graphic/table extends outside right margin: x1={max_x:.1f} pt.",
                })

        if p_idx == 0:
            for w in words:
                if re.match(r"^14\d{2}$", w[4]) or re.match(r"^14\d{2}[/-]", w[4]):
                    issues.append({
                        "type": "ENGLISH_DATE_IN_PDF",
                        "location": "Page 1",
                        "detail": f'Found English digits in date token "{w[4]}" on page 1.',
                    })
            year_tokens = [w for w in words if re.match(r"^۱۴\d{2}$", w[4])]
            for yw in year_tokens:
                same_line = [w for w in words if abs(w[1] - yw[1]) < 6 and w != yw]
                day_tokens = [w for w in same_line if re.match(r"^[۰-۳]?[۰-۹]$", w[4]) and abs(w[0] - yw[0]) < 80]
                for dw in day_tokens:
                    if yw[0] > dw[0]:
                        issues.append({
                            "type": "REVERSED_DATE_IN_PDF",
                            "location": "Page 1",
                            "detail": "Date is visually reversed (Day on left, Year on right).",
                        })

    doc.close()
    return issues


def render_pdf_pages_to_images(pdf_path: str, output_dir: Optional[str] = None, zoom: float = 2.0) -> List[Path]:
    """Renders all pages of a PDF to PNG images and returns their paths."""
    import pymupdf

    pdf_file = Path(pdf_path)
    if not pdf_file.exists():
        raise FileNotFoundError(f"PDF file not found: {pdf_file}")

    out_dir = Path(output_dir) if output_dir else pdf_file.parent / f".audit_{pdf_file.stem}"
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(str(pdf_file))
    rendered: List[Path] = []
    mat = pymupdf.Matrix(zoom, zoom)
    for p_idx in range(len(doc)):
        pix = doc[p_idx].get_pixmap(matrix=mat)
        img_path = out_dir / f"page_{p_idx + 1:03d}.png"
        pix.save(str(img_path))
        rendered.append(img_path)
    doc.close()
    return rendered


def cleanup_audit_artifacts(output_dir: str) -> None:
    """Removes temporary rendered audit images."""
    target = Path(output_dir)
    if target.exists() and target.is_dir():
        shutil.rmtree(target, ignore_errors=True)


def print_audit_report(
    docx_path: str,
    forbidden_terms: Optional[Iterable[str]] = None,
    config: Optional[AuditConfig] = None,
) -> bool:
    """Prints a human-readable audit report and returns True if zero issues were found."""
    issues = audit_docx_text_and_xml(docx_path, forbidden_terms=forbidden_terms, config=config)
    print(f"=== DOCX PRE-FLIGHT AUDIT: {os.path.basename(docx_path)} ===")
    if not issues:
        print("PASS: 100% compliant with all typographical, BiDi, and table layout rules.")
        return True
    print(f"REJECT: Found {len(issues)} defect(s):")
    for i, iss in enumerate(issues, 1):
        print(f"  {i}. [{iss['type']}] at {iss['location']}: {iss['detail']}")
        if "text" in iss:
            print(f'     Preview: "{iss["text"]}"')
    return False


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage: persian-docx-audit <path_to_docx>")
        return 2
    passed = print_audit_report(sys.argv[1])
    return 0 if passed else 1
