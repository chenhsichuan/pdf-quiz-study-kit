#!/usr/bin/env python3
"""Universal CLI toolkit for converting PDF exam banks into explained Word docs and offline interactive HTML study files."""

import argparse
import base64
import html as html_lib
import io
import json
import os
import re
import sys
from typing import Any, Dict, List, Optional, Tuple

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

import fitz
import pdfplumber
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

FONT_MAIN = "微軟正黑體"
FONT_CODE = "Consolas"
COLOR_PRIMARY = RGBColor(0x1F, 0x4E, 0x79)
COLOR_TEXT = RGBColor(0x1A, 0x1A, 0x1A)
COLOR_MUTED = RGBColor(0x59, 0x59, 0x59)
COLOR_NOTE_TEXT = RGBColor(0x1F, 0x29, 0x37)
COLOR_STAR = RGBColor(0xC0, 0x00, 0x00)
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEX_HEADER_BG = "1F4E79"
HEX_ORIG_NOTE_BG = "EDF5FC"
HEX_NEW_NOTE_BG = "FFFFFF"
HEX_BORDER = "BFBFBF"


# ---------------------------------------------------------------------------
# Shared text & XML helpers
# ---------------------------------------------------------------------------
def normalize_answer(ans: str) -> str:
    return ans.strip().replace("Ｏ", "O").replace("Ｘ", "X")


def clean_note_text(raw: str) -> str:
    text = raw.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("$\\rightarrow$", "→").replace("$\\to$", "→")
    text = text.replace("**", "").replace("`", "")
    text = re.sub(r"^#{1,6}\s+", "", text, flags=re.MULTILINE)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def is_option_line(text: str) -> bool:
    return bool(re.match(r"^\s*(?:[1-6]\.\s|\([1-4]\)\s)", text))


def is_code_line(raw_line: str) -> bool:
    stripped = raw_line.strip()
    if not stripped:
        return False
    if raw_line.startswith("  ") and not is_option_line(raw_line):
        return True
    code_prefixes = (
        "import ", "from ", "client.", "client ", "client=", "poller",
        "response ", "response=", "result =", "body ", "body=", "speechsdk.",
        "model=", "input=", "input_url=", "base_url=", "prompt=",
        "...", "{", "}", "[", "]", '"', "）", ")",
    )
    if stripped.startswith(code_prefixes):
        return True
    if stripped.endswith(('"}', '",')) and '"' in stripped:
        return True
    return False


def join_wrapped_text(prev_raw: str, curr_raw: str) -> str:
    prev_space = prev_raw.endswith(" ")
    prev = prev_raw.rstrip()
    curr = curr_raw.lstrip()
    if not prev:
        return curr
    if not curr:
        return prev
    if (
        "http://" in prev
        or "https://" in prev
        or prev.endswith(("/", "<", "-", "_", "("))
        or curr.startswith((">", "/", ".", "-", "_", ")", "）", "。", "，", "：", "？", "！"))
    ):
        return prev + curr
    prev_ascii = bool(re.search(r"[A-Za-z0-9,.;:\])]$", prev))
    curr_ascii = bool(re.search(r"^[A-Za-z0-9(]", curr))
    if prev_ascii and curr_ascii:
        return prev + " " + curr
    if prev_space and (prev_ascii or curr_ascii):
        return prev + " " + curr
    return prev + curr


def set_run_font(run, font_name: str = FONT_MAIN, size_pt: float = 10.5, bold: bool = False, color: RGBColor = COLOR_TEXT):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), FONT_MAIN)
    rFonts.set(qn("w:cs"), FONT_MAIN)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:shd")):
        tcPr.remove(existing)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_width_cm(cell, width_cm: float):
    cell.width = Cm(width_cm)
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcW")):
        tcPr.remove(existing)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(int(round(width_cm * 567.0))))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def set_cell_margins(cell, top=80, bottom=80, left=110, right=110):
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(existing)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    tcPr.append(tcMar)


def configure_table_layout(table, col_widths_cm: List[float]):
    tblPr = table._tbl.tblPr
    for tag in ("w:tblLayout", "w:tblW", "w:tblBorders"):
        for ex in tblPr.findall(qn(tag)):
            tblPr.remove(ex)

    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(round(sum(col_widths_cm) * 567.0))))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    old_grid = table._tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        table._tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w in col_widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(round(w * 567.0))))
        new_grid.append(gc)
    tblPr.addnext(new_grid)

    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:left w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:right w:val="single" w:sz="6" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tblBorders>'
    ))


def set_row_flags(row, is_header: bool = False, cant_split: bool = True):
    trPr = row._tr.get_or_add_trPr()
    if is_header and trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))
    if cant_split and trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def add_page_number_field(paragraph, field_name: str):
    for kind, text in (("begin", None), ("instr", f" {field_name} "), ("separate", None), ("val", "1"), ("end", None)):
        r = paragraph.add_run()
        set_run_font(r, FONT_MAIN, 9, False, COLOR_MUTED)
        if kind in ("begin", "separate", "end"):
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r._r.append(fc)
        elif kind == "instr":
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = text
            r._r.append(it)
        else:
            r.text = text


def add_scaled_picture(paragraph, img_bytes: bytes, max_width_cm: float, max_height_cm: float):
    pix = fitz.Pixmap(img_bytes)
    ratio = pix.width / max(pix.height, 1)
    width_cm = max_width_cm
    height_cm = width_cm / ratio
    if height_cm > max_height_cm:
        height_cm = max_height_cm
        width_cm = height_cm * ratio
    paragraph.add_run().add_picture(io.BytesIO(img_bytes), width=Cm(width_cm))


# ---------------------------------------------------------------------------
# Subcommand 1: inspect-pdf
# ---------------------------------------------------------------------------
def cmd_inspect_pdf(args):
    doc = fitz.open(args.pdf)
    total_annots = 0
    yellow_pages = 0
    table_pages = 0
    images = []

    with pdfplumber.open(args.pdf) as pdf:
        for i, page in enumerate(pdf.pages):
            if page.find_tables():
                table_pages += 1
            fpage = doc[i]
            for a in fpage.annots() or []:
                if (a.info.get("content") or "").strip():
                    total_annots += 1
            for im in fpage.get_images(full=True):
                xref = im[0]
                base = doc.extract_image(xref)
                images.append({"page": i + 1, "xref": xref, "width": base["width"], "height": base["height"], "ext": base["ext"]})
            for d in fpage.get_drawings():
                fill = d.get("fill")
                if fill and len(fill) == 3 and fill[0] > 0.9 and fill[1] > 0.9 and fill[2] < 0.2:
                    yellow_pages += 1
                    break

    mode_guess = "table" if table_pages >= max(1, len(doc) // 2) else ("highlight" if yellow_pages >= 3 else "table")
    report = {
        "pdf": args.pdf,
        "pages": len(doc),
        "table_pages": table_pages,
        "yellow_highlight_pages": yellow_pages,
        "text_annotations": total_annots,
        "images": images,
        "recommended_mode": mode_guess,
    }
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(f"Inspected {args.pdf}: {len(doc)} pages, mode={mode_guess}, annots={total_annots}, images={len(images)} -> {args.output}")


# ---------------------------------------------------------------------------
# Subcommand 2: extract-pdf
# ---------------------------------------------------------------------------
def _save_image_asset(images_dir: Optional[str], name: str, img_bytes: bytes) -> Dict[str, Any]:
    if images_dir:
        os.makedirs(images_dir, exist_ok=True)
        path = os.path.join(images_dir, name)
        with open(path, "wb") as f:
            f.write(img_bytes)
        return {"kind": "image", "file": name}
    ext = name.rsplit(".", 1)[-1].lower()
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
    b64 = base64.b64encode(img_bytes).decode("ascii")
    return {"kind": "image", "src": f"data:{mime};base64,{b64}"}


def _extract_table_cell_items(
    fitz_doc: fitz.Document,
    fitz_page: fitz.Page,
    col2_bbox: Tuple[float, float, float, float],
    row_bbox: Tuple[float, float, float, float],
    pending_img: Optional[Tuple[bytes, str]],
    images_dir: Optional[str],
    img_prefix: str,
) -> List[Dict[str, Any]]:
    cx0, _, cx1, _ = col2_bbox
    _, ry0, _, ry1 = row_bbox
    raw_lines = []
    for b in fitz_page.get_text("dict").get("blocks", []):
        if b.get("type") != 0:
            continue
        for line in b.get("lines", []):
            lx0, ly0, lx1, ly1 = line["bbox"]
            lcx, lcy = (lx0 + lx1) / 2.0, (ly0 + ly1) / 2.0
            if cx0 - 2.0 <= lcx <= cx1 + 2.0 and ry0 <= lcy <= ry1:
                raw_lines.append({"y0": ly0, "x0": lx0, "x1": lx1, "raw": "".join(s.get("text", "") for s in line.get("spans", []))})
    raw_lines.sort(key=lambda r: (round(r["y0"], 1), r["x0"]))

    inline_imgs = []
    for img in fitz_page.get_images(full=True):
        xref = img[0]
        for rect in fitz_page.get_image_rects(xref):
            if ry0 <= (rect.y0 + rect.y1) / 2.0 <= ry1 and rect.x0 >= cx0 - 5.0:
                base = fitz_doc.extract_image(xref)
                inline_imgs.append((rect.y0, base["image"], base["ext"]))
    inline_imgs.sort(key=lambda x: x[0])

    events: List[Tuple[float, str, Any]] = []
    if pending_img is not None:
        events.append((-1.0, "image", pending_img))
    for iy0, ibytes, iext in inline_imgs:
        events.append((iy0, "image", (ibytes, iext)))
    for rl in raw_lines:
        stripped = rl["raw"].strip()
        if not stripped:
            kind = "blank"
        elif is_option_line(rl["raw"]):
            kind = "option"
        elif is_code_line(rl["raw"]):
            kind = "code"
        else:
            kind = "prose"
        events.append((rl["y0"], "line", {**rl, "kind": kind}))
    events.sort(key=lambda e: e[0])

    items: List[Dict[str, Any]] = []
    prev_meta = None
    img_counter = 0

    for _, etype, payload in events:
        if etype == "image":
            img_counter += 1
            ibytes, iext = payload
            items.append(_save_image_asset(images_dir, f"{img_prefix}_{img_counter}.{iext}", ibytes))
            prev_meta = None
            continue
        kind = payload["kind"]
        if kind == "blank":
            if items and items[-1]["kind"] not in ("blank", "image"):
                items.append({"kind": "blank", "text": ""})
            prev_meta = None
            continue
        if kind == "code":
            items.append({"kind": "code", "text": payload["raw"].rstrip()})
            prev_meta = None
            continue
        if kind == "option":
            items.append({"kind": "option", "text": re.sub(r" {2,}", " ", payload["raw"].strip())})
            prev_meta = payload
            continue
        if (
            items
            and items[-1]["kind"] in ("prose", "option")
            and prev_meta is not None
            and prev_meta["kind"] in ("prose", "option")
            and prev_meta["x1"] >= 490.0
            and (payload["y0"] - prev_meta["y0"]) <= 22.3
        ):
            merged = re.sub(r" {2,}", " ", join_wrapped_text(prev_meta["raw"], payload["raw"]))
            items[-1]["text"] = merged
            prev_meta = {**payload, "raw": merged + (" " if payload["raw"].endswith(" ") else "")}
        else:
            items.append({"kind": "prose", "text": re.sub(r" {2,}", " ", payload["raw"].strip())})
            prev_meta = payload

    while items and items[0]["kind"] == "blank":
        items.pop(0)
    while items and items[-1]["kind"] == "blank":
        items.pop()
    return items


def _extract_table_mode(pdf_path: str, images_dir: Optional[str]) -> Dict[str, Any]:
    fitz_doc = fitz.open(pdf_path)
    questions: List[Dict[str, Any]] = []
    sec_counts = {"TF": 0, "SC": 0, "MC": 0}
    cur_sec = "TF"
    pending_img: Optional[Tuple[bytes, str]] = None

    with pdfplumber.open(pdf_path) as pdf:
        for p_idx in range(len(pdf.pages)):
            p_page = pdf.pages[p_idx]
            f_page = fitz_doc[p_idx]
            page_txt = p_page.extract_text() or ""
            if "單選題" in page_txt:
                cur_sec = "SC"
            elif "複選題" in page_txt:
                cur_sec = "MC"
            elif "是非題" in page_txt:
                cur_sec = "TF"

            tables = p_page.find_tables()
            if not tables:
                continue

            page_rows = []
            for tbl in tables:
                for row in tbl.rows:
                    if len(row.cells) < 3:
                        continue
                    c0_txt = (p_page.crop(row.cells[0]).extract_text() or "").strip() if row.cells[0] else ""
                    c1_txt = (p_page.crop(row.cells[1]).extract_text() or "").strip() if row.cells[1] else ""
                    if c0_txt == "題號":
                        continue
                    if not c0_txt:
                        ry0, ry1 = row.bbox[1], row.bbox[3]
                        for im in f_page.get_images(full=True):
                            for rect in f_page.get_image_rects(im[0]):
                                if ry0 <= (rect.y0 + rect.y1) / 2.0 <= ry1:
                                    b = fitz_doc.extract_image(im[0])
                                    pending_img = (b["image"], b["ext"])
                                    break
                            if pending_img:
                                break
                        continue
                    if not c0_txt.isdigit():
                        continue
                    q_num = int(c0_txt)
                    sec_counts[cur_sec] += 1
                    qid = f"{cur_sec}-{q_num}"
                    items = _extract_table_cell_items(
                        fitz_doc, f_page, row.cells[2], row.bbox, pending_img, images_dir, qid
                    )
                    pending_img = None
                    sec_label = {"TF": "是非題", "SC": "單選題", "MC": "複選題"}[cur_sec]
                    sec_title = {
                        "TF": "AI-901 模擬試題（是非題）",
                        "SC": "AI-901（單選題）",
                        "MC": "AI-901（複選題）",
                    }[cur_sec]
                    rec = {
                        "id": qid,
                        "section": cur_sec,
                        "section_label": sec_label,
                        "section_title": sec_title,
                        "q_num": q_num,
                        "answer": normalize_answer(c1_txt),
                        "items": items,
                        "notes": "",
                        "is_orig_note": False,
                        "starred": False,
                        "star_count": 0,
                        "_row_bbox": row.bbox,
                    }
                    questions.append(rec)
                    page_rows.append(rec)

            # Map Text annotations on this page
            annots = []
            for a in f_page.annots() or []:
                c = (a.info.get("content") or "").strip()
                if c:
                    annots.append(((a.rect.y0 + a.rect.y1) / 2.0, clean_note_text(c)))
            annots.sort(key=lambda x: x[0])
            for ay, content in annots:
                matched = [r for r in page_rows if r["_row_bbox"][1] <= ay <= r["_row_bbox"][3]]
                target = matched[0] if matched else min(
                    page_rows, key=lambda r: min(abs(ay - r["_row_bbox"][1]), abs(ay - r["_row_bbox"][3]))
                )
                target["notes"] = (target["notes"] + "\n\n" + content).strip() if target["notes"] else content
                target["is_orig_note"] = True

    for q in questions:
        q.pop("_row_bbox", None)
    return {"source_pdf": pdf_path, "mode": "table", "questions": questions}


def _extract_highlight_mode(pdf_path: str, images_dir: Optional[str]) -> Dict[str, Any]:
    fitz_doc = fitz.open(pdf_path)
    questions: List[Dict[str, Any]] = []

    # Part 1: table pages before 第二部分
    part2_start_page = len(fitz_doc)
    for i, page in enumerate(fitz_doc):
        if "第二部分" in page.get_text("text"):
            part2_start_page = i
            break

    with pdfplumber.open(pdf_path) as pdf:
        for pno in range(part2_start_page):
            for tbl in pdf.pages[pno].find_tables():
                for row in tbl.extract():
                    vals = [c.strip() for c in row if c and c.strip()]
                    if len(vals) < 3 or not vals[0].isdigit():
                        continue
                    q_num = int(vals[0])
                    text = re.sub(r" {2,}", " ", re.sub(r"\s*\n\s*", "", " ".join(vals[2:]))).strip()
                    questions.append({
                        "id": f"TF-{q_num}",
                        "section": "TF",
                        "section_label": "是非題",
                        "section_title": "第一部分：是非題",
                        "q_num": q_num,
                        "answer": normalize_answer(vals[1]),
                        "items": [{"kind": "prose", "text": text}],
                        "notes": "",
                        "is_orig_note": False,
                        "starred": False,
                        "star_count": 0,
                    })

    # Parts 2..4: numbered blocks with yellow highlights & colored spans
    events = []
    for p_idx in range(part2_start_page, len(fitz_doc)):
        page = fitz_doc[p_idx]
        pno = p_idx + 1
        y_rects = [
            fitz.Rect(d["rect"])
            for d in page.get_drawings()
            if d.get("fill") and len(d["fill"]) == 3 and d["fill"][0] > 0.9 and d["fill"][1] > 0.9 and d["fill"][2] < 0.2
        ]
        for im in page.get_images(full=True):
            for rect in page.get_image_rects(im[0]):
                events.append((pno, rect.y0, "IMG", im[0]))
        for b in page.get_text("dict").get("blocks", []):
            if b.get("type") != 0:
                continue
            for l in b.get("lines", []):
                lrect = fitz.Rect(l["bbox"])
                raw = "".join(s.get("text", "") for s in l.get("spans", []))
                if not raw.strip():
                    continue
                is_y = any(not (lrect & yr).is_empty and (lrect & yr).get_area() > 5 for yr in y_rects)
                events.append((pno, lrect.y0, "LINE", raw.rstrip(), lrect.x1, is_y))
    events.sort(key=lambda e: (e[0], e[1]))

    sec_map = {
        "第二部分": ("SC", "單選題", "第二部分：單選題"),
        "第三部分": ("MC", "複選題", "第三部分：複選題"),
        "第四部分": ("SUP", "補充題庫", "第四部分：補充題庫"),
    }
    cur_sec = None
    cur_q = None
    grouped: List[Dict[str, Any]] = []

    for ev in events:
        pno, y0, kind = ev[0], ev[1], ev[2]
        if kind == "IMG":
            if cur_q is not None:
                cur_q["imgs"].append(ev[3])
            continue
        raw, x1, is_y = ev[3], ev[4], ev[5]
        s = raw.strip()
        switched = False
        for prefix, meta in sec_map.items():
            if s.startswith(prefix):
                cur_sec = meta
                cur_q = None
                switched = True
                break
        if switched:
            continue
        if re.fullmatch(r"第\s*\d+\s*頁.*", s) or (s.isdigit() and y0 > 780):
            continue
        m_q = re.match(r"^第\s*(\d+)\s*題(.*)$", s)
        if m_q and cur_sec:
            cur_q = {"sec": cur_sec, "num": int(m_q.group(1)), "extra": m_q.group(2).strip(), "lines": [], "imgs": []}
            grouped.append(cur_q)
            continue
        if cur_q is not None:
            cur_q["lines"].append({"raw": raw, "y0": y0, "x1": x1, "is_y": is_y})

    def lines_to_items(raw_list: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        out, prev = [], None
        for ln in raw_list:
            s = ln["raw"].strip()
            if not s:
                continue
            if is_code_line(s):
                out.append({"kind": "code", "text": ln["raw"].rstrip()})
                prev = None
            elif is_option_line(s):
                out.append({"kind": "option", "text": re.sub(r" {2,}", " ", s)})
                prev = {"x1": ln["x1"], "y0": ln["y0"]}
            elif prev is not None and prev["x1"] >= 505.0 and abs(ln["y0"] - prev["y0"]) <= 23.0:
                out[-1]["text"] = join_wrapped_text(out[-1]["text"], s)
                prev = {"x1": ln["x1"], "y0": ln["y0"]}
            else:
                out.append({"kind": "prose", "text": re.sub(r" {2,}", " ", s)})
                prev = {"x1": ln["x1"], "y0": ln["y0"]}
        return out

    for q in grouped:
        sec_key, sec_label, sec_title = q["sec"]
        q_num = q["num"]
        qid = f"{sec_key}-{q_num}"
        extra = q["extra"]
        lines = q["lines"]

        if "組合是非題" in extra:
            sub_ans = []
            cleaned = []
            for ln in lines:
                m_tf = re.match(r"^（([是否])）(.*)$", ln["raw"].strip())
                if m_tf:
                    sub_ans.append(m_tf.group(1))
                    cleaned.append({**ln, "raw": f"（　）{m_tf.group(2).strip()}"})
                else:
                    cleaned.append(ln)
            items = lines_to_items(cleaned)
            for it in items:
                it["text"] = re.sub(r"\(註：[^)]+\)", "", it["text"]).strip()
            ans_str = "\n".join(f"{i + 1}.{a}" for i, a in enumerate(sub_ans))
        elif "配對題" in extra:
            items = lines_to_items(lines)
            short_map = {"Fairness": "公平性", "Privacy and Security": "隱私安全", "Transparency": "透明度", "Reliability and safety": "可靠性"}
            new_items, ans_parts, idx_c = [], [], 1
            for it in items:
                hit = next((v for k, v in short_map.items() if it["text"].startswith(k)), None)
                if hit:
                    desc = it["text"].split("：", 1)[1].strip() if "：" in it["text"] else it["text"]
                    new_items.append({"kind": "option", "text": f"({idx_c}) ＿＿＿＿：{desc}"})
                    ans_parts.append(f"{idx_c}.{hit}")
                    idx_c += 1
                else:
                    new_items.append(it)
            items = new_items
            ans_str = "\n".join(ans_parts)
        elif "配對填空題" in extra:
            items = lines_to_items(lines)
            new_items, ans_parts, idx_c = [], [], 1
            for it in items:
                if "→" in it["text"]:
                    left, right = it["text"].split("→", 1)
                    new_items.append({"kind": "option", "text": f"({idx_c}) {left.strip()} → ____________"})
                    ans_parts.append(f"{idx_c}.{right.strip()}")
                    idx_c += 1
                else:
                    new_items.append(it)
            items = new_items
            ans_str = "\n".join(ans_parts)
        else:
            ans_nums = [
                m_o.group(1)
                for ln in lines
                if ln["is_y"]
                for m_o in [re.match(r"^([1-6])\.", ln["raw"].strip())]
                if m_o
            ]
            # Handle inline "第一空：..." / "第二空：..." answers
            inline_blanks = [re.match(r"^第([一二三四])空：\s*([1-6])\.", ln["raw"].strip()) for ln in lines]
            inline_hits = [m for m in inline_blanks if m]
            if inline_hits:
                filtered = [ln for ln in lines if not re.match(r"^第[一二三四]空：", ln["raw"].strip())]
                items = lines_to_items(filtered)
                ans_str = "\n".join(f"{m.group(1)}:{m.group(2)}" for m in inline_hits)
            else:
                items = lines_to_items(lines)
                ans_str = ",".join(ans_nums) if ans_nums else "TODO"

        for idx_im, xref in enumerate(q["imgs"], 1):
            b = fitz_doc.extract_image(xref)
            items.append(_save_image_asset(images_dir, f"{qid}_{idx_im}.{b['ext']}", b["image"]))

        questions.append({
            "id": qid,
            "section": sec_key,
            "section_label": sec_label,
            "section_title": sec_title,
            "q_num": q_num,
            "answer": ans_str,
            "items": items,
            "notes": "",
            "is_orig_note": False,
            "starred": False,
            "star_count": 0,
        })

    return {"source_pdf": pdf_path, "mode": "highlight", "questions": questions}


def cmd_extract_pdf(args):
    mode = args.mode
    if mode == "auto":
        doc = fitz.open(args.pdf)
        with pdfplumber.open(args.pdf) as pdf:
            table_pages = sum(1 for p in pdf.pages if p.find_tables())
        yellow_pages = sum(
            1
            for p in doc
            if any(
                d.get("fill") and len(d["fill"]) == 3 and d["fill"][0] > 0.9 and d["fill"][1] > 0.9 and d["fill"][2] < 0.2
                for d in p.get_drawings()
            )
        )
        mode = "table" if table_pages >= max(1, len(doc) // 2) else ("highlight" if yellow_pages >= 3 else "table")

    data = _extract_table_mode(args.pdf, args.images_dir) if mode == "table" else _extract_highlight_mode(args.pdf, args.images_dir)
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"Extracted {len(data['questions'])} questions (mode={mode}) -> {args.output}")


# ---------------------------------------------------------------------------
# Subcommand 3 & 4: export-batches & merge-notes
# ---------------------------------------------------------------------------
def cmd_export_batches(args):
    with open(args.input_json, "r", encoding="utf-8") as f:
        data = json.load(f)
    questions = data["questions"] if isinstance(data, dict) else data
    os.makedirs(args.output_dir, exist_ok=True)

    todo = []
    for q in questions:
        if args.only_empty_notes and (q.get("notes") or "").strip():
            continue
        todo.append({
            "id": q["id"],
            "section": q.get("section_label", q.get("section", "")),
            "q_num": q["q_num"],
            "answer": q["answer"].replace("\n", " / "),
            "question": "\n".join(it.get("text", "") for it in q["items"] if it.get("text")),
        })

    bs = max(1, args.batch_size)
    written = 0
    for idx in range(0, len(todo), bs):
        chunk = todo[idx: idx + bs]
        bpath = os.path.join(args.output_dir, f"batch_{written + 1:02d}.json")
        with open(bpath, "w", encoding="utf-8") as f:
            json.dump(chunk, f, ensure_ascii=False, indent=2)
        written += 1
    print(f"Exported {len(todo)} items into {written} batch file(s) -> {args.output_dir}")


def cmd_merge_notes(args):
    with open(args.input_json, "r", encoding="utf-8") as f:
        data = json.load(f)
    questions = data["questions"] if isinstance(data, dict) else data

    notes_map: Dict[str, str] = {}
    for fname in sorted(os.listdir(args.notes_dir)):
        if not fname.endswith(".json"):
            continue
        with open(os.path.join(args.notes_dir, fname), "r", encoding="utf-8") as f:
            part = json.load(f)
        for k, v in part.items():
            notes_map[k] = clean_note_text(str(v))

    missing = []
    errata = []
    for q in questions:
        qid = q["id"]
        existing = (q.get("notes") or "").strip()
        if args.preserve_existing and existing:
            q["notes"] = clean_note_text(existing)
        elif qid in notes_map and notes_map[qid]:
            q["notes"] = notes_map[qid]
        elif existing:
            q["notes"] = clean_note_text(existing)
        else:
            missing.append(qid)
        if "【題庫答案勘誤提醒】" in q.get("notes", ""):
            errata.append(qid)

    if missing:
        raise SystemExit(f"Missing explanations for {len(missing)} items: {missing[:10]}")

    out_obj = {**data, "questions": questions} if isinstance(data, dict) else questions
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(out_obj, f, ensure_ascii=False, indent=2)
    print(f"Merged notes for {len(questions)} questions (errata={errata}) -> {args.output}")


# ---------------------------------------------------------------------------
# Subcommand 5: build-docx
# ---------------------------------------------------------------------------
def _resolve_image_bytes(item: Dict[str, Any], images_dir: Optional[str]) -> bytes:
    if item.get("src", "").startswith("data:image/"):
        _, b64 = item["src"].split(",", 1)
        return base64.b64decode(b64)
    if item.get("file"):
        p = item["file"] if os.path.isabs(item["file"]) or not images_dir else os.path.join(images_dir, item["file"])
        with open(p, "rb") as f:
            return f.read()
    raise ValueError(f"Unresolvable image item: {item}")


def _load_stars_map(stars_json: Optional[str]) -> Dict[str, int]:
    if not stars_json:
        return {}
    with open(stars_json, "r", encoding="utf-8") as f:
        raw = json.load(f)
    if isinstance(raw, dict) and "stars" in raw and isinstance(raw["stars"], dict):
        raw = raw["stars"]
    out: Dict[str, int] = {}
    for k, v in raw.items():
        if isinstance(v, list):
            for num in v:
                out[f"{k}-{num}"] = 1
        else:
            n = int(v)
            if n > 0:
                out[k] = n
    return out


def cmd_build_docx(args):
    with open(args.input_json, "r", encoding="utf-8") as f:
        data = json.load(f)
    questions = data["questions"] if isinstance(data, dict) else data
    stars_override = _load_stars_map(args.stars_json)

    col_widths = [1.40, 2.10, 12.86, 10.80]  # 27.16 cm usable Landscape A4
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = FONT_MAIN
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = COLOR_TEXT
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        rFonts.set(qn(attr), FONT_MAIN)

    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    sec.top_margin, sec.bottom_margin = Cm(1.15), Cm(1.45)
    sec.footer_distance = Cm(0.65)
    sec.left_margin = sec.right_margin = Cm(1.27)
    sec.different_first_page_header_footer = True

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(fp.add_run(f"{args.title}｜第 "), FONT_MAIN, 9, False, COLOR_MUTED)
    add_page_number_field(fp, "PAGE")
    set_run_font(fp.add_run(" 頁 / 共 "), FONT_MAIN, 9, False, COLOR_MUTED)
    add_page_number_field(fp, "NUMPAGES")
    set_run_font(fp.add_run(" 頁"), FONT_MAIN, 9, False, COLOR_MUTED)

    # Cover
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(48)
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(14)
    set_run_font(p_title.add_run(args.title), FONT_MAIN, 26, True, COLOR_PRIMARY)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(10)
    set_run_font(p_sub.add_run(args.subtitle), FONT_MAIN, 12.5, False, COLOR_MUTED)

    # Group by section in order of appearance
    sec_order: List[Tuple[str, str]] = []
    by_sec: Dict[str, List[Dict[str, Any]]] = {}
    for q in questions:
        sk = q["section"]
        if sk not in by_sec:
            by_sec[sk] = []
            sec_order.append((sk, q.get("section_title", q.get("section_label", sk))))
        by_sec[sk].append(q)

    for sk, stitle in sec_order:
        doc.add_page_break()
        ps = doc.add_paragraph()
        ps.paragraph_format.space_after = Pt(6)
        ps.paragraph_format.keep_with_next = True
        set_run_font(ps.add_run(stitle), FONT_MAIN, 15, True, COLOR_PRIMARY)

        table = doc.add_table(rows=1, cols=4)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        configure_table_layout(table, col_widths)

        hdr = table.rows[0]
        set_row_flags(hdr, is_header=True, cant_split=True)
        for idx, htxt in enumerate(("題號", "答案", "題目", "說明")):
            c = hdr.cells[idx]
            set_cell_width_cm(c, col_widths[idx])
            set_cell_margins(c, top=90, bottom=90, left=100, right=100)
            set_cell_shading(c, HEX_HEADER_BG)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            hp = c.paragraphs[0]
            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            hp.paragraph_format.space_after = Pt(0)
            set_run_font(hp.add_run(htxt), FONT_MAIN, 11, True, COLOR_WHITE)

        for q in by_sec[sk]:
            row = table.add_row()
            set_row_flags(row, is_header=False, cant_split=True)
            qid = q["id"]
            star_n = stars_override.get(qid, int(q.get("star_count", 1 if q.get("starred") else 0)))

            # Col 0: 題號
            c0 = row.cells[0]
            set_cell_width_cm(c0, col_widths[0])
            set_cell_margins(c0, top=80, bottom=80, left=45 if star_n else 110, right=45 if star_n else 110)
            c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p0 = c0.paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p0.paragraph_format.space_after = Pt(0)
            if star_n > 0:
                star_txt = "*" * star_n if star_n <= 4 else f"★×{star_n} "
                set_run_font(p0.add_run(star_txt), FONT_MAIN, 10.5, True, COLOR_STAR)
            set_run_font(p0.add_run(str(q["q_num"])), FONT_MAIN, 10.5, True, COLOR_PRIMARY)

            # Col 1: 答案
            c1 = row.cells[1]
            set_cell_width_cm(c1, col_widths[1])
            set_cell_margins(c1, top=80, bottom=80, left=60, right=60)
            c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            ans_color = COLOR_WHITE if args.hide_answers else COLOR_TEXT
            ans_lines = [ln.strip() for ln in str(q["answer"]).split("\n") if ln.strip()] or [""]
            for li, ln in enumerate(ans_lines):
                ap = c1.paragraphs[0] if li == 0 else c1.add_paragraph()
                ap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                ap.paragraph_format.space_after = Pt(1.5 if li < len(ans_lines) - 1 else 0)
                set_run_font(ap.add_run(ln), FONT_MAIN, 10.0, True, ans_color)

            # Col 2: 題目
            c2 = row.cells[2]
            set_cell_width_cm(c2, col_widths[2])
            set_cell_margins(c2)
            c2.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            p2_0 = c2.paragraphs[0]
            used = False
            for it in q["items"]:
                tp = p2_0 if not used else c2.add_paragraph()
                used = True
                kind = it.get("kind", "prose")
                if kind == "blank":
                    tp.paragraph_format.space_after = Pt(2)
                    set_run_font(tp.add_run(""), FONT_MAIN, 4.0)
                elif kind == "image":
                    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    tp.paragraph_format.space_before = Pt(4)
                    tp.paragraph_format.space_after = Pt(4)
                    add_scaled_picture(tp, _resolve_image_bytes(it, args.images_dir), 11.8, 6.5)
                elif kind == "code":
                    tp.paragraph_format.left_indent = Cm(0.35)
                    tp.paragraph_format.space_after = Pt(0)
                    tp.paragraph_format.line_spacing = 1.08
                    set_run_font(tp.add_run(it["text"].replace(" ", "\u00A0")), FONT_CODE, 9.5, False, COLOR_TEXT)
                else:
                    tp.paragraph_format.space_after = Pt(2.0 if kind == "prose" else 1.5)
                    tp.paragraph_format.line_spacing = 1.15
                    set_run_font(tp.add_run(it["text"]), FONT_MAIN, 10.5, False, COLOR_TEXT)

            # Col 3: 說明
            c3 = row.cells[3]
            set_cell_width_cm(c3, col_widths[3])
            set_cell_margins(c3)
            c3.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            note_txt = clean_note_text(q.get("notes") or "")
            p3_0 = c3.paragraphs[0]
            p3_0.paragraph_format.space_after = Pt(0)
            if note_txt:
                set_cell_shading(c3, HEX_ORIG_NOTE_BG if q.get("is_orig_note") else HEX_NEW_NOTE_BG)
                blocks = [b.strip() for b in note_txt.split("\n\n") if b.strip()]
                is_long = len(note_txt) > 500
                nsize, nspace, nafter = (9.0, 1.10, 2.0) if is_long else (9.5, 1.15, 2.5)
                for bi, blk in enumerate(blocks):
                    np = p3_0 if bi == 0 else c3.add_paragraph()
                    np.paragraph_format.space_after = Pt(nafter if bi < len(blocks) - 1 else 0)
                    np.paragraph_format.line_spacing = nspace
                    for li, ln in enumerate(blk.split("\n")):
                        if li > 0:
                            np.add_run().add_break()
                        set_run_font(np.add_run(ln), FONT_MAIN, nsize, False, COLOR_NOTE_TEXT)

    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    doc.save(args.output)
    print(f"Built DOCX ({len(questions)} questions) -> {args.output}")


# ---------------------------------------------------------------------------
# Subcommand 6: build-html (supports JSON or DOCX input)
# ---------------------------------------------------------------------------
def _load_questions_from_docx(docx_path: str) -> List[Dict[str, Any]]:
    doc = Document(docx_path)
    questions = []
    for t_idx, tbl in enumerate(doc.tables):
        for r_idx in range(1, len(tbl.rows)):
            row = tbl.rows[r_idx]
            c0 = row.cells[0].text.strip()
            star_m = re.match(r"^(\*+|★×(\d+)\s*)?(\d+)$", c0)
            if not star_m:
                continue
            prefix, mult, num_s = star_m.group(1), star_m.group(2), star_m.group(3)
            q_num = int(num_s)
            star_count = int(mult) if mult else (len(prefix) if prefix else 0)

            ans_lines = [p.text.strip() for p in row.cells[1].paragraphs if p.text.strip()]
            answer = "\n".join(ans_lines)

            items = []
            for p in row.cells[2].paragraphs:
                if p.text.strip():
                    is_code = any(
                        r.text.strip() and (
                            r.font.name == FONT_CODE or (
                                r._r.find(qn("w:rPr")) is not None
                                and r._r.find(qn("w:rPr")).find(qn("w:rFonts")) is not None
                                and r._r.find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:ascii")) == FONT_CODE
                            )
                        )
                        for r in p.runs
                    )
                    if is_code:
                        items.append({"kind": "code", "text": p.text.replace("\u00A0", " ").rstrip()})
                    elif is_option_line(p.text):
                        items.append({"kind": "option", "text": p.text.strip()})
                    else:
                        items.append({"kind": "prose", "text": p.text.strip()})
                for blip in p._p.findall(".//" + qn("a:blip")):
                    rid = blip.get(qn("r:embed"))
                    if rid and rid in doc.part.related_parts:
                        part = doc.part.related_parts[rid]
                        b64 = base64.b64encode(part.blob).decode("ascii")
                        items.append({"kind": "image", "src": f"data:{part.content_type};base64,{b64}"})

            tcPr = row.cells[3]._tc.find(qn("w:tcPr"))
            shd = tcPr.find(qn("w:shd")) if tcPr is not None else None
            is_orig = shd is not None and (shd.get(qn("w:fill")) or "").upper() == HEX_ORIG_NOTE_BG

            note_blocks = []
            for p in row.cells[3].paragraphs:
                lines = [""]
                for el in p._p.iter():
                    if el.tag == qn("w:t") and el.text:
                        lines[-1] += el.text
                    elif el.tag == qn("w:br"):
                        lines.append("")
                cleaned = [ln.strip() for ln in lines if ln.strip()]
                if cleaned:
                    note_blocks.append("\n".join(cleaned))

            sec_key = f"SEC{t_idx + 1}"
            sec_label = f"第{t_idx + 1}部分"
            sec_title = f"第 {t_idx + 1} 部分"
            questions.append({
                "id": f"{sec_key}-{q_num}",
                "section": sec_key,
                "section_label": sec_label,
                "section_title": sec_title,
                "q_num": q_num,
                "answer": answer,
                "items": items,
                "notes": "\n\n".join(note_blocks),
                "is_orig_note": is_orig,
                "starred": star_count > 0,
                "star_count": star_count,
            })
    return questions


def _format_stars(count: int) -> str:
    if count <= 0:
        return ""
    if count <= 4:
        return "*" * count
    return f"★×{count} "


def _render_html_blocks(items: List[Dict[str, Any]], images_dir: Optional[str]) -> str:
    parts = []
    code_buf: List[str] = []

    def flush_code():
        if code_buf:
            parts.append(f'<pre class="q-code"><code>{html_lib.escape(chr(10).join(code_buf))}</code></pre>')
            code_buf.clear()

    for it in items:
        kind = it.get("kind", "prose")
        if kind == "blank":
            continue
        if kind == "code":
            code_buf.append(it["text"])
            continue
        flush_code()
        if kind == "image":
            raw = _resolve_image_bytes(it, images_dir)
            src = it.get("src") or f"data:image/png;base64,{base64.b64encode(raw).decode('ascii')}"
            parts.append(f'<div class="q-img-wrap"><img class="q-img" src="{src}" alt="題目附圖" loading="lazy"></div>')
        elif kind == "option":
            parts.append(f'<div class="q-opt">{html_lib.escape(it["text"])}</div>')
        else:
            parts.append(f'<p class="q-prose">{html_lib.escape(it["text"])}</p>')
    flush_code()
    return "\n".join(parts)


def _render_html_notes(notes: str, is_orig: bool) -> str:
    badge = '<span class="orig-badge">原 PDF 註解</span>' if is_orig else ""
    parts = [badge] if badge else []
    for blk in [b.strip() for b in clean_note_text(notes).split("\n\n") if b.strip()]:
        esc = "<br>".join(html_lib.escape(ln) for ln in blk.split("\n"))
        if "【題庫答案勘誤提醒】" in blk:
            parts.append(f'<div class="errata-callout">{esc}</div>')
        else:
            parts.append(f'<p class="note-p">{esc}</p>')
    return "\n".join(parts)


def cmd_build_html(args):
    if args.input_json:
        with open(args.input_json, "r", encoding="utf-8") as f:
            raw = json.load(f)
        questions = raw["questions"] if isinstance(raw, dict) else raw
    elif args.input_docx:
        questions = _load_questions_from_docx(args.input_docx)
    else:
        raise SystemExit("Must pass either --input-json or --input-docx")

    stars_override = _load_stars_map(args.stars_json)
    for q in questions:
        if q["id"] in stars_override:
            q["star_count"] = stars_override[q["id"]]
            q["starred"] = q["star_count"] > 0

    sec_meta: List[Tuple[str, str, int]] = []
    sec_counts: Dict[str, int] = {}
    sec_labels: Dict[str, str] = {}
    sec_titles: Dict[str, str] = {}
    for q in questions:
        sk = q["section"]
        sec_counts[sk] = sec_counts.get(sk, 0) + 1
        sec_labels[sk] = q.get("section_label", sk)
        sec_titles[sk] = q.get("section_title", sec_labels[sk])
    for sk, cnt in sec_counts.items():
        sec_meta.append((sk, sec_labels[sk], cnt))

    default_stars = {
        q["qid"] if "qid" in q else q["id"]: int(q.get("star_count", 1 if q.get("starred") else 0))
        for q in questions
        if int(q.get("star_count", 1 if q.get("starred") else 0)) > 0
    }
    saved_payload = json.dumps(
        {"savedAt": 0, "defaultStars": default_stars, "stars": default_stars},
        ensure_ascii=False, separators=(",", ":"),
    ).replace("</", "<\\/")

    rows_parts = []
    last_sec = None
    for q in questions:
        sk = q["section"]
        if sk != last_sec:
            last_sec = sk
            rows_parts.append(f'<tr class="sec-divider" data-sec-header="{sk}"><td colspan="4">{html_lib.escape(sec_titles[sk])}</td></tr>')

        scount = int(q.get("star_count", 1 if q.get("starred") else 0))
        row_cls = "q-row is-starred" if scount > 0 else "q-row"
        is_orig = bool(q.get("is_orig_note"))
        note_cls = "note-td is-orig-note" if is_orig else "note-td"
        ans_html = "<br>".join(html_lib.escape(ln) for ln in str(q["answer"]).split("\n") if ln.strip())
        q_html = _render_html_blocks(q["items"], args.images_dir)
        n_html = _render_html_notes(q.get("notes", ""), is_orig)

        search_blob = html_lib.escape(" ".join([
            q["id"], str(q["q_num"]), sec_labels[sk],
            *[it.get("text", "") for it in q["items"] if it.get("text")],
            q.get("notes", ""),
        ]).lower())

        rows_parts.append(
            f'<tr class="{row_cls}" data-qid="{q["id"]}" data-sec="{sk}" '
            f'data-starred="{"true" if scount > 0 else "false"}" data-star-count="{scount}" data-search="{search_blob}">\n'
            f'  <td class="num-td"><button type="button" class="num-btn" title="點一下 +1 星號；右鍵 -1 星號">'
            f'<span class="star-mark">{html_lib.escape(_format_stars(scount))}</span>'
            f'<span class="q-num">{q["q_num"]}</span></button>'
            f'<div class="sec-tag">{html_lib.escape(sec_labels[sk])}</div>'
            f'<div class="star-actions">'
            f'<button type="button" class="star-dec" title="減少 1 顆星號" aria-label="減少星號">−</button>'
            f'<button type="button" class="star-clear" title="取消此題所有星號" aria-label="取消全部星號">✕</button>'
            f'</div></td>\n'
            f'  <td class="ans-td"><div class="reveal-box ans-box" tabindex="0" role="button" aria-label="顯示或隱藏答案">'
            f'<span class="reveal-hint ans-hint">移入看答案</span>'
            f'<span class="reveal-val ans-val">{ans_html}</span>'
            f'<span class="pin-dot" title="已固定顯示">●</span></div></td>\n'
            f'  <td class="q-td">{q_html}</td>\n'
            f'  <td class="{note_cls}"><div class="reveal-box note-box" tabindex="0" role="button" aria-label="顯示或隱藏說明">'
            f'<div class="reveal-hint note-hint">移入看詳解（點擊可固定）</div>'
            f'<div class="reveal-val note-val">{n_html}</div></div></td>\n'
            f'</tr>'
        )

    sec_btns = [f'<button type="button" class="btn active" data-sec="ALL">全部 ({len(questions)})</button>']
    for sk, slabel, cnt in sec_meta:
        sec_btns.append(f'<button type="button" class="btn" data-sec="{sk}">{html_lib.escape(slabel)} ({cnt})</button>')

    star_total = len(default_stars)
    multi_total = sum(1 for v in default_stars.values() if v >= 2)
    storage_key = args.storage_key or ("quiz_kit_" + re.sub(r"[^a-zA-Z0-9_]", "_", os.path.basename(args.output))[:40])
    default_filename = os.path.basename(args.output)
    sec_init = ", ".join(f"{sk}: 0" for sk, _, _ in sec_meta)

    html_out = f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{html_lib.escape(args.title)}｜互動刷題詳解版</title>
<script id="saved-stars-data" type="application/json">{saved_payload}</script>
<style>
  :root {{ --navy:#1F4E79; --navy-dark:#163A5A; --bg:#F4F7FA; --card:#FFF; --border:#DCE3EC; --text:#1A202C; --muted:#5A6778; --star:#C00000; --star-bg:#FFF9F9; --orig-bg:#F0F7FF; --amber-bg:#FFFBEB; --amber-border:#D97706; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:"Microsoft JhengHei","微軟正黑體","PingFang TC","Noto Sans TC",sans-serif; background:var(--bg); color:var(--text); line-height:1.55; }}
  .page-header {{ background:linear-gradient(135deg,#1F4E79 0%,#2B6CB0 100%); color:#fff; padding:20px 28px 16px; }}
  .page-header h1 {{ margin:0 0 6px; font-size:22px; }}
  .page-header p {{ margin:0; font-size:13.5px; opacity:.92; }}
  .toolbar {{ position:sticky; top:0; z-index:50; background:rgba(255,255,255,.97); backdrop-filter:blur(6px); border-bottom:1px solid var(--border); box-shadow:0 2px 8px rgba(15,23,42,.06); padding:10px 24px; }}
  .toolbar-row {{ max-width:1460px; margin:0 auto; display:flex; flex-wrap:wrap; align-items:center; gap:8px; }}
  .btn-group {{ display:inline-flex; flex-wrap:wrap; gap:6px; align-items:center; }}
  .btn {{ appearance:none; border:1px solid var(--border); background:#fff; color:var(--text); padding:6px 11px; border-radius:7px; font-size:13px; font-family:inherit; font-weight:600; cursor:pointer; transition:all .15s ease; white-space:nowrap; }}
  .btn:hover {{ border-color:#93B4D7; background:#F0F6FC; }}
  .btn.active {{ background:var(--navy); color:#fff; border-color:var(--navy); }}
  .btn.star-btn.active {{ background:var(--star); border-color:var(--star); color:#fff; }}
  .btn.toggle-btn.active {{ background:#0F766E; border-color:#0F766E; color:#fff; }}
  .btn.save-btn {{ background:#EFF6FF; border-color:#93C5FD; color:#1E40AF; }}
  .btn.save-btn:hover {{ background:#DBEAFE; border-color:#60A5FA; }}
  .search-wrap {{ position:relative; display:inline-flex; align-items:center; flex:1 1 180px; max-width:260px; }}
  .search-input {{ width:100%; padding:6px 28px 6px 10px; border:1px solid var(--border); border-radius:7px; font-size:13px; font-family:inherit; outline:none; }}
  .search-input:focus {{ border-color:var(--navy); box-shadow:0 0 0 2px rgba(31,78,121,.15); }}
  .search-clear {{ position:absolute; right:6px; background:none; border:none; color:var(--muted); font-size:15px; cursor:pointer; display:none; padding:2px 5px; }}
  .search-clear.visible {{ display:inline-block; }}
  .status-bar {{ max-width:1460px; margin:6px auto 0; display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; font-size:12.5px; color:var(--muted); }}
  .status-count strong {{ color:var(--navy); }}
  .save-toast {{ color:#0F766E; font-weight:600; margin-left:8px; }}
  .main-wrap {{ max-width:1460px; margin:16px auto 40px; padding:0 18px; }}
  .table-card {{ background:var(--card); border:1px solid var(--border); border-radius:10px; box-shadow:0 4px 16px rgba(15,23,42,.05); overflow-x:auto; }}
  table.quiz-table {{ width:100%; border-collapse:collapse; table-layout:fixed; min-width:920px; }}
  col.col-num {{ width:94px; }} col.col-ans {{ width:128px; }} col.col-q {{ width:50%; }} col.col-note {{ width:auto; }}
  thead th {{ background:var(--navy); color:#fff; font-size:14px; font-weight:700; padding:11px 10px; text-align:center; border-right:1px solid rgba(255,255,255,.18); }}
  thead th:last-child {{ border-right:none; }}
  tr.sec-divider td {{ background:#E8F0F8; color:var(--navy-dark); font-size:15px; font-weight:700; padding:10px 14px; border-top:2px solid #B6CBE0; border-bottom:1px solid var(--border); }}
  tr.q-row td {{ border-bottom:1px solid var(--border); border-right:1px solid var(--border); vertical-align:top; padding:12px 13px; }}
  tr.q-row td:last-child {{ border-right:none; }}
  tr.q-row:hover {{ background:#FAFBFD; }}
  tr.q-row.is-starred td.num-td {{ border-left:4px solid var(--star); background:var(--star-bg); }}
  tr.q-row.hidden-row, tr.sec-divider.hidden-row {{ display:none; }}
  td.num-td {{ text-align:center; vertical-align:middle!important; font-weight:700; color:var(--navy); font-size:15px; padding:10px 6px!important; }}
  .num-btn {{ appearance:none; background:transparent; border:1px solid transparent; border-radius:6px; padding:3px 5px; font-family:inherit; font-size:15px; font-weight:700; color:var(--navy); cursor:pointer; display:inline-flex; align-items:center; justify-content:center; white-space:nowrap; }}
  .num-btn:hover {{ background:#EFF6FF; border-color:#BFDBFE; }}
  tr.q-row.is-starred .num-btn:hover {{ background:#FEE2E2; border-color:#FCA5A5; }}
  .star-mark {{ color:var(--star); font-weight:800; margin-right:1px; letter-spacing:-.5px; }}
  .sec-tag {{ margin-top:2px; font-size:11px; font-weight:500; color:var(--muted); }}
  .star-actions {{ margin-top:5px; display:flex; justify-content:center; gap:4px; }}
  tr.q-row:not(.is-starred) .star-actions {{ display:none; }}
  .star-dec, .star-clear {{ appearance:none; border:1px solid #E2E8F0; background:#fff; color:#64748B; border-radius:4px; font-size:11px; line-height:1; padding:2px 6px; cursor:pointer; font-family:inherit; font-weight:700; }}
  .star-dec:hover {{ background:#FEF2F2; border-color:#FCA5A5; color:var(--star); }}
  .star-clear:hover {{ background:#DC2626; border-color:#DC2626; color:#fff; }}
  td.ans-td {{ text-align:center; vertical-align:middle!important; padding:10px 8px!important; }}
  .reveal-box {{ position:relative; border-radius:8px; cursor:pointer; outline:none; transition:background-color .15s ease,border-color .15s ease; }}
  .ans-box {{ min-height:46px; display:flex; align-items:center; justify-content:center; border:1px dashed #CBD5E1; background:#F8FAFC; padding:7px 8px; }}
  .ans-hint {{ position:absolute; inset:0; display:flex; align-items:center; justify-content:center; font-size:12px; color:#64748B; font-weight:600; user-select:none; pointer-events:none; transition:opacity .12s ease; }}
  .ans-val {{ display:block; text-align:center; font-size:14.5px; line-height:1.4; font-weight:800; color:var(--navy-dark); opacity:0; filter:blur(6px); user-select:none; transition:opacity .14s ease,filter .14s ease; }}
  .pin-dot {{ position:absolute; top:3px; right:5px; font-size:9px; color:#0F766E; opacity:0; }}
  .ans-box:hover, .ans-box.pinned, body.show-all-answers .ans-box {{ background:#EFF6FF; border-style:solid; border-color:#93C5FD; }}
  .ans-box:hover .ans-hint, .ans-box.pinned .ans-hint, body.show-all-answers .ans-box .ans-hint {{ opacity:0; }}
  .ans-box:hover .ans-val, .ans-box.pinned .ans-val, body.show-all-answers .ans-box .ans-val {{ opacity:1; filter:none; user-select:text; }}
  .ans-box.pinned .pin-dot {{ opacity:1; }}
  td.note-td.is-orig-note {{ background:var(--orig-bg); }}
  .note-box {{ min-height:54px; padding:8px 10px; border:1px dashed #CBD5E1; background:rgba(248,250,252,.7); }}
  .note-td.is-orig-note .note-box {{ background:rgba(237,245,252,.85); border-color:#BFDBFE; }}
  .note-hint {{ position:absolute; inset:0; display:flex; align-items:center; justify-content:center; font-size:12.5px; font-weight:600; color:#64748B; text-align:center; padding:8px; user-select:none; z-index:2; transition:opacity .14s ease; }}
  .note-val {{ font-size:13.5px; color:#1F2937; opacity:.06; filter:blur(5px); user-select:none; transition:opacity .16s ease,filter .16s ease; }}
  .note-box:hover, .note-box.pinned, body.show-all-notes .note-box {{ border-style:solid; border-color:#CBD5E1; background:#fff; }}
  .note-td.is-orig-note .note-box:hover, .note-td.is-orig-note .note-box.pinned, body.show-all-notes .note-td.is-orig-note .note-box {{ background:var(--orig-bg); border-color:#93C5FD; }}
  .note-box:hover .note-hint, .note-box.pinned .note-hint, body.show-all-notes .note-box .note-hint {{ opacity:0; pointer-events:none; }}
  .note-box:hover .note-val, .note-box.pinned .note-val, body.show-all-notes .note-box .note-val {{ opacity:1; filter:none; user-select:text; }}
  .orig-badge {{ display:inline-block; font-size:11px; font-weight:700; color:#1E40AF; background:#DBEAFE; padding:1px 7px; border-radius:999px; margin-bottom:6px; }}
  .note-p {{ margin:0 0 8px; }} .note-p:last-child {{ margin-bottom:0; }}
  .errata-callout {{ margin-top:6px; padding:8px 10px; background:var(--amber-bg); border-left:4px solid var(--amber-border); border-radius:4px; color:#78350F; font-size:13px; }}
  .q-prose {{ margin:0 0 8px; font-size:14.5px; }}
  .q-opt {{ margin:4px 0; padding-left:4px; font-size:14px; }}
  .q-code {{ margin:8px 0 10px; padding:10px 12px; background:#F1F5F9; border:1px solid #E2E8F0; border-radius:6px; font-family:Consolas,"Courier New",monospace; font-size:13px; line-height:1.45; overflow-x:auto; white-space:pre; color:#0F172A; }}
  .q-img-wrap {{ margin:8px 0; text-align:center; }} .q-img {{ max-width:100%; height:auto; border:1px solid var(--border); border-radius:6px; }}
  .empty-state {{ display:none; text-align:center; padding:36px 16px; color:var(--muted); font-size:15px; }} .empty-state.visible {{ display:block; }}
  @media print {{ .toolbar,.star-actions,.ans-hint,.note-hint,.pin-dot {{ display:none!important; }} .ans-val,.note-val {{ opacity:1!important; filter:none!important; }} .table-card {{ box-shadow:none; border:none; }} }}
</style>
</head>
<body>
<header class="page-header">
  <h1>{html_lib.escape(args.title)}｜互動刷題詳解版</h1>
  <p>{html_lib.escape(args.subtitle)}｜共 {len(questions)} 題（含 <span id="headerStarCount">{star_total}</span> 題 * 重點星號題）</p>
</header>
<div class="toolbar">
  <div class="toolbar-row">
    <div class="btn-group" id="secFilters">{"".join(sec_btns)}</div>
    <div class="btn-group">
      <button type="button" class="btn star-btn" id="btnStarOnly">★ 僅顯示重點星號題 (<span id="starFilterCount">{star_total}</span>)</button>
      <button type="button" class="btn star-btn" id="btnMultiStarOnly" title="只顯示標記 2 顆以上星號的題目">★★+ (<span id="multiStarCount">{multi_total}</span>)</button>
    </div>
    <div class="search-wrap">
      <input type="text" class="search-input" id="searchInput" placeholder="搜尋題號、關鍵字或詳解...">
      <button type="button" class="search-clear" id="searchClear" title="清除搜尋">✕</button>
    </div>
    <div class="btn-group">
      <button type="button" class="btn toggle-btn" id="btnShowAllAns">顯示全部答案</button>
      <button type="button" class="btn toggle-btn" id="btnShowAllNotes">顯示全部說明</button>
      <button type="button" class="btn" id="btnResetPins">重置固定項目</button>
      <button type="button" class="btn save-btn" id="btnSaveHtml">💾 保存進度到 HTML 檔</button>
      <button type="button" class="btn" id="btnResetStars">↺ 還原預設星號</button>
    </div>
  </div>
  <div class="status-bar">
    <div class="status-count">目前顯示：<strong id="visibleCount">{len(questions)}</strong> / {len(questions)} 題 <span class="save-toast" id="saveToast"></span></div>
    <div>操作提示：<strong>點題號</strong>可累加星號（右鍵或按 <code>−</code> 減星，<code>✕</code> 取消）；<strong>移入</strong>「答案／說明」即顯示，點擊可固定。</div>
  </div>
</div>
<main class="main-wrap">
  <div class="table-card">
    <table class="quiz-table">
      <colgroup><col class="col-num"><col class="col-ans"><col class="col-q"><col class="col-note"></colgroup>
      <thead><tr><th>題號</th><th>答案</th><th>題目</th><th>說明</th></tr></thead>
      <tbody id="quizBody">{"".join(rows_parts)}</tbody>
    </table>
    <div class="empty-state" id="emptyState">找不到符合條件的題目，請調整篩選或搜尋關鍵字。</div>
  </div>
</main>
<script>
(function () {{
  const STORAGE_KEY = {json.dumps(storage_key)};
  const DEFAULT_FILENAME = {json.dumps(default_filename, ensure_ascii=False)};
  let activeSec = "ALL", starOnly = false, multiStarOnly = false, query = "";
  const secButtons = document.querySelectorAll("#secFilters .btn");
  const btnStarOnly = document.getElementById("btnStarOnly");
  const btnMultiStarOnly = document.getElementById("btnMultiStarOnly");
  const searchInput = document.getElementById("searchInput");
  const searchClear = document.getElementById("searchClear");
  const btnShowAllAns = document.getElementById("btnShowAllAns");
  const btnShowAllNotes = document.getElementById("btnShowAllNotes");
  const btnResetPins = document.getElementById("btnResetPins");
  const btnSaveHtml = document.getElementById("btnSaveHtml");
  const btnResetStars = document.getElementById("btnResetStars");
  const visibleCountEl = document.getElementById("visibleCount");
  const headerStarCountEl = document.getElementById("headerStarCount");
  const starFilterCountEl = document.getElementById("starFilterCount");
  const multiStarCountEl = document.getElementById("multiStarCount");
  const saveToastEl = document.getElementById("saveToast");
  const emptyStateEl = document.getElementById("emptyState");
  const quizBody = document.getElementById("quizBody");
  const qRows = Array.from(document.querySelectorAll("tr.q-row"));
  const secDividers = Array.from(document.querySelectorAll("tr.sec-divider"));
  let defaultStars = {{}}, embeddedSavedAt = 0;

  function formatStars(n) {{ return n <= 0 ? "" : (n <= 4 ? "*".repeat(n) : "★×" + n + " "); }}
  function setRowStarsDOM(row, count) {{
    const n = Math.max(0, Math.floor(Number(count) || 0));
    row.dataset.starCount = String(n);
    row.dataset.starred = n > 0 ? "true" : "false";
    row.classList.toggle("is-starred", n > 0);
    const m = row.querySelector(".star-mark");
    if (m) m.textContent = formatStars(n);
  }}
  function collectStarsMap() {{
    const map = {{}};
    for (const r of qRows) {{ const n = Number(r.dataset.starCount || 0); if (n > 0) map[r.dataset.qid] = n; }}
    return map;
  }}
  function updateStarCounters() {{
    let st = 0, mt = 0;
    for (const r of qRows) {{ const n = Number(r.dataset.starCount || 0); if (n >= 1) st++; if (n >= 2) mt++; }}
    if (headerStarCountEl) headerStarCountEl.textContent = String(st);
    if (starFilterCountEl) starFilterCountEl.textContent = String(st);
    if (multiStarCountEl) multiStarCountEl.textContent = String(mt);
    return st;
  }}
  function showToast(msg) {{ if (saveToastEl) saveToastEl.textContent = msg; }}
  function persistLS(map, ts) {{ try {{ localStorage.setItem(STORAGE_KEY, JSON.stringify({{ savedAt: ts, stars: map }})); return true; }} catch (e) {{ return false; }} }}
  function applyStarsMap(map) {{
    const m = map && typeof map === "object" ? map : {{}};
    for (const r of qRows) setRowStarsDOM(r, m[r.dataset.qid] || 0);
    return updateStarCounters();
  }}
  function loadInitialStars() {{
    let embStars = {{}};
    const dEl = document.getElementById("saved-stars-data");
    if (dEl && dEl.textContent) {{
      try {{ const p = JSON.parse(dEl.textContent); embeddedSavedAt = typeof p.savedAt === "number" ? p.savedAt : 0; defaultStars = p.defaultStars || {{}}; embStars = p.stars || defaultStars; }} catch (e) {{}}
    }}
    let chosen = embStars, fromLs = false;
    try {{
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {{ const p = JSON.parse(raw); if (p && typeof p.savedAt === "number" && p.savedAt >= embeddedSavedAt && p.stars) {{ chosen = p.stars; fromLs = true; }} }}
    }} catch (e) {{}}
    const tot = applyStarsMap(chosen);
    if (fromLs) showToast("✓ 已自動載入上次星號紀錄（共 " + tot + " 題有星號）");
  }}
  function updateRowStars(row, nextN) {{
    setRowStarsDOM(row, nextN);
    const tot = updateStarCounters();
    applyFilters();
    const ok = persistLS(collectStarsMap(), Date.now());
    showToast(ok ? "✓ 已自動儲存星號紀錄（共 " + tot + " 題有星號）" : "⚠ 瀏覽器限制本機自動暫存，請點「保存進度到 HTML 檔」");
  }}
  function applyFilters() {{
    const q = query.trim().toLowerCase();
    const visSec = {{ {sec_init} }};
    let tot = 0;
    for (const r of qRows) {{
      const s = r.dataset.sec, cnt = Number(r.dataset.starCount || 0);
      const show = (activeSec === "ALL" || s === activeSec) && (!starOnly || cnt >= 1) && (!multiStarOnly || cnt >= 2) && (!q || r.dataset.search.includes(q));
      r.classList.toggle("hidden-row", !show);
      if (show) {{ tot++; visSec[s]++; }}
    }}
    for (const d of secDividers) d.classList.toggle("hidden-row", visSec[d.dataset.secHeader] === 0);
    visibleCountEl.textContent = String(tot);
    emptyStateEl.classList.toggle("visible", tot === 0);
  }}
  secButtons.forEach((b) => b.addEventListener("click", () => {{ activeSec = b.dataset.sec; secButtons.forEach((x) => x.classList.toggle("active", x === b)); applyFilters(); }}));
  btnStarOnly.addEventListener("click", () => {{ starOnly = !starOnly; if (starOnly) {{ multiStarOnly = false; btnMultiStarOnly.classList.remove("active"); }} btnStarOnly.classList.toggle("active", starOnly); applyFilters(); }});
  btnMultiStarOnly.addEventListener("click", () => {{ multiStarOnly = !multiStarOnly; if (multiStarOnly) {{ starOnly = false; btnStarOnly.classList.remove("active"); }} btnMultiStarOnly.classList.toggle("active", multiStarOnly); applyFilters(); }});
  searchInput.addEventListener("input", () => {{ query = searchInput.value; searchClear.classList.toggle("visible", query.length > 0); applyFilters(); }});
  searchClear.addEventListener("click", () => {{ searchInput.value = ""; query = ""; searchClear.classList.remove("visible"); applyFilters(); searchInput.focus(); }});
  btnShowAllAns.addEventListener("click", () => {{ const on = document.body.classList.toggle("show-all-answers"); btnShowAllAns.classList.toggle("active", on); btnShowAllAns.textContent = on ? "隱藏全部答案" : "顯示全部答案"; }});
  btnShowAllNotes.addEventListener("click", () => {{ const on = document.body.classList.toggle("show-all-notes"); btnShowAllNotes.classList.toggle("active", on); btnShowAllNotes.textContent = on ? "隱藏全部說明" : "顯示全部說明"; }});
  btnResetPins.addEventListener("click", () => document.querySelectorAll(".reveal-box.pinned").forEach((el) => el.classList.remove("pinned")));
  btnResetStars.addEventListener("click", () => {{
    if (!confirm("確定要還原為預設星號標記嗎？這會清除您目前自訂的星號紀錄。")) return;
    const tot = applyStarsMap(defaultStars);
    applyFilters();
    persistLS(collectStarsMap(), Date.now());
    showToast("↺ 已還原為預設星號標記（共 " + tot + " 題）");
  }});
  btnSaveHtml.addEventListener("click", async () => {{
    const now = Date.now(), cur = collectStarsMap();
    persistLS(cur, now);
    const payload = JSON.stringify({{ savedAt: now, defaultStars, stars: cur }}).replace(/<\\//g, "<\\\\/");
    const liveEl = document.getElementById("saved-stars-data");
    if (liveEl) liveEl.textContent = payload;
    const clone = document.documentElement.cloneNode(true);
    const cb = clone.querySelector("body"); if (cb) cb.classList.remove("show-all-answers", "show-all-notes");
    const cs = clone.querySelector("#searchInput"); if (cs) {{ cs.value = ""; cs.removeAttribute("value"); }}
    const cc = clone.querySelector("#searchClear"); if (cc) cc.classList.remove("visible");
    clone.querySelectorAll("#secFilters .btn").forEach((b) => b.classList.toggle("active", b.dataset.sec === "ALL"));
    ["#btnStarOnly", "#btnMultiStarOnly", "#btnShowAllAns", "#btnShowAllNotes"].forEach((s) => {{ const e = clone.querySelector(s); if (e) e.classList.remove("active"); }});
    const ca = clone.querySelector("#btnShowAllAns"); if (ca) ca.textContent = "顯示全部答案";
    const cn = clone.querySelector("#btnShowAllNotes"); if (cn) cn.textContent = "顯示全部說明";
    clone.querySelectorAll(".reveal-box.pinned").forEach((e) => e.classList.remove("pinned"));
    clone.querySelectorAll("tr.q-row, tr.sec-divider").forEach((e) => e.classList.remove("hidden-row"));
    const ce = clone.querySelector("#emptyState"); if (ce) ce.classList.remove("visible");
    const cv = clone.querySelector("#visibleCount"); if (cv) cv.textContent = String(qRows.length);
    const ct = clone.querySelector("#saveToast"); if (ct) ct.textContent = "";
    const cd = clone.querySelector("#saved-stars-data"); if (cd) cd.textContent = payload;
    const fullHtml = "<!DOCTYPE html>\\n" + clone.outerHTML;
    if (typeof window.showSaveFilePicker === "function") {{
      try {{
        const h = await window.showSaveFilePicker({{ suggestedName: DEFAULT_FILENAME, types: [{{ description: "HTML 網頁檔", accept: {{ "text/html": [".html"] }} }}] }});
        const w = await h.createWritable(); await w.write(fullHtml); await w.close();
        showToast("✓ 已將最新星號進度寫入 HTML 檔！"); return;
      }} catch (err) {{ if (err && err.name === "AbortError") return; }}
    }}
    const blob = new Blob([fullHtml], {{ type: "text/html;charset=utf-8" }});
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a"); a.href = url; a.download = DEFAULT_FILENAME;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast("✓ 已匯出含最新星號進度的 HTML 檔！");
  }});
  quizBody.addEventListener("click", (e) => {{
    const nb = e.target.closest(".num-btn"); if (nb) {{ updateRowStars(nb.closest("tr.q-row"), Number(nb.closest("tr.q-row").dataset.starCount || 0) + 1); return; }}
    const db = e.target.closest(".star-dec"); if (db) {{ updateRowStars(db.closest("tr.q-row"), Number(db.closest("tr.q-row").dataset.starCount || 0) - 1); return; }}
    const cb = e.target.closest(".star-clear"); if (cb) {{ updateRowStars(cb.closest("tr.q-row"), 0); return; }}
    const box = e.target.closest(".reveal-box"); if (!box) return;
    const sel = window.getSelection(); if (sel && sel.toString().length > 0) return;
    box.classList.toggle("pinned");
  }});
  quizBody.addEventListener("contextmenu", (e) => {{
    const nb = e.target.closest(".num-btn"); if (!nb) return;
    e.preventDefault();
    const r = nb.closest("tr.q-row"); if (r) updateRowStars(r, Number(r.dataset.starCount || 0) - 1);
  }});
  quizBody.addEventListener("keydown", (e) => {{
    if (e.key !== "Enter" && e.key !== " ") return;
    const box = e.target.closest(".reveal-box"); if (!box) return;
    e.preventDefault(); box.classList.toggle("pinned");
  }});
  loadInitialStars();
  applyFilters();
}})();
</script>
</body>
</html>
"""
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        f.write(html_out)
    print(f"Built interactive HTML ({len(questions)} questions, {star_total} starred) -> {args.output}")


# ---------------------------------------------------------------------------
# Subcommand 7: sync-stars (HTML -> DOCX)
# ---------------------------------------------------------------------------
def cmd_sync_stars(args):
    with open(args.from_html, "r", encoding="utf-8") as f:
        htxt = f.read()

    starred_by_sec: Dict[int, Dict[int, int]] = {}
    m_data = re.search(r'<script id="saved-stars-data" type="application/json">(.*?)</script>', htxt, re.DOTALL)
    # Build mapping from DOM rows to table index order
    sec_order: List[str] = []
    dom_rows = re.findall(r'data-qid="([^"]+)"[^>]*data-sec="([^"]+)"[^>]*data-starred="(true|false)"(?:\s+data-star-count="(\d+)")?', htxt)
    if not dom_rows:
        raise SystemExit("No data-qid rows found in HTML")

    for _, sec, _, _ in dom_rows:
        if sec not in sec_order:
            sec_order.append(sec)

    stars_json = json.loads(m_data.group(1)).get("stars", {}) if m_data else {}
    for qid, sec, st, cnt in dom_rows:
        t_idx = sec_order.index(sec)
        q_num = int(qid.rsplit("-", 1)[-1])
        val = stars_json.get(qid, int(cnt) if cnt else (1 if st == "true" else 0))
        if val > 0:
            starred_by_sec.setdefault(t_idx, {})[q_num] = int(val)

    doc = Document(args.input_docx)
    total_starred = 0
    for t_idx, tbl in enumerate(doc.tables):
        tmap = starred_by_sec.get(t_idx, {})
        for r_idx in range(1, len(tbl.rows)):
            c0 = tbl.rows[r_idx].cells[0]
            q_num = int(re.search(r"\d+$", c0.text.strip()).group(0))
            p = c0.paragraphs[0]
            p.clear()
            cnt = tmap.get(q_num, 0)
            if cnt > 0:
                set_cell_margins(c0, top=80, bottom=80, left=45, right=45)
                set_run_font(p.add_run(_format_stars(cnt)), FONT_MAIN, 10.5, True, COLOR_STAR)
                set_run_font(p.add_run(str(q_num)), FONT_MAIN, 10.5, True, COLOR_PRIMARY)
                total_starred += 1
            else:
                set_cell_margins(c0, top=80, bottom=80, left=110, right=110)
                set_run_font(p.add_run(str(q_num)), FONT_MAIN, 10.5, True, COLOR_PRIMARY)

    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    doc.save(args.output)
    print(f"Synced {total_starred} starred questions from HTML -> {args.output}")


# ---------------------------------------------------------------------------
# Subcommand 8: verify
# ---------------------------------------------------------------------------
def cmd_verify(args):
    if args.docx:
        doc = Document(args.docx)
        total = 0
        starred = 0
        for tbl in doc.tables:
            for r_idx in range(1, len(tbl.rows)):
                row = tbl.rows[r_idx]
                assert len(row.cells) == 4
                c0 = row.cells[0].text.strip()
                if c0.startswith(("*", "★")):
                    starred += 1
                ans = row.cells[1].text.strip()
                assert ans != "", f"Empty answer at row {r_idx}"
                if args.expect_hidden_answers:
                    for p in row.cells[1].paragraphs:
                        for r in p.runs:
                            assert r.font.color.rgb == COLOR_WHITE, "Expected white hidden answer"
                note = "\n".join(p.text for p in row.cells[3].paragraphs).strip()
                assert note != "", f"Empty note at row {r_idx}"
                total += 1
        if args.expected_total is not None:
            assert total == args.expected_total, f"DOCX total={total} != {args.expected_total}"
        if args.expected_stars is not None:
            assert starred == args.expected_stars, f"DOCX stars={starred} != {args.expected_stars}"
        print(f"DOCX verified OK: total={total}, starred={starred}")

    if args.html:
        with open(args.html, "r", encoding="utf-8") as f:
            txt = f.read()
        assert "<script src=" not in txt and '<link rel="stylesheet"' not in txt, "External dependency found"
        rows = re.findall(r'data-qid="([^"]+)"[^>]*data-starred="(true|false)"', txt)
        total = len(rows)
        starred = sum(1 for _, st in rows if st == "true")
        if args.expected_total is not None:
            assert total == args.expected_total, f"HTML total={total} != {args.expected_total}"
        if args.expected_stars is not None:
            assert starred == args.expected_stars, f"HTML stars={starred} != {args.expected_stars}"
        print(f"HTML verified OK: total={total}, starred={starred}, offline=True")


def main():
    parser = argparse.ArgumentParser(description="PDF Quiz Study Kit CLI")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p1 = sub.add_parser("inspect-pdf")
    p1.add_argument("--pdf", required=True)
    p1.add_argument("--output", required=True)
    p1.set_defaults(func=cmd_inspect_pdf)

    p2 = sub.add_parser("extract-pdf")
    p2.add_argument("--pdf", required=True)
    p2.add_argument("--output", required=True)
    p2.add_argument("--images-dir", default=None)
    p2.add_argument("--mode", choices=("auto", "table", "highlight"), default="auto")
    p2.set_defaults(func=cmd_extract_pdf)

    p3 = sub.add_parser("export-batches")
    p3.add_argument("--input-json", required=True)
    p3.add_argument("--output-dir", required=True)
    p3.add_argument("--batch-size", type=int, default=40)
    p3.add_argument("--only-empty-notes", action="store_true")
    p3.set_defaults(func=cmd_export_batches)

    p4 = sub.add_parser("merge-notes")
    p4.add_argument("--input-json", required=True)
    p4.add_argument("--notes-dir", required=True)
    p4.add_argument("--output", required=True)
    p4.add_argument("--preserve-existing", action="store_true")
    p4.set_defaults(func=cmd_merge_notes)

    p5 = sub.add_parser("build-docx")
    p5.add_argument("--input-json", required=True)
    p5.add_argument("--output", required=True)
    p5.add_argument("--title", default="模擬試題")
    p5.add_argument("--subtitle", default="含完整詳解說明")
    p5.add_argument("--hide-answers", action="store_true")
    p5.add_argument("--stars-json", default=None)
    p5.add_argument("--images-dir", default=None)
    p5.set_defaults(func=cmd_build_docx)

    p6 = sub.add_parser("build-html")
    p6.add_argument("--input-json", default=None)
    p6.add_argument("--input-docx", default=None)
    p6.add_argument("--output", required=True)
    p6.add_argument("--title", default="模擬試題")
    p6.add_argument("--subtitle", default="互動刷題詳解版")
    p6.add_argument("--storage-key", default=None)
    p6.add_argument("--stars-json", default=None)
    p6.add_argument("--images-dir", default=None)
    p6.set_defaults(func=cmd_build_html)

    p7 = sub.add_parser("sync-stars")
    p7.add_argument("--from-html", required=True)
    p7.add_argument("--input-docx", required=True)
    p7.add_argument("--output", required=True)
    p7.set_defaults(func=cmd_sync_stars)

    p8 = sub.add_parser("verify")
    p8.add_argument("--docx", default=None)
    p8.add_argument("--html", default=None)
    p8.add_argument("--expected-total", type=int, default=None)
    p8.add_argument("--expected-stars", type=int, default=None)
    p8.add_argument("--expect-hidden-answers", action="store_true")
    p8.set_defaults(func=cmd_verify)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
