# -*- coding: utf-8 -*-
"""Automated acceptance check for the 3134 operations quick-reference card.

Asserts on the DOCX source and the rendered PDF:
  - front checklist items == 20
  - front groups == 4
  - signin exception items == 5
  - review metrics == 6
  - 48h follow-up actions == 4
  - body font size >= 9pt (docx run sizes; PDF char sizes cross-checked)
  - PDF page count == 2 (A4 double sided)

Prints VERIFY_OK (exit 0) when all pass, otherwise prints VERIFY_FAIL (exit 1).
"""
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
DOCX = os.path.join(REPO, "source", "ops-quickcard.docx")
PDF = os.path.join(REPO, "dist", "ops-quickcard-A4.pdf")

MIN_BODY_PT = 9.0
results = []


def check(name, expected, actual, ok=None):
    if ok is None:
        ok = (expected == actual)
    results.append((name, expected, actual, ok))
    print("[%s] %s | expected=%s actual=%s" % ("PASS" if ok else "FAIL", name, expected, actual))


def para_texts_from_docx(path):
    from docx import Document
    doc = Document(path)
    return [p.text for p in doc.paragraphs]


def section_lines(paras, start_marker, end_marker):
    out = []
    active = False
    for t in paras:
        if not active:
            if t.strip().startswith(start_marker):
                active = True
            continue
        if end_marker and t.strip().startswith(end_marker):
            break
        out.append(t)
    return out


def main():
    if not os.path.exists(DOCX):
        print("missing", DOCX)
        print("VERIFY_FAIL")
        return 1
    paras = para_texts_from_docx(DOCX)

    # ---- front checklist items: "☐ NN ..." ----
    front_items = [t for t in paras if re.match(r"^☐\s*\d{2}\s", t)]
    check("front_checklist_items", 20, len(front_items))

    # ---- front groups: lines starting with circled digits ----
    groups = [t for t in paras if re.match(r"^[①②③④]\s", t)]
    check("front_groups", 4, len(groups))

    # ---- signin exception items ----
    seg = section_lines(paras, "一、签到异常处理", "二、复盘必填指标")
    signin = [t for t in seg if re.match(r"^\d+\.\s", t)]
    check("signin_exception_items", 5, len(signin))

    # ---- review metrics ----
    seg = section_lines(paras, "二、复盘必填指标", "三、会后 48 小时内必须完成")
    metrics = [t for t in seg if re.match(r"^☐\s*指标\s*\d+\s*[:：]", t)]
    check("review_metrics", 6, len(metrics))

    # ---- 48h follow ups ----
    seg = section_lines(paras, "三、会后 48 小时内必须完成", "说明")
    followups = [t for t in seg if re.match(r"^\d+\.\s", t)]
    check("followup_48h_actions", 4, len(followups))

    # ---- body font size from docx ----
    from docx import Document
    d = Document(DOCX)
    sizes = []
    for p in d.paragraphs:
        for r in p.runs:
            if r.text.strip() and r.font.size is not None:
                sizes.append(r.font.size.pt)
    min_size = min(sizes) if sizes else 0.0
    check("docx_min_font_pt", ">=%.1f" % MIN_BODY_PT, min_size,
          ok=(min_size >= MIN_BODY_PT - 1e-6))

    # ---- PDF cross-check ----
    pdf_pages = -1
    pdf_min_pt = -1.0
    try:
        import pdfplumber
        with pdfplumber.open(PDF) as pdf:
            pdf_pages = len(pdf.pages)
            psizes = []
            for pg in pdf.pages:
                for ch in pg.chars:
                    if ch.get("text", "").strip():
                        psizes.append(round(ch["size"], 2))
            pdf_min_pt = min(psizes) if psizes else 0.0
    except Exception as e:  # noqa: BLE001
        print("pdf parse warning:", e)
    check("pdf_pages", 2, pdf_pages)
    check("pdf_min_font_pt", ">=9.0", pdf_min_pt, ok=(pdf_min_pt >= 8.9))

    print("-" * 48)
    all_ok = all(r[3] for r in results)
    if all_ok:
        print("VERIFY_OK")
        return 0
    print("VERIFY_FAIL")
    return 1


if __name__ == "__main__":
    sys.exit(main())
