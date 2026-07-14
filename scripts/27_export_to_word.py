#!/usr/bin/env python3
"""
27_export_to_word.py
Generate manuscript_blind.docx from manuscript_full.txt via pandoc.
- Heading levels detected from numbering patterns
- Table 2 embedded inline after its first reference in Section 4.2
- Table 1 embedded as appendix after References
- Figures embedded where first mentioned in text
- Double-spaced, 12pt Times New Roman via reference.docx
"""
import subprocess
import csv
import re
from pathlib import Path
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_LINE_SPACING

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
MANUSCRIPT   = BASE / "manuscript/manuscript_full.txt"
TABLE1_CSV   = BASE / "results/table1_final.csv"
TABLE2_CSV   = BASE / "results/table2_themes.csv"
FIG1         = BASE / "results/PRISMA_flow.png"
FIG2         = BASE / "results/VOS_screenshot.png"
FIG3         = BASE / "results/VOS_screenshot_overlay.png"
FIG4         = BASE / "results/bertopic_themes.png"
OUTPUT_MD    = BASE / "manuscript/manuscript_blind.md"
OUTPUT_DOCX  = BASE / "manuscript/manuscript_blind.docx"
REF_DEFAULT  = BASE / "manuscript/reference_default.docx"
REF_DOCX     = BASE / "manuscript/reference_style.docx"


# ── 1. Create styled reference.docx ─────────────────────────────────────────

def create_reference_docx():
    # Get pandoc default reference.docx
    with open(str(REF_DEFAULT), "wb") as f:
        subprocess.run(
            ["pandoc", "--print-default-data-file", "reference.docx"],
            stdout=f, check=True
        )
    # Load and modify styles
    doc = Document(str(REF_DEFAULT))

    def set_style(name, size_pt, bold=False, italic=False, double=True,
                  space_before=0, space_after=0):
        try:
            st = doc.styles[name]
        except KeyError:
            return
        st.font.name = "Times New Roman"
        st.font.size = Pt(size_pt)
        st.font.bold  = bold
        st.font.italic = italic
        if double:
            st.paragraph_format.line_spacing_rule = WD_LINE_SPACING.DOUBLE
        st.paragraph_format.space_before = Pt(space_before)
        st.paragraph_format.space_after  = Pt(space_after)

    set_style("Normal",    12)
    set_style("Body Text", 12)
    set_style("Heading 1", 14, bold=True,  space_before=12, space_after=6)
    set_style("Heading 2", 12, bold=True,  space_before=8,  space_after=3)
    set_style("Heading 3", 12, bold=True,  italic=True, space_before=6, space_after=2)
    set_style("Compact",   10, double=False)  # used inside tables by pandoc

    doc.save(str(REF_DOCX))
    print(f"[OK] reference_style.docx created")


# ── 2. CSV -> markdown table ──────────────────────────────────────────────────

def csv_to_md(csv_path, key_find_limit=150):
    with open(csv_path, newline="", encoding="utf-8") as f:
        rows = list(csv.reader(f))
    if not rows:
        return ""
    headers = rows[0]
    data    = rows[1:]

    def clean(cell):
        return cell.replace("\n", " ").replace("\r", " ").replace("|", "\\|").strip()

    clean_h = [clean(h) for h in headers]
    clean_d = []
    for row in data:
        r = [clean(row[i]) if i < len(row) else "" for i, _ in enumerate(headers)]
        # Truncate Key Finding (last col) to keep table readable
        if key_find_limit and len(r) > 0:
            last = len(headers) - 1
            if len(r[last]) > key_find_limit:
                r[last] = r[last][:key_find_limit] + "..."
        clean_d.append(r)

    sep = ["---"] * len(clean_h)
    lines = ["| " + " | ".join(clean_h) + " |",
             "| " + " | ".join(sep)     + " |"]
    for row in clean_d:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


# ── 3. Manuscript -> Markdown ─────────────────────────────────────────────────

def fig_block(path, n, caption):
    p = str(path).replace("\\", "/")
    return f'\n\n![Figure {n}: {caption}]({p})\n\n**Figure {n}.** {caption}\n'


def convert_to_markdown(text, table2_md, table1_md):

    # --- heading conversion ---
    out_lines = []
    for line in text.split("\n"):
        s = line.strip()
        # bare all-caps labels: ABSTRACT, AI DISCLOSURE, REFERENCES
        if s in ("ABSTRACT", "AI DISCLOSURE", "REFERENCES"):
            out_lines.append(f"# {s}\n")
            continue
        # sub-subsections: 3.4.1.  or 3.4.1
        if re.match(r"^\d+\.\d+\.\d+\.?\s+\S", s):
            out_lines.append(f"### {s}")
            continue
        # subsections: 3.1.  or 4.1  or 5.1
        if re.match(r"^\d+\.\d+\.?\s+\S", s):
            out_lines.append(f"## {s}")
            continue
        # main sections: 1. INTRODUCTION … (all caps or mixed)
        if re.match(r"^\d+\.\s+[A-Z]", s) and len(s) < 80:
            out_lines.append(f"# {s}")
            continue
        out_lines.append(line)

    text = "\n".join(out_lines)

    # --- insert Figure 1 (PRISMA) after eligibility section ─────────────────
    anchor1 = "This process produced a final corpus of 53 eligible papers."
    text = text.replace(
        anchor1,
        anchor1 + fig_block(FIG1, 1, "PRISMA 2020 flow diagram.")
    )

    # --- insert Figure 4 (BERTopic) and Table 2 after their anchor ──────────
    anchor4 = "which were grouped into nine thematic areas (Figure 4)."
    text = text.replace(
        anchor4,
        anchor4
        + fig_block(FIG4, 4, "BERTopic theme distribution (sentence counts).")
        + "\n\n**Table 2.** BERTopic thematic clusters.\n\n"
        + table2_md + "\n"
    )

    # --- insert Figure 2 (VOSviewer network) after its anchor ───────────────
    anchor2 = "six clusters from 38 keywords across 46 papers (Figure 2)."
    text = text.replace(
        anchor2,
        anchor2 + fig_block(FIG2, 2, "VOSviewer keyword co-occurrence network (38 keywords, 6 clusters).")
    )

    # --- insert Figure 3 (temporal overlay) after its paragraph anchor ──────
    anchor3 = "while resistance, privacy, and face recognition keywords are associated with more recent publications (2022 to 2025)."
    text = text.replace(
        anchor3,
        anchor3 + fig_block(FIG3, 3, "VOSviewer temporal overlay (average publication year per keyword).")
    )

    # --- Table 1 as appendix after REFERENCES block ─────────────────────────
    appendix = (
        "\n\n# APPENDIX\n\n"
        "**Table 1.** Summary of included papers (n = 53).\n\n"
        + table1_md + "\n"
    )
    text = text.rstrip() + "\n" + appendix

    return text


# ── 4. Main ──────────────────────────────────────────────────────────────────

def main():
    print("=== 27_export_to_word.py ===")

    # Step 1: reference.docx
    print("\n[1] Creating reference_style.docx ...")
    create_reference_docx()

    # Step 2: read manuscript
    print("[2] Reading manuscript_full.txt ...")
    with open(MANUSCRIPT, encoding="utf-8") as f:
        text = f.read()

    # Step 3: tables
    print("[3] Converting CSV tables to markdown ...")
    table2_md = csv_to_md(TABLE2_CSV, key_find_limit=None)  # Table 2 is short
    table1_md = csv_to_md(TABLE1_CSV, key_find_limit=150)   # Table 1 is long

    # Step 4: markdown
    print("[4] Building markdown ...")
    md = convert_to_markdown(text, table2_md, table1_md)
    with open(OUTPUT_MD, "w", encoding="utf-8") as f:
        f.write(md)
    print(f"    Markdown written -> {OUTPUT_MD}")

    # Step 5: pandoc
    print("[5] Running pandoc ...")
    cmd = [
        "pandoc", str(OUTPUT_MD),
        "-o",              str(OUTPUT_DOCX),
        "--reference-doc", str(REF_DOCX),
        "--wrap=none",
        "--standalone",
        "--resource-path", str(BASE / "results"),
    ]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        print(f"[ERROR] pandoc:\n{r.stderr}")
        return
    if r.stderr:
        print(f"[WARN] {r.stderr.strip()}")
    print(f"\n[DONE] manuscript_blind.docx -> {OUTPUT_DOCX}")
    print("\nOne manual step remaining in Word:")
    print("  Layout -> Line Numbers -> Continuous")


if __name__ == "__main__":
    main()
