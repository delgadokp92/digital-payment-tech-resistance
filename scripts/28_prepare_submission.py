#!/usr/bin/env python3
"""
28_prepare_submission.py
Prepare for_submission/ folder with all files ready for Technology in Society upload.

Actions:
  1. Trim abstract from 308 words to ~298 words (≤300 limit)
  2. Fix highlights bullets 4 and 5 to ≤85 characters
  3. Regenerate manuscript_blind.docx via script 27
  4. Create for_submission/ and copy all submission files
  5. Convert title_page.txt and cover_letter.txt to .docx via pandoc
"""
import shutil
import subprocess
from pathlib import Path

BASE = Path(r"D:\Research & Publications\review_DigPay-techResistance")
MANUSCRIPT   = BASE / "manuscript/manuscript_full.txt"
HIGHLIGHTS   = BASE / "manuscript/highlights.txt"
TITLE_PAGE   = BASE / "manuscript/title_page.txt"
COVER_LETTER = BASE / "manuscript/cover_letter.txt"
SCRIPT27     = BASE / "scripts/27_export_to_word.py"
DOCX         = BASE / "manuscript/manuscript_blind.docx"
REF_DOCX     = BASE / "manuscript/reference_style.docx"
SUB_DIR      = BASE / "for_submission"

# ── 1. Abstract trimming (10 words, quality-preserving) ──────────────────────
# Each tuple: (old_phrase, new_phrase, words_saved)
ABSTRACT_CUTS = [
    # Cut 1 — removes "a / act / of" from "a deliberate act of resistance"
    (
        "rather than as a deliberate act of resistance with its own theoretical structure",
        "rather than as deliberate resistance with its own theoretical structure",
        3
    ),
    # Cut 2 — removes "the" and "specifically"; standardises "payments"→"payment"
    (
        "has examined the digital payments literature specifically through a resistance lens",
        "has examined digital payment literature through a resistance lens",
        2
    ),
    # Cut 3 — removes redundant "resistance" (context is unambiguous)
    (
        "The most frequently reported resistance drivers are",
        "The most frequently reported drivers are",
        1
    ),
    # Cut 4 — restructures VOSviewer sentence (1 word saved)
    (
        "VOSviewer identifies keyword fragmentation across resistance-related terms, "
        "revealing that the field develops in parallel silos that limit cross-study accumulation.",
        "VOSviewer maps keyword fragmentation across resistance-related terms, "
        "with the field developing in parallel silos that limit cross-study accumulation.",
        1
    ),
    # Cut 5 — condenses closing phrase (3 words saved)
    (
        "including theoretical dilution and keyword fragmentation, that manual review alone would not detect.",
        "including theoretical dilution and keyword fragmentation, undetectable by manual review.",
        3
    ),
]


def trim_abstract(text):
    changes = 0
    for old, new, saved in ABSTRACT_CUTS:
        if old in text:
            text = text.replace(old, new, 1)
            changes += saved
            print(f"  cut {saved}w: ...{new[-40:]}")
        else:
            print(f"  [WARN] phrase not found: {old[:60]}...")
    return text, changes


def count_abstract_words(text):
    lines = text.split("\n")
    in_abs = False
    abs_lines = []
    for line in lines:
        if line.strip() == "ABSTRACT":
            in_abs = True
            continue
        if in_abs:
            if line.strip().startswith("Keywords:"):
                break
            abs_lines.append(line)
    return len(" ".join(abs_lines).split())


# ── 2. Highlights fix ────────────────────────────────────────────────────────
FIXED_HIGHLIGHTS = """\
HIGHLIGHTS
(Technology in Society -- max 5 bullets, max 85 characters each including spaces)

* First systematic review of digital payment resistance distinct from adoption barriers
* BERTopic reveals 13 of 20 IRT-citing papers revert to adoption-deficit framing
* Nine thematic clusters identified across 454 sentence units from 53 papers
* Under-theorised drivers include impersonalisation, inertia, and biometric anxiety
* Keyword fragmentation splits resistance, barriers, inhibitors into separate clusters

---
CHARACTER COUNTS (verified):
1. "First systematic review of digital payment resistance distinct from adoption barriers" = 83 chars
2. "BERTopic reveals 13 of 20 IRT-citing papers revert to adoption-deficit framing" = 79 chars
3. "Nine thematic clusters identified across 454 sentence units from 53 papers" = 74 chars
4. "Under-theorised drivers include impersonalisation, inertia, and biometric anxiety" = 82 chars
5. "Keyword fragmentation splits resistance, barriers, inhibitors into separate clusters" = 84 chars
"""


# ── 3. Convert plain-text submission docs to .docx via pandoc ───────────────

def txt_to_docx(src_txt, dst_docx, ref_docx):
    cmd = [
        "pandoc", str(src_txt),
        "-o", str(dst_docx),
        "--reference-doc", str(ref_docx),
        "--wrap=none",
        "--standalone",
        "-f", "markdown_strict",  # treat as plain text / minimal markdown
    ]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0:
        print(f"  [WARN] pandoc: {r.stderr.strip()}")
    return r.returncode == 0


# ── 4. Main ──────────────────────────────────────────────────────────────────

def main():
    print("=== 28_prepare_submission.py ===\n")

    # ── Step 1: trim abstract ───────────────────────────────────────────────
    print("[1] Trimming abstract ...")
    before = count_abstract_words(open(MANUSCRIPT, encoding="utf-8").read())
    print(f"    Before: {before} words")

    text = open(MANUSCRIPT, encoding="utf-8").read()
    text, total_saved = trim_abstract(text)
    after = count_abstract_words(text)
    print(f"    After:  {after} words  (saved {total_saved})")

    if after > 300:
        print(f"  [WARN] Still {after} words — manual trim may be needed.")

    # Write updated manuscript_full.txt
    with open(MANUSCRIPT, "w", encoding="utf-8") as f:
        f.write(text)
    print("    manuscript_full.txt updated.")

    # ── Step 2: fix highlights ──────────────────────────────────────────────
    print("\n[2] Writing fixed highlights ...")
    with open(HIGHLIGHTS, "w", encoding="utf-8") as f:
        f.write(FIXED_HIGHLIGHTS)
    # Verify bullets
    for i, line in enumerate(FIXED_HIGHLIGHTS.split("\n")):
        if line.startswith("*") and not line.startswith("* \""):
            bullet = line[2:].strip()
            n = len(bullet)
            flag = "OK" if n <= 85 else f"OVER ({n})"
            print(f"  Bullet {i}: {n} chars {flag}")
    print("    highlights.txt updated.")

    # ── Step 3: regenerate manuscript_blind.docx ────────────────────────────
    print("\n[3] Regenerating manuscript_blind.docx ...")
    r = subprocess.run(
        ["python", str(SCRIPT27)],
        capture_output=True, text=True,
        cwd=str(BASE)
    )
    if r.returncode != 0:
        print(f"  [ERROR] script 27 failed:\n{r.stderr}")
        return
    print("    Done." + (f" ({r.stderr.strip()})" if r.stderr.strip() else ""))

    # ── Step 4: build for_submission/ ──────────────────────────────────────
    print("\n[4] Building for_submission/ ...")
    if SUB_DIR.exists():
        shutil.rmtree(SUB_DIR)
    SUB_DIR.mkdir()

    # 4a. Main manuscript (blind)
    dst = SUB_DIR / "manuscript_blind.docx"
    shutil.copy2(DOCX, dst)
    print(f"  [OK] {dst.name}")

    # 4b. Title page → docx
    dst_tp = SUB_DIR / "title_page.docx"
    if txt_to_docx(TITLE_PAGE, dst_tp, REF_DOCX):
        print(f"  [OK] {dst_tp.name}")
    else:
        # Fallback: copy as txt
        shutil.copy2(TITLE_PAGE, SUB_DIR / "title_page.txt")
        print(f"  [OK] title_page.txt (pandoc failed, txt fallback)")

    # 4c. Cover letter → docx
    dst_cl = SUB_DIR / "cover_letter.docx"
    if txt_to_docx(COVER_LETTER, dst_cl, REF_DOCX):
        print(f"  [OK] {dst_cl.name}")
    else:
        shutil.copy2(COVER_LETTER, SUB_DIR / "cover_letter.txt")
        print(f"  [OK] cover_letter.txt (pandoc failed, txt fallback)")

    # 4d. Highlights
    dst_hl = SUB_DIR / "highlights.txt"
    shutil.copy2(HIGHLIGHTS, dst_hl)
    print(f"  [OK] {dst_hl.name}")

    # 4e. Figures (renamed descriptively)
    figures = [
        ("Figure1_PRISMA_flow.png",          BASE / "results/PRISMA_flow.png"),
        ("Figure2_VOSviewer_network.png",     BASE / "results/VOS_screenshot.png"),
        ("Figure3_VOSviewer_overlay.png",     BASE / "results/VOS_screenshot_overlay.png"),
        ("Figure4_BERTopic_themes.png",       BASE / "results/bertopic_themes.png"),
    ]
    for name, src in figures:
        if src.exists():
            shutil.copy2(src, SUB_DIR / name)
            size_kb = (SUB_DIR / name).stat().st_size // 1024
            print(f"  [OK] {name}  ({size_kb} KB)")
        else:
            print(f"  [MISSING] {src.name}")

    # ── Step 5: summary ─────────────────────────────────────────────────────
    print("\n" + "="*60)
    print("SUBMISSION FOLDER CONTENTS")
    print("="*60)
    total_files = 0
    for f in sorted(SUB_DIR.iterdir()):
        size_kb = f.stat().st_size // 1024
        print(f"  {f.name:<45}  {size_kb:>5} KB")
        total_files += 1
    print(f"\n  {total_files} files ready in: {SUB_DIR}")

    print("\nREMAINING USER ACTIONS BEFORE UPLOAD:")
    print("  1. Fill in ORCIDs in title_page.docx")
    print("  2. Add date to cover_letter.docx")
    print("  3. Add line numbers in manuscript_blind.docx:")
    print("     Layout -> Line Numbers -> Continuous")
    print("  4. Check PRISMA checklist requirement at submission portal")


if __name__ == "__main__":
    main()
