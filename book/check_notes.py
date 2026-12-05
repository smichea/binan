"""Check that every English footnote of the history appears in the built PDF.

Usage: python3 book/check_notes.py book/word/print/history_english_interior.pdf \\
           book/raw_files/history.md book/raw_files/introduction.md
WeasyPrint has dropped footnotes silently in the past (see _patch_weasyprint_footnotes
in build_pdf.py); run this after a build.
"""
import re, subprocess, sys, glob
pdf = sys.argv[1]
txt = subprocess.run(["pdftotext", pdf, "-"], capture_output=True, text=True).stdout
norm = lambda s: re.sub(r"[^a-z0-9]", "", s.lower())
T = norm(txt)
missing = 0
for md in sys.argv[2:]:
    for line in open(md):
        if re.search(r"\b(ng|ang|mga|sa)\b", line) and line.count(" ng ") > 2: continue  # Tagalog paragraph
        for n in re.findall(r"\{\{note:\s*(.*?)\}\}(?!\})", line):
            n = re.sub(r"\{\{page:[^}]*\}\}|\[([^\]]*)\]\([^)]*\)|[*_]", lambda m: m.group(1) or "", n)
            key = norm(n)[:40]
            if key and key not in T:
                missing += 1; print("MISSING:", md, n[:90])
print("missing", missing)
