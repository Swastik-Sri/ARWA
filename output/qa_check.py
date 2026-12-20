import math
from docx import Document

hl = open("output/highlights_JOI.txt", encoding="utf-8").read().splitlines()
for i, line in enumerate(hl, 1):
    txt = line.lstrip("• ").strip()
    print(f"HL{i} len={len(txt)}: {txt}")
    assert len(txt) <= 85

for name, path in (("JOI", "output/manuscript_JOI.docx"), ("QSS", "output/manuscript_QSS.docx")):
    d = Document(path)
    paras = [p.text for p in d.paragraphs if p.text.strip()]
    abs_idx = paras.index("Abstract") + 1
    kw_line = [p for p in paras if p.startswith("Keywords")][0]
    print(
        f"{name}: total_words={len(' '.join(paras).split())}, "
        f"abs_words={len(paras[abs_idx].split())}, "
        f"figs={len(d.inline_shapes)}, tables={len(d.tables)}, kw={kw_line[:20]!r}"
    )

for lbl, b in (
    ("TWFE", -0.526280),
    ("PairxYear", -0.738536),
    ("Fast lag=2", -1.027532),
    ("Slow lag>2", -1.027532 + 0.357054),
    ("k=+5", -1.273414),
):
    irr = math.exp(b)
    pct = (irr - 1.0) * 100.0
    print(f"Spot-check {lbl}: beta={b:.6f}, IRR={irr:.4f}, pct={pct:.1f}%")
