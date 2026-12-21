"""Programmatically verify first-appearance citation order in output/manuscript_JOI.docx."""

import re
from docx import Document

doc = Document("output/manuscript_JOI.docx")
paras = [p.text for p in doc.paragraphs if p.text.strip()]
ref_idx = paras.index("References")
body = "\n".join(paras[:ref_idx])
refs = paras[ref_idx + 1 :]

# Extract all numeric citation brackets [1], [1–3], [2, 5], etc. (ignore [95% CI] or [−3, +5])
first_seen = []
for m in re.finditer(r"\[([0-9,\s–-]+)\]", body):
    token = m.group(1).strip()
    # Skip non-citation brackets like [-3, +5]
    if token.startswith("-"):
        continue
    for part in token.split(","):
        part = part.strip()
        if "–" in part:
            a, b = map(int, part.split("–"))
            nums = list(range(a, b + 1))
        else:
            nums = [int(part)]
        for n in nums:
            if n not in first_seen:
                first_seen.append(n)

print("First-appearance order in body:", first_seen)
print("Total references in list:", len(refs))
assert first_seen == list(range(1, len(refs) + 1)), f"Mismatch! {first_seen}"
print(f"VERIFIED: Exact 1..{len(refs)} first-appearance order matches Reference list!")
