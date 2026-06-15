from docx import Document
doc = Document(r"e:\Miss Joli\New folder\joli paper FINAL.docx")
paras = [p for p in doc.paragraphs if p.text.strip()]
checks = [
    ('Abstract has meta-analysis', 'meta-analysis'),
    ('Discussion quantitative para', 'first to pool OHIP-14'),
    ('Conclusion has g=0.877', 'g=0.877'),
    ('Data avail has GitHub', 'github.com'),
    ('Section 3.8 present', '3.8 Meta-Analysis'),
    ('Section 3.8.3 Zamora', 'Zamora-Martinez et al. [14]\nat 6 months'),
]
found = set()
for p in paras:
    t = p.text
    for label, kw in checks:
        if kw.lower() in t.lower() and label not in found:
            safe = t[:200].encode('ascii','replace').decode('ascii')
            print(f'[OK] {label}')
            print(f'     >> {safe[:120]}')
            found.add(label)

for label, kw in checks:
    if label not in found:
        print(f'[MISSING] {label}: "{kw}"')

print(f'\nTotal paragraphs: {len(paras)}')
print(f'Doc size: {__import__("os").path.getsize(r"e:\\Miss Joli\\New folder\\joli paper FINAL.docx")//1024} KB')
