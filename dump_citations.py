import re
from docx import Document

doc = Document(r'C:\Users\abdlr\Downloads\word\final dissertation_2.docx')
text = ' '.join(p.text for p in doc.paragraphs)

pattern = re.compile(r'\([A-Za-zÀ-ÖØ-öø-ÿ\.\s&,]+?,\s*\d{4}\)')
matches = {}

for match in pattern.finditer(text):
    m = match.group(0)
    start = max(0, match.start() - 60)
    end = min(len(text), match.end() + 60)
    context = text[start:end].replace('\n', ' ')
    if m not in matches:
        matches[m] = []
    matches[m].append(context)

artifact_path = r'C:/Users/abdlr/.gemini/antigravity-ide/brain/a941846e-4a60-48b4-a262-bdbba9f92242/chapter2_extracted_citations.md'
with open(artifact_path, 'w', encoding='utf-8') as f:
    f.write('# Extracted Citations from Chapter 2\n\n')
    f.write('Here is the list of every citation found in `final dissertation_2.docx`, along with the context where it appears.\n\n')
    for m, contexts in matches.items():
        f.write(f'### `{m}`\n')
        f.write(f'**Occurrences:** {len(contexts)}\n\n')
        f.write('**Context(s):**\n')
        for c in contexts[:3]:  # Show up to 3 contexts
            f.write(f'- "... {c} ..."\n')
        f.write('\n---\n\n')
print('Generated artifact.')
