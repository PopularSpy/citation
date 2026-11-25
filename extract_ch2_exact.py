import json
import re
from docx import Document

# Read structured references base
with open("structured_references_updated.json", "r", encoding="utf-8") as f:
    refs = json.load(f)

# Read docx
doc = Document(r"C:\Users\abdlr\Downloads\word\final dissertation_2.docx")
text = ' '.join(p.text for p in doc.paragraphs)

for ref in refs:
    if "tag" not in ref:
        continue
    
    author = ref["author"]
    year = ref["year"]
    
    first_author_surname = author.split(',')[0].strip()
    
    # regex to find something like: Name ... 2025)
    # up to 40 characters in between
    pattern = re.compile(re.escape(first_author_surname) + r'.{1,40}?' + re.escape(year) + r'\)?')
    
    # We will reset found_variations so it only has what is in this doc, or we can keep the old ones and add new ones.
    # User said: "make a file specificlly for it so i can use automatic citation process"
    # Let's keep existing and add new ones so it's most robust.
    found_variations = set(ref.get("replace_text", []))
    for match in pattern.finditer(text):
        start = match.start()
        end = match.end()
        if start > 0 and text[start-1] == '(':
            matched_str = '(' + text[start:end]
        else:
            matched_str = text[start:end]
        
        matched_str = matched_str.strip()
        found_variations.add(matched_str)

    ref["replace_text"] = list(found_variations)

with open("chapter2_references.json", "w", encoding="utf-8") as f:
    json.dump(refs, f, indent=4)

print("Created chapter2_references.json with citations from final dissertation_2.docx")
