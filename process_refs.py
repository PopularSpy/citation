import json
import re
from docx import Document

with open("new_refs.txt", "r", encoding="utf-8") as f:
    raw_data = f.read()

lines = raw_data.strip().split('\n')
json_data = []
refs_for_docx = []

for line in lines:
    line = line.strip()
    if not line:
        continue
    
    # Remove the [1] part for docx and general cleaning
    # The prompt explicitly asked to not use [1], [2] in docx
    clean_line = re.sub(r'^\[\d+\]\s*', '', line)
    
    # We noticed some URLs from google search instead of direct, let's just keep the text as the user provided.
    
    refs_for_docx.append(clean_line)
    
    # Parse into JSON structure
    match = re.match(r'^(.*?)\s+\((\d{4})\)\.\s+(.*?)\.\s+(.*)$', clean_line)
    if match:
        author = match.group(1).strip()
        year = match.group(2).strip()
        title = match.group(3).strip()
        rest = match.group(4).strip()
        
        last_name = author.split(',')[0].strip()
        tag = f"{last_name}{year}"
        
        url_match = re.search(r'Available at:\s*(.*?)$', rest)
        url = url_match.group(1) if url_match else ""
        if url.startswith("[") and "]" in url:
            url = ""
        
        json_data.append({
            "tag": tag,
            "title": title,
            "author": author,
            "year": year,
            "type": "JournalArticle",
            "full_citation": clean_line,
            "url": url
        })
    else:
        json_data.append({
            "full_citation": clean_line
        })

# Save JSON file
with open("structured_references.json", "w", encoding="utf-8") as f:
    json.dump(json_data, f, indent=4)
print("Saved structured_references.json")

# Process DOCX
doc = Document("final dissertation.docx")
start_idx = -1

for i, p in enumerate(doc.paragraphs):
    if "Arhinful" in p.text and "2025" in p.text:
        start_idx = i
        break

if start_idx != -1:
    # Keep paragraphs before start_idx
    # It's difficult to delete paragraphs reliably in python-docx,
    # so we will clear the text of all paragraphs from start_idx to the end,
    # then write our new ones into those empty paragraphs. If we run out, we add more.
    
    curr_idx = start_idx
    for ref in refs_for_docx:
        if curr_idx < len(doc.paragraphs):
            doc.paragraphs[curr_idx].text = ref
            # Keep original style if it had one
        else:
            p = doc.add_paragraph(ref)
            if start_idx < len(doc.paragraphs):
                p.style = doc.paragraphs[start_idx].style
        curr_idx += 1
        
    # clear remaining paragraphs
    while curr_idx < len(doc.paragraphs):
        doc.paragraphs[curr_idx].text = ""
        curr_idx += 1

    doc.save("final dissertation.docx") # overwrite original
    print(f"Updated references in 'final dissertation.docx'.")
else:
    print("Could not find the starting reference (Arhinful) in the document.")
