import json
import re
from docx import Document

# Read structured references
with open("structured_references.json", "r", encoding="utf-8") as f:
    refs = json.load(f)

# Read docx
doc = Document("final dissertation.docx")
text = ' '.join(p.text for p in doc.paragraphs)

for ref in refs:
    if "tag" not in ref:
        continue
    
    author = ref["author"]
    year = ref["year"]
    
    last_names = []
    if "et al" in author.lower() or "et. al" in author.lower():
        last_name = author.split(',')[0].strip()
        names_amp = f"{last_name} et al."
        names_and = f"{last_name} et al."
    elif "&" in author:
        parts = author.split('&')
        first_author = parts[0].split(',')[0].strip()
        second_author = parts[1].split(',')[0].strip()
        names_amp = f"{first_author} & {second_author}"
        names_and = f"{first_author} and {second_author}"
    else:
        if author.count(',') >= 2 and "&" in author:
            parts = author.split('&')
            last_author = parts[1].split(',')[0].strip()
            first_author = author.split(',')[0].strip()
            names_amp = f"{first_author} et al."
            names_and = f"{first_author} et al."
        else:
            names_amp = author.split(',')[0].strip()
            names_and = names_amp
            
    # We will search the text for any occurrence of the first author's name
    first_author_surname = author.split(',')[0].strip()
    
    # regex to find something like: Name ... 2025)
    # up to 40 characters in between
    pattern = re.compile(re.escape(first_author_surname) + r'.{1,40}?' + re.escape(year) + r'\)?')
    
    found_variations = set(ref.get("replace_text", []))
    for match in pattern.finditer(text):
        # expand match to include leading parenthesis if it exists
        start = match.start()
        end = match.end()
        # check if there is a parenthesis before
        if start > 0 and text[start-1] == '(':
            matched_str = '(' + text[start:end]
        else:
            matched_str = text[start:end]
        
        # fix: if the string matched doesn't end with a parenthesis but should?
        # the regex ends with \)?
        # we can just add the literal string matched to found_variations
        # wait, let's just make sure it's a valid citation-like string
        matched_str = matched_str.strip()
        found_variations.add(matched_str)

    # Some hardcoded ones based on observations
    if "Modigliani" in author:
        if year == "1958":
            found_variations.add("Modigliani & Miller (1958)")
        elif year == "1963":
            found_variations.add("Modigliani & Miller (1963)")
    if "Myers" in author and "Majluf" in author:
        found_variations.add("Majluf & Myers (1984)")
    if "Elmarzouky" in author:
        found_variations.add("Marzouki (2025)")

    ref["replace_text"] = list(found_variations)

with open("structured_references_updated.json", "w", encoding="utf-8") as f:
    json.dump(refs, f, indent=4)

print("Updated structured_references_updated.json with citations from final dissertation.docx")
