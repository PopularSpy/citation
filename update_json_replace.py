import json
import re

# Read the citations from citations.txt
with open("citations.txt", "r", encoding="utf-8") as f:
    text = f.read()

# Read structured references
with open("structured_references.json", "r", encoding="utf-8") as f:
    refs = json.load(f)

for ref in refs:
    if "tag" not in ref:
        continue
    
    author = ref["author"]
    year = ref["year"]
    
    # We need to build possible citation strings.
    # Depending on the author format, e.g. "Arhinful, K. D., et al." -> "Arhinful et al."
    # "Bevan, A. A., & Danbolt, J." -> "Bevan & Danbolt", "Bevan and Danbolt"
    # "Dao, B. T. T., & Ta, T. D. N." -> "Dao & Ta", "Dao and Ta"
    
    last_names = []
    # simple heuristic to grab last names
    # Author strings are like: "Nguyen, T. H., & Nguyen, H. A."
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
        # single author or multiple without & (not likely based on our data but possible)
        # e.g., "Musa, H., Matemilola, B. T., & Bany-Ariffin, A. N."
        if author.count(',') >= 2 and "&" in author:
            parts = author.split('&')
            last_author = parts[1].split(',')[0].strip()
            first_author = author.split(',')[0].strip()
            # for 3+ authors, APA says first et al. or list them
            names_amp = f"{first_author} et al."
            names_and = f"{first_author} et al."
            names_list = "Musa, Matemilola, and Bany-Ariffin" if "Musa" in first_author else ""
        else:
            names_amp = author.split(',')[0].strip()
            names_and = names_amp
            
    possible_formats = [
        f"({names_amp}, {year})",
        f"({names_and}, {year})",
        f"{names_and} ({year})",
        f"{names_amp} ({year})"
    ]
    
    # Check for hardcoded variations
    if "Musa" in author:
        possible_formats.append("Musa, Matemilola, and Bany-Ariffin (2021)")
        possible_formats.append("Musa et al. (2021)")
        
    found_variations = set()
    for fmt in possible_formats:
        # search in text
        if fmt in text:
            found_variations.add(fmt)
            
    ref["replace_text"] = list(found_variations)

with open("structured_references_updated.json", "w", encoding="utf-8") as f:
    json.dump(refs, f, indent=4)

print("Updated structured_references_updated.json")
