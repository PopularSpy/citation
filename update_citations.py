import json
import logging
from core.citation_manager import WordCitationManager

def main():
    with open('manual refrences.json', 'r', encoding='utf-8') as f:
        citations = json.load(f)

    # Note: ensure the correct document is open in Word
    manager = WordCitationManager()
    print(f"Connected to document: {manager.active_doc.Name}")

    for cit in citations:
        tag = cit.get('tag')
        title = cit.get('title', 'Unknown Title')
        author = cit.get('author', 'Unknown Author')
        year = cit.get('year', '')
        source_type = cit.get('type', 'Book')
        
        print(f"Updating source: {tag}...")
        try:
            manager.add_source(tag, title, author, year, source_type)
        except Exception as e:
            print(f"Failed to add {tag}: {e}")
            
    print("Updating document fields...")
    manager.active_doc.Fields.Update()
    
    print("Done! Citations should now be correctly formatted.")

if __name__ == "__main__":
    main()
