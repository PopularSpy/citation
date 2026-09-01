import json
import os
import win32com.client
from core.citation_manager import WordCitationManager

def main():
    print("1. Creating dummy reference JSON...")
    dummy_data = [
        {
            "tag": "Nakamoto2008",
            "title": "Bitcoin: A Peer-to-Peer Electronic Cash System",
            "author": "S. Nakamoto",
            "year": "2008",
            "type": "Report",
            "replace_text": "[Nakamoto]"
        },
        {
            "tag": "BankOfEngland2024",
            "title": "Statistical Interactive Database",
            "author": "Bank of England",
            "year": "2024",
            "type": "Website",
            "replace_text": "[BOE]"
        },
        {
            "tag": "Baur2021",
            "title": "The volatility of Bitcoin",
            "author": "D. G. Baur and T. Dimpfl",
            "year": "2021",
            "type": "JournalArticle",
            "replace_text": "[Baur]"
        }
    ]
    with open('dummy_refs.json', 'w', encoding='utf-8') as f:
        json.dump(dummy_data, f, indent=4)
        
    print("2. Launching Word and creating a new document...")
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = True
    doc = word.Documents.Add()
    
    # Add some dummy text
    selection = word.Selection
    selection.TypeText("This is a test of a person author citation [Nakamoto].\n")
    selection.TypeText("This is a test of a corporate author citation [BOE].\n")
    selection.TypeText("This is a test of a multiple author citation [Baur].\n")
    
    # Save the document first so WordCitationManager can connect explicitly or just use ActiveDocument
    doc_path = os.path.abspath("test_citation_doc.docx")
    doc.SaveAs(doc_path)
    
    print("3. Running WordCitationManager to add and replace citations...")
    manager = WordCitationManager(doc_path=doc_path)
    
    for cit in dummy_data:
        manager.add_source(
            tag=cit['tag'],
            title=cit['title'],
            author_str=cit['author'],
            year=cit['year'],
            source_type=cit['type']
        )
        count = manager.replace_text_with_citation(cit['replace_text'], cit['tag'])
        print(f"Replaced {count} instances of {cit['replace_text']} with tag {cit['tag']}")
        
    print("4. Updating fields...")
    manager.active_doc.Fields.Update()
    
    # Attempt to read back the text
    content = manager.active_doc.Content.Text
    print("\n--- Final Document Content ---")
    print(content.strip())
    print("------------------------------")
    
    # Save and leave open for user inspection
    manager.active_doc.Save()
    print(f"Test complete. Document saved at {doc_path}")

if __name__ == "__main__":
    main()
