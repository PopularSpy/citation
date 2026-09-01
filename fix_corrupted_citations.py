import sys
import win32com.client
from core.citation_manager import WordCitationManager

def fix_document():
    print("Connecting to Word document...")
    doc_path = r"C:\Users\abdlr\Downloads\typing simulator\oheed final dissertation .docx"
    manager = WordCitationManager(doc_path=doc_path)
    doc = manager.active_doc
    
    # 1. Add the fully cleaned and fixed sources under new tags
    fixes = [
        {
            "old_tag": "Nakamoto2008",
            "new_tag": "Nakamoto2008_fixed",
            "title": "Bitcoin: A Peer-to-Peer Electronic Cash System",
            "author": "S. Nakamoto",
            "year": "2008",
            "type": "Report"
        },
        {
            "old_tag": "BankOfEngland2024",
            "new_tag": "BankOfEngland2024_fixed",
            "title": "Statistical Interactive Database",
            "author": "Bank of England",
            "year": "2024",
            "type": "Report"
        },
        {
            "old_tag": "OfficeForNationalStatistics2024",
            "new_tag": "ONS2024_fixed",
            "title": "Consumer price inflation, UK",
            "author": "Office for National Statistics",
            "year": "2024",
            "type": "Report"
        }
    ]
    
    for fix in fixes:
        print(f"Injecting fixed source for {fix['old_tag']} as {fix['new_tag']}...")
        manager.add_source(
            tag=fix['new_tag'],
            title=fix['title'],
            author_str=fix['author'],
            year=fix['year'],
            source_type=fix['type']
        )
        
    print("Replacing broken fields in document...")
    count = 0
    # Iterate backwards when deleting/modifying collections
    for i in range(doc.Fields.Count, 0, -1):
        field = doc.Fields.Item(i)
        code = field.Code.Text
        
        for fix in fixes:
            if f"CITATION {fix['old_tag']}" in code:
                # Save where the field is
                rng = field.Result
                # Delete old field
                field.Delete()
                # Re-add with new tag
                doc.Fields.Add(rng, -1, f"CITATION {fix['new_tag']}", False)
                count += 1
                break
                
    print(f"Replaced {count} corrupted fields!")
    
    # 2. Now that the fields are gone, we can safely delete the corrupted sources
    print("Purging old corrupted sources from Word...")
    for i in range(doc.Bibliography.Sources.Count, 0, -1):
        src = doc.Bibliography.Sources.Item(i)
        for fix in fixes:
            if src.Tag == fix['old_tag']:
                try:
                    src.Delete()
                    print(f"Deleted old {fix['old_tag']}")
                except Exception as e:
                    print(f"Failed to delete {fix['old_tag']}: {e}")
                
    print("Updating all fields to reflect changes visually...")
    doc.Fields.Update()
    print("Done! Check your Word document. The citations should now be completely fixed.")

if __name__ == "__main__":
    fix_document()
