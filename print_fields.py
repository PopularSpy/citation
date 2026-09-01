import win32com.client
import os

def print_fields():
    word = win32com.client.Dispatch("Word.Application")
    doc = None
    for d in word.Documents:
        if "oheed" in d.Name.lower():
            doc = d
            break
            
    if not doc:
        print("Could not find document named 'oheed' currently open in Word")
        return
        
    print(f"Found doc: {doc.Name}")
    print(f"Total Fields: {doc.Fields.Count}")
    
    count = 0
    for field in doc.Fields:
        if field.Type == 96:
            print(repr(field.Code.Text))
            count += 1
            if count > 100: break

if __name__ == "__main__":
    print_fields()
