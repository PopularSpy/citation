import win32com.client

def print_fields():
    word = win32com.client.Dispatch("Word.Application")
    doc = word.Documents.Open(r"C:\Users\abdlr\Downloads\typing simulator\oheed final dissertation .docx")
    
    print(f"Opened doc: {doc.Name}")
    count = 0
    for field in doc.Fields:
        if field.Type == 96:
            print(repr(field.Code.Text))
            count += 1
            if count > 100: break
    
    doc.Close(False)

if __name__ == "__main__":
    print_fields()
