import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import json
import threading
import pythoncom
from core.citation_manager import WordCitationManager
from core.ai_parser import CitationAIParser

# Set appearance mode and color theme
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

class CitationApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        self.title("Word Citation Manager")
        self.geometry("700x600")
        
        # Initialize AI parser
        self.ai_parser = CitationAIParser()
        
        # Create Tabview
        self.tabview = ctk.CTkTabview(self, width=650, height=500)
        self.tabview.pack(padx=20, pady=20, fill="both", expand=True)
        
        self.tabview.add("AI Extractor")
        self.tabview.add("Bulk Process")
        self.tabview.add("Single Source")
        
        self.setup_ai_extractor_tab()
        self.setup_bulk_process_tab()
        self.setup_single_source_tab()

    def setup_ai_extractor_tab(self):
        tab = self.tabview.tab("AI Extractor")
        
        # API Key Input
        api_frame = ctk.CTkFrame(tab, fg_color="transparent")
        api_frame.pack(fill="x", pady=10)
        
        ctk.CTkLabel(api_frame, text="Gemini API Key:").pack(side="left", padx=5)
        self.api_key_entry = ctk.CTkEntry(api_frame, show="*", width=300, placeholder_text="Paste your GEMINI_API_KEY here")
        self.api_key_entry.pack(side="left", padx=5, fill="x", expand=True)
        
        # Model Selection
        model_frame = ctk.CTkFrame(tab, fg_color="transparent")
        model_frame.pack(fill="x", pady=10)
        
        ctk.CTkLabel(model_frame, text="Model:").pack(side="left", padx=5)
        
        models = ["gemini-3.6-flash", "gemini-3.6-pro"]
        self.model_var = ctk.StringVar(value=models[0])
        self.model_dropdown = ctk.CTkOptionMenu(model_frame, values=models, variable=self.model_var)
        self.model_dropdown.pack(side="left", padx=5, fill="x", expand=True)
        
        # Text Input
        ctk.CTkLabel(tab, text="Paste Unstructured References Here:").pack(anchor="w", pady=(10, 0))
        self.textbox = ctk.CTkTextbox(tab, height=250)
        self.textbox.pack(fill="both", expand=True, pady=5)
        
        # Parse Button
        self.parse_btn = ctk.CTkButton(tab, text="Parse with Gemini", command=self.run_ai_parser)
        self.parse_btn.pack(pady=10)

    def run_ai_parser(self):
        text = self.textbox.get("1.0", "end-1c")
        model = self.model_var.get()
        api_key = self.api_key_entry.get().strip()
        
        if not text.strip():
            messagebox.showwarning("Warning", "Please paste some text to parse.")
            return
        if not api_key:
            messagebox.showerror("Error", "Please enter your Gemini API Key.")
            return
            
        self.parse_btn.configure(state="disabled", text="Parsing (This may take a minute)...")
        
        # Run in thread so GUI doesn't freeze
        def parse_thread():
            try:
                parsed_data = self.ai_parser.parse_references(text, model, api_key)
                self.after(0, self.on_parse_success, parsed_data)
            except Exception as e:
                self.after(0, self.on_parse_error, str(e))
                
        threading.Thread(target=parse_thread, daemon=True).start()

    def on_parse_success(self, parsed_data):
        self.parse_btn.configure(state="normal", text="Parse with Gemini")
        filepath = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("JSON Files", "*.json")],
            title="Save Parsed Citations"
        )
        if filepath:
            try:
                with open(filepath, 'w', encoding='utf-8') as f:
                    json.dump(parsed_data, f, indent=4)
                messagebox.showinfo("Success", f"Saved parsed citations to {filepath}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save: {str(e)}")

    def on_parse_error(self, error_msg):
        self.parse_btn.configure(state="normal", text="Parse with Gemini")
        messagebox.showerror("Error", f"Failed to parse: {error_msg}")

    def setup_bulk_process_tab(self):
        tab = self.tabview.tab("Bulk Process")
        
        # JSON File selection
        ctk.CTkLabel(tab, text="1. Select the generated citations.json file:", font=("Arial", 14)).pack(pady=(20, 0))
        self.file_label = ctk.CTkLabel(tab, text="No JSON file selected.", text_color="gray")
        self.file_label.pack(pady=5)
        
        self.selected_json_path = None
        def select_json():
            filepath = filedialog.askopenfilename(filetypes=[("JSON Files", "*.json")])
            if filepath:
                self.selected_json_path = filepath
                self.file_label.configure(text=filepath, text_color="white")
                
        ctk.CTkButton(tab, text="Select JSON File", command=select_json).pack(pady=10)
        
        # Word Doc selection
        ctk.CTkLabel(tab, text="2. Select the target Word Document (Optional):", font=("Arial", 14)).pack(pady=(20, 0))
        self.doc_label = ctk.CTkLabel(tab, text="No Word file selected (will use Active Document).", text_color="gray")
        self.doc_label.pack(pady=5)
        
        self.selected_doc_path = None
        def select_doc():
            filepath = filedialog.askopenfilename(filetypes=[("Word Documents", "*.docx;*.doc")])
            if filepath:
                self.selected_doc_path = filepath
                self.doc_label.configure(text=filepath, text_color="white")
                
        ctk.CTkButton(tab, text="Select Word Document", command=select_doc).pack(pady=10)
        
        self.process_btn = ctk.CTkButton(tab, text="Inject into Word", fg_color="green", hover_color="darkgreen", command=self.run_bulk_process)
        self.process_btn.pack(pady=30)
        
    def run_bulk_process(self):
        if not self.selected_json_path:
            messagebox.showwarning("Warning", "Please select a JSON file first.")
            return
            
        self.process_btn.configure(state="disabled", text="Processing...")
        
        def process_thread():
            pythoncom.CoInitialize() # Required for COM multithreading
            try:
                with open(self.selected_json_path, 'r', encoding='utf-8') as f:
                    raw_data = json.load(f)
                    
                # Robustly handle if the AI wrapped the array in a dictionary (e.g., {"citations": [...]})
                # OR if it just output a single dictionary citation object
                if isinstance(raw_data, dict):
                    if 'tag' in raw_data and 'title' in raw_data:
                        # It's a single citation object, wrap it in a list
                        citations = [raw_data]
                    else:
                        # Search for the first list in the dictionary values
                        for val in raw_data.values():
                            if isinstance(val, list):
                                citations = val
                                break
                        else:
                            raise ValueError("Could not find a list of citations in the JSON file.")
                elif isinstance(raw_data, list):
                    citations = raw_data
                else:
                    raise ValueError("The JSON file must contain a list of citations.")
                    
                word_manager = WordCitationManager(doc_path=self.selected_doc_path)
                
                added = 0
                replaced = 0
                for cit in citations:
                    tag = cit.get('tag')
                    if not tag: continue
                    
                    word_manager.add_source(
                        tag=tag,
                        title=cit.get('title', 'Unknown'),
                        author_str=cit.get('author', 'Unknown'),
                        year=cit.get('year', ''),
                        source_type=cit.get('type', 'Book')
                    )
                    added += 1
                    
                    replace_text = cit.get('replace_text')
                    if replace_text:
                        replaced += word_manager.replace_text_with_citation(replace_text, tag)
                
                self.after(0, lambda: messagebox.showinfo("Success", f"Added {added} sources and replaced {replaced} in-text citations in Word!"))
            except Exception as e:
                self.after(0, lambda e=e: messagebox.showerror("Error", f"Processing failed: {str(e)}"))
            finally:
                self.after(0, lambda: self.process_btn.configure(state="normal", text="Inject into Word"))
                pythoncom.CoUninitialize()
                
        threading.Thread(target=process_thread, daemon=True).start()

    def setup_single_source_tab(self):
        tab = self.tabview.tab("Single Source")
        
        entries = {}
        fields = [("Tag (e.g., Doe24)", "tag"), ("Author", "author"), ("Title", "title"), ("Year", "year")]
        
        for i, (label, key) in enumerate(fields):
            ctk.CTkLabel(tab, text=label).grid(row=i, column=0, padx=20, pady=10, sticky="e")
            entry = ctk.CTkEntry(tab, width=300)
            entry.grid(row=i, column=1, padx=20, pady=10)
            entries[key] = entry
            
        def submit():
            try:
                tag = entries['tag'].get()
                if not tag:
                    messagebox.showwarning("Warning", "Tag is required.")
                    return
                    
                pythoncom.CoInitialize()
                word_manager = WordCitationManager()
                word_manager.add_source(
                    tag=tag,
                    title=entries['title'].get(),
                    author_str=entries['author'].get(),
                    year=entries['year'].get()
                )
                word_manager.insert_citation(tag)
                messagebox.showinfo("Success", f"Inserted citation for {tag} at cursor position!")
                
                # Clear fields
                for e in entries.values(): e.delete(0, 'end')
                pythoncom.CoUninitialize()
            except Exception as e:
                messagebox.showerror("Error", str(e))
                
        ctk.CTkButton(tab, text="Add & Insert at Cursor", command=submit).grid(row=4, column=0, columnspan=2, pady=30)


if __name__ == "__main__":
    app = CitationApp()
    app.mainloop()
