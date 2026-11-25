import win32com.client
import logging
from xml.sax.saxutils import escape

logging.basicConfig(level=logging.INFO, format='%(levelname)s: %(message)s')

class WordCitationManager:
    def __init__(self, doc_path: str = None):
        """Initializes connection to Microsoft Word."""
        try:
            # Connect to an active Word instance or start a new one
            self.word_app = win32com.client.Dispatch("Word.Application")
            self.word_app.Visible = True # Ensure Word is visible to the user
            
            if doc_path:
                import os
                abs_path = os.path.abspath(doc_path)
                self.active_doc = self.word_app.Documents.Open(abs_path)
            else:
                # If no documents are open, create one
                if self.word_app.Documents.Count == 0:
                    self.active_doc = self.word_app.Documents.Add()
                else:
                    self.active_doc = self.word_app.ActiveDocument
                    
            logging.info(f"Connected to document: {self.active_doc.Name}")
        except Exception as e:
            logging.error(f"Failed to connect to Microsoft Word: {e}")
            raise

    def add_source(self, tag: str, title: str, author_str: str, year: str, source_type: str = "Book", url: str = ""):
        """
        Adds a source to the Word Bibliography XML.
        Returns the sanitized tag used for the source.
        """
        import re
        
        # Word is EXTREMELY strict about tags. Remove all non-alphanumeric chars.
        safe_tag = re.sub(r'[^a-zA-Z0-9]', '', str(tag))
        if not safe_tag:
            safe_tag = "UnknownTag"

        # Check if tag already exists, and if so, delete it to allow updating
        try:
            for i in range(1, self.active_doc.Bibliography.Sources.Count + 1):
                if self.active_doc.Bibliography.Sources(i).Tag == safe_tag:
                    # Delete the existing source from the document list
                    self.active_doc.Bibliography.Sources(i).Delete()
                    logging.info(f"Deleted existing source '{safe_tag}' to update it.")
                    break
        except Exception as e:
            logging.warning(f"Error checking/deleting existing source: {e}")

        # Safe escaping
        def safe_esc(val):
            if val is None: return ""
            return escape(str(val).strip(), {'"': "&quot;", "'": "&apos;"})

        # Basic parsing of author string
        corporate_authors = ["Bank of England", "Office for National Statistics"]
        
        author_xml = "<b:Author><b:Author>"
        
        if str(author_str).strip() in corporate_authors:
            author_xml += f"<b:Corporate>{safe_esc(str(author_str).strip())}</b:Corporate>"
        else:
            author_xml += "<b:NameList>"
            import re
            authors = re.split(r'\s+and\s+|,\s*', str(author_str).strip())
            for a in authors:
                a = a.strip()
                if not a: continue
                parts = a.split(" ")
                last_name = parts[-1] if len(parts) > 0 else "Unknown"
                first_name = " ".join(parts[:-1]) if len(parts) > 1 else ""
                
                author_xml += "<b:Person>"
                author_xml += f"<b:Last>{safe_esc(last_name)}</b:Last>"
                if first_name:
                    author_xml += f"<b:First>{safe_esc(first_name)}</b:First>"
                author_xml += "</b:Person>"
            author_xml += "</b:NameList>"
            
        author_xml += "</b:Author></b:Author>"

        year_xml = f"<b:Year>{safe_esc(year)}</b:Year>" if str(year).strip() else ""
        title_xml = f"<b:Title>{safe_esc(title)}</b:Title>" if title else "<b:Title>Unknown</b:Title>"
        url_xml = f"<b:URL>{safe_esc(url)}</b:URL>" if url and str(url).strip() else ""

        xml_source = f"""<b:Source xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">
            <b:Tag>{safe_tag}</b:Tag>
            <b:SourceType>{safe_esc(source_type)}</b:SourceType>
            {author_xml}
            {title_xml}
            {year_xml}
            {url_xml}
        </b:Source>"""

        try:
            # Check if tag already exists in the DOCUMENT to prevent Word COM Error 0x800A1837
            for i in range(1, self.active_doc.Bibliography.Sources.Count + 1):
                if self.active_doc.Bibliography.Sources(i).Tag == safe_tag:
                    logging.info(f"Source with tag {safe_tag} already exists in document. Skipping add.")
                    return safe_tag
            
            self.active_doc.Bibliography.Sources.Add(xml_source)
            logging.info(f"Successfully added source with tag: {safe_tag} to document")
            return safe_tag
        except Exception as e:
            logging.error(f"Failed to add source (Tag: {safe_tag}): {e}")
            raise

    def insert_citation(self, tag: str):
        """
        Inserts a citation field for the given tag at the current cursor position.
        """
        try:
            # Ensure the source exists in the document's sources list before inserting
            source_exists = False
            for source in self.active_doc.Bibliography.Sources:
                if source.Tag == tag:
                    source_exists = True
                    break
            
            if not source_exists:
                logging.warning(f"Warning: Tag '{tag}' might not exist in the document's bibliography.")

            # Get the current selection (cursor position)
            selection = self.word_app.Selection
            
            # Add a citation field: wdFieldCitation = 87
            # Format: CITATION tag
            # The Text argument is the field code string
            field_text = f'CITATION {tag}'
            
            # Selection.Fields.Add(Range, Type, Text, PreserveFormatting)
            # 87 is the constant for wdFieldCitation
            self.active_doc.Fields.Add(selection.Range, -1, field_text, False)
            logging.info(f"Successfully inserted citation for tag: {tag}")
            
        except Exception as e:
            logging.error(f"Failed to insert citation: {e}")
            raise

    def replace_text_with_citation(self, replace_text: str, tag: str):
        """
        Finds all instances of replace_text in the document and replaces them
        with a native citation field for the given tag.
        """
        try:
            # Move selection to the start of the document (wdStory = 6)
            self.word_app.Selection.HomeKey(Unit=6)
            
            find_obj = self.word_app.Selection.Find
            find_obj.ClearFormatting()
            find_obj.Text = replace_text
            find_obj.Forward = True
            find_obj.Wrap = 0 # wdFindStop
            find_obj.Format = False
            find_obj.MatchCase = False
            find_obj.MatchWholeWord = False
            find_obj.MatchWildcards = False
            find_obj.MatchSoundsLike = False
            find_obj.MatchAllWordForms = False

            count = 0
            last_start = -1
            while find_obj.Execute():
                # Selection is now highlighting the found text.
                current_start = self.word_app.Selection.Range.Start
                
                # Prevent infinite loop if we are stuck on the same match
                if current_start == last_start:
                    logging.warning(f"Infinite loop detected at position {current_start} for '{replace_text}'. Skipping to next.")
                    self.word_app.Selection.MoveRight(Unit=1, Count=1)
                    continue
                    
                last_start = current_start

                try:
                    # Attempt to safely remove any ContentControls (like native Word citations)
                    if self.word_app.Selection.ContentControls.Count > 0:
                        for i in range(self.word_app.Selection.ContentControls.Count, 0, -1):
                            try:
                                cc = self.word_app.Selection.ContentControls(i)
                                cc.LockContentControl = False
                                cc.LockContents = False
                                cc.Delete(True) # True means delete the control and its contents
                            except Exception:
                                pass

                    # Attempt to safely unlink any Fields (like Mendeley/Zotero citations) to convert them to plain text
                    if self.word_app.Selection.Fields.Count > 0:
                        try:
                            self.word_app.Selection.Fields.Unlink()
                        except Exception:
                            pass

                    # Delete the found text
                    sel_range = self.word_app.Selection.Range
                    sel_range.Delete()

                    # Insert the native field
                    field_text = f'CITATION {tag}'
                    self.active_doc.Fields.Add(self.word_app.Selection.Range, -1, field_text, False)
                    count += 1
                except Exception as e:
                    logging.warning(f"Failed to replace instance of '{replace_text}' at pos {current_start}. Error: {e}")
                    # Move past it so we don't get stuck in an infinite loop
                    self.word_app.Selection.MoveRight(Unit=1, Count=1)
                
            logging.info(f"Replaced {count} instances of '{replace_text}' with citation tag '{tag}'.")
            return count
        except Exception as e:
            logging.error(f"Failed during find and replace for '{replace_text}': {e}")
            raise

