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

    def add_source(self, tag: str, title: str, author_str: str, year: str, source_type: str = "Book"):
        """
        Adds a source to the Word Bibliography XML.
        """
        # Basic parsing of author string (e.g., "First Last")
        author_parts = author_str.split(" ")
        first_name = " ".join(author_parts[:-1]) if len(author_parts) > 1 else ""
        last_name = author_parts[-1] if len(author_parts) > 0 else "Unknown"

        # Construct the Bibliography XML
        # Using Microsoft's Bibliography Schema
        xml_source = f"""<b:Source xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">
            <b:Tag>{escape(tag)}</b:Tag>
            <b:SourceType>{escape(source_type)}</b:SourceType>
            <b:Author>
                <b:Author>
                    <b:NameList>
                        <b:Person>
                            <b:Last>{escape(last_name)}</b:Last>
                            <b:First>{escape(first_name)}</b:First>
                        </b:Person>
                    </b:NameList>
                </b:Author>
            </b:Author>
            <b:Title>{escape(title)}</b:Title>
            <b:Year>{escape(str(year))}</b:Year>
        </b:Source>"""

        try:
            # This adds the source to the Application's Master List AND the Document's List
            self.word_app.Bibliography.Sources.Add(xml_source)
            logging.info(f"Successfully added source with tag: {tag}")
            
            # Save changes if necessary (optional, usually added to master list automatically)
            # self.active_doc.Save()
        except Exception as e:
            logging.error(f"Failed to add source: {e}")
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
            while find_obj.Execute():
                # Selection is now highlighting the found text.
                # Overwrite it with the native field.
                field_text = f'CITATION {tag}'
                self.active_doc.Fields.Add(self.word_app.Selection.Range, -1, field_text, False)
                count += 1
                
            logging.info(f"Replaced {count} instances of '{replace_text}' with citation tag '{tag}'.")
            return count
        except Exception as e:
            logging.error(f"Failed during find and replace for '{replace_text}': {e}")
            raise

