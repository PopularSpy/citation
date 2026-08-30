import ollama
import json
import logging

class CitationAIParser:
    def __init__(self):
        """Initializes the AI parser which uses the local Ollama instance."""
        pass

    def get_available_models(self):
        """Returns a list of models currently available in the local Ollama instance."""
        try:
            response = ollama.list()
            # ollama.list() returns a Pydantic object with a .models attribute
            return [m.model for m in response.models]
        except Exception as e:
            logging.error(f"Failed to connect to Ollama. Ensure it is running: {e}")
            return []

    def parse_references(self, unstructured_text: str, model_name: str):
        """
        Sends unstructured text to Ollama and strictly requests JSON output.
        """
        system_prompt = '''
You are a highly constrained citation parsing engine. Your ONLY job is to take the unstructured reference text provided by the user and convert it into a strict JSON array.
You MUST output valid JSON and absolutely nothing else. Do not chat, do not explain, do not output markdown code blocks. Just output raw JSON.

CRITICAL INSTRUCTION: You MUST parse EVERY SINGLE citation provided in the input text. If the user provides 100 references, your JSON array MUST contain 100 objects. Do not summarize, do not skip, and do not truncate the list.

The output MUST be a JSON array (starting with `[` and ending with `]`), where each object has the following keys:
- "tag": A unique identifier (e.g., "Doe2024"). Create a sensible one if not obvious.
- "title": The title of the work.
- "author": The author(s) name(s).
- "year": The publication year as a string.
- "type": The type of source (usually "Book", "JournalArticle", or "Website").
- "replace_text": The exact text snippet that would appear in the document body that this citation should replace (e.g., "(Doe, 2024)" or "[1]"). Infer this based on standard academic formats.

Example Output:
[
  {
    "tag": "Turing1950",
    "title": "Computing Machinery and Intelligence",
    "author": "Alan Turing",
    "year": "1950",
    "type": "JournalArticle",
    "replace_text": "(Turing, 1950)"
  },
  {
    "tag": "Smith2021",
    "title": "Another Paper",
    "author": "John Smith",
    "year": "2021",
    "type": "Book",
    "replace_text": "(Smith, 2021)"
  }
]
'''
        try:
            response = ollama.chat(
                model=model_name,
                messages=[
                    {'role': 'system', 'content': system_prompt},
                    {'role': 'user', 'content': unstructured_text}
                ],
                format='json' # This physically restricts the model to only output valid JSON
            )
            
            # The output should be a JSON string
            content = response['message']['content']
            
            # Parse it to ensure it's valid before returning
            parsed_json = json.loads(content)
            return parsed_json
            
        except json.JSONDecodeError:
            logging.error("Ollama failed to return valid JSON.")
            raise ValueError("The model did not return valid JSON. Try a larger model like llama3 or try again.")
        except Exception as e:
            logging.error(f"Ollama parsing failed: {e}")
            raise
