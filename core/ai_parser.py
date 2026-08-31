import json
import logging
from google import genai
from google.genai import types

class CitationAIParser:
    def __init__(self):
        """Initializes the AI parser which uses the Gemini API."""
        pass

    def parse_references(self, unstructured_text: str, model_name: str, api_key: str):
        """
        Sends unstructured text to Gemini and strictly requests JSON output.
        """
        system_prompt = '''
You are a highly constrained citation parsing engine. Your ONLY job is to take the unstructured reference text provided by the user and convert it into a strict JSON array.
You MUST output valid JSON and absolutely nothing else. Do not chat, do not explain, do not output markdown code blocks. Just output raw JSON.

CRITICAL INSTRUCTIONS:
1. ARRAY OUTPUT: The output MUST be a JSON array (starting with `[` and ending with `]`), even if there is only one citation.
2. IGNORE GARBAGE: If there is text that is clearly not a citation (e.g. invalid references, random sentences), IGNORE IT entirely. Do not include it as a citation object.
3. PARSE ALL: You MUST parse EVERY SINGLE VALID citation provided in the input text. If the user provides 100 references, your JSON array MUST contain 100 objects. Do not summarize, do not skip valid ones, and do not truncate the list.

The output MUST be a JSON array where each object has the following keys:
- "tag": A unique identifier (e.g., "Doe2024"). Create a sensible one if not obvious.
- "title": The title of the work.
- "author": The author(s) name(s).
- "year": The publication year as a string.
- "type": The type of source (usually "Book", "JournalArticle", or "Website").
- "replace_text": The exact text snippet that would appear in the document body that this citation should replace. CRITICAL: Look at how the reference is listed in the input! If the input reference starts with a number like "[1]" or "1.", the replace_text MUST be "[1]". If the reference is not numbered, infer the in-text citation format based on the authors and year (e.g., "(Doe, 2024)"). Do not hallucinate; try to match the exact citation marker that would be used in the text.

Example Output:
[
  {
    "tag": "Turing1950",
    "title": "Computing Machinery and Intelligence",
    "author": "Alan Turing",
    "year": "1950",
    "type": "JournalArticle",
    "replace_text": "[1]"
  }
]
'''
        try:
            client = genai.Client(api_key=api_key)
            
            max_retries = 3
            base_delay = 2
            
            for attempt in range(max_retries):
                try:
                    response = client.models.generate_content(
                        model=model_name,
                        contents=unstructured_text,
                        config=types.GenerateContentConfig(
                            system_instruction=system_prompt,
                            response_mime_type="application/json",
                            temperature=0.0,
                        ),
                    )
                    break
                except Exception as e:
                    if "503" in str(e) and attempt < max_retries - 1:
                        import time
                        logging.warning(f"Gemini API 503 Error. Retrying in {base_delay}s... (Attempt {attempt+1}/{max_retries})")
                        time.sleep(base_delay)
                        base_delay *= 2
                    else:
                        raise e
            
            content = response.text
            
            # Parse it to ensure it's valid before returning
            parsed_json = json.loads(content)
            return parsed_json
            
        except json.JSONDecodeError:
            logging.error("Gemini failed to return valid JSON.")
            raise ValueError("The model did not return valid JSON. Try again.")
        except Exception as e:
            logging.error(f"Gemini parsing failed: {e}")
            raise
