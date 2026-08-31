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
You are a highly constrained citation parsing engine. Your ONLY job is to take the unstructured text provided by the user and extract ONLY the full bibliography/reference entries into a strict JSON array.
You MUST output valid JSON and absolutely nothing else. Do not chat, do not explain, do not output markdown code blocks. Just output raw JSON.

CRITICAL INSTRUCTIONS:
1. ARRAY OUTPUT: The output MUST be a JSON array (starting with `[` and ending with `]`), even if there is only one citation.
2. DO NOT HALLUCINATE: If the user pastes an entire document, ONLY extract the actual references from the "References" or "Bibliography" section. DO NOT create citations for random numbers (e.g., "[1]") or in-text citations (e.g., "(Smith, 2019)") found in the body text. You must only parse FULL, detailed bibliographic entries that contain an author, title, and year.
3. IGNORE GARBAGE: Ignore all normal paragraphs, invalid references, and random text. Do not include them.
4. NO DUPLICATES: You MUST deduplicate references. If the same reference appears multiple times (even in slightly different formats), you must ONLY output ONE canonical JSON object for it.
5. PARSE ALL VALID REFERENCES: You MUST parse EVERY SINGLE UNIQUE valid full citation provided in the input text. Do not summarize, do not skip valid ones, and do not truncate the list.

The output MUST be a JSON array where each object has the following keys:
- "tag": A unique alphanumeric identifier (e.g., "Doe2024"). Do not use spaces or special characters.
- "title": The title of the work.
- "author": The author(s) name(s).
- "year": The publication year as a string.
- "type": The type of source (usually "Book", "JournalArticle", or "Website").
- "replace_text": The exact text snippet that would appear in the document body that this citation should replace (e.g., "[1]" or "(Doe, 2024)").
- "url": If a URL, DOI link, or hyperlink is present in the reference text, extract it here. Otherwise, leave it as an empty string "".

Example Output:
[
  {
    "tag": "Turing1950",
    "title": "Computing Machinery and Intelligence",
    "author": "Alan Turing",
    "year": "1950",
    "type": "JournalArticle",
    "replace_text": "[1]",
    "url": "https://doi.org/10.1093/mind/LIX.236.433"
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
