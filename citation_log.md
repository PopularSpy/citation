# Citation Project Log
Log length: 7

## Log Entry 1
- Cloned repository `https://github.com/PopularSpy/citation` into `c:\Users\abdlr\Downloads\citation`.

## Log Entry 2
- Parsed structured references provided by the user.
- Created `structured_references.json` with the extracted authors, years, titles, and URLs.
- Updated `final dissertation.docx` to replace the old references with the updated structured references (without the `[1]`, `[2]` indices as requested).

## Log Entry 3
- Fixed the `ImportError: cannot import name 'genai' from 'google'` issue when the user tried running `gui.py`.
- Installed the required packages listed in `requirements.txt` (including `google-genai`) into the Python environment.

## Log Entry 4
- Analyzed the document for all in-text citations.
- Updated `structured_references.json` to include an array of `replace_text` keys containing variations of citations found in the document (e.g., `(Dao & Ta, 2020)` and `Dao and Ta (2020)`).
- Updated the bulk processing logic in `gui.py` to support replacing multiple variation keys for a single reference source, meaning the UI app will now handle and replace all in-text variations properly.

## Log Entry 5
- Re-analyzed `final dissertation.docx` specifically, as it contained different citation text formatting (e.g., `Arhinful et al., (2025)` with a comma) than the previous draft.
- Added these exact formatting variations to `structured_references.json` so that Word's `Find.Execute()` function can successfully locate and replace them when running `gui.py`.

## Log Entry 6
- Parsed the updated 22 Harvard-style references provided by the user into the `structured_references.json` format.
- Re-generated the references list at the end of `final dissertation.docx` to include all 22 items without numerical indices.
- Scanned `final dissertation.docx` again to extract in-text citation replacement keys for all 22 entries (including the three new ones: Abeywardhana, Salim & Yadav, and Rahman et al.) and added them to `structured_references.json`.

## Log Entry 7
- Improved the document text parsing script to guarantee it captures the entire surrounding string for a citation instead of breaking on unexpected characters or punctuation marks.
- Refreshed `structured_references.json` so that all the replacement strings include their bounding `()` parentheses exactly as they appear in the original `final dissertation.docx` document. Ensure all 22 references now have populated string keys for replacement.
