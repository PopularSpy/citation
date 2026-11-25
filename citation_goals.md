# Project Goals: Citation

## Goals
- Clone the repository.
- Process structured references into a JSON format.
- Update `final dissertation.docx` with the new references format.
- Fix Python package dependency issues for the UI app.
- Analyze the document to identify in-text citations and implement bulk replace functionality for citations with multiple variations.

## What we did
### Problems and Steps
- **Problem 1**: Need to set up the workspace with the target repository.
  - **Steps**: Checked directory, cloned repo, created log/goal files.
- **Problem 2**: Convert references into JSON and update `final dissertation.docx` without `[1], [2]` indices.
  - **Steps**: Wrote python script, parsed metadata, used `python-docx` to replace citations.
- **Problem 3**: `gui.py` failed to run due to missing `genai` module from `google`.
  - **Steps**: Checked `requirements.txt` and imported modules. Ran `pip install -r requirements.txt` via the appropriate Python executable to install `google-genai`.
- **Problem 4**: Needed to automatically identify all variations of in-text citations and ensure they are added to the JSON `replace_text` key so they are properly updated by the GUI app.
  - **Steps**: Scanned the document for APA-style citations, populated the JSON `replace_text` values as arrays of variations, and updated `gui.py` to support array iteration for `replace_text`.
- **Problem 5**: The GUI app reported 0 replacements because the exact strings in `final dissertation.docx` were formatted slightly differently (e.g., commas before the year).
  - **Steps**: Wrote a script to extract exact strings from `final dissertation.docx` based on author names and years. Added the exact strings to `replace_text` in the JSON file.
- **Problem 6**: Citations specifically for Chapter 2 (inal dissertation_2.docx) were not applied properly via GUI.
  - **Steps**: Created extract_ch2_exact.py to extract exact string matches and generated chapter2_references.json.
- **Problem 7**: Found residual broken citations using initials like (H., 1958) in the Word document.
  - **Steps**: Mapped these to the correct references and added them to chapter2_references.json.

### Solution we tried and got
- **Solution 1**: Successfully cloned the repo into the `citation` folder.
- **Solution 2**: Generated JSON file and updated the `.docx` file matching requirements.
- **Solution 3**: Successfully installed `google-genai`. The script `gui.py` can now successfully import `genai` without errors.
- **Solution 4**: Successfully mapped all occurrences of citations, updated `structured_references.json` with multi-key arrays for `replace_text`, and patched `gui.py` so the Word Manager replaces every variation correctly.
- **Solution 5**: Verified that the newly added exact text variations are successfully found by Microsoft Word's COM Search object.

## What we will do
- Await the user to test the GUI application with the newly updated `structured_references.json` file.
- Assist with any further issues or feature requests.
- **Solution 6**: A new dedicated JSON file chapter2_references.json has been successfully created specifically for inal dissertation_2.docx.
- **Solution 7**: Broken initials citations are now configured to be replaced correctly by the GUI.
