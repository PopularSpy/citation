| Date | Action | Description |
|---|---|---|
| 2026-08-26 | Research | Initiated web searches to find the best programmatic method for interacting with Word's native citations (COM vs. OpenXML). |
| 2026-08-26 | Planning | Created implementation plan recommending Python win32com approach. User approved. |
| 2026-08-26 | Setup | Created `requirements.txt` with `pywin32` and `click`. |
| 2026-08-26 | Development | Built `core/citation_manager.py` to interface with Word's Bibliography Object Model. |
| 2026-08-26 | Development | Built `cli.py` using Click to expose commands for adding sources and inserting citations. |
| 2026-08-26 | Testing | Successfully tested adding sources and inserting citations into a live Word document via the CLI. |
| 2026-08-26 | Planning | User requested bulk import and automatic replacement of plain text citations with native fields. Updated implementation plan and requested approval. |
| 2026-08-26 | Development | Built `replace_text_with_citation` logic using Word's `Find` COM object and added `bulk-process` to the CLI to handle JSON processing. |
| 2026-08-26 | Planning | Refined the plan to use a local `ollama` AI model to ensure privacy and strict constraint adherence, and to use `customtkinter` for a GUI. |
| 2026-08-26 | Development | Built `core/ai_parser.py` combining `ollama` Python SDK with strict JSON mode. Built `gui.py` to wrap all features in a sleek Desktop UI. |
| 2026-08-30 | Deployment | Initialized git repository, configured `.gitignore`, created `README.md`, and uploaded project files to GitHub repository `https://github.com/PopularSpy/citation`. |
