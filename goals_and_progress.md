# Word Citation Manager - Project Goals and Progress

## Our Goals
- Build a program/CLI to insert native citations into Microsoft Word documents.
- Citations must use Word's native features (not just plain text) so they can be reused and managed via Word's built-in tools.
- Allow users to input citation information and insert them directly into the document.

## What We Did (Summary of problems, steps, solutions)
- **Problem**: Need to find the best programmatic approach to add *native* citations to Word.
- **Steps**: Researched Word OpenXML format, `python-docx`, and `win32com`. 
- **Solution Tried & Result**: Found that `python-docx` doesn't support native citations. OpenXML requires complex custom XML hacking. `win32com` (Python COM automation) is the best and most reliable way to interact with Word's native Bibliography object model on Windows.
- **Problem**: Project code needed to be hosted in a remote GitHub repository.
- **Steps**: Configured `.gitignore` and `README.md`, initialized Git repo, linked remote origin `https://github.com/PopularSpy/citation.git`, and pushed all files to the `main` branch.
- **Solution Tried & Result**: Successfully pushed codebase to GitHub.

## What We Will Do (Next steps based on results)
- Keep repository updated as additional features or improvements are made to the Word Citation Manager.
- Ensure future updates adhere to clean commit and documentation standards.
