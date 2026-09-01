# Citation Manager - Recent Changes & Fixes

This document outlines the recent updates made to the Citation Manager application, specifically addressing Harvard formatting quirks in Microsoft Word, corporate author handling, and GUI functionality.

## 1. Microsoft Word Bugs Discovered & Bypassed
During development, we discovered two major bugs in Microsoft Word's Harvard formatting engine that were causing citations to render incorrectly:
*   **The "Website" Source Bug:** Word's Harvard style engine completely breaks down when the `SourceType` is set to `"Website"`. If a source is categorized as a Website, Word fails to parse both Person and Corporate authors, instantly falling back to displaying the raw Tag (e.g., `(BankOfEngland2024)` or `(Nakamoto2008)`).
    *   **The Fix:** Changed the source types in the JSON configuration (e.g., `manual refrences.json`) from `"Website"` to `"Report"` or `"DocumentFromInternetSite"`. This successfully bypasses the bug and forces Word to render the authors correctly.
*   **Locked Citation Updates:** When a source is actively cited in a document text (e.g., `[CITATION Nakamoto2008]`), Word completely locks that source in its Master List and Current Document List. Word's COM API strictly prohibits third-party scripts from deleting or overwriting the source XML of locked fields.
    *   **The Fix:** We implemented a surgical fix script (`fix_corrupted_citations.py`) that handles corrupted tags by generating brand new internal tags (e.g., `Nakamoto2008_fixed`), updating the document fields to point to the new tags, and then purging the old corrupted tags from Word's memory.

## 2. Core Logic Updates (`core/citation_manager.py`)
*   **Author XML Generation:** 
    *   Updated the XML generation logic to differentiate between individual authors and Corporate Authors.
    *   Individual authors (e.g., Satoshi Nakamoto) are now correctly split into First and Last names using the `<b:Person>` tag structure.
    *   Corporate authors (e.g., Bank of England, Office for National Statistics) are detected via a predefined array and correctly wrapped in the `<b:Corporate>` tag structure.
*   **Automatic Source Replacement:** Modified the `add_source` function to automatically detect if a Tag already exists in the document. If the source is *not* actively cited/locked, the application will automatically delete the old source and inject the newly updated version, allowing seamless updates via JSON.

## 3. GUI Updates (`gui.py`)
*   **Native Field Refreshing:** Added `word_manager.active_doc.Fields.Update()` to the end of both the Bulk Process and Single Source tabs. 
    *   *What it does:* When you click "Add Sources Only (Manual)" or "Add Sources & Auto-Replace", the GUI will now instantly force Word to refresh all visual citation fields in the entire document to reflect the new data. You no longer need to right-click and update fields manually in Word.

## 4. Helper Scripts Created
*   `fix_corrupted_citations.py`: A targeted Python script designed to completely replace and fix broken citations in the dissertation document by bypassing Word's cached formatting errors.
*   `update_citations.py`: A background automation script for pushing JSON updates directly into the Word document.
*   `verify_word.py` / `print_fields.py`: Background testing scripts used to extract field codes and diagnose the Microsoft Word Harvard formatting engine bugs.
