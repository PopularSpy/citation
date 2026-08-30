# Word Citation Manager

A Python tool and Desktop GUI application to manage and insert native Microsoft Word citations and bibliography sources automatically using Word's native COM Object Model and local AI parsing.

## Features

- **Native Word Citations**: Inserts true native Word citations and bibliography XML sources into `.docx` files rather than static plain text.
- **Desktop GUI**: Sleek modern user interface powered by `customtkinter` with tabs for:
  - **Single Citation**: Insert a custom source directly to an open Word document.
  - **Bulk Match & Replace**: Automatically detect plain-text bracketed/in-text citations (e.g., `(Smith, 2020)`) in a Word document and convert them into native dynamic Word citation fields.
  - **AI Reference Extractor**: Parse unstructured text/reference lists into structured citation JSON using a local Ollama model (`llama3.2` or any available model).
- **Command Line Interface (CLI)**: CLI powered by `click` for scripting and terminal workflows.
- **Local AI Parsing**: Uses local Ollama LLM for private, offline citation extraction into structured JSON format.

---

## Installation

1. **Clone the repository:**
   ```bash
   git clone https://github.com/PopularSpy/citation.git
   cd citation
   ```

2. **Install requirements:**
   ```bash
   pip install -r requirements.txt
   ```

> **Note**: Requires Windows OS with Microsoft Word installed (utilizes `pywin32` COM automation).

---

## Usage

### 1. Graphical User Interface (GUI)

Run the desktop application:
```bash
python gui.py
```

### 2. Command-Line Interface (CLI)

```bash
# Add a single source and insert citation at cursor
python cli.py insert --title "Sample Article" --author "John Doe" --year 2023

# Bulk process plain text citations from JSON mapping in a Word document
python cli.py bulk-process "path/to/document.docx" "path/to/sources.json"
```

---

## Project Structure

```
├── core/
│   ├── ai_parser.py         # Ollama LLM integration for reference extraction
│   └── citation_manager.py  # Win32 COM automation for Word bibliography sources
├── gui.py                   # CustomTkinter Desktop User Interface
├── cli.py                   # Click-based CLI utility
├── action_log.md            # Action and activity log
├── goals_and_progress.md    # Project goals and roadmap tracking
├── requirements.txt         # Python dependencies
└── README.md                # Project documentation
```
