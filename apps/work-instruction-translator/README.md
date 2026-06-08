# Work Instruction Translator

Windows desktop application for batch translation of DOCX, PPTX, XLSX, and PDF work instructions.

## Features

- Google, DeepL, OpenAI, and Claude translation providers.
- Multi-language glossary support.
- Batch processing with progress and cancellation controls.
- Office document parsing and translated file generation.

## Run From Source

Requirements: Windows and Python 3.11 or newer.

```powershell
cd apps/work-instruction-translator
uv venv
uv pip install -r requirements.txt
.\.venv\Scripts\python.exe .\main.pyw
```

API keys are entered in the application for each run and cleared from the UI state after processing. They are not committed or written to a repository file.

The generated web welcome screen, packaged runtime, temporary conversion files, caches, and executable build output are intentionally excluded. When the web welcome build is absent, the application falls back to its Tk welcome overlay.

## Data

`data/glossary.csv` contains generic manufacturing and safety terminology only. Replace or extend it with your own non-sensitive terminology.

## Security Notes

- `.env` and all `*.env` files are ignored repository-wide.
- Do not commit API keys, translated confidential documents, or generated output.
- Legacy Office conversion may invoke locally installed desktop software; review files before processing untrusted documents.
