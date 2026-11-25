# word-driven-template

A small Python learning project, based on the Word-driven template work
I did at Peloton with Aspose: read a Word template, replace the
`{{ placeholders }}` with real values from JSON, and create a PDF.

## How it works

1. `generate_template.py` creates `template.docx` with placeholders.
2. `data.json` holds the values to fill in.
3. `main.py` renders the template with those values, saves
   `output/output.docx`, and converts it to `output/output.pdf`
   with LibreOffice if it is installed.

## Run it

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# Mac / Linux: source .venv/bin/activate
pip install -r requirements.txt
python generate_template.py
python main.py
```

Then open `output/output.docx` or `output/output.pdf`.

If LibreOffice is not installed, the Word file is still created and the
script prints a note instead of failing. On Windows, `docx2pdf` (which
uses Word) is an alternative for the PDF step.

## Next steps

- Add more placeholders to the template and `data.json`.
- Add a second template.
- Read data from a list in JSON and generate one file per record.
