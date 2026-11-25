# Word-driven template — starter project
# Step 1: read a Word template, replace placeholders from JSON, save a new Word file, then convert it to PDF.

import json
import subprocess
from pathlib import Path

from docxtpl import DocxTemplate

BASE_DIR = Path(__file__).parent
TEMPLATE_PATH = BASE_DIR / "template.docx"
DATA_PATH = BASE_DIR / "data.json"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DOCX = OUTPUT_DIR / "output.docx"
OUTPUT_PDF = OUTPUT_DIR / "output.pdf"


def load_data(path: Path) -> dict:
    """Read the JSON file and return it as a Python dictionary."""
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def render_docx(template_path: Path, data: dict, output_path: Path) -> Path:
    """Fill the {{ placeholders }} in the Word template and save the result."""
    if not template_path.exists():
        raise FileNotFoundError(
            f"Template not found: {template_path}\n"
            "Run this first:  python generate_template.py"
        )
    doc = DocxTemplate(template_path)
    doc.render(data)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    return output_path


def convert_to_pdf(docx_path: Path, output_dir: Path) -> Path | None:
    """Convert the filled Word file to PDF with LibreOffice, if it is installed.

    Returns the PDF path, or None if LibreOffice is not available.
    On Windows, docx2pdf (which uses Word) is an alternative.
    """
    try:
        subprocess.run(
            [
                "soffice",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_dir),
                str(docx_path),
            ],
            check=True,
            capture_output=True,
            text=True,
        )
    except FileNotFoundError:
        print("LibreOffice (soffice) not found — skipping PDF step.")
        print("Install LibreOffice, or on Windows use docx2pdf instead.")
        return None
    except subprocess.CalledProcessError as e:
        print(f"PDF conversion failed: {e.stderr}")
        return None

    pdf_path = output_dir / (docx_path.stem + ".pdf")
    return pdf_path if pdf_path.exists() else None


def main() -> None:
    data = load_data(DATA_PATH)
    print(f"Loaded data for: {data.get('client_name')}")

    output_docx = render_docx(TEMPLATE_PATH, data, OUTPUT_DOCX)
    print(f"Created Word file: {output_docx}")

    pdf_path = convert_to_pdf(output_docx, OUTPUT_DIR)
    if pdf_path:
        print(f"Created PDF file: {pdf_path}")
    else:
        print("No PDF created — the Word file above is still ready to open.")


if __name__ == "__main__":
    main()
