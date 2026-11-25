# Create template.docx — the Word file with {{ placeholders }}.
# Run this once before main.py. It is a script, not a file to edit by hand,
# so the template itself is never a binary file in the repo.
# You can also open template.docx in Word afterwards and change the wording.

from docx import Document

doc = Document()

doc.add_heading("Work Summary", level=1)
doc.add_paragraph("Client: {{ client_name }}")
doc.add_paragraph("Company: {{ company }}")
doc.add_paragraph("Project: {{ project }}")
doc.add_paragraph("Date: {{ date }}")
doc.add_paragraph("Total amount: ${{ amount }}")

doc.add_heading("Work items", level=2)
doc.add_paragraph("{% for item in items %}- {{ item.name }}: {{ item.hours }} hours\n{% endfor %}")

doc.add_paragraph("Thank you for your business.")
doc.save("template.docx")
print("Created template.docx")
