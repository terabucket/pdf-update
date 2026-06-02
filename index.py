import os
from docx import Document


def replace_in_paragraph(paragraph, search_text, replace_text):
  """Replace search_text even when Word split it across multiple runs."""
  if not paragraph.runs:
    return

  full_text = ''.join(run.text for run in paragraph.runs)
  if search_text not in full_text:
    return

  new_text = full_text.replace(search_text, replace_text)
  paragraph.runs[0].text = new_text
  for run in paragraph.runs[1:]:
    run.text = ''


def replace_text_in_docx(file_path, search_text, replace_text):
  doc = Document(file_path)

  for paragraph in doc.paragraphs:
    replace_in_paragraph(paragraph, search_text, replace_text)

  for table in doc.tables:
    for row in table.rows:
      for cell in row.cells:
        for paragraph in cell.paragraphs:
          replace_in_paragraph(paragraph, search_text, replace_text)

  doc.save(file_path)


def process_folder(root_folder, search_text, replace_text):
  for root, dirs, files in os.walk(root_folder):
    for file in files:
      if file.startswith("~$"):
        continue
      if file.endswith(".docx"):
        file_path = os.path.join(root, file)
        replace_text_in_docx(file_path, search_text, replace_text)


# Usage
process_folder(
  root_folder="resumes/",
  search_text="(440) 560-2273",
  replace_text="(737) 227-6373"
)
