import os
import copy
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# Hardcoded search text and target URL
SEARCH_TEXT = "linkedin.com/in/steven-han-lee"
HYPERLINK_URL = "https://www.linkedin.com/in/steven-han-lee"


def make_hyperlink_element(paragraph, text, url):
    r_id = paragraph.part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "Hyperlink")
    rPr.append(rStyle)
    run.append(rPr)

    t = OxmlElement("w:t")
    t.text = text
    run.append(t)
    hyperlink.append(run)
    return hyperlink


def consolidate_runs(paragraph, search_text):
    """Merge consecutive runs so search_text is never split across run boundaries."""
    while True:
        runs = paragraph.runs
        full_text = "".join(r.text for r in runs)
        if search_text not in full_text:
            return

        offsets, pos = [], 0
        for run in runs:
            offsets.append(pos)
            pos += len(run.text)

        idx = full_text.find(search_text)
        end_idx = idx + len(search_text)

        spanning = [
            i for i, (run, off) in enumerate(zip(runs, offsets))
            if off < end_idx and off + len(run.text) > idx
        ]

        if len(spanning) <= 1:
            return

        first = runs[spanning[0]]
        first.text = "".join(runs[i].text for i in spanning)
        for i in spanning[1:]:
            runs[i]._element.getparent().remove(runs[i]._element)


def replace_with_hyperlink(paragraph, search_text, url):
    consolidate_runs(paragraph, search_text)
    runs_to_process = [run for run in paragraph.runs if search_text in run.text]
    for run in runs_to_process:
        parts = run.text.split(search_text)
        parent = run._element.getparent()
        idx = list(parent).index(run._element)

        rPr_elem = run._element.find(qn("w:rPr"))
        rPr_copy = copy.deepcopy(rPr_elem) if rPr_elem is not None else None

        parent.remove(run._element)

        for i, part in enumerate(parts):
            if part:
                new_run = OxmlElement("w:r")
                if rPr_copy is not None:
                    new_run.append(copy.deepcopy(rPr_copy))
                t = OxmlElement("w:t")
                t.text = part
                if part[0] == " " or part[-1] == " ":
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                new_run.append(t)
                parent.insert(idx, new_run)
                idx += 1

            if i < len(parts) - 1:
                parent.insert(idx, make_hyperlink_element(paragraph, search_text, url))
                idx += 1


def print_runs(file_path):
    doc = Document(file_path)
    print(f"\n=== {file_path} ===")
    for i, paragraph in enumerate(doc.paragraphs):
        for j, run in enumerate(paragraph.runs):
            if run.text.strip():
                print(f"  para[{i}] run[{j}]: {repr(run.text)}")
    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                for pi, paragraph in enumerate(cell.paragraphs):
                    for j, run in enumerate(paragraph.runs):
                        if run.text.strip():
                            print(f"  table[{ti}] row[{ri}] cell[{ci}] para[{pi}] run[{j}]: {repr(run.text)}")


def process_docx(file_path, search_text, url):
    doc = Document(file_path)

    for paragraph in doc.paragraphs:
        replace_with_hyperlink(paragraph, search_text, url)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_with_hyperlink(paragraph, search_text, url)

    doc.save(file_path)


def process_folder(root_folder, search_text, url):
    for root, _, files in os.walk(root_folder):
        for file in files:
            if file.startswith("~$"):
                continue
            if file.endswith(".docx"):
                file_path = os.path.join(root, file)
                # print_runs(file_path)
                process_docx(file_path, search_text, url)


# Usage
process_folder(
    root_folder="resumes/",
    search_text=SEARCH_TEXT,
    url=HYPERLINK_URL,
)
