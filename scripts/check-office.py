"""Verify DOCX and XLSX generation and editing in memory with independent readers."""

import base64
import io
import json
import subprocess
from pathlib import Path

try:
    from docx import Document
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font
except ImportError as exc:
    raise SystemExit("This optional check needs python-docx and openpyxl.") from exc

ROOT = Path(__file__).resolve().parents[1]
# Only synthetic data travels through the pipes. No Microsoft account or Worker is used.
NODE_CHECK = """
const {createWord, createExcel, editWord, editExcel} = require("./src/office.ts");
const input = JSON.parse(require("node:fs").readFileSync(0, "utf8"));
const [doc, book] = input.map(s => Buffer.from(s, "base64"));
const results = [
  editWord(doc, [{find: "Hello World", replace: "Quarter 1", expectedCount: 2}]).bytes,
  editExcel(book, "Revenue", [{cell: "B4", value: 32.01}, {cell: "C8", value: true}]).bytes,
  createWord(["Hello & Welcome", "Another line"]),
  createExcel("Costs", [["Food", 32.1, true], ["=2+2", null, "Literal"]])
];
process.stdout.write(JSON.stringify(results.map(b => Buffer.from(b).toString("base64"))));
"""


def encode(package):
    stream = io.BytesIO()
    package.save(stream)
    return base64.b64encode(stream.getvalue()).decode("ascii")


def check(condition, message):
    if not condition:
        raise ValueError(message)


def main():
    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run("Hello ").bold = True
    paragraph.add_run("World")
    doc.add_table(rows=1, cols=2).cell(0, 0).text = "Hello World"

    book = Workbook()
    book.active["A2"] = "unchanged"
    sheet = book.create_sheet("Revenue")
    sheet["B4"] = "Original"
    sheet["B4"].font = Font(bold=True)
    sheet["C4"] = "=SUM(B4:B10)"

    result = subprocess.run(
        ["node", "--import", "tsx", "-e", NODE_CHECK],
        cwd=ROOT,
        input=json.dumps([encode(doc), encode(book)]),
        text=True,
        encoding="utf-8",
        stdout=subprocess.PIPE,
        check=True,
        timeout=60,
    )
    revised_doc, revised_book, new_doc, new_book = (
        io.BytesIO(base64.b64decode(value, validate=True))
        for value in json.loads(result.stdout)
    )
    edited = Document(revised_doc)
    check(edited.paragraphs[0].text == "Quarter 1", "Split-run replacement failed")
    check(edited.paragraphs[0].runs[0].bold, "First run lost bold formatting")
    check(edited.tables[0].cell(0, 0).text == "Quarter 1", "Table edit failed")

    edited = load_workbook(revised_book)
    check(edited.active["A2"].value == "unchanged", "Unrelated sheet changed")
    sheet = edited["Revenue"]
    check(sheet["B4"].value == 32.01 and sheet["B4"].font.bold, "Styled cell edit failed")
    check(sheet["C4"].value == "=SUM(B4:B10)", "Existing formula changed")
    check(sheet["C8"].value is True, "New Boolean cell is missing")

    created = Document(new_doc)
    check([p.text for p in created.paragraphs] == ["Hello & Welcome", "Another line"], "DOCX creation failed")
    created = load_workbook(new_book)
    check(created.active.title == "Costs", "Wrong worksheet name")
    check(list(created.active.values) == [("Food", 32.1, True), ("=2+2", None, "Literal")], "XLSX creation failed")
    check(created.active["A2"].data_type == "s", "Formula-like text was converted to a formula")
    print("PASS: python-docx and openpyxl verified all four Office operations in memory.")


if __name__ == "__main__":
    main()
