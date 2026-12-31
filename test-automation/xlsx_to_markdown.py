#!/usr/bin/env python3
"""Export each worksheet in the EN 301 549 workbooks as Markdown, CSV, and HTML."""

import csv
import html
import io
import posixpath
import re
import unicodedata
import zipfile
from pathlib import Path
from xml.etree import ElementTree


REPOSITORY_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIRECTORY = REPOSITORY_ROOT / "test-automation" / "markdown"
CSV_OUTPUT_DIRECTORY = REPOSITORY_ROOT / "test-automation" / "csv"
HTML_OUTPUT_DIRECTORY = REPOSITORY_ROOT / "test-automation" / "html"
HTML_INDEX = HTML_OUTPUT_DIRECTORY / "index.html"
WORKBOOKS = (
    "test-automation/EN301549v4.1.1-ListOfCriteria.xlsx",
    "test-automation/EN301549v4.1.1-automation-matrix.en.xlsx",
)
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _column_number(cell_reference):
    letters = re.match(r"[A-Z]+", cell_reference)
    if letters is None:
        raise ValueError(f"Invalid spreadsheet cell reference: {cell_reference!r}")
    number = 0
    for letter in letters.group():
        number = number * 26 + ord(letter) - ord("A") + 1
    return number


def _column_name(number):
    name = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        name = chr(ord("A") + remainder) + name
    return name


def _text(element):
    return "".join(part.text or "" for part in element.iter(f"{{{MAIN_NS}}}t"))


def _shared_strings(archive):
    path = "xl/sharedStrings.xml"
    if path not in archive.namelist():
        return []
    root = ElementTree.fromstring(archive.read(path))
    return [_text(item) for item in root.findall(f"{{{MAIN_NS}}}si")]


def _cell_value(cell, shared_strings):
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        inline = cell.find(f"{{{MAIN_NS}}}is")
        return _text(inline) if inline is not None else ""

    value = cell.find(f"{{{MAIN_NS}}}v")
    if value is None or value.text is None:
        formula = cell.find(f"{{{MAIN_NS}}}f")
        return f"={formula.text}" if formula is not None and formula.text else ""

    raw_value = value.text
    if cell_type == "s":
        return shared_strings[int(raw_value)]
    if cell_type == "b":
        return "TRUE" if raw_value == "1" else "FALSE"
    return raw_value


def _worksheet_rows(archive, worksheet_path, shared_strings):
    root = ElementTree.fromstring(archive.read(worksheet_path))
    rows = []
    max_column = 0
    for row in root.findall(f".//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row"):
        cells = {}
        for cell in row.findall(f"{{{MAIN_NS}}}c"):
            reference = cell.get("r")
            if reference is None:
                continue
            column = _column_number(reference)
            cells[column] = _cell_value(cell, shared_strings)
            max_column = max(max_column, column)
        if cells:
            rows.append((int(row.get("r", len(rows) + 1)), cells))
    return rows, max_column


def _markdown_cell(value):
    return (
        str(value)
        .replace("\\", "\\\\")
        .replace("|", "\\|")
        .replace("\r\n", "<br>")
        .replace("\n", "<br>")
        .replace("\r", "<br>")
    )


def _sheet_filename(workbook_stem, index, sheet_name):
    normalized = unicodedata.normalize("NFKD", sheet_name)
    ascii_name = normalized.encode("ascii", "ignore").decode("ascii").lower()
    slug = re.sub(r"[^a-z0-9]+", "-", ascii_name).strip("-") or "sheet"
    return f"{workbook_stem}__{index:02d}-{slug}.md"


def _render_csv(rows, max_column):
    output = io.StringIO(newline="")
    writer = csv.writer(output, lineterminator="\n")
    rows_by_number = dict(rows)
    for row_number in range(1, max(rows_by_number, default=0) + 1):
        cells = rows_by_number.get(row_number, {})
        writer.writerow([cells.get(column, "") for column in range(1, max_column + 1)])
    return output.getvalue()


def _render_html(workbook_name, sheet_name, rows, max_column):
    title = html.escape(sheet_name)
    source = html.escape(workbook_name)
    data_columns = [
        column
        for column in range(1, max_column + 1)
        if any(cells.get(column, "").strip() for _, cells in rows)
    ]
    nonempty_rows = [
        (row_number, cells)
        for row_number, cells in rows
        if any(cells.get(column, "").strip() for column in data_columns)
    ]
    columns = ["Row"] + [_column_name(column) for column in data_columns]
    lines = [
        "<!doctype html>",
        '<html lang="en">',
        "<head>",
        '  <meta charset="utf-8">',
        '  <meta name="viewport" content="width=device-width, initial-scale=1">',
        f"  <title>{title}</title>",
        "  <style>",
        "    body { font-family: system-ui, sans-serif; margin: 1rem; }",
        "    .table-container { height: calc(100vh - 9rem); min-height: 12rem; "
        "max-width: 100%; overflow: scroll; scrollbar-width: auto; "
        "scrollbar-color: #697586 #e9edf2; padding-bottom: .4rem; }",
        "    .table-container::-webkit-scrollbar { height: 16px; }",
        "    .table-container::-webkit-scrollbar-track { background: #e9edf2; "
        "border: 1px solid #c5cbd3; }",
        "    .table-container::-webkit-scrollbar-thumb { background: #697586; "
        "border: 3px solid #e9edf2; border-radius: 8px; }",
        "    table { border-collapse: collapse; table-layout: fixed; "
        "min-width: max-content; width: max-content; }",
        "    th, td { border: 1px solid #8c959f; width: 12rem; max-width: 12rem; "
        "padding: .35rem .5rem; text-align: left; vertical-align: top; "
        "white-space: normal; overflow-wrap: anywhere; }",
        "    th:first-child, td:first-child { width: 4rem; max-width: 4rem; }",
        "    thead th { background: #f6f8fa; position: sticky; top: 0; }",
        "    tbody tr:nth-child(even) { background: #f6f8fa; }",
        "  </style>",
        "</head>",
        "<body>",
        f"  <h1>{title}</h1>",
        f'  <p>Source: <code>{source}</code></p>',
    ]
    if not nonempty_rows:
        lines.extend(["  <p>No data in this worksheet.</p>", "</body>", "</html>"])
        return "\n".join(lines) + "\n"

    lines.extend(
        [
            '  <div class="table-container">',
            "    <table>",
            "      <thead>",
            "        <tr>"
            + "".join(
                f'<th scope="col">{html.escape(column)}</th>' for column in columns
            )
            + "</tr>",
            "      </thead>",
            "      <tbody>",
        ]
    )
    for row_number, cells in nonempty_rows:
        values = [str(row_number)] + [cells.get(column, "") for column in data_columns]
        rendered_values = [html.escape(value) for value in values]
        lines.append(
            '        <tr><th scope="row">'
            + rendered_values[0]
            + "</th>"
            + "".join(f"<td>{value}</td>" for value in rendered_values[1:])
            + "</tr>"
        )
    lines.extend(
        [
            "      </tbody>",
            "    </table>",
            "  </div>",
            "</body>",
            "</html>",
        ]
    )
    return "\n".join(lines) + "\n"


def _render_html_index(worksheets):
    lines = [
        "<!doctype html>",
        '<html lang="en">',
        "<head>",
        '  <meta charset="utf-8">',
        '  <meta name="viewport" content="width=device-width, initial-scale=1">',
        "  <title>EN 301 549 worksheets</title>",
        "</head>",
        "<body>",
        "  <h1>EN 301 549 worksheets</h1>",
    ]
    workbook_names = dict.fromkeys(workbook_name for workbook_name, _, _ in worksheets)
    for workbook_name in workbook_names:
        lines.extend([f"  <h2>{html.escape(workbook_name)}</h2>", "  <ul>"])
        for source, sheet_name, filename in worksheets:
            if source != workbook_name:
                continue
            lines.append(
                f'    <li><a href="{html.escape(filename, quote=True)}">'
                f"{html.escape(sheet_name)}</a></li>"
            )
        lines.append("  </ul>")
    lines.extend(["</body>", "</html>"])
    return "\n".join(lines) + "\n"


def _render_sheet(workbook_name, sheet_name, rows, max_column):
    lines = [f"# {sheet_name}", "", f"Source: `{workbook_name}`", ""]
    if not rows:
        return "\n".join(lines + ["No data in this worksheet.", ""])

    headings = ["Row"] + [_column_name(column) for column in range(1, max_column + 1)]
    lines.extend(
        [
            "| " + " | ".join(headings) + " |",
            "| " + " | ".join(["---"] * len(headings)) + " |",
        ]
    )
    for row_number, cells in rows:
        values = [str(row_number)] + [
            _markdown_cell(cells.get(column, ""))
            for column in range(1, max_column + 1)
        ]
        lines.append("| " + " | ".join(values) + " |")
    return "\n".join(lines) + "\n"


def convert_workbook(
    workbook_path,
    output_directory=OUTPUT_DIRECTORY,
    csv_output_directory=CSV_OUTPUT_DIRECTORY,
    html_output_directory=HTML_OUTPUT_DIRECTORY,
    html_index_entries=None,
):
    workbook_path = Path(workbook_path)
    if not workbook_path.is_file():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    output_directory = Path(output_directory)
    csv_output_directory = Path(csv_output_directory)
    html_output_directory = Path(html_output_directory)
    output_directory.mkdir(parents=True, exist_ok=True)
    csv_output_directory.mkdir(parents=True, exist_ok=True)
    html_output_directory.mkdir(parents=True, exist_ok=True)
    workbook_stem = workbook_path.stem

    with zipfile.ZipFile(workbook_path) as archive:
        workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        relationships = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {
            relationship.get("Id"): posixpath.normpath(
                relationship.get("Target", "").lstrip("/")
                if relationship.get("Target", "").startswith("/")
                else posixpath.join("xl", relationship.get("Target", ""))
            )
            for relationship in relationships.findall(
                f"{{{PACKAGE_REL_NS}}}Relationship"
            )
        }
        shared_strings = _shared_strings(archive)
        sheet_outputs = []
        csv_outputs = []
        html_outputs = []
        sheets = workbook.find(f"{{{MAIN_NS}}}sheets")
        if sheets is None:
            raise ValueError(f"No worksheets found in {workbook_path}")

        for index, sheet in enumerate(sheets, start=1):
            relationship_id = sheet.get(f"{{{DOC_REL_NS}}}id")
            worksheet_path = targets.get(relationship_id)
            if worksheet_path is None or worksheet_path not in archive.namelist():
                raise ValueError(
                    f"Worksheet file missing for sheet {sheet.get('name')!r}"
                )
            rows, max_column = _worksheet_rows(archive, worksheet_path, shared_strings)
            filename = _sheet_filename(workbook_stem, index, sheet.get("name", ""))
            content = _render_sheet(
                workbook_path.name, sheet.get("name", ""), rows, max_column
            )
            sheet_outputs.append((filename, content))
            csv_filename = Path(filename).with_suffix(".csv").name
            csv_outputs.append((csv_filename, _render_csv(rows, max_column)))
            html_filename = Path(filename).with_suffix(".html").name
            html_outputs.append(
                (
                    html_filename,
                    _render_html(
                        workbook_path.name, sheet.get("name", ""), rows, max_column
                    ),
                )
            )
            if html_index_entries is not None:
                html_index_entries.append(
                    (workbook_path.stem, sheet.get("name", ""), html_filename)
                )

    for old_output in output_directory.glob(f"{workbook_stem}__*.md"):
        old_output.unlink()
    for old_output in csv_output_directory.glob(f"{workbook_stem}__*.csv"):
        old_output.unlink()
    for old_output in html_output_directory.glob(f"{workbook_stem}__*.html"):
        old_output.unlink()
    for filename, content in sheet_outputs:
        (output_directory / filename).write_text(content, encoding="utf-8")
    for filename, content in csv_outputs:
        (csv_output_directory / filename).write_text(content, encoding="utf-8", newline="")
    for filename, content in html_outputs:
        (html_output_directory / filename).write_text(content, encoding="utf-8")
    return [output_directory / filename for filename, _ in sheet_outputs] + [
        csv_output_directory / filename for filename, _ in csv_outputs
    ] + [
        html_output_directory / filename for filename, _ in html_outputs
    ]


def main():
    html_index_entries = []
    for workbook in WORKBOOKS:
        outputs = convert_workbook(
            REPOSITORY_ROOT / workbook, html_index_entries=html_index_entries
        )
        for output in outputs:
            print(f"Generated {output.relative_to(REPOSITORY_ROOT)}")
    HTML_INDEX.write_text(
        _render_html_index(html_index_entries), encoding="utf-8"
    )
    print(f"Generated {HTML_INDEX.relative_to(REPOSITORY_ROOT)}")


if __name__ == "__main__":
    main()
