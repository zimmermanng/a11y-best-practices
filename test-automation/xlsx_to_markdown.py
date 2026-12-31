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
from urllib.parse import quote
from urllib.parse import urlsplit
from xml.etree import ElementTree


REPOSITORY_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIRECTORY = REPOSITORY_ROOT / "test-automation" / "markdown"
CSV_OUTPUT_DIRECTORY = REPOSITORY_ROOT / "test-automation" / "csv"
HTML_OUTPUT_DIRECTORY = REPOSITORY_ROOT / "test-automation" / "html"
HTML_INDEX = HTML_OUTPUT_DIRECTORY / "index.html"
SOURCE_FILE_URL = "https://github.com/zimmermanng/a11y-best-practices/blob/main/test-automation"
MIN_COLUMN_WIDTH_CH = 12
MAX_COLUMN_WIDTH_CH = 36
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
    text = []
    for part in element.iter():
        if part.tag == f"{{{MAIN_NS}}}t":
            text.append(part.text or "")
        elif part.tag == f"{{{MAIN_NS}}}br":
            text.append("\n")
    return "".join(text)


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


def _safe_hyperlink(target):
    parsed = urlsplit(target)
    if parsed.scheme.lower() in {"http", "https", "mailto"}:
        return target
    if target.startswith("//"):
        return f"https:{target}"
    if not parsed.scheme and re.match(r"^(?:www\.)?[\w-]+(?:\.[\w-]+)+(?:[:/]|$)", target):
        return f"https://{target}"
    return None


def _worksheet_hyperlinks(archive, worksheet_path):
    worksheet_root = ElementTree.fromstring(archive.read(worksheet_path))
    relationship_path = posixpath.join(
        posixpath.dirname(worksheet_path),
        "_rels",
        posixpath.basename(worksheet_path) + ".rels",
    )
    relationships = {}
    if relationship_path in archive.namelist():
        relationship_root = ElementTree.fromstring(archive.read(relationship_path))
        for relationship in relationship_root.findall(
            f"{{{PACKAGE_REL_NS}}}Relationship"
        ):
            relationships[relationship.get("Id")] = relationship

    hyperlinks = {}
    for hyperlink in worksheet_root.findall(
        f".//{{{MAIN_NS}}}hyperlinks/{{{MAIN_NS}}}hyperlink"
    ):
        reference = hyperlink.get("ref", "").split(":", 1)[0]
        if not re.fullmatch(r"[A-Z]+[1-9]\d*", reference):
            continue
        target = None
        relationship_id = hyperlink.get(f"{{{DOC_REL_NS}}}id")
        relationship = relationships.get(relationship_id)
        if relationship is not None and relationship.get("TargetMode") == "External":
            target = _safe_hyperlink(relationship.get("Target", ""))
        elif hyperlink.get("location"):
            target = f"#{quote(hyperlink.get('location'), safe='!$&\'()*+,;=:@/?')}"
        if target:
            hyperlinks[reference] = target
    return hyperlinks


def _theme_colors(archive):
    theme_path = "xl/theme/theme1.xml"
    if theme_path not in archive.namelist():
        return {}
    theme_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    root = ElementTree.fromstring(archive.read(theme_path))
    scheme = root.find(f".//{{{theme_ns}}}clrScheme")
    if scheme is None:
        return {}
    colors = {}
    for entry in scheme:
        color = next(iter(entry), None)
        if color is None:
            continue
        value = color.get("lastClr") or color.get("val")
        if value and re.fullmatch(r"[0-9A-Fa-f]{6}", value):
            colors[entry.tag.rsplit("}", 1)[-1]] = value.upper()
    return colors


def _color_css(color, theme_colors):
    if color is None:
        return None
    value = color.get("rgb")
    if value:
        value = value[-6:]
    elif color.get("theme") is not None:
        theme_names = (
            "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
            "accent4", "accent5", "accent6", "hlink", "folHlink",
        )
        theme_index = int(color.get("theme"))
        if theme_index >= len(theme_names):
            return None
        value = theme_colors.get(theme_names[theme_index])
    elif color.get("indexed") is not None:
        indexed_colors = {
            0: "000000", 1: "FFFFFF", 2: "FF0000", 3: "00FF00",
            4: "0000FF", 5: "FFFF00", 6: "FF00FF", 7: "00FFFF",
            8: "000000", 9: "FFFFFF",
        }
        value = indexed_colors.get(int(color.get("indexed")))
    if not value or not re.fullmatch(r"[0-9A-Fa-f]{6}", value):
        return None

    tint = float(color.get("tint", "0"))
    if tint:
        channels = [int(value[i : i + 2], 16) for i in (0, 2, 4)]
        channels = [
            round(channel * (1 + tint) if tint < 0 else channel * (1 - tint) + 255 * tint)
            for channel in channels
        ]
        value = "".join(f"{channel:02X}" for channel in channels)
    return f"#{value.upper()}"


def _enabled(element):
    return element is not None and element.get("val", "1") not in ("0", "false")


def _font_css(font, theme_colors):
    if font is None:
        return []
    rules = []
    name = font.find(f"{{{MAIN_NS}}}name")
    if name is not None and name.get("val"):
        family = re.sub(r"[^A-Za-z0-9 _-]", "", name.get("val"))
        if family:
            rules.append(f"font-family: '{family}'")
    size = font.find(f"{{{MAIN_NS}}}sz")
    if size is not None and re.fullmatch(r"\d+(?:\.\d+)?", size.get("val", "")):
        rules.append(f"font-size: {size.get('val')}pt")
    if _enabled(font.find(f"{{{MAIN_NS}}}b")):
        rules.append("font-weight: bold")
    if _enabled(font.find(f"{{{MAIN_NS}}}i")):
        rules.append("font-style: italic")
    decorations = []
    if _enabled(font.find(f"{{{MAIN_NS}}}u")):
        decorations.append("underline")
    if _enabled(font.find(f"{{{MAIN_NS}}}strike")):
        decorations.append("line-through")
    if decorations:
        rules.append(f"text-decoration: {' '.join(decorations)}")
    color = _color_css(font.find(f"{{{MAIN_NS}}}color"), theme_colors)
    if color:
        rules.append(f"color: {color}")
    return rules


_BORDER_STYLES = {
    "thin": "1px solid",
    "medium": "2px solid",
    "thick": "3px solid",
    "dashed": "1px dashed",
    "dotted": "1px dotted",
    "dashDot": "1px dashed",
    "dashDotDot": "1px dashed",
    "double": "3px double",
    "hair": "1px solid",
    "mediumDashed": "2px dashed",
    "mediumDashDot": "2px dashed",
    "mediumDashDotDot": "2px dashed",
    "slantDashDot": "1px dashed",
}


def _cell_style_css(style, fonts, fills, borders, theme_colors):
    rules = []
    font_index = int(style.get("fontId", "0"))
    if font_index < len(fonts):
        rules.extend(_font_css(fonts[font_index], theme_colors))

    fill_index = int(style.get("fillId", "0"))
    if fill_index < len(fills):
        pattern = fills[fill_index].find(f"{{{MAIN_NS}}}patternFill")
        if pattern is not None and pattern.get("patternType") == "solid":
            color = _color_css(pattern.find(f"{{{MAIN_NS}}}fgColor"), theme_colors)
            if color:
                rules.append(f"background-color: {color}")

    border_index = int(style.get("borderId", "0"))
    if border_index < len(borders):
        border = borders[border_index]
        for edge in ("left", "right", "top", "bottom"):
            edge_style = border.find(f"{{{MAIN_NS}}}{edge}")
            css_border = _BORDER_STYLES.get(
                edge_style.get("style") if edge_style is not None else None
            )
            if not css_border:
                continue
            color = _color_css(
                edge_style.find(f"{{{MAIN_NS}}}color"), theme_colors
            )
            rules.append(
                f"border-{edge}: {css_border} {color or 'currentColor'}"
            )

    alignment = style.find(f"{{{MAIN_NS}}}alignment")
    if alignment is not None:
        horizontal = alignment.get("horizontal")
        horizontal_css = {
            "centerContinuous": "center",
            "distributed": "justify",
        }.get(horizontal, horizontal)
        if horizontal_css in ("left", "center", "right", "justify"):
            rules.append(f"text-align: {horizontal_css}")
        vertical = alignment.get("vertical")
        if vertical in ("top", "center", "bottom"):
            rules.append(
                f"vertical-align: {'middle' if vertical == 'center' else vertical}"
            )
        if alignment.get("wrapText") == "1":
            rules.append("white-space: pre-wrap")
        indent = alignment.get("indent")
        if indent and indent.isdigit() and int(indent):
            rules.append(f"padding-left: {int(indent) * 12}px")
        if alignment.get("shrinkToFit") == "1":
            rules.append("font-size: smaller")
        if alignment.get("readingOrder") == "2":
            rules.append("direction: rtl")
    return "; ".join(rules)


def _cell_styles(archive):
    path = "xl/styles.xml"
    if path not in archive.namelist():
        return [""]
    root = ElementTree.fromstring(archive.read(path))
    fonts_element = root.find(f"{{{MAIN_NS}}}fonts")
    fills_element = root.find(f"{{{MAIN_NS}}}fills")
    borders_element = root.find(f"{{{MAIN_NS}}}borders")
    xfs_element = root.find(f"{{{MAIN_NS}}}cellXfs")
    fonts = list(fonts_element) if fonts_element is not None else []
    fills = list(fills_element) if fills_element is not None else []
    borders = list(borders_element) if borders_element is not None else []
    xfs = list(xfs_element) if xfs_element is not None else []
    theme_colors = _theme_colors(archive)
    return [
        _cell_style_css(
            style,
            fonts,
            fills,
            borders,
            theme_colors,
        )
        for style in xfs
    ] or [""]


def _worksheet_rows(archive, worksheet_path, shared_strings, styles):
    root = ElementTree.fromstring(archive.read(worksheet_path))
    rows = []
    max_column = 0
    cell_styles = {}
    for row in root.findall(f".//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row"):
        cells = {}
        row_number = int(row.get("r", len(rows) + 1))
        for cell in row.findall(f"{{{MAIN_NS}}}c"):
            reference = cell.get("r")
            if reference is None:
                continue
            column = _column_number(reference)
            cells[column] = _cell_value(cell, shared_strings)
            style_index = int(cell.get("s", "0"))
            if style_index < len(styles) and styles[style_index]:
                cell_styles[(row_number, column)] = styles[style_index]
            max_column = max(max_column, column)
        if cells:
            rows.append((row_number, cells))
    return rows, max_column, cell_styles, _worksheet_hyperlinks(archive, worksheet_path)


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


def _style_attribute(style):
    return f' style="{html.escape(style, quote=True)}"' if style else ""


def _column_width_ch(rows, column):
    lengths = sorted(
        max(
            (len(line.strip()) for line in cells.get(column, "").replace("\r\n", "\n").replace("\r", "\n").split("\n")),
            default=0,
        )
        for _, cells in rows
    )
    # Include empty cells so sparse columns stay narrow despite occasional long values.
    typical_length = (
        lengths[(len(lengths) - 1) * 3 // 4]
        if len(lengths) > 1
        else 0
    )
    return min(
        MAX_COLUMN_WIDTH_CH,
        max(MIN_COLUMN_WIDTH_CH, typical_length + 2),
    )


def _render_html(
    workbook_name,
    sheet_name,
    rows,
    max_column,
    cell_styles=None,
    cell_hyperlinks=None,
):
    title = html.escape(sheet_name)
    source = html.escape(workbook_name)
    source_url = f"{SOURCE_FILE_URL}/{quote(workbook_name, safe='')}"
    cell_styles = cell_styles or {}
    cell_hyperlinks = cell_hyperlinks or {}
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
        "width: max-content; }",
        "    th, td { border: 1px solid #8c959f; "
        "padding: .35rem .5rem; text-align: left; vertical-align: top; "
        "white-space: normal; overflow-wrap: anywhere; "
        "writing-mode: horizontal-tb; text-orientation: mixed; }",
        "    th:first-child, td:first-child { width: 4rem; max-width: 4rem; }",
        "    thead th { background: #f6f8fa; position: sticky; top: 0; }",
        "    tbody tr:nth-child(even) { background: #f6f8fa; }",
        "  </style>",
        "</head>",
        "<body>",
        f"  <h1>{title}</h1>",
        f'  <p>Source: <a href="{html.escape(source_url, quote=True)}">{source}</a></p>',
    ]
    if not nonempty_rows:
        lines.extend(["  <p>No data in this worksheet.</p>", "</body>", "</html>"])
        return "\n".join(lines) + "\n"

    lines.extend(
        [
            '  <div class="table-container">',
            "    <table>",
            "      <colgroup>",
            '        <col style="width: 4rem">',
            *[
                f'        <col style="width: {_column_width_ch(nonempty_rows, column)}ch">'
                for column in data_columns
            ],
            "      </colgroup>",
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
        rendered_values = [
            "<br>".join(
                html.escape(line)
                for line in value.replace("\r\n", "\n").replace("\r", "\n").split("\n")
            )
            for value in values
        ]
        for index, column in enumerate(data_columns, start=1):
            target = cell_hyperlinks.get(f"{_column_name(column)}{row_number}")
            if target and values[index].strip():
                rendered_values[index] = (
                    f'<a href="{html.escape(target, quote=True)}">'
                    f"{rendered_values[index]}</a>"
                )
        row_style_attribute = _style_attribute(cell_styles.get((row_number, 1), ""))
        lines.append(
            f'        <tr><th scope="row"{row_style_attribute}>'
            + rendered_values[0]
            + "</th>"
            + "".join(
                f"<td{_style_attribute(cell_styles.get((row_number, column), ''))}>"
                f"{rendered_values[index]}</td>"
                for index, column in enumerate(data_columns, start=1)
            )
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
        styles = _cell_styles(archive)

        for index, sheet in enumerate(sheets, start=1):
            relationship_id = sheet.get(f"{{{DOC_REL_NS}}}id")
            worksheet_path = targets.get(relationship_id)
            if worksheet_path is None or worksheet_path not in archive.namelist():
                raise ValueError(
                    f"Worksheet file missing for sheet {sheet.get('name')!r}"
                )
            rows, max_column, cell_styles, cell_hyperlinks = _worksheet_rows(
                archive, worksheet_path, shared_strings, styles
            )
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
                        workbook_path.name,
                        sheet.get("name", ""),
                        rows,
                        max_column,
                        cell_styles,
                        cell_hyperlinks,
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
