import csv
import io
import tempfile
import unittest
import zipfile
from pathlib import Path

from xlsx_to_markdown import _render_html_index, convert_workbook


class ConvertWorkbookTests(unittest.TestCase):
    def test_exports_each_sheet_and_removes_stale_exports(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            workbook_path = root / "example.xlsx"
            output_directory = root / "markdown"
            csv_output_directory = root / "csv"
            html_output_directory = root / "html"
            output_directory.mkdir()
            (output_directory / "example__99-removed-sheet.md").write_text(
                "stale", encoding="utf-8"
            )
            csv_output_directory.mkdir()
            (csv_output_directory / "example__99-removed-sheet.csv").write_text(
                "stale", encoding="utf-8"
            )
            html_output_directory.mkdir()
            (html_output_directory / "example__99-removed-sheet.html").write_text(
                "stale", encoding="utf-8"
            )

            with zipfile.ZipFile(workbook_path, "w") as archive:
                archive.writestr(
                    "xl/workbook.xml",
                    """<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                      <sheets>
                        <sheet name="First Sheet" sheetId="1" r:id="rId1"/>
                        <sheet name="Second" sheetId="2" r:id="rId2"/>
                      </sheets>
                    </workbook>""",
                )
                archive.writestr(
                    "xl/_rels/workbook.xml.rels",
                    """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
                      <Relationship Id="rId2" Target="worksheets/sheet2.xml"/>
                    </Relationships>""",
                )
                archive.writestr(
                    "xl/sharedStrings.xml",
                    """<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                      <si><t>Title</t></si>
                      <si><t>Value | &lt;one&gt;</t></si>
                      <si><t>This is a longer value that should wrap inside its cell</t></si>
                      <si><r><t>First line&#10;Second line</t></r></si>
                    </sst>""",
                )
                archive.writestr(
                    "xl/styles.xml",
                    """<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                      <fonts count="2">
                        <font><sz val="11"/><name val="Calibri"/></font>
                        <font><b/><color rgb="FFFF0000"/><sz val="12"/><name val="Arial"/></font>
                      </fonts>
                      <fills count="2">
                        <fill><patternFill patternType="none"/></fill>
                        <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>
                      </fills>
                      <borders count="2">
                        <border><left/><right/><top/><bottom/></border>
                        <border><left/><right/><top/><bottom style="thin"><color rgb="FF0000FF"/></bottom></border>
                      </borders>
                      <cellXfs count="2">
                        <xf fontId="0" fillId="0" borderId="0"/>
                        <xf fontId="1" fillId="1" borderId="1">
                          <alignment horizontal="center" vertical="center"
                            wrapText="1" textRotation="90"/>
                        </xf>
                      </cellXfs>
                    </styleSheet>""",
                )
                archive.writestr(
                    "xl/worksheets/sheet1.xml",
                    """<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                      <sheetData><row r="1"><c r="A1" t="s"><v>0</v></c>
                      <c r="C1" t="s" s="1"><v>1</v></c>
                      <c r="E1" t="s"><v>2</v></c></row>
                      <row r="2"><c r="A2" t="inlineStr"><is><t></t></is></c></row>
                      <row r="3"><c r="B3" t="b" s="1"><v>1</v></c>
                      <c r="C3" t="inlineStr"><is><t>ok</t></is></c>
                      <c r="E3" t="inlineStr"><is><t>short</t></is></c></row>
                      <row r="4"><c r="D4" t="inlineStr"><is><t></t></is></c></row>
                      <row r="5"><c r="C5" t="inlineStr"><is><t>x</t></is></c>
                      <c r="E5" t="inlineStr"><is><t>ok</t></is></c>
                      <c r="F5" t="s"><v>3</v></c></row>
                      </sheetData>
                      <hyperlinks>
                        <hyperlink ref="C1" r:id="rId1"/>
                        <hyperlink ref="F5" r:id="rId2"/>
                        <hyperlink ref="C3" r:id="rId3"/>
                      </hyperlinks>
                    </worksheet>""",
                )
                archive.writestr(
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
                        Target="https://example.org/?a=1&amp;b=2" TargetMode="External"/>
                      <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
                        Target="https://example.org/details" TargetMode="External"/>
                      <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
                        Target="javascript:alert(1)" TargetMode="External"/>
                    </Relationships>""",
                )
                archive.writestr(
                    "xl/worksheets/sheet2.xml",
                    """<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                      <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Other</t></is></c></row></sheetData>
                    </worksheet>""",
                )

            html_index_entries = []
            outputs = convert_workbook(
                workbook_path,
                output_directory,
                csv_output_directory,
                html_output_directory,
                html_index_entries,
            )

            self.assertEqual(
                [path.name for path in outputs[:2]],
                ["example__01-first-sheet.md", "example__02-second.md"],
            )
            first_sheet = outputs[0].read_text(encoding="utf-8")
            self.assertIn("| Row | A | B | C | D | E | F |", first_sheet)
            self.assertIn("| 1 | Title |  | Value \\| <one> |  | This is a longer value that should wrap inside its cell |  |", first_sheet)
            self.assertIn("| 3 |  | TRUE | ok |  | short |", first_sheet)
            self.assertFalse((output_directory / "example__99-removed-sheet.md").exists())

            self.assertEqual(
                [path.name for path in outputs[2:4]],
                ["example__01-first-sheet.csv", "example__02-second.csv"],
            )
            with (csv_output_directory / outputs[2].name).open(
                encoding="utf-8", newline=""
            ) as csv_file:
                csv_rows = list(csv.reader(csv_file))
            self.assertEqual(
                csv_rows,
                [
                    [
                        "Title",
                        "",
                        "Value | <one>",
                        "",
                        "This is a longer value that should wrap inside its cell",
                        "",
                    ],
                    ["", "", "", "", "", ""],
                    ["", "TRUE", "ok", "", "short", ""],
                    ["", "", "", "", "", ""],
                    ["", "", "x", "", "ok", "First line\nSecond line"],
                ],
            )
            self.assertFalse(
                (csv_output_directory / "example__99-removed-sheet.csv").exists()
            )

            self.assertEqual(
                [path.name for path in outputs[4:]],
                ["example__01-first-sheet.html", "example__02-second.html"],
            )
            first_html = outputs[4].read_text(encoding="utf-8")
            self.assertIn(
                '<a href="https://github.com/zimmermanng/a11y-best-practices/'
                'blob/main/test-automation/example.xlsx">example.xlsx</a>',
                first_html,
            )
            self.assertIn("<th scope=\"col\">Row</th>", first_html)
            self.assertIn("<th scope=\"col\">C</th>", first_html)
            self.assertIn("<th scope=\"col\">E</th>", first_html)
            self.assertIn("<th scope=\"col\">F</th>", first_html)
            self.assertNotIn("<th scope=\"col\">D</th>", first_html)
            self.assertIn("Value | &lt;one&gt;</a></td>", first_html)
            self.assertIn(
                "This is a longer value that should wrap inside its cell</td>",
                first_html,
            )
            self.assertIn("First line<br>Second line</a></td>", first_html)
            self.assertIn(
                '<a href="https://example.org/?a=1&amp;b=2">'
                "Value | &lt;one&gt;</a></td>",
                first_html,
            )
            self.assertIn(
                '<a href="https://example.org/details">First line<br>Second line</a></td>',
                first_html,
            )
            self.assertNotIn("javascript:alert", first_html)
            self.assertIn(
                '<td style="font-family: &#x27;Arial&#x27;; font-size: 12pt; '
                'font-weight: bold; color: #FF0000; background-color: #FFFF00; '
                'border-bottom: 1px solid #0000FF; text-align: center; '
                'vertical-align: middle; white-space: pre-wrap">'
                '<a href="https://example.org/?a=1&amp;b=2">'
                'Value | &lt;one&gt;</a></td>',
                first_html,
            )
            self.assertIn("<th scope=\"row\">3</th>", first_html)
            self.assertNotIn('<th scope="row">2</th>', first_html)
            self.assertNotIn('<th scope="row">4</th>', first_html)
            self.assertIn("overflow: scroll", first_html)
            self.assertIn("height: calc(100vh - 9rem)", first_html)
            self.assertIn("::-webkit-scrollbar", first_html)
            self.assertIn("border: 1px solid #8c959f", first_html)
            self.assertIn("overflow-wrap: anywhere", first_html)
            self.assertIn("table-layout: fixed", first_html)
            self.assertIn(
                '<colgroup>\n'
                '        <col style="width: 4rem">\n'
                '        <col style="width: 12ch">\n'
                '        <col style="width: 12ch">\n'
                '        <col style="width: 12ch">\n'
                '        <col style="width: 12ch">\n'
                '        <col style="width: 12ch">',
                first_html,
            )
            self.assertIn("font-family: &#x27;Arial&#x27;", first_html)
            self.assertIn("background-color: #FFFF00", first_html)
            self.assertIn("border-bottom: 1px solid #0000FF", first_html)
            self.assertIn("writing-mode: horizontal-tb", first_html)
            self.assertIn("text-orientation: mixed", first_html)
            self.assertNotIn("writing-mode: vertical", first_html)
            self.assertFalse(
                (html_output_directory / "example__99-removed-sheet.html").exists()
            )
            index = _render_html_index(html_index_entries)
            self.assertIn(
                '<a href="example__01-first-sheet.html">First Sheet</a>', index
            )
            self.assertIn(
                '<a href="example__02-second.html">Second</a>', index
            )


if __name__ == "__main__":
    unittest.main()
