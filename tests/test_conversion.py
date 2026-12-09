import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import converter_core as cc
from tests.pdf_fixtures import (
    FONT, draw_scan, draw_table, new_pdf, save_one_table,
)


class ConversionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)

    def convert(self, source, **options):
        result = cc.convert(str(source), str(self.folder), **options)
        workbook = load_workbook(result["output"], data_only=False)
        self.addCleanup(workbook.close)
        return result, workbook

    @staticmethod
    def rows(workbook):
        return [list(row) for sheet in workbook for row in sheet.iter_rows(values_only=True)]

    def assert_source_rows(self, workbook, expected):
        actual = [
            tuple(value for value in row if value not in (None, ""))
            for row in self.rows(workbook)
        ]
        for row in expected:
            wanted = tuple(value for value in row if value not in (None, ""))
            self.assertIn(wanted, actual)

    def test_ruled_cjk_arbitrary_columns_preserve_literal_values(self):
        source = self.folder / "中文销售表.pdf"
        rows = [
            ["货号", "商品名称", "原始金额", "日期", "备注"],
            ["00123", "红色 苹果", "001.20", "2026-12-05", "=1+1"],
            ["00007", "Green tea", "-5.00", None, "@SUM(A1)"],
            ["00009", "米", "+2.50", "01/02/03", "保留文本"],
            ["00010", "茶", "#N/A", "2026-12-06", "=SUM(A1:A2)"],
        ]
        save_one_table(source, rows, widths=[100, 170, 130, 140, 150])
        result, workbook = self.convert(source, parser_mode="auto")
        self.assertEqual("generic", result["parser_mode"])
        self.assert_source_rows(workbook, rows)
        for sheet in workbook:
            for row in sheet:
                for cell in row:
                    self.assertNotIn(cell.data_type, ("f", "e"), cell.coordinate)
        literal = next(cell for sheet in workbook for row in sheet for cell in row
                       if cell.value == "00123")
        self.assertEqual("s", literal.data_type)

    def test_ruled_generic_export_keeps_grid_borders(self):
        source = self.folder / "ruled-borders.pdf"
        rows = [["Code", "Product", "Amount"],
                ["001", "Green tea", "12.50"]]
        save_one_table(source, rows)
        _, workbook = self.convert(source, parser_mode="generic",
                                   table_strategy="lines")
        sheet = workbook.active
        cells = [next(cell for row in sheet for cell in row
                      if cell.value == value)
                 for value in ("Code", "Product", "Amount", "001")]
        for cell in cells:
            for side in (cell.border.left, cell.border.right,
                         cell.border.top, cell.border.bottom):
                self.assertEqual("thin", side.style, cell.coordinate)
                self.assertEqual("FF000000", side.color.rgb, cell.coordinate)

    def test_short_pdf_rules_inside_cells_become_visible_underscores(self):
        source = self.folder / "underscores.pdf"
        pdf = new_pdf(source)
        rows = [["Code", "Price", "Average"]]
        draw_table(pdf, rows, widths=[100, 100, 100])
        # The source uses a short rule instead of underscore characters.
        pdf.line(140, 545, 165, 545)
        pdf.save()

        _, workbook = self.convert(source, parser_mode="generic",
                                   table_strategy="lines")
        values = [cell.value for row in workbook.active for cell in row
                  if isinstance(cell.value, str)]
        self.assertTrue(any("_____" in value for value in values), values)

    def test_blank_cells_keep_column_positions(self):
        source = self.folder / "blanks.pdf"
        rows = [["A", "B", "C", "D"],
                [None, "middle", None, "last"],
                ["first", None, "third", None]]
        save_one_table(source, rows)
        _, workbook = self.convert(source, parser_mode="generic", table_strategy="lines")
        self.assert_source_rows(workbook, rows)

    def test_incomplete_outer_border_warns_and_text_mode_recovers_content(self):
        rows = [["Code", "Product", "Amount"],
                ["001", "Tea", "12.50"], ["002", "Rice", "9.00"]]
        for missing in ("right", "bottom"):
            with self.subTest(missing=missing):
                source = self.folder / f"missing-{missing}-border.pdf"
                pdf = new_pdf(source)
                for xx in ((30, 160, 290) if missing == "right" else (30, 160, 290, 420)):
                    pdf.line(xx, 560, xx, 476)
                for yy in ((560, 532, 504) if missing == "bottom" else (560, 532, 504, 476)):
                    pdf.line(30, yy, 420, yy)
                pdf.setFont(FONT, 9)
                for ri, row in enumerate(rows):
                    for ci, value in enumerate(row):
                        pdf.drawString(35 + ci * 130, 543 - ri * 28, value)
                pdf.save()
                result, _ = self.convert(source, parser_mode="generic")
                self.assertTrue(any("1" in warning and ("无框线" in warning or "文字" in warning)
                                    for warning in result["warnings"]), result["warnings"])
                _, workbook = self.convert(source, parser_mode="generic", table_strategy="text")
                self.assert_source_rows(workbook, rows)

    def test_borderless_table_preserves_multiword_cells(self):
        source = self.folder / "borderless.pdf"
        rows = [["Product", "Region", "Amount"],
                ["Green tea", "North East", "12.50"],
                ["Black coffee", "South West", "9.00"],
                ["Rice crackers", "West Coast", "3.50"]]
        save_one_table(source, rows, borders=False, widths=[220, 220, 140])
        result, workbook = self.convert(source, parser_mode="generic", table_strategy="text")
        self.assert_source_rows(workbook, rows)
        self.assertTrue(result["warnings"], "Text alignment is heuristic and should be reported")

    def test_text_strategy_falls_back_to_ruled_table(self):
        source = self.folder / "ruled-text-strategy.pdf"
        rows = [["序号", "品名", "规格", "报价", "执行价"]]
        save_one_table(source, rows, rectangles=True)
        result, workbook = self.convert(source, parser_mode="generic",
                                        table_strategy="text")
        self.assert_source_rows(workbook, rows)
        self.assertTrue(any("框线" in warning and "自动" in warning
                            for warning in result["warnings"]), result["warnings"])

    def test_auto_detects_borderless_table(self):
        source = self.folder / "borderless-auto.pdf"
        rows = [["Code", "Category", "Count"],
                ["P01", "Drinks", "10"], ["P02", "Foods", "20"],
                ["P03", "Tools", "30"]]
        save_one_table(source, rows, borders=False, widths=[180, 180, 180])
        result, workbook = self.convert(source)
        self.assertEqual("generic", result["parser_mode"])
        self.assert_source_rows(workbook, rows)

    def test_multiple_borderless_tables_on_one_page(self):
        source = self.folder / "two-borderless.pdf"
        groups = [
            [["Product", "Region", "Amount"],
             ["Green tea", "North East", "12.50"],
             ["Black coffee", "South West", "9.00"]],
            [["Month", "Revenue"], ["January", "200"],
             ["February", "300"]],
        ]
        pdf = new_pdf(source)
        draw_table(pdf, groups[0], top=570, borders=False, widths=[220, 220, 140])
        draw_table(pdf, groups[1], top=320, borders=False, widths=[220, 220])
        pdf.save()
        result, workbook = self.convert(source, parser_mode="generic",
                                        table_strategy="text", layout_mode="separate")
        self.assertEqual(2, len(result["blocks"]))
        self.assertEqual(1, len(workbook.sheetnames))
        for group in groups:
            self.assert_source_rows(workbook, group)

    def test_borderless_right_aligned_numbers_keep_column(self):
        source = self.folder / "right-aligned.pdf"
        pdf = new_pdf(source)
        pdf.setFont(FONT, 10)
        rows = [["Product", "Region", "Amount"],
                ["Tea", "North", "1.00"],
                ["Coffee", "South", "12345.67"],
                ["Rice", "West", "90.00"]]
        for index, row in enumerate(rows):
            yy = 550 - index * 28
            pdf.drawString(35, yy, row[0])
            pdf.drawString(220, yy, row[1])
            pdf.drawRightString(570, yy, row[2])
        pdf.save()
        _, workbook = self.convert(source, parser_mode="generic", table_strategy="text")
        self.assert_source_rows(workbook, rows)

    def test_borderless_sparse_last_row_is_not_discarded(self):
        source = self.folder / "sparse-last-row.pdf"
        rows = [["Product", "Region", "Amount"],
                ["Tea", "North", "1.00"],
                ["Coffee", "South", "2.50"],
                ["Rice", None, None]]
        save_one_table(source, rows, borders=False, widths=[220, 220, 140])
        _, workbook = self.convert(source, parser_mode="generic", table_strategy="text")
        self.assert_source_rows(workbook, rows)

    def test_full_width_note_below_borderless_table_does_not_destroy_table(self):
        source = self.folder / "borderless-note.pdf"
        pdf = new_pdf(source)
        rows = [["Product", "Region", "Amount"],
                ["Tea", "North", "1.00"],
                ["Coffee", "South", "2.50"]]
        draw_table(pdf, rows, borders=False, widths=[160, 160, 160])
        pdf.setFont(FONT, 10)
        pdf.drawString(35, 450, "Note: values shown in this report include all regional sales and are preliminary.")
        pdf.save()
        _, workbook = self.convert(source, parser_mode="generic", table_strategy="text")
        self.assert_source_rows(workbook, rows)

    def test_auto_combines_ruled_and_borderless_without_duplicate_rows(self):
        source = self.folder / "mixed-table-types.pdf"
        ruled = [["Code", "Product", "Count"], ["001", "Rice", "2"], ["002", "Tea", "4"]]
        borderless = [["Month", "Revenue"], ["January", "200"], ["February", "300"]]
        pdf = new_pdf(source)
        draw_table(pdf, ruled, top=570)
        draw_table(pdf, borderless, top=320, borders=False, widths=[220, 220])
        pdf.save()
        result, workbook = self.convert(source, parser_mode="generic", layout_mode="separate")
        self.assertEqual(2, len(result["blocks"]))
        self.assert_source_rows(workbook, ruled)
        self.assert_source_rows(workbook, borderless)
        actual = [
            tuple(value for value in row if value not in (None, ""))
            for row in self.rows(workbook)
        ]
        for row in ruled + borderless:
            wanted = tuple(value for value in row if value not in (None, ""))
            self.assertEqual(1, actual.count(wanted), row)

    def test_generic_export_restores_page_text_and_geometry(self):
        source = self.folder / "page-layout.pdf"
        rows = [["Code", "Product", "Count"],
                ["001", "Tea", "2"],
                ["002", "Rice", "4"]]
        pdf = new_pdf(source)
        pdf.setFont(FONT, 18)
        pdf.drawCentredString(300, 610, "Monthly report")
        draw_table(pdf, rows, x=40, top=560, widths=[180, 220, 120])
        pdf.setFont(FONT, 10)
        pdf.drawString(40, 430, "Note: values are preliminary.")
        pdf.save()

        result, workbook = self.convert(
            source, parser_mode="generic", layout_mode="separate"
        )
        self.assertEqual(["PDF第1页"], workbook.sheetnames)
        self.assert_source_rows(workbook, rows)
        values = [cell.value for row in workbook.active for cell in row]
        self.assertIn("Monthly report", values)
        self.assertIn("Note: values are preliminary.", values)
        self.assertEqual(1, len(result["blocks"]))
        self.assertGreater(workbook.active.max_row, len(rows) + 2)

    def test_ruled_merged_header_keeps_content_and_span(self):
        source = self.folder / "merged-header.pdf"
        pdf = new_pdf(source)
        # Three columns below a single full-width heading cell.
        for yy in (560, 532, 504, 476):
            pdf.line(30, yy, 420, yy)
        for xx in (30, 420):
            pdf.line(xx, 560, xx, 476)
        for xx in (160, 290):
            pdf.line(xx, 532, xx, 476)
        pdf.setFont(FONT, 9)
        pdf.drawString(35, 543, "Regional sales")
        for xx, text in ((35, "Region"), (165, "City"), (295, "Count")):
            pdf.drawString(xx, 515, text)
        for xx, text in ((35, "North"), (165, "Beijing"), (295, "2")):
            pdf.drawString(xx, 487, text)
        pdf.save()
        _, workbook = self.convert(source, parser_mode="generic", table_strategy="lines")
        self.assert_source_rows(workbook, [["Regional sales", None, None],
                                          ["Region", "City", "Count"],
                                          ["North", "Beijing", "2"]])
        sheet = workbook.active
        title = next(cell for row in sheet for cell in row if cell.value == "Regional sales")
        self.assertIn(f"A{title.row}:C{title.row}",
                      [str(merged) for merged in sheet.merged_cells.ranges])

    def test_ruled_vertical_merged_cell_keeps_content_and_span(self):
        source = self.folder / "vertical-merge.pdf"
        pdf = new_pdf(source)
        for xx in (30, 160, 290, 420):
            pdf.line(xx, 560, xx, 476)
        for yy in (560, 532, 476):
            pdf.line(30, yy, 420, yy)
        pdf.line(160, 504, 420, 504)
        pdf.setFont(FONT, 9)
        for xx, text in ((35, "Region"), (165, "City"), (295, "Count")):
            pdf.drawString(xx, 543, text)
        for xx, text in ((35, "North"), (165, "Beijing"), (295, "2")):
            pdf.drawString(xx, 515, text)
        for xx, text in ((165, "Tianjin"), (295, "3")):
            pdf.drawString(xx, 487, text)
        pdf.save()
        _, workbook = self.convert(source, parser_mode="generic", table_strategy="lines")
        self.assert_source_rows(workbook, [["Region", "City", "Count"],
                                          ["North", "Beijing", "2"],
                                          [None, "Tianjin", "3"]])
        sheet = workbook.active
        merged_value = next(cell for row in sheet for cell in row if cell.value == "North")
        self.assertIn(f"A{merged_value.row}:A{merged_value.row + 1}",
                      [str(merged) for merged in sheet.merged_cells.ranges])

    def test_multiple_tables_per_page_and_multiple_pages_both_layouts(self):
        source = self.folder / "multiple.pdf"
        groups = [
            [["Code", "Description", "Count"], ["A01", "Tea", "2"], ["A02", "Rice", "4"]],
            [["Month", "Value"], ["January", "200"], ["February", "300"]],
            [["Name", "City", "Status", "ID"], ["Alice", "Beijing", "Open", "007"]],
        ]
        pdf = new_pdf(source)
        draw_table(pdf, groups[0], top=570)
        draw_table(pdf, groups[1], top=330)
        pdf.showPage()
        draw_table(pdf, groups[2], top=570)
        pdf.save()
        for layout, sheet_count in (("single", 1), ("separate", 2)):
            with self.subTest(layout=layout):
                result, workbook = self.convert(source, layout_mode=layout, parser_mode="generic")
                self.assertEqual(sheet_count, len(workbook.sheetnames))
                self.assertEqual(3, len(result["blocks"]))
                for group in groups:
                    # Single-sheet tables share the largest column width; trailing blanks are padding.
                    actual = [row[:len(group[0])] for row in self.rows(workbook)]
                    for row in group:
                        self.assertIn(row, actual)

    def test_repeated_page_headers_are_kept(self):
        source = self.folder / "repeated-header.pdf"
        pdf = new_pdf(source)
        header = ["Item", "Quantity"]
        for name in ("Tea", "Rice"):
            draw_table(pdf, [header, [name, "1"]])
            pdf.showPage()
        pdf.save()
        _, workbook = self.convert(source, parser_mode="generic")
        self.assertEqual(2, self.rows(workbook).count(header))

    def test_more_than_26_columns(self):
        source = self.folder / "wide.pdf"
        rows = [[f"C{index:02d}" for index in range(28)],
                [f"V{index:02d}" for index in range(28)]]
        pdf = new_pdf(source, size=(1200, 400))
        draw_table(pdf, rows, top=340, widths=[40] * 28, font_size=8)
        pdf.save()
        _, workbook = self.convert(source, parser_mode="generic", table_strategy="lines")
        self.assert_source_rows(workbook, rows)
        self.assertEqual(28, workbook.active.max_column)
        self.assertIn("AB", workbook.active.column_dimensions)

    def test_other_nine_and_eleven_column_tables_do_not_use_tiantian(self):
        for count in (9, 11):
            with self.subTest(columns=count):
                source = self.folder / f"unrelated-{count}.pdf"
                rows = [[f"Field{index}" for index in range(count)],
                        [str(index) for index in range(count)],
                        [f"Value{index}" for index in range(count)]]
                save_one_table(source, rows, widths=[70] * count, rectangles=True)
                result, workbook = self.convert(source, parser_mode="auto")
                self.assertEqual("generic", result["parser_mode"])
                self.assert_source_rows(workbook, rows)

    def test_original_tiantian_templates_keep_numeric_prices(self):
        source = self.folder / "天天采配.pdf"
        pdf = new_pdf(source, size=(1000, 650))
        expected = []
        for count in (11, 9):
            pdf.setFont(FONT, 14)
            pdf.drawString(30, 615, "欢迎访问天天采配")
            headers = cc.HEADERS[:11] if count == 11 else cc.HEADERS[:7] + cc.HEADERS[11:13]
            data = ["1", "00017", "苹果", "大果", "山东", "斤", "市场"] + ["12.50"] * (count - 7)
            draw_table(pdf, [headers, data], widths=[82] * count, rectangles=True, font_size=8)
            expected.append([1, "00017", "苹果", "大果", "山东", "斤", "市场"] + [12.5] * (count - 7))
            pdf.showPage()
        pdf.save()
        for parser in ("auto", "tiantian"):
            for layout in ("single", "separate"):
                with self.subTest(parser=parser, layout=layout):
                    result, workbook = self.convert(source, parser_mode=parser, layout_mode=layout)
                    self.assertEqual("tiantian", result["parser_mode"])
                    self.assertEqual(2, result["rows"])
                    for row in expected:
                        self.assertIn(row, [actual[:len(row)] for actual in self.rows(workbook)])

    def test_auto_does_not_apply_tiantian_to_reordered_known_headers(self):
        source = self.folder / "reordered-tiantian-fields.pdf"
        headers = cc.HEADERS[:7] + cc.HEADERS[11:13]
        headers[6], headers[7] = headers[7], headers[6]
        rows = [headers, ["1", "00017", "苹果", "大果", "山东", "斤",
                          "12.50", "市场", "14.50"]]
        pdf = new_pdf(source, size=(1000, 650))
        draw_table(pdf, rows, widths=[82] * 9, rectangles=True, font_size=8)
        pdf.save()
        result, workbook = self.convert(source)
        self.assertEqual("generic", result["parser_mode"])
        self.assert_source_rows(workbook, rows)

    def test_auto_warns_for_scanned_region_on_tiantian_page(self):
        source = self.folder / "tiantian-with-scan.pdf"
        rows = [cc.HEADERS[:7] + cc.HEADERS[11:13],
                ["1", "00017", "苹果", "大果", "山东", "斤", "市场", "12.50", "14.50"]]
        pdf = new_pdf(source, size=(1000, 650))
        draw_table(pdf, rows, top=600, widths=[82] * 9, rectangles=True, font_size=8)
        draw_scan(pdf)
        pdf.save()
        result, workbook = self.convert(source)
        self.assertEqual("generic", result["parser_mode"])
        self.assert_source_rows(workbook, rows)
        self.assert_source_rows(workbook, [["Code", "Item", "Count"],
                                           ["001", "Tea", "2"]])
        self.assertIn("Scanned Items", [value for row in self.rows(workbook)
                                        for value in row if value])
        self.assertTrue(any("OCR" in warning and "1" in warning for warning in result["warnings"]),
                        result["warnings"])

    def test_auto_handles_mixed_template_and_other_table_pages(self):
        source = self.folder / "tiantian-with-other-table.pdf"
        legacy = [cc.HEADERS[:7] + cc.HEADERS[11:13],
                  ["1", "00017", "苹果", "大果", "山东", "斤", "市场", "12.50", "14.50"]]
        general = [["Code", "Product", "Count"], ["001", "Tea", "2"]]
        pdf = new_pdf(source, size=(1000, 650))
        draw_table(pdf, legacy, widths=[82] * 9, rectangles=True, font_size=8)
        pdf.showPage()
        draw_table(pdf, general)
        pdf.save()
        result, workbook = self.convert(source, layout_mode="separate")
        self.assertEqual("generic", result["parser_mode"])
        self.assert_source_rows(workbook, legacy)
        self.assert_source_rows(workbook, general)

    def test_scanned_only_pdf_uses_local_ocr(self):
        source = self.folder / "scanned.pdf"
        pdf = new_pdf(source)
        draw_scan(pdf)
        pdf.save()
        result, workbook = self.convert(source, parser_mode="generic")
        self.assertEqual("generic", result["parser_mode"])
        self.assert_source_rows(workbook, [
            ["Code", "Item", "Count"],
            ["001", "Tea", "2"],
        ])
        self.assertIn("Scanned Items", [value for row in self.rows(workbook)
                                        for value in row if value])
        self.assertTrue(any("OCR" in warning for warning in result["warnings"]),
                        result["warnings"])

    def test_mixed_scanned_and_text_pages_both_convert(self):
        source = self.folder / "mixed.pdf"
        pdf = new_pdf(source)
        rows = [["Item", "Count"], ["Tea", "2"]]
        draw_table(pdf, rows)
        pdf.showPage()
        draw_scan(pdf)
        pdf.save()
        result, workbook = self.convert(source)
        self.assert_source_rows(workbook, rows)
        self.assert_source_rows(workbook, [["Code", "Item", "Count"],
                                           ["001", "Tea", "2"]])
        self.assertIn("Scanned Items", [value for row in self.rows(workbook)
                                        for value in row if value])
        self.assertTrue(any("2" in warning and ("OCR" in warning or "扫描" in warning
                                                or "文字" in warning)
                            for warning in result["warnings"]), result["warnings"])

    def test_text_pdf_does_not_invoke_ocr(self):
        source = self.folder / "text-fast-path.pdf"
        rows = [["Code", "Item"], ["001", "Tea"]]
        save_one_table(source, rows)
        with patch("ocr_engine.recognize",
                   side_effect=AssertionError("OCR should be lazy")):
            result, workbook = self.convert(source, parser_mode="generic")
        self.assert_source_rows(workbook, rows)
        self.assertFalse(any("OCR" in warning for warning in result["warnings"]))

    def test_blank_page_is_reported_in_partial_conversion(self):
        source = self.folder / "with-blank-page.pdf"
        pdf = new_pdf(source)
        rows = [["Item", "Count"], ["Tea", "2"]]
        draw_table(pdf, rows)
        pdf.showPage()
        pdf.showPage()
        pdf.save()
        result, workbook = self.convert(source, parser_mode="generic")
        self.assert_source_rows(workbook, rows)
        self.assertTrue(any("2" in warning for warning in result["warnings"]),
                        result["warnings"])

    def test_prose_only_is_not_successfully_exported_as_table(self):
        source = self.folder / "prose.pdf"
        pdf = new_pdf(source)
        pdf.setFont(FONT, 10)
        lines = ["This document contains a short paragraph and no table.",
                 "There are ordinary words on several lines of prose.",
                 "It should not be exported as a table with fabricated columns."]
        for index, line in enumerate(lines):
            pdf.drawString(30, 560 - index * 20, line)
        pdf.save()
        with self.assertRaises(cc.ConvertError):
            cc.convert(str(source), str(self.folder), parser_mode="generic")

    def test_corrupt_pdf_fails_with_conversion_error(self):
        source = self.folder / "broken.pdf"
        source.write_bytes(b"This is not a PDF")
        with self.assertRaises(cc.ConvertError):
            cc.convert(str(source), str(self.folder))

    def test_invalid_options_are_rejected(self):
        source = self.folder / "valid.pdf"
        save_one_table(source, [["Item", "Value"], ["Tea", "1"]])
        for options in ({"parser_mode": "unknown"}, {"table_strategy": "unknown"},
                        {"layout_mode": "unknown"}):
            with self.subTest(options=options), self.assertRaises(cc.ConvertError):
                cc.convert(str(source), str(self.folder), **options)


if __name__ == "__main__":
    unittest.main()
