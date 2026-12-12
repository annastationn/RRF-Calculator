import math
import json
import tempfile
import unittest
from pathlib import Path

import core
from openpyxl import Workbook, load_workbook


class FormulaRuleTests(unittest.TestCase):
    def test_n_can_be_used_in_each_element_expression(self):
        formula, elements = core.instantiate_formula_rule(
            "C[n+6]H[2*n+6]O2N", 10
        )

        self.assertEqual(formula, "C16H26O2N")
        self.assertEqual(elements, {"C": 16, "H": 26, "O": 2, "N": 1})

    def test_resolved_carbon_count_comes_from_expanded_formula(self):
        rows = [
            {
                "name": "shifted series",
                "type": "class",
                "formula_rule": "C[n+6]H[2*n+6]O2N",
                "summary_group": "nitrogen compounds",
            }
        ]

        resolved = core.resolve_group_name("shifted series C10", rows)

        self.assertEqual(resolved.formula, "C16H26O2N")
        self.assertEqual(resolved.carbon_count, 16)
        self.assertEqual(resolved.hydrogen_count, 26)

    def test_prefix_class_notation(self):
        rows = [
            {
                "name": "benzene",
                "type": "class",
                "formula_rule": "C[n+6]H[2*n+6]",
                "summary_group": "monocyclic aromatics",
            }
        ]

        resolved = core.resolve_group_name("C2-benzene", rows)

        self.assertEqual(resolved.formula, "C8H10")
        self.assertEqual(resolved.carbon_count, 8)

    def test_heteroatoms_are_included_in_molecular_weight(self):
        formula, elements = core.instantiate_formula_rule("C[n]H[2*n]O2NCl", 3)
        expected = (
            3 * core.ATOMIC_WEIGHTS["C"]
            + 6 * core.ATOMIC_WEIGHTS["H"]
            + 2 * core.ATOMIC_WEIGHTS["O"]
            + core.ATOMIC_WEIGHTS["N"]
            + core.ATOMIC_WEIGHTS["Cl"]
        )

        self.assertEqual(formula, "C3H6O2NCl")
        self.assertTrue(math.isclose(core.molecular_weight(elements), expected))

    def test_complete_periodic_table_is_available(self):
        self.assertEqual(len(core.ATOMIC_WEIGHTS), 118)
        elements, _ = core.parse_molecular_formula("Na2MoO4")
        self.assertEqual(elements, {"Na": 2, "Mo": 1, "O": 4})

    def test_unidentified_rrf_accepts_presets_custom_and_decimal_comma(self):
        for value, expected in [
            ("0.8", 0.8),
            ("1.0", 1.0),
            ("1.2", 1.2),
            ("1.37", 1.37),
            ("1,45", 1.45),
        ]:
            with self.subTest(value=value):
                self.assertEqual(core.parse_unidentified_rrf(value), expected)

    def test_unidentified_rrf_rejects_invalid_values(self):
        for value in ["", "text", "0", "-1", "nan", "inf", True]:
            with self.subTest(value=value):
                with self.assertRaises(ValueError):
                    core.parse_unidentified_rrf(value)


class DictionaryFileTests(unittest.TestCase):
    def setUp(self):
        self.rows = [
            {
                "name": "phenol",
                "type": "compound",
                "formula_rule": "C6H6O",
                "summary_group": "phenols",
            },
            {
                "name": "aromatic",
                "type": "class",
                "formula_rule": "C[n]H[2*n-6]",
                "summary_group": "aromatics",
            },
        ]

    def test_dictionary_export_import_round_trip(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "dictionary.json"

            saved = core.save_dictionary_json(path, self.rows)
            loaded = core.load_dictionary_json(path)

            self.assertEqual(loaded, saved)
            self.assertEqual(loaded, core.validate_dictionary(self.rows))
            self.assertTrue(path.read_text(encoding="utf-8").endswith("\n"))

    def test_dictionary_import_rejects_non_list_json(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "dictionary.json"
            path.write_text(json.dumps({"name": "phenol"}), encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "must contain a list"):
                core.load_dictionary_json(path)


class InputColumnTests(unittest.TestCase):
    def setUp(self):
        self.rows = [
            {
                "name": "aromatic",
                "type": "class",
                "formula_rule": "C[n]H[2*n-6]",
                "summary_group": "aromatics",
            },
            {
                "name": "toluene",
                "type": "compound",
                "formula_rule": "C7H8",
                "summary_group": "exact compounds",
            },
        ]

    def test_compound_name_only_uses_exact_formula(self):
        resolved = core.resolve_input_chemical("Toluene", None, self.rows)
        self.assertEqual(resolved.formula, "C7H8")
        self.assertEqual(resolved.entry_type, "compound")

    def test_compound_name_column_may_contain_a_parameterized_class(self):
        rows = self.rows + [
            {
                "name": "benzene",
                "type": "class",
                "formula_rule": "C[n+6]H[2*n+6]",
                "summary_group": "aromatics",
            }
        ]

        resolved = core.resolve_input_chemical("C2-benzene", None, rows)

        self.assertEqual(resolved.formula, "C8H10")
        self.assertEqual(resolved.entry_type, "class")

    def test_uncertainty_marker_is_not_part_of_compound_name(self):
        rows = self.rows + [
            {
                "name": "methylpiperazine",
                "type": "compound",
                "formula_rule": "C5H12N2",
                "summary_group": "nitrogen heterocycles",
            }
        ]

        resolved = core.resolve_input_chemical("Methylpiperazine (?)", None, rows)

        self.assertEqual(resolved.formula, "C5H12N2")

    def test_unidentified_has_a_dedicated_skip_signal(self):
        with self.assertRaises(core.UnidentifiedChemical):
            core.resolve_input_chemical("Unidentified", None, self.rows)

    def test_unidentified_name_matching_is_case_and_whitespace_insensitive(self):
        for value in ["Unidentified", "unidentified", "UNIDENTIFIED", " Unidentified "]:
            with self.subTest(value=value):
                self.assertTrue(core.is_unidentified_name(value))

    def test_group_name_only_uses_class_rule(self):
        resolved = core.resolve_input_chemical(None, "aromatic C10", self.rows)
        self.assertEqual(resolved.formula, "C10H14")
        self.assertEqual(resolved.entry_type, "class")

    def test_both_names_use_compound_formula_and_group_summary(self):
        resolved = core.resolve_input_chemical(
            "toluene", "aromatic C7", self.rows
        )
        self.assertEqual(resolved.formula, "C7H8")
        self.assertEqual(resolved.summary_group, "aromatics")

    def test_unknown_compound_falls_back_to_group(self):
        resolved = core.resolve_input_chemical(
            "Unidentified", "aromatic C10", self.rows
        )
        self.assertEqual(resolved.formula, "C10H14")
        self.assertTrue(resolved.compound_fallback)

    def test_calculate_file_accepts_compound_name_without_group_name(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "input.xlsx"
            output_path = Path(temp_dir) / "output.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["Compound Name", "Volume"])
            ws.append(["Toluene", 100])
            wb.save(input_path)

            stats = core.calculate_file(input_path, self.rows, output_path)
            result = load_workbook(output_path, data_only=True).active
            headers = {cell.value: cell.column for cell in result[1]}

            self.assertEqual(stats["calculated_rows"], 1)
            self.assertEqual(result.cell(2, headers["Formula"]).value, "C7H8")

    def test_unidentified_rows_use_fixed_rrf_and_enter_normalization(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "input.xlsx"
            output_path = Path(temp_dir) / "output.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["Compound Name", "Group Name", "Volume"])
            ws.append(["Toluene", "Unidentified", 100])
            ws.append([None, " unidentified ", 50])
            ws.append([None, "UNIDENTIFIED", 25])
            ws.append([None, "aromatic C10", 200])
            wb.save(input_path)

            stats = core.calculate_file(input_path, self.rows, output_path)
            result_wb = load_workbook(output_path, data_only=True)
            result = result_wb.active
            headers = {cell.value: cell.column for cell in result[1]}

            unidentified_rrf_v = [120.0, 60.0, 30.0]
            identified = core.resolve_input_chemical(None, "aromatic C10", self.rows)
            identified_rrf_v = (
                core.calculate_rrf(identified.molecular_weight, identified.carbon_count)
                * 200
            )
            expected_total = sum(unidentified_rrf_v) + identified_rrf_v

            self.assertEqual(stats["calculated_rows"], 4)
            self.assertEqual(len(stats["unidentified_rows"]), 3)
            self.assertTrue(math.isclose(stats["sum_rrf_v"], expected_total))
            self.assertTrue(math.isclose(stats["sum_w"], 100.0))

            for row_idx, expected_rrf_v in zip(range(2, 5), unidentified_rrf_v):
                self.assertIsNone(result.cell(row_idx, headers["C"]).value)
                self.assertIsNone(result.cell(row_idx, headers["H"]).value)
                self.assertIsNone(result.cell(row_idx, headers["Formula"]).value)
                self.assertIsNone(result.cell(row_idx, headers["Molecular Weight"]).value)
                self.assertEqual(result.cell(row_idx, headers["RRF"]).value, 1.2)
                self.assertEqual(
                    result.cell(row_idx, headers["RRF*V"]).value,
                    expected_rrf_v,
                )
                expected_w = expected_rrf_v / expected_total * 100
                self.assertTrue(
                    math.isclose(result.cell(row_idx, headers["w, %"]).value, expected_w)
                )

            summary = result_wb[core.SUMMARY_SHEET_NAME]
            summary_headers = {cell.value: cell.column for cell in summary[1]}
            unidentified_row = next(
                row for row in range(2, summary.max_row + 1)
                if summary.cell(row, 1).value == "Unidentified"
            )
            expected_unidentified_w = sum(unidentified_rrf_v) / expected_total * 100
            self.assertTrue(
                math.isclose(
                    summary.cell(
                        unidentified_row, summary_headers["Unidentified"]
                    ).value,
                    expected_unidentified_w,
                )
            )

    def test_custom_unidentified_rrf_is_used_for_each_peak(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = Path(temp_dir) / "input.xlsx"
            output_path = Path(temp_dir) / "output.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["Group Name", "Volume"])
            ws.append(["Unidentified", 100])
            ws.append(["Unidentified", 50])
            wb.save(input_path)

            stats = core.calculate_file(
                input_path,
                self.rows,
                output_path,
                unidentified_rrf=0.8,
            )
            result = load_workbook(output_path, data_only=True).active
            headers = {cell.value: cell.column for cell in result[1]}

            self.assertEqual(stats["unidentified_rrf"], 0.8)
            self.assertEqual(result.cell(2, headers["RRF"]).value, 0.8)
            self.assertEqual(result.cell(3, headers["RRF"]).value, 0.8)
            self.assertEqual(result.cell(2, headers["RRF*V"]).value, 80)
            self.assertEqual(result.cell(3, headers["RRF*V"]).value, 40)

    def test_header_requires_at_least_one_name_column(self):
        ws = Workbook().active
        ws.append(["BlobID", "Volume"])
        with self.assertRaisesRegex(ValueError, "Compound Name.*Group Name"):
            core.find_header_row_and_columns(ws)


if __name__ == "__main__":
    unittest.main()
