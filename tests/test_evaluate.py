"""Evaluation behaviour.

The tests that matter most here are not "does SUM add up" — they are the three
engine behaviours that can produce a *confidently wrong* answer:

- an override key the engine silently ignores (``test_unknown_override_*``),
- a function the engine lacks but computes anyway (``test_unsupported_*``),
- a cell with no node in the model, which must not read as zero.
"""

from pathlib import Path
from typing import Any

import pytest
import xlsxwriter
from conftest import TableWorkbookFactory, WorkbookFactory
from evaluate import (
    CellValue,
    EvaluationError,
    EvaluationResult,
    ModelBuildError,
    UnsupportedFunctionError,
    _rewrite_formula,
    _Table,
    check_archive_size,
    collect_formula_cells,
    evaluate_workbook,
    parse_cell_ref,
    unsupported_functions,
)

CELL_CAP = 10_000


def evaluate(data: bytes, **kwargs: Any) -> EvaluationResult:
    kwargs.setdefault("max_formula_cells", CELL_CAP)
    return evaluate_workbook(data, **kwargs)


class TestFormulaCollection:
    def test_collects_formulas_per_sheet(self, simple_workbook: bytes) -> None:
        cells = collect_formula_cells(simple_workbook)
        assert cells["Data"]["E1"] == "=SUM(C2:C4)"
        assert set(cells["Data"]) == {"E1", "E2", "E3", "E4"}

    def test_sheets_without_formulas_are_absent(self, workbook_factory: WorkbookFactory) -> None:
        assert collect_formula_cells(workbook_factory()) == {}

    def test_unreadable_workbook_is_an_evaluation_error(self) -> None:
        with pytest.raises(EvaluationError, match="cannot read workbook"):
            collect_formula_cells(b"not a workbook")


class TestUnsupportedDetection:
    """Static detection, because behaviour is not a reliable signal.

    ``INDIRECT`` and ``LET`` are absent from the engine registry yet return the
    *correct* answer for simple arguments — so a results-based check would pass
    them through. Both are listed here to pin that they are refused anyway.
    """

    @pytest.mark.parametrize(
        "formula, expected",
        [
            ("=SUM(C2:C4)", []),
            ('=SUMIFS(C2:C4,A2:A4,"EMEA")', []),
            ("=IFERROR(SUM(C2:C4),0)", []),
            ("=SUM(OFFSET(C2,0,0,3,1))", ["OFFSET"]),
            ('=SUM(INDIRECT("C2:C4"))', ["INDIRECT"]),
            ("=LET(x,C2,x*2)", ["LET"]),
            ("=SUM(SEQUENCE(3))", ["SEQUENCE"]),
            ("=_xlfn.XLOOKUP(1,A2:A4,C2:C4)", []),
        ],
    )
    def test_registry_membership(self, formula: str, expected: object) -> None:
        assert unsupported_functions({"Data": {"G1": formula}}) == expected

    def test_a_string_literal_is_not_a_function_call(self) -> None:
        """`=CONCATENATE("SEQUENCE(1)")` is text, not a call to SEQUENCE."""
        assert unsupported_functions({"Data": {"G1": '=CONCATENATE("SEQUENCE(1)")'}}) == []

    def test_a_defined_name_is_scanned_too(self) -> None:
        """A named range can hide an unimplemented function from a cell-only walk.

        That path would otherwise skip the gate entirely and evaluate anyway —
        the "plausible wrong number" outcome the gate exists to prevent.
        """
        found = unsupported_functions({}, {"MyRange": "SUM(OFFSET(Data!$A$1,0,0,3,1))"})
        assert found == ["OFFSET"]

    def test_names_are_deduplicated_and_sorted(self) -> None:
        found = unsupported_functions(
            {"Data": {"G1": "=OFFSET(C2,1,1)", "G2": "=OFFSET(C3,1,1)+SEQUENCE(2)"}}
        )
        assert found == ["OFFSET", "SEQUENCE"]

    def test_evaluation_refuses_and_names_the_function(
        self, workbook_factory: WorkbookFactory
    ) -> None:
        data = workbook_factory({"Data": {"G1": "=SUM(OFFSET(C2,0,0,3,1))"}})
        with pytest.raises(UnsupportedFunctionError, match="OFFSET") as exc:
            evaluate(data)
        assert exc.value.names == ["OFFSET"]

    def test_allow_unsupported_opts_into_best_effort(
        self, workbook_factory: WorkbookFactory
    ) -> None:
        """The escape hatch exists, and INDIRECT is why it is not the default."""
        data = workbook_factory({"Data": {"G1": '=SUM(INDIRECT("C2:C4"))'}})
        result = evaluate(data, allow_unsupported=True)
        assert result.values["Data!G1"].value == pytest.approx(450.0)


class TestEvaluation:
    def test_uncached_formulas_get_real_values(self, simple_workbook: bytes) -> None:
        """The core case: every one of these reads back as 0 without an evaluator."""
        result = evaluate(simple_workbook)
        assert result.values["Data!E1"].value == pytest.approx(450.0)
        assert result.values["Data!E2"].value == pytest.approx(250.0)
        assert result.values["Data!E3"].value == pytest.approx(900.0)

    def test_excel_errors_are_carried_as_errors_not_values(self, simple_workbook: bytes) -> None:
        cell = evaluate(simple_workbook).values["Data!E4"]
        assert cell.value is None
        assert cell.error == "#DIV/0!"

    def test_reports_every_formula_cell_by_default(self, simple_workbook: bytes) -> None:
        result = evaluate(simple_workbook)
        assert set(result.values) == {"Data!E1", "Data!E2", "Data!E3", "Data!E4"}
        assert result.formula_cells == 4
        assert result.sheets == ["Data"]

    def test_cells_argument_restricts_the_response(self, simple_workbook: bytes) -> None:
        result = evaluate(simple_workbook, cells=["Data!E1"])
        assert set(result.values) == {"Data!E1"}

    def test_cell_with_no_node_reports_na_rather_than_zero(self, simple_workbook: bytes) -> None:
        """Absence must never be readable as zero."""
        cell = evaluate(simple_workbook, cells=["Data!Z99"]).values["Data!Z99"]
        assert cell.value is None
        assert cell.error == "#N/A"

    def test_formula_cell_cap_is_enforced(self, simple_workbook: bytes) -> None:
        with pytest.raises(EvaluationError, match="above the 2 limit"):
            evaluate_workbook(simple_workbook, max_formula_cells=2)


class TestExcelCriteria:
    """Results that need ``patches/``: every case under a "Patched" comment fails without it.

    The data is EMEA 100, EMEA 150, APAC 200 in rows 2 to 4, and row 5 is blank.
    """

    @pytest.mark.parametrize(
        "formula, expected",
        [
            # Patched: a bare "<>" is non-blank and a bare "=" is blank.
            ('=COUNTIFS(A2:A5,"<>")', 3),
            ('=COUNTIFS(A2:A5,"=")', 1),
            ('=COUNTIFS(A2:A5,"<>",C2:C5,">120")', 2),
            ('=SUMIFS(C2:C5,A2:A5,"<>")', 450),
            ('=AVERAGEIFS(C2:C5,A2:A5,"<>")', 150),
            ('=_xlfn.MAXIFS(C2:C5,A2:A5,"<>")', 200),
            ('=_xlfn.MINIFS(C2:C5,A2:A5,"<>")', 100),
            # Patched: "<>x" also matches cells of another type, here the blank B2 and 100.
            ('=COUNTIF(A2:C2,"<>EMEA")', 2),
            ('=COUNTIF(C2:C5,"<>100")', 3),
            ('=COUNTIF(A2:A5,"<>E*")', 2),
            # Patched: "--" converts TRUE and FALSE to numbers.
            ('=SUMPRODUCT(--(A2:A4="EMEA"))', 2),
            ("=--TRUE", 1),
            # Unchanged: after "<>" the rest is text, so ">5" is not a second operator.
            ('=COUNTIF(A2:A5,"<>>5")', 4),
            # Unchanged: a unary plus leaves a boolean as it is.
            ("=+TRUE", True),
            ('=SUMPRODUCT(+(A2:A4="EMEA"))', 0),
            ('=--"x"', None),
        ],
    )
    def test_matches_excel(
        self, workbook_factory: WorkbookFactory, formula: str, expected: object
    ) -> None:
        cell = evaluate(workbook_factory({"Data": {"G1": formula}})).values["Data!G1"]
        if expected is None:
            assert cell.error == "#VALUE!"
            return
        assert cell.value == expected
        # `True == 1` in Python, so the type is what tells `+TRUE` from `--TRUE`.
        assert isinstance(cell.value, bool) == isinstance(expected, bool)


class TestArchiveSizeGate:
    """`.xlsx` is a zip, so the upload size bounds compressed bytes only.

    The formula-cell cap cannot stand in for this: it needs the file parsed
    first, which is the very step a decompression bomb attacks.
    """

    def test_inflation_above_the_limit_is_rejected(self, simple_workbook: bytes) -> None:
        with pytest.raises(EvaluationError, match="uncompressed limit"):
            check_archive_size(simple_workbook, max_uncompressed_bytes=64)

    def test_a_normal_workbook_passes(self, simple_workbook: bytes) -> None:
        check_archive_size(simple_workbook, max_uncompressed_bytes=100 * 1024 * 1024)

    def test_a_non_zip_upload_is_an_evaluation_error(self) -> None:
        with pytest.raises(EvaluationError, match="cannot read workbook"):
            check_archive_size(b"not a zip at all", max_uncompressed_bytes=1024)

    def test_the_gate_runs_before_parsing(self, simple_workbook: bytes) -> None:
        with pytest.raises(EvaluationError, match="uncompressed limit"):
            evaluate(simple_workbook, max_uncompressed_bytes=64)


class TestWhatIf:
    def test_override_propagates_through_dependents(self, simple_workbook: bytes) -> None:
        result = evaluate(simple_workbook, overrides={"Data!C2": 500})
        assert result.values["Data!E1"].value == pytest.approx(850.0)
        assert result.values["Data!E3"].value == pytest.approx(1700.0)
        assert result.overrides_applied == 1

    def test_overridden_cell_is_always_reported(self, simple_workbook: bytes) -> None:
        result = evaluate(simple_workbook, overrides={"Data!C2": 500}, cells=["Data!E1"])
        assert set(result.values) == {"Data!E1", "Data!C2"}

    def test_a_formula_cell_can_itself_be_overridden(self, simple_workbook: bytes) -> None:
        result = evaluate(simple_workbook, overrides={"Data!E1": 1000})
        assert result.values["Data!E3"].value == pytest.approx(2000.0)

    def test_unknown_override_is_rejected(self, simple_workbook: bytes) -> None:
        """Without this the engine returns baseline numbers and raises nothing."""
        with pytest.raises(EvaluationError, match="does not resolve to a cell"):
            evaluate(simple_workbook, overrides={"Data!ZZ1": 1})

    def test_unknown_sheet_in_override_is_rejected(self, simple_workbook: bytes) -> None:
        with pytest.raises(EvaluationError, match="does not resolve to a cell"):
            evaluate(simple_workbook, overrides={"NoSuchSheet!A1": 1})

    def test_sheet_name_case_does_not_decide_the_answer(self, simple_workbook: bytes) -> None:
        """The engine uppercases sheet names in its keys; we must not leak that.

        Passing the engine a mis-cased key makes it ignore the override silently,
        so this asserts the override actually *bit* rather than merely that the
        call succeeded.
        """
        result = evaluate(simple_workbook, overrides={"data!C2": 500})
        assert result.values["Data!E1"].value == pytest.approx(850.0)


class TestParseCellRef:
    @pytest.mark.parametrize(
        "address, expected",
        [
            ("Data!A1", ("Data", "A1")),
            ("'Raw Data'!B2", ("Raw Data", "B2")),
            ("Summary!AA100", ("Summary", "AA100")),
        ],
    )
    def test_valid_addresses(self, address: str, expected: object) -> None:
        assert parse_cell_ref(address) == expected

    @pytest.mark.parametrize("address", ["A1", "", "Data!", "!A1"])
    def test_invalid_addresses(self, address: str) -> None:
        with pytest.raises(EvaluationError, match="must be 'Sheet!Ref'"):
            parse_cell_ref(address)


class TestTableReferences:
    """Excel table references are evaluated, not refused.

    The engine fails the whole model on any structured reference, and every table
    total row stores one, so before the translation a workbook with a table could
    not be evaluated or edited at all, whatever was asked of it.
    """

    def test_a_total_row_no_longer_blocks_the_workbook(
        self, table_workbook: TableWorkbookFactory
    ) -> None:
        result = evaluate(table_workbook({"A1": "=1+1"}))
        assert result.values["Journal!B4"].value == 300
        assert result.values["Summary!A1"].value == 2

    @pytest.mark.parametrize(
        "formula, expected",
        [
            ("=SUM(Sales[Amount])", 300),
            ("=SUM(sales[amount])", 300),
            ("=SUM(Sales[[#Data],[Amount]])", 300),
            ("=Sales[[#Totals],[Amount]]", 300),
            ("=SUM(Sales[[Amount]:[Tax]])", 330),
            ("=COUNTA(Sales[#All])", 11),
            ("=COUNTA(Sales[#Headers])", 3),
            ('=SUMIFS(Sales[Amount],Sales[Region],"APAC")', 200),
            ('=LEN("Sales[Amount]")', 13),
        ],
    )
    def test_qualified_references_resolve(
        self, table_workbook: TableWorkbookFactory, formula: str, expected: int
    ) -> None:
        result = evaluate(table_workbook({"A1": formula}), cells=["Summary!A1"])
        assert result.values["Summary!A1"] == CellValue(value=expected)

    def test_a_this_row_reference_reads_its_own_row(
        self, table_workbook: TableWorkbookFactory
    ) -> None:
        result = evaluate(table_workbook(calculated=True), cells=["Journal!D2", "Journal!D3"])
        assert [result.values[a].value for a in ("Journal!D2", "Journal!D3")] == [200, 400]

    def test_an_unknown_column_is_refused_naming_the_engine_error(
        self, table_workbook: TableWorkbookFactory
    ) -> None:
        with pytest.raises(ModelBuildError) as exc:
            evaluate(table_workbook({"A1": "=SUM(Sales[Missing])"}))
        assert exc.value.exception == "FormulaError"
        assert "Sales[Missing]" in exc.value.detail
        assert exc.value.features == ["Excel tables"]


class TestRewriteFormula:
    """The rewrite on its own, for the forms a workbook fixture cannot easily hold."""

    TABLE = _Table(
        sheet="Journal",
        min_col=1,
        min_row=1,
        max_col=3,
        max_row=4,
        header_rows=1,
        totals_rows=1,
        columns=("region", "amount", "tax"),
    )

    @pytest.mark.parametrize(
        "formula, sheet, row, col, expected",
        [
            ("=SUBTOTAL(109,[Amount])", "Journal", 4, 2, "=SUBTOTAL(109,$B$2:$B$3)"),
            ("=[@Amount]*2", "Journal", 3, 4, "=[@Amount]*2"),
            ("=Sales[@Amount]*2", "Journal", 3, 1, "=$B$3*2"),
            ("=Sales[[#This Row],[Tax]]", "Journal", 2, 1, "=$C$2"),
            ("=SUM(Sales[Amount])", "Summary", 1, 1, "=SUM('Journal'!$B$2:$B$3)"),
            ("=[1]Journal!A1+1", "Journal", 4, 2, "=[1]Journal!A1+1"),
            ("='[other.xlsx]Journal'!A1", "Summary", 1, 1, "='[other.xlsx]Journal'!A1"),
            ("=Other[Amount]", "Summary", 1, 1, "=Other[Amount]"),
            ("=Sales[@Amount]", "Summary", 1, 1, "=Sales[@Amount]"),
            ("=[1]'My Sheet'!A1+1", "Journal", 4, 2, "=[1]'My Sheet'!A1+1"),
        ],
        ids=[
            "unqualified-in-total-row",
            "this-row-outside-the-table",
            "this-row-qualified",
            "this-row-long-form",
            "other-sheet",
            "external-link-index",
            "external-link-quoted",
            "unknown-table",
            "this-row-from-another-sheet",
            "external-link-quoted-sheet",
        ],
    )
    def test_rewrites(self, formula: str, sheet: str, row: int, col: int, expected: str) -> None:
        assert _rewrite_formula(formula, {"sales": self.TABLE}, sheet, row, col) == expected


class TestSubtotal:
    """SUBTOTAL is evaluated as the plain function when the two are equal.

    The engine does not implement SUBTOTAL. It equals the plain function over a
    range with no hidden row and no other SUBTOTAL inside, and only then is it
    rewritten. Anything else is still refused by name, never approximated.
    """

    @pytest.mark.parametrize(
        "formula, expected",
        [
            ("=SUBTOTAL(9,C2:C4)", 450),
            ("=SUBTOTAL(109,C2:C4)", 450),
            ("=SUBTOTAL(1,Data!C2:C4)", 150),
            ("=SUBTOTAL(3,C2:C4)+SUBTOTAL(4,C2:C4)", 203),
            ('=LEN("SUBTOTAL(9,C2:C4)")', 17),
        ],
    )
    def test_safe_calls_compute(
        self, workbook_factory: WorkbookFactory, formula: str, expected: int
    ) -> None:
        result = evaluate(workbook_factory({"Data": {"G1": formula}}), cells=["Data!G1"])
        assert result.values["Data!G1"] == CellValue(value=expected)

    @pytest.mark.parametrize(
        "cells",
        [
            {"G1": "=SUBTOTAL(9,C2:C4)", "G2": "=SUBTOTAL(9,G1:G1)"},
            {"G1": "=SUBTOTAL(A1,C2:C4)"},
            {"G1": "=SUBTOTAL(12,C2:C4)"},
            {"G1": "=SUBTOTAL(9,C2:C4*2)"},
        ],
        ids=["range-holds-a-subtotal", "computed-number", "unknown-number", "not-a-range"],
    )
    def test_unsafe_calls_are_refused_by_name(
        self, workbook_factory: WorkbookFactory, cells: dict[str, str]
    ) -> None:
        with pytest.raises(UnsupportedFunctionError) as exc:
            evaluate(workbook_factory({"Data": cells}))
        assert exc.value.names == ["SUBTOTAL"]

    def test_a_hidden_row_keeps_the_refusal(self, tmp_path: Path) -> None:
        path = tmp_path / "hidden.xlsx"
        wb = xlsxwriter.Workbook(str(path))
        ws = wb.add_worksheet("Data")
        for row, amount in enumerate((100, 150, 200), start=1):
            ws.write_number(row, 2, amount)
        ws.set_row(2, None, None, {"hidden": True})
        ws.write_formula("G1", "=SUBTOTAL(109,C2:C4)")
        wb.close()
        with pytest.raises(UnsupportedFunctionError, match="SUBTOTAL"):
            evaluate(path.read_bytes())

    def test_an_escaped_column_name_resolves(self) -> None:
        table = _Table("Journal", 1, 1, 2, 3, header_rows=1, totals_rows=0, columns=("k", "q[1]"))
        assert _rewrite_formula("=SUM(Sales[Q'[1']])", {"sales": table}, "Journal") == (
            "=SUM($B$2:$B$3)"
        )
