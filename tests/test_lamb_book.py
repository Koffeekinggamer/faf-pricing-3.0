"""Lamb prints finished wholesale columns only."""

from openpyxl import Workbook

from scripts.lamb_book import process_lamb_workbook
from scripts.pricing_lib import retail_whole_dollar


def test_finished_columns_only(tmp_path):
    path = tmp_path / "lamb_synth.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Wholesale"
    wb.create_sheet("Retail Finished")
    wb.create_sheet("Retail Unfinished")
    # Single price column before any unfinished band stays.
    ws.append(["OPTIONS"])
    ws.append(["LA-OPT-1", "Sample option", 424201])
    # Quick-ship band: unfinished, finishing cost, then finished.
    ws.append(["QUICK SHIP"])
    ws.append([None, None, "Unfinished Price", "Estimated Finishing Cost", "Finished Price"])
    ws.append(["LA-QS-1", "Sample desk", 424203, 424207, 424209])
    # Seating: finish-cost column, then a species column shared by both labels.
    ws.append(["SEATING"])
    ws.append([None, "Estimated Finishing Cost", "Oak\nSelect"])
    ws.append(["LA-SEAT-1", "Unfinished", 424211])
    ws.append([None, "Finished", 424221])
    # Main grid: unfinished band, then finished band.
    ws.append(["SAMPLE LINE"])
    ws.append(
        [
            None,
            "Unfinished",
            None,
            None,
            None,
            "Finished",
        ]
    )
    ws.append(["LA-GRID-1", "Sample case", 424231, 424233, 424237, 424239, 424241])
    wb.save(path)
    wb.close()

    rows = process_lamb_workbook(path, multiplier=2.7)
    text = "\n".join(" ".join(str(c) for c in pr.cells) for pr in rows)
    assert f"${retail_whole_dollar(424201, 2.7):,}" in text
    assert f"${retail_whole_dollar(424209, 2.7):,}" in text
    assert f"${retail_whole_dollar(424203, 2.7):,}" not in text
    assert f"${retail_whole_dollar(424207, 2.7):,}" not in text
    assert "Unfinished" not in text
    assert "Finishing Cost" not in text
    assert f"${retail_whole_dollar(424211, 2.7):,}" not in text
    assert f"${retail_whole_dollar(424221, 2.7):,}" in text
    assert f"${retail_whole_dollar(424241, 2.7):,}" in text
    assert f"${retail_whole_dollar(424231, 2.7):,}" not in text
