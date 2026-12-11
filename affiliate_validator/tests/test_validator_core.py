"""Tests use made-up orders only - never commit real OMS data (this repo is public)."""
import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import validator_core as vc  # noqa: E402


def oms(rows):
    cols = ["Order Number", "Channel", "Order Status", "Has Pending Cancellation", "Brand", "Name"]
    return pd.DataFrame(rows, columns=cols)


def test_rules_end_to_end():
    df = oms([
        ["W100", "Website", "Delivered", "no", "Apple", "Apple iPhone"],
        ["W100", "Website", "Delivered", "no", "Misc Acc", "Shipping cost"],
        ["W200-A", "Website", "Cancelled", "yes", "Sony", "Game"],
        ["W200-B", "Website", "Delivered", "no", "Sony", "Console"],      # sibling cancelled -> Cancelled
        ["W300", "VAS", "Invoiced", "yes", "Samsung", "Phone"],           # not final -> Cancelled
        ["W400", "Website", "Delivered", "yes", "Samsung", "Vacuum"],     # pending ignored -> Delivered
        ["W500-C", "Store Staff", "Collected", "no", " apple ", "AirPods"],
        ["grs_1-1", "grs", "Delivered", "no", "Bose", "Earbuds"],          # dropped
        ["SIT01-1900", "POS Orders", "Delivered", "no", "LG", "TV"],       # dropped
    ])
    out, s = vc.build_validator(df)
    assert list(out.columns) == vc.OUTPUT_COLUMNS
    assert out.values.tolist() == [
        ["W100", "Website", "Delivered", "Apple"],
        ["W100", "Website", "Delivered", "Non-Apple"],
        ["W200", "Website", "Cancelled", "Non-Apple"],
        ["W200", "Website", "Cancelled", "Non-Apple"],
        ["W300", "VAS", "Cancelled", "Non-Apple"],
        ["W400", "Website", "Delivered", "Non-Apple"],
        ["W500", "Store Staff", "Collected", "Apple"],
    ]
    assert s.rows_in == 9 and s.rows_out == 7 and s.dropped_non_website == 2
    assert s.suffix_stripped == 3 and s.cancelled_by_order_rule == 1 and s.cancelled_not_final == 1


def test_column_order_does_not_matter_and_extra_columns_ignored():
    df = oms([["W1", "Website", "Delivered", "no", "Apple", "x"]])
    df = df[["Brand", "Name", "Order Status", "Channel", "Order Number"]].assign(Extra="z")
    out, _ = vc.build_validator(df)
    assert out.values.tolist() == [["W1", "Website", "Delivered", "Apple"]]


def test_missing_column_is_explained():
    df = oms([["W1", "Website", "Delivered", "no", "Apple", "x"]]).drop(columns=["Channel"])
    with pytest.raises(vc.ValidationError, match="Channel"):
        vc.build_validator(df)


def test_file_round_trip_and_compare(tmp_path):
    df = oms([["W1", "Website", "Delivered", "no", "Apple", "x"], ["W2-A", "VAS", "New", "no", "LG", "y"]])
    src, dst = tmp_path / "Data.xlsx", tmp_path / "ValidatorFile.xlsx"
    df.to_excel(src, index=False, sheet_name="Order lines")
    s = vc.run(src, dst, log=lambda m: None)
    back = pd.read_excel(dst, dtype=str)
    assert back.values.tolist() == [["W1", "Website", "Delivered", "Apple"], ["W2", "VAS", "Cancelled", "Non-Apple"]]
    assert s.rows_out == 2
    report = vc.compare_with_previous(back, dst)
    assert all("100.00%" in line for line in report[1:])
