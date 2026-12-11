"""
Affiliate order validator - processing engine.

Turns a full OMS "Order lines" export into the simplified ValidatorFile:
    Order Number | Channel | Order Status | Brand (Apple / Non-Apple)

Rules (reverse-engineered from the original Step1.exe / Step2.exe output):
  1. Keep website orders only: order numbers that start with "W" + digits.
     POS orders (SI...), GRS orders (grs_...) and anything else are dropped.
  2. Strip split-order suffixes: W6197830-A / -B  ->  W6197830.
  3. One status per order: if any line of the order is Cancelled, the whole
     order is Cancelled. Otherwise the order keeps its status. Anything not
     Delivered / Collected at that point (e.g. New, Invoiced, Shipped) is not
     payable, so it is Cancelled. "Has Pending Cancellation" is ignored: the
     old tool kept delivered orders as Delivered even when it said yes.
  4. Brand becomes "Apple" when the OMS Brand column is Apple, else "Non-Apple".
  5. Row order follows the OMS file; one output row per OMS line.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

REQUIRED_COLUMNS = ["Order Number", "Channel", "Order Status", "Brand"]
OUTPUT_COLUMNS = ["Order Number", "Channel", "Order Status", "Brand"]
FINAL_STATUSES = {"delivered": "Delivered", "collected": "Collected", "cancelled": "Cancelled"}

_ORDER_RE = re.compile(r"^\s*(W\d+)(?:-[A-Za-z]+)?\s*$")


class ValidationError(Exception):
    """The input file cannot be processed (e.g. missing columns)."""


@dataclass
class Summary:
    rows_in: int = 0
    rows_out: int = 0
    orders_out: int = 0
    dropped_non_website: int = 0
    dropped_examples: list[str] = field(default_factory=list)
    suffix_stripped: int = 0
    cancelled_by_order_rule: int = 0
    cancelled_not_final: int = 0
    status_counts: dict[str, int] = field(default_factory=dict)
    brand_counts: dict[str, int] = field(default_factory=dict)
    channel_counts: dict[str, int] = field(default_factory=dict)
    header_warnings: list[str] = field(default_factory=list)

    def lines(self) -> list[str]:
        out = [
            f"OMS lines read:            {self.rows_in:,}",
            f"Lines in ValidatorFile:    {self.rows_out:,}  ({self.orders_out:,} orders)",
            f"Dropped (not W orders):    {self.dropped_non_website:,}",
            f"Split suffix removed:      {self.suffix_stripped:,} lines",
            f"Set to Cancelled (another part of the order cancelled): {self.cancelled_by_order_rule:,} lines",
            f"Set to Cancelled (not yet delivered/collected):         {self.cancelled_not_final:,} lines",
            "Status:  " + ", ".join(f"{k} {v:,}" for k, v in self.status_counts.items()),
            "Brand:   " + ", ".join(f"{k} {v:,}" for k, v in self.brand_counts.items()),
            "Channel: " + ", ".join(f"{k} {v:,}" for k, v in self.channel_counts.items()),
        ]
        if self.dropped_examples:
            out.append("Dropped examples: " + ", ".join(self.dropped_examples))
        return out


# ---------------------------------------------------------------- reading

def read_table(path: str | Path, sheet: str | int | None = None) -> pd.DataFrame:
    """Read an OMS export (.xlsx/.xls/.csv) as text, so order numbers stay intact."""
    path = Path(path)
    ext = path.suffix.lower()
    if ext == ".csv":
        return pd.read_csv(path, dtype=str, keep_default_na=False, encoding_errors="replace")
    kw = dict(dtype=str, keep_default_na=False, sheet_name=0 if sheet is None else sheet)
    try:
        return pd.read_excel(path, engine="calamine", **kw)  # fast engine, if installed
    except (ImportError, ValueError):
        return pd.read_excel(path, **kw)


def read_reference_headers(path: str | Path) -> list[str]:
    df = pd.read_excel(path, nrows=0)
    return [str(c).strip() for c in df.columns]


def check_columns(df: pd.DataFrame, ref_headers: list[str] | None = None) -> list[str]:
    """Raise if required columns are missing; return soft warnings vs. Ref.xlsx."""
    cols = [str(c).strip() for c in df.columns]
    df.columns = cols
    missing = [c for c in REQUIRED_COLUMNS if c not in cols]
    if missing:
        raise ValidationError(
            "The OMS file is missing these columns: " + ", ".join(missing)
            + ".\nCheck whether DG Lab renamed them and rename them back in the file."
        )
    warnings: list[str] = []
    if ref_headers:
        new = [c for c in cols if c not in ref_headers]
        gone = [c for c in ref_headers if c not in cols]
        if new:
            warnings.append("New columns vs Ref.xlsx (ignored): " + ", ".join(new[:10]))
        if gone:
            warnings.append("Columns in Ref.xlsx but not in OMS file: " + ", ".join(gone[:10]))
    return warnings


# ---------------------------------------------------------------- processing

def build_validator(df: pd.DataFrame, ref_headers: list[str] | None = None) -> tuple[pd.DataFrame, Summary]:
    s = Summary()
    s.header_warnings = check_columns(df, ref_headers)
    s.rows_in = len(df)

    raw_no = df["Order Number"].astype(str).str.strip()
    base = raw_no.str.extract(_ORDER_RE, expand=False)
    keep = base.notna()
    s.dropped_non_website = int((~keep).sum())
    s.dropped_examples = list(dict.fromkeys(raw_no[~keep]))[:5]

    w = df.loc[keep].copy()
    w["_base"] = base[keep]
    s.suffix_stripped = int((raw_no[keep] != w["_base"]).sum())

    status = w["Order Status"].astype(str).str.strip()
    line_cancelled = status.str.lower().eq("cancelled")
    order_cancelled = line_cancelled.groupby(w["_base"]).transform("any")
    first_status = status.groupby(w["_base"]).transform("first")

    final = first_status.where(~order_cancelled, "Cancelled")
    s.cancelled_by_order_rule = int((order_cancelled & ~line_cancelled).sum())
    norm = final.str.lower().map(FINAL_STATUSES)
    s.cancelled_not_final = int(norm.isna().sum())
    final = norm.fillna("Cancelled")

    brand = w["Brand"].astype(str).str.strip().str.lower().eq("apple").map({True: "Apple", False: "Non-Apple"})

    out = pd.DataFrame({
        "Order Number": w["_base"].values,
        "Channel": w["Channel"].astype(str).str.strip().values,
        "Order Status": final.values,
        "Brand": brand.values,
    }, columns=OUTPUT_COLUMNS)

    s.rows_out = len(out)
    s.orders_out = int(out["Order Number"].nunique())
    s.status_counts = out["Order Status"].value_counts().to_dict()
    s.brand_counts = out["Brand"].value_counts().to_dict()
    s.channel_counts = out["Channel"].value_counts().to_dict()
    return out, s


def write_validator(out: pd.DataFrame, path: str | Path) -> None:
    out.to_excel(path, index=False, sheet_name="Sheet1")


def compare_with_previous(new: pd.DataFrame, previous_path: str | Path) -> list[str]:
    """Line-by-line check against a ValidatorFile made by the old tool (same OMS input)."""
    old = read_table(previous_path)
    old.columns = [str(c).strip() for c in old.columns]
    old = old[[c for c in OUTPUT_COLUMNS if c in old.columns]].astype(str)
    lines = [f"Previous file: {len(old):,} lines   New file: {len(new):,} lines"]
    n = min(len(old), len(new))
    if n == 0:
        return lines + ["Nothing to compare."]
    a, b = new.iloc[:n].reset_index(drop=True), old.iloc[:n].reset_index(drop=True)
    for col in old.columns:
        diff = int((a[col].astype(str) != b[col]).sum())
        lines.append(f"  {col}: {n - diff:,} of {n:,} match ({(n - diff) / n:.2%})")
    return lines


def run(input_path, output_path, ref_path=None, log=print) -> Summary:
    log("Reading OMS file...")
    df = read_table(input_path)
    ref = read_reference_headers(ref_path) if ref_path else None
    log(f"Read {len(df):,} lines. Building ValidatorFile...")
    out, s = build_validator(df, ref)
    log("Saving...")
    write_validator(out, output_path)
    return s


if __name__ == "__main__":  # command-line use: python validator_core.py Data.xlsx ValidatorFile.xlsx [Ref.xlsx]
    import sys
    if len(sys.argv) < 3:
        sys.exit("usage: validator_core.py <OMS export> <output.xlsx> [Ref.xlsx]")
    summary = run(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
    print("\n".join(summary.header_warnings + summary.lines()))
