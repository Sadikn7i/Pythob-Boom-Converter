"""BOM converter: read BOM Excel files, check them, and write import files.

Usage:
    python src/convert.py input/sample_bom.xlsx
    python src/convert.py input/day --config config/mapping_day.yaml
A folder converts every .xlsx file in it and writes a daily summary.
"""
import argparse
import logging
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
import yaml

ROOT = Path(__file__).resolve().parent.parent


def load_config(path: Path) -> dict:
    with open(path, encoding="utf-8") as f:
        return yaml.safe_load(f)


def setup_logging() -> Path:
    log_dir = ROOT / "logs"
    log_dir.mkdir(exist_ok=True)
    log_file = log_dir / f"convert_{datetime.now():%Y%m%d_%H%M%S}.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[logging.FileHandler(log_file, encoding="utf-8"), logging.StreamHandler()],
    )
    return log_file


def clean_text(value):
    """Turn full-width characters into normal ones (４ -> 4) and trim spaces."""
    if pd.isna(value):
        return None
    text = unicodedata.normalize("NFKC", str(value)).strip()
    return text or None


def read_bom(path: Path, cfg: dict) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=cfg["input"]["sheet"],
                       header=cfg["input"]["header_row"], dtype=str)
    missing = [c for c in cfg["columns"] if c not in df.columns]
    if missing:
        raise ValueError(f"Columns missing in Excel file: {missing}")
    df = df[list(cfg["columns"])].rename(columns=cfg["columns"])
    # Remember the real Excel row number for error messages.
    df["EXCEL_ROW"] = df.index + cfg["input"]["header_row"] + 2
    for col in cfg["columns"].values():
        df[col] = df[col].map(clean_text)
    return df


def validate(df: pd.DataFrame, rules: dict) -> pd.DataFrame:
    """Return a table of problems: one line per row and problem."""
    problems = []

    def add(rows, column, message):
        for _, r in rows.iterrows():
            problems.append((r.EXCEL_ROW, r.get("ITEM_CODE"), column, message(r)))

    for col in rules.get("required", []):
        add(df[df[col].isna()], col, lambda r: "empty")

    for col in rules.get("positive_number", []):
        numbers = pd.to_numeric(df[col], errors="coerce")
        add(df[df[col].notna() & ~(numbers > 0)], col,
            lambda r, c=col: f"not a number above 0: {r[c]}")

    for col, allowed in rules.get("allowed_values", {}).items():
        add(df[df[col].notna() & ~df[col].isin(allowed)], col,
            lambda r, c=col, a=allowed: f"'{r[c]}' not allowed, use one of {a}")

    for col, cond in rules.get("required_when", {}).items():
        mask = (df[cond["column"]] == cond["equals"]) & df[col].isna()
        if "except" in cond:  # skip rows like assemblies
            mask &= df[cond["except"]["column"]] != cond["except"]["equals"]
        add(df[mask], col, lambda r, c=cond: f"empty but required when {c['column']} = {c['equals']}")

    keys = rules.get("no_duplicates", [])
    if keys:
        add(df[df.duplicated(subset=keys, keep="first")], "+".join(keys), lambda r: "duplicate")

    pm = rules.get("parent_must_exist")
    if pm:
        known = set(df[pm["parent"]].dropna())
        mask = df[pm["child"]].notna() & ~df[pm["child"]].isin(known)
        add(df[mask], pm["child"], lambda r, c=pm["child"]: f"parent '{r[c]}' not found in this BOM")

    cols = ["excel_row", "item_code", "column", "problem"]
    return pd.DataFrame(problems, columns=cols).sort_values("excel_row")


def convert_file(path: Path, cfg: dict, out_dir: Path) -> dict:
    logging.info("Reading %s", path.name)
    df = read_bom(path, cfg)
    rules = cfg["rules"]
    if rules.get("default_unit") and "UNIT" in df:
        df["UNIT"] = df["UNIT"].fillna(rules["default_unit"])

    problems = validate(df, rules)
    bad_rows = set(problems["excel_row"])
    good = df[~df["EXCEL_ROW"].isin(bad_rows)]
    if "QTY" in good:
        good = good.assign(QTY=pd.to_numeric(good["QTY"], errors="coerce"))
    good = good[cfg["output_order"]]

    out_cfg = cfg["output"]
    if out_cfg["format"] == "xlsx":
        out_file = out_dir / f"{path.stem}_import.xlsx"
        good.to_excel(out_file, index=False)
    else:
        out_file = out_dir / f"{path.stem}_import.csv"
        good.to_csv(out_file, index=False, encoding=out_cfg["encoding"])

    if not problems.empty:
        problems.to_csv(out_dir / f"{path.stem}_errors.csv", index=False, encoding="utf-8-sig")
        for _, p in problems.iterrows():
            logging.warning("%s row %s (%s), %s: %s", path.name, p.excel_row,
                            p.item_code, p.column, p.problem)

    logging.info("%s: read %d, converted %d, rejected %d",
                 path.name, len(df), len(good), len(bad_rows))
    return {"file": path.name, "read": len(df), "converted": len(good),
            "rejected": len(bad_rows), "problems": len(problems)}


def main():
    parser = argparse.ArgumentParser(description="Convert BOM Excel files for import.")
    parser.add_argument("input", type=Path, help="BOM Excel file, or a folder of them")
    parser.add_argument("--config", type=Path, default=ROOT / "config" / "mapping.yaml")
    args = parser.parse_args()

    log_file = setup_logging()
    cfg = load_config(args.config)
    out_dir = ROOT / "output"
    out_dir.mkdir(exist_ok=True)

    if not args.input.exists():
        logging.error("Not found: %s", args.input)
        return 2
    files = sorted(args.input.glob("*.xlsx")) if args.input.is_dir() else [args.input]
    files = [f for f in files if not f.name.startswith("~$")]  # skip Excel temp files
    if not files:
        logging.warning("No .xlsx files in %s", args.input)
        return 0
    results = [convert_file(f, cfg, out_dir) for f in files]

    summary = pd.DataFrame(results)
    if len(results) > 1:
        summary_file = out_dir / f"summary_{datetime.now():%Y%m%d}.csv"
        summary.to_csv(summary_file, index=False, encoding="utf-8-sig")
        logging.info("Day total: %d files, %d lines read, %d converted, %d rejected",
                     len(summary), summary["read"].sum(),
                     summary["converted"].sum(), summary["rejected"].sum())
        logging.info("Summary: %s", summary_file)

    logging.info("Log: %s", log_file)
    return 1 if summary["rejected"].sum() else 0


if __name__ == "__main__":
    sys.exit(main())