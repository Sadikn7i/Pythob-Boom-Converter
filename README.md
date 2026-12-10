# BOM converter (practice project)

Reads a BOM (bill of materials) Excel file, checks it for mistakes,
and writes a clean file for import into TECHS-S. Practice version
with fake data, built to be adapted once the real format is known.

## Setup (once)

    python -m venv .venv
    .venv\Scripts\Activate.ps1
    pip install -r requirements.txt

## Run

    python src/make_sample.py              # creates input/sample_bom.xlsx
    python src/convert.py input/sample_bom.xlsx

## What it does

1. Reads the Excel file named in the command.
2. Renames columns using `config/mapping.yaml`.
3. Cleans text: full-width characters to normal (４ -> 4), extra spaces removed.
4. Checks rules: required fields, quantity above 0, no duplicates.
5. Writes good rows to `output/<name>_import.csv`.
6. Writes problems to `output/<name>_errors.csv`, with the Excel row number.
7. Keeps a log in `logs/`.

## Adapting to the real format

Edit only `config/mapping.yaml`: column names, output order, rules, encoding.

## Folders

- `config/` column mapping and rules
- `input/` BOM files to convert
- `output/` converted files and error reports
- `logs/` one log per run
- `src/` code