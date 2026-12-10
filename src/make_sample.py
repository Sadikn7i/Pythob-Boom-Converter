"""Create a fake BOM Excel file with some deliberate mistakes, for practice."""
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent

rows = [
    # 親品番, 品番, 品名, 数量, 単位, 材質
    ["ASSY-100", "P-001", "ベースプレート", 1, "個", "SS400"],
    ["ASSY-100", "P-002", "ボルト M8x20", 4, "本", "SUS304"],
    ["ASSY-100", "P-003", "ワッシャー M8", "４", "個", "SUS304"],   # full-width number
    ["ASSY-100", "  P-004 ", "カバー", 1, "", "A5052"],              # extra spaces, empty unit
    ["ASSY-100", "", "スペーサー", 2, "個", "S45C"],                  # missing part number
    ["ASSY-100", "P-006", "ピン", None, "本", "SUJ2"],               # missing quantity
    ["ASSY-100", "P-007", "ブラケット", -1, "個", "SS400"],          # negative quantity
    ["ASSY-100", "P-002", "ボルト M8x20", 4, "本", "SUS304"],        # duplicate of P-002
    ["ASSY-200", "P-101", "シャフト", 1, "本", "S45C"],
    ["ASSY-200", "P-102", "ベアリング", 2, "個", "SUJ2"],
]

df = pd.DataFrame(rows, columns=["親品番", "品番", "品名", "数量", "単位", "材質"])
out = ROOT / "input" / "sample_bom.xlsx"
out.parent.mkdir(exist_ok=True)
df.to_excel(out, index=False, sheet_name="BOM")
print(f"Created {out}")