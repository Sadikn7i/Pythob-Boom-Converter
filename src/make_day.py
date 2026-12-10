"""Create one realistic day of BOM files for a die and metal-parts maker.

Makes 4 Excel files in input/day/ (2 press dies, 1 jig, 1 parts order),
each with a few realistic mistakes. Data is invented for practice.
"""
import random
from datetime import date
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "input" / "day"
random.seed(42)  # same data every run

COLUMNS = ["レベル", "親品番", "品番", "品名", "図番", "改訂", "数量", "単位",
           "材質", "寸法", "手配区分", "工程", "仕入先", "備考"]

MADE = [  # name, material, process, size
    ("上型", "FC300", "MC→研削", "800x600x250"),
    ("下型", "FC300", "MC→研削", "800x600x280"),
    ("パンチ", "SKD11", "WEDM→熱処理→研削", "60x40x90"),
    ("ダイインサート", "SKD11", "MC→熱処理→研削", "120x80x40"),
    ("ストリッパープレート", "S50C", "MC→研削", "500x300x30"),
    ("ガイドプレート", "S50C", "レーザー→MC", "300x200x20"),
    ("バッキングプレート", "SS400", "レーザー→MC", "400x250x16"),
    ("パイロット", "SKD11", "旋盤→熱処理", "φ10x50"),
    ("ブラケット", "SS400", "レーザー→曲げ", "150x80x6"),
    ("ベースプレート", "SS400", "レーザー→MC", "600x400x25"),
    ("位置決めピン", "SUJ2", "旋盤→熱処理→研削", "φ12x40"),
    ("クランプアーム", "S45C", "MC", "120x40x20"),
]
BOUGHT = [  # name, unit, supplier
    ("ガイドポスト φ32", "本", "MISUMI"),
    ("ガイドブッシュ φ32", "個", "MISUMI"),
    ("コイルスプリング 角線", "個", "MISUMI"),
    ("六角穴付ボルト M10x40", "本", "MISUMI"),
    ("六角穴付ボルト M8x30", "本", "MISUMI"),
    ("ノックピン φ10x40", "本", "MISUMI"),
    ("トグルクランプ", "個", "イマオ"),
    ("ストリッパーボルト M12", "本", "MISUMI"),
]


def build_bom(top_code: str, top_name: str, n_sub: int, parts_per_sub: tuple) -> list:
    rows = [[0, "", top_code, top_name, f"D-{top_code}", "A", 1, "式", "", "", "製作", "組立", "", ""]]
    for s in range(1, n_sub + 1):
        sub = f"{top_code}-S{s:02d}"
        rows.append([1, top_code, sub, f"サブASSY {s}", f"D-{sub}", "A", 1, "式", "", "", "製作", "組立", "", ""])
        for p in range(1, random.randint(*parts_per_sub) + 1):
            code = f"{sub}-{p:03d}"
            if random.random() < 0.6:
                name, mat, proc, size = random.choice(MADE)
                rows.append([2, sub, code, name, f"D-{code}", random.choice("AAB"),
                             random.choice([1, 1, 2, 4]), "個", mat, size, "製作", proc, "", ""])
            else:
                name, unit, sup = random.choice(BOUGHT)
                rows.append([2, sub, code, name, "", "", random.choice([2, 4, 8, 12]),
                             unit, "", "", "購入", "", sup, ""])
    return rows


def add_mistakes(rows: list, n: int) -> None:
    """Insert typical human mistakes into existing part rows."""
    parts = [i for i, r in enumerate(rows) if r[0] == 2]
    kinds = ["no_qty", "fullwidth_qty", "no_material", "no_supplier",
             "bad_type", "spaces", "duplicate", "orphan"]
    for i, kind in zip(random.sample(parts, n), random.sample(kinds, n)):
        r = rows[i]
        if kind == "no_qty":
            r[6] = None
        elif kind == "fullwidth_qty":
            r[6] = "２"                      # fixed by cleaning, not an error
        elif kind == "no_material" and r[10] == "製作":
            r[8] = ""
        elif kind == "no_supplier" and r[10] == "購入":
            r[12] = ""
        elif kind == "bad_type":
            r[10] = "作成"                    # typo: should be 製作 or 購入
        elif kind == "spaces":
            r[2] = f"  {r[2]} "               # fixed by cleaning
        elif kind == "duplicate":
            rows.append(list(r))
        elif kind == "orphan":
            r[1] = r[1] + "X"                 # parent code does not exist


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    today = date.today().strftime("%Y%m%d")
    jobs = [
        ("PD-2401", "プレス金型 ブラケット成形", 4, (8, 14), 4),
        ("PD-2402", "プレス金型 ステー抜き", 3, (10, 16), 3),
        ("JG-0815", "溶接治具 フレーム", 2, (8, 12), 2),
        ("MP-3310", "機械部品 受注加工", 1, (15, 25), 2),
    ]
    for code, name, n_sub, pps, n_err in jobs:
        rows = build_bom(code, name, n_sub, pps)
        add_mistakes(rows, n_err)
        df = pd.DataFrame(rows, columns=COLUMNS)
        path = OUT / f"BOM_{code}_{today}.xlsx"
        df.to_excel(path, index=False, sheet_name="BOM")
        print(f"{path.name}: {len(df)} lines")


if __name__ == "__main__":
    main()