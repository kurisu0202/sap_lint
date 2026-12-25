"""振り分け案の Excel（資料/指摘カタログ_lint振り分け案.xlsx）から、画面用のデータ data.js を作る。

使い方:  python build_data.py <振り分け案.xlsx> <出力先 data.js>
"""
import json
import re
import sys

from openpyxl import load_workbook

ID_PATTERN = re.compile(r"[A-Z0-9]+(-[A-Z0-9]+)*")
CODE = {"止める": "S", "知らせる": "N", "lint にしない": "X"}


def main(src, out):
    ws = load_workbook(src, read_only=True)["振り分け案"]
    items = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        cat, id_, name, body, why, det, target, ai, reason, decided, memo = (list(row) + [None] * 11)[:11]
        if not id_:
            continue
        if not ID_PATTERN.fullmatch(str(id_)):
            raise SystemExit("ID の形が想定と違います（英大文字・数字・ハイフンだけ）: %r" % (id_,))
        items.append({
            "id": id_, "cat": cat, "name": name or "", "body": body or "", "why": why or "",
            "det": det or "", "target": "T" if target == "テストコード" else "P",
            "ai": CODE[ai], "reason": reason or "",
            "pre": CODE.get(decided or "", ""), "preMemo": memo or "",
        })
    with open(out, "w", encoding="utf-8", newline="\n") as f:
        f.write("window.CATALOG = ")
        json.dump(items, f, ensure_ascii=False, separators=(",", ":"))
        f.write(";\n")
    print(len(items))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
