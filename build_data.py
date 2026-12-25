"""振り分け案の Excel と指摘カタログ（Markdown）から、画面用のデータ data.js を作る。

使い方:  python build_data.py <振り分け案.xlsx> <出力先 data.js> [<指摘カタログのフォルダ>]

- Excel（資料/指摘カタログ_lint振り分け案.xlsx）: ID・名称・内容・なぜ悪いか・検出手段・AI の振り分け案
- カタログのフォルダ（任意）: 設計者向けの表にある平易な説明・業務への影響・設計で決めることと、
  開発者向けの表にある修正方針を、ID で突き合わせて足す
"""
import glob
import json
import os
import re
import sys

from openpyxl import load_workbook

ID_PATTERN = re.compile(r"[A-Z0-9]+(-[A-Z0-9]+)*")
CODE = {"止める": "S", "知らせる": "N", "lint にしない": "X"}


def split_row(line):
    return [x.strip().replace("\\|", "|") for x in re.split(r"(?<!\\)\|", line.strip())[1:-1]]


def read_catalog(folder):
    """カタログの表から、ID ごとの追加の説明を集める。"""
    extra = {}
    for path in sorted(glob.glob(os.path.join(folder, "*.md"))):
        cols = None
        with open(path, encoding="utf-8") as f:
            for line in f:
                if re.match(r"\|\s*ID\s*\|", line):
                    cols = split_row(line)
                elif cols and re.match(r"\|\s*[A-Z0-9]+-AP-\d+", line):
                    row = dict(zip(cols, split_row(line)))
                    e = extra.setdefault(row["ID"], {})
                    for key, value in row.items():
                        if "何がまずいか" in key:
                            e["plain"] = value
                        elif "業務への影響" in key:
                            e["impact"] = value
                        elif "設計" in key and "防げるか" in key:
                            e["design"] = value
                        elif key == "修正方針":
                            e["fix"] = value
                elif not line.startswith("|"):
                    cols = None
    return extra


def main(src, out, catalog=None):
    extra = read_catalog(catalog) if catalog else {}
    ws = load_workbook(src, read_only=True)["振り分け案"]
    items = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        cat, id_, name, body, why, det, target, ai, reason, decided, memo = (list(row) + [None] * 11)[:11]
        if not id_:
            continue
        if not ID_PATTERN.fullmatch(str(id_)):
            raise SystemExit("ID の形が想定と違います（英大文字・数字・ハイフンだけ）: %r" % (id_,))
        e = extra.get(id_, {})
        items.append({
            "id": id_, "cat": cat, "name": name or "", "body": body or "", "why": why or "",
            "det": det or "", "target": "T" if target == "テストコード" else "P",
            "ai": CODE[ai], "reason": reason or "",
            "plain": e.get("plain", ""), "impact": e.get("impact", ""),
            "design": e.get("design", ""), "fix": e.get("fix", ""),
            "pre": CODE.get(decided or "", ""), "preMemo": memo or "",
        })
    with open(out, "w", encoding="utf-8", newline="\n") as f:
        f.write("window.CATALOG = ")
        json.dump(items, f, ensure_ascii=False, separators=(",", ":"))
        f.write(";\n")
    filled = {k: sum(1 for it in items if it[k]) for k in ("plain", "impact", "design", "fix")}
    print(len(items), filled)


if __name__ == "__main__":
    main(*sys.argv[1:4])
