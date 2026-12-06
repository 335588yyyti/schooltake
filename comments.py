"""生活評量「評量描述」匯入檔產生器

把評語生成器的結果，填進校務系統下載的匯入格式檔（xls），產生可以直接「匯入」的檔案。

用法（最簡單：雙擊「評語匯入檔.bat」）：
  1. 校務系統：生活評量 → 日常生活 → 評量描述 → 匯入 → 點【評量描述】下載格式檔
  2. 評語生成器按「📑 複製成表格（貼到 Excel）」
  3. 雙擊「評語匯入檔.bat」：自動讀剪貼簿的評語、找到下載的格式檔，產生「評語匯入_日期.xls」
  4. 回校務系統按「匯入」，選這個新檔案

評語也可以來自 Excel／CSV（欄位要有「姓名」「評語」，「座號」可有可無）。
"""

import csv
import datetime as dt
import io
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
MAX_LEN = 300  # 系統說明：每欄最多 300 個中文字（含標點）


def norm_seat(s):
    s = re.sub(r"[^\d]", "", str(s or ""))
    return str(int(s)) if s else ""


def norm_name(s):
    return re.sub(r"\s+", "", str(s or ""))


# ---------- 讀評語 ----------

def rows_from_text(text):
    text = text.lstrip("﻿")
    first = text.splitlines()[0] if text.strip() else ""
    if "\t" in first:
        return [line.split("\t") for line in text.splitlines()]
    return list(csv.reader(io.StringIO(text)))


def rows_from_file(path):
    p = Path(path)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl
        ws = openpyxl.load_workbook(p, data_only=True).active
        return [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]
    if p.suffix.lower() == ".xls":
        import xlrd
        sh = xlrd.open_workbook(p).sheet_by_index(0)
        return [[str(sh.cell_value(r, c)) for c in range(sh.ncols)] for r in range(sh.nrows)]
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "cp950"):
        try:
            return rows_from_text(raw.decode(enc))
        except UnicodeDecodeError:
            continue
    sys.exit(f"無法讀取 {p.name}")


def parse_comments(rows):
    """找出有「姓名」「評語」的標題列，回傳 [(座號, 姓名, 評語)]。"""
    for i, row in enumerate(rows):
        head = [str(c).strip() for c in row]
        if "姓名" in head and "評語" in head:
            ci = {k: (head.index(k) if k in head else None) for k in ("座號", "姓名", "評語")}
            out = []
            for r in rows[i + 1:]:
                cell = lambda k: (r[ci[k]] if ci[k] is not None and ci[k] < len(r) else "")
                name, text = norm_name(cell("姓名")), str(cell("評語")).strip()
                if name and text:
                    out.append((norm_seat(cell("座號")), name, text))
            return out
    return None


def read_clipboard():
    try:
        import tkinter
        tk = tkinter.Tk()
        tk.withdraw()
        text = tk.clipboard_get()
        tk.destroy()
        return text
    except Exception:
        return ""


def pick_file(title, types):
    try:
        import tkinter
        from tkinter import filedialog
        tk = tkinter.Tk()
        tk.withdraw()
        path = filedialog.askopenfilename(title=title, filetypes=types)
        tk.destroy()
        return path or None
    except Exception:
        return None


# ---------- 找格式檔 ----------

def search_dirs():
    sys.path.insert(0, str(HERE))
    try:
        from autofill import download_dirs
        return [HERE] + download_dirs()
    except Exception:
        return [HERE, Path.home() / "Downloads", Path.home() / "Desktop"]


def is_template(path):
    try:
        import xlrd
        sh = xlrd.open_workbook(path).sheet_by_index(0)
        return sh.nrows > 2 and [str(sh.cell_value(1, c)).strip() for c in range(min(3, sh.ncols))] == ["座號", "姓名", "評量描述"]
    except Exception:
        return False


def find_template():
    cands = [f for d in search_dirs() for f in d.glob("*.xls") if not f.name.startswith("評語匯入_")]
    cands = sorted({f.resolve() for f in cands if is_template(f)}, key=lambda f: f.stat().st_mtime, reverse=True)
    return cands[0] if cands else None


# ---------- 產生匯入檔 ----------

def build(template, comments):
    import xlrd
    from xlutils.copy import copy as xl_copy

    book = xlrd.open_workbook(str(template), formatting_info=True)
    sh = book.sheet_by_index(0)
    out_book = xl_copy(book)
    out = out_book.get_sheet(0)

    by_seat = {s: (n, t) for s, n, t in comments if s}
    by_name = {n: t for s, n, t in comments}
    filled, problems, used = [], [], set()
    for r in range(2, sh.nrows):
        seat, name = norm_seat(sh.cell_value(r, 0)), norm_name(sh.cell_value(r, 1))
        if not name:
            continue
        text = None
        if seat in by_seat:
            cname, ctext = by_seat[seat]
            if cname != name:
                problems.append(f"{seat}號：系統是「{name}」，評語檔是「{cname}」，姓名不符，沒有填")
                continue
            text = ctext
        elif name in by_name:
            text = by_name[name]
        if text is None:
            problems.append(f"{seat}號 {name}：沒有評語")
            continue
        used.add(name)
        if len(text) > MAX_LEN:
            problems.append(f"{seat}號 {name}：評語 {len(text)} 字，超過 {MAX_LEN} 字上限，沒有填（請縮短）")
            continue
        out.write(r, 2, text)
        filled.append((seat, name, len(text)))
    extra = [n for s, n, t in comments if n not in used and not any(n in p for p in problems)]
    for n in extra:
        problems.append(f"評語檔裡的「{n}」在系統名單裡找不到")

    target = template.parent / f"評語匯入_{dt.datetime.now():%Y%m%d-%H%M}.xls"
    out_book.save(str(target))
    return target, filled, problems


def main():
    args = sys.argv[1:]
    comments = None
    if args:
        comments = parse_comments(rows_from_file(args[0]))
    if comments is None:
        comments = parse_comments(rows_from_text(read_clipboard()))
        if comments:
            print(f"已從剪貼簿讀到 {len(comments)} 則評語。")
    if not comments:
        print("剪貼簿裡沒有評語表格（評語生成器請先按「📑 複製成表格」）。")
        path = pick_file("選擇評語檔（Excel 或 CSV）", [("Excel / CSV", "*.xlsx *.xls *.csv *.tsv *.txt")])
        if not path:
            sys.exit("沒有選擇評語檔，已結束。")
        comments = parse_comments(rows_from_file(path))
        if not comments:
            sys.exit("這個檔案裡找不到「姓名」和「評語」的標題列。")
        print(f"已從 {Path(path).name} 讀到 {len(comments)} 則評語。")

    template = find_template()
    if template:
        print(f"使用格式檔：{template}")
    else:
        print("找不到校務系統的評量描述格式檔（匯入視窗裡的【評量描述】下載）。")
        path = pick_file("選擇校務系統下載的格式檔（xls）", [("Excel 97-2003", "*.xls")])
        if not path or not is_template(Path(path)):
            sys.exit("沒有可用的格式檔，已結束。")
        template = Path(path)

    target, filled, problems = build(template, comments)
    print(f"\n已填入 {len(filled)} 位學生的評語。")
    if problems:
        print("\n⚠ 以下需要注意：")
        for p in problems:
            print("  - " + p)
    print(f"\n匯入檔已產生：{target}")
    print("回到校務系統「評量描述」→「匯入」，選這個檔案，按確定。")


if __name__ == "__main__":
    main()
