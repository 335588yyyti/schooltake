"""成績匯入檔產生器

把老師的成績 Excel，填進校務系統「成績管理 → 匯出」下載的匯入檔（xls），產生可以直接「匯入」的檔案。

用法（最簡單：雙擊「成績匯入檔.bat」）：
  1. 校務系統：成績管理 → 勾選要匯入的科目 → 匯出（存到「下載」資料夾）
  2. 雙擊「成績匯入檔.bat」：第一次會請你選成績 Excel，之後自動記住
  3. 產生「成績匯入_日期.xls」→ 回校務系統「匯入」選這個檔案

哪一科對應 Excel 的哪一欄，寫在 grades_map.json，可以自行修改。
分數一律四捨五入到小數一位；空白或不是數字（例如 X）的不會填，會列出來。
"""

import datetime as dt
import json
import re
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

HERE = Path(__file__).resolve().parent
MAP_FILE = HERE / "grades_map.json"
SETTINGS = HERE / "grades_settings.json"  # 記住上次選的成績 Excel（不進 git）

# 匯入檔的固定欄位（從 0 算）：定期1 平時、定期；定期2 平時、定期
TEMPLATE_COLS = {("定期1", "平時"): 3, ("定期1", "定期"): 4, ("定期2", "平時"): 6, ("定期2", "定期"): 7}
FIRST_ROW = 3  # 第 4 列開始是學生


def norm_seat(s):
    s = re.sub(r"[^\d]", "", str(s if s is not None else ""))
    return str(int(s)) if s else ""


def norm_name(s):
    return re.sub(r"\s+", "", str(s or ""))


def round1(v):
    return float(Decimal(str(v)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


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


def search_dirs():
    sys.path.insert(0, str(HERE))
    try:
        from autofill import download_dirs
        return [HERE] + download_dirs()
    except Exception:
        return [HERE, Path.home() / "Downloads", Path.home() / "Desktop"]


# ---------- 校務系統匯出的匯入檔 ----------

def is_grade_template(path):
    try:
        import xlrd
        sh = xlrd.open_workbook(str(path)).sheet_by_index(0)
        return sh.nrows > FIRST_ROW and str(sh.cell_value(2, 0)).strip() == "座號" and "平時" in str(sh.cell_value(2, 3))
    except Exception:
        return False


def find_template():
    cands = {f.resolve() for d in search_dirs() for f in d.glob("*.xls")
             if not f.name.startswith("成績匯入_") and is_grade_template(f)}
    return max(cands, key=lambda f: f.stat().st_mtime) if cands else None


def subject_of(sheet_name):
    m = re.search(r"班(.+?)\(", sheet_name)
    return m.group(1) if m else sheet_name


# ---------- 老師的成績 Excel ----------

def load_settings():
    try:
        return json.loads(SETTINGS.read_text(encoding="utf-8"))
    except Exception:
        return {}


def find_teacher_excel():
    saved = load_settings().get("excel")
    if saved and Path(saved).exists():
        return Path(saved)
    for d in search_dirs():
        hits = sorted(d.glob("*成績*.xlsx"), key=lambda f: f.stat().st_mtime, reverse=True)
        if hits:
            return hits[0]
    return None


def read_source(wb, spec):
    """依 grades_map.json 的設定讀出 {座號: (姓名, {(定期, 項目): 值})}。"""
    if spec["sheet"] not in wb.sheetnames:
        raise ValueError(f"Excel 裡還沒有「{spec['sheet']}」工作表")
    ws = wb[spec["sheet"]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    hr = next((i for i, r in enumerate(rows) if "座號" in [str(c).strip() if c else "" for c in r]), None)
    if hr is None:
        raise ValueError(f"工作表「{spec['sheet']}」找不到「座號」標題列")
    head = [str(c).strip() if c is not None else "" for c in rows[hr]]

    def col_of(name, nth):
        idx = [i for i, h in enumerate(head) if h == name]
        if len(idx) < nth:
            raise ValueError(f"工作表「{spec['sheet']}」找不到第 {nth} 個「{name}」欄")
        return idx[nth - 1]

    cols = {}
    for exam, items in spec["columns"].items():
        for item, (name, nth) in items.items():
            cols[(exam, item)] = col_of(name, nth)
    seat_c, name_c = head.index("座號"), head.index("姓名")
    data = {}
    for r in rows[hr + 1:]:
        seat = norm_seat(r[seat_c] if seat_c < len(r) else "")
        if not seat:
            continue
        data[seat] = (norm_name(r[name_c]), {k: (r[c] if c < len(r) else None) for k, c in cols.items()})
    return data


# ---------- 產生匯入檔 ----------

def build(template, excel, mapping, blank_ok=()):
    import openpyxl
    import xlrd
    from xlutils.copy import copy as xl_copy

    wb = openpyxl.load_workbook(str(excel), data_only=True)
    book = xlrd.open_workbook(str(template), formatting_info=True)
    out_book = xl_copy(book)
    report = []
    for si, sh in enumerate(book.sheets()):
        subject = subject_of(sh.name)
        spec = mapping.get(subject)
        if not spec or not spec.get("sheet"):
            report.append((subject, "未設定來源，這科沒有填（grades_map.json）", []))
            continue
        try:
            data = read_source(wb, spec)
        except Exception as e:
            report.append((subject, f"讀取失敗：{e}", []))
            continue
        out = out_book.get_sheet(si)
        filled, issues = 0, {}
        students = 0
        for r in range(FIRST_ROW, sh.nrows):
            raw = str(sh.cell_value(r, 0)).strip()
            if not re.fullmatch(r"\d{1,2}(\.0)?", raw):  # 表尾的說明列不是學生
                continue
            seat, name = norm_seat(raw.split(".")[0]), norm_name(sh.cell_value(r, 1))
            students += 1
            if seat not in data:
                issues.setdefault("Excel 裡沒有這位學生", []).append(f"{seat}{name}")
                continue
            ename, values = data[seat]
            if ename != name:
                issues.setdefault("姓名不符（沒有填）", []).append(f"{seat}號 系統{name}／Excel{ename}")
                continue
            for key, v in values.items():
                label = f"{key[0]}{key[1]}"
                if str(v).strip() in blank_ok:
                    issues.setdefault(f"{label} 留白（{str(v).strip()}）", []).append(seat)
                    continue
                if v is None or str(v).strip() == "":
                    issues.setdefault(f"{label} 空白", []).append(seat)
                    continue
                try:
                    num = round1(float(v))
                except (TypeError, ValueError):
                    issues.setdefault(f"{label} 不是數字", []).append(f"{seat}({v})")
                    continue
                if not 0 <= num <= 100:
                    issues.setdefault(f"{label} 超出 0～100", []).append(f"{seat}({num})")
                    continue
                out.write(r, TEMPLATE_COLS[key], num)
                filled += 1
        for k, who in issues.items():
            if len(who) == students:
                issues[k] = ["全班"]
        report.append((subject, f"填入 {filled} 格", sorted(issues.items())))

    target = template.parent / f"成績匯入_{dt.datetime.now():%Y%m%d-%H%M}.xls"
    out_book.save(str(target))
    return target, report


def main():
    raw_map = json.loads(MAP_FILE.read_text(encoding="utf-8"))
    blank_ok = tuple(raw_map.get("_留白的值", []))
    mapping = {k: v for k, v in raw_map.items() if not k.startswith("_")}

    template = find_template()
    if not template:
        print("找不到校務系統匯出的成績檔（成績管理 → 勾選科目 → 匯出）。")
        path = pick_file("選擇校務系統匯出的成績檔（xls）", [("Excel 97-2003", "*.xls")])
        if not path or not is_grade_template(Path(path)):
            sys.exit("沒有可用的匯出檔，已結束。")
        template = Path(path)
    print(f"校務系統匯出檔：{template}")

    excel = find_teacher_excel()
    if len(sys.argv) > 1 and sys.argv[1] == "--choose":
        excel = None
    if not excel:
        path = pick_file("選擇你的成績 Excel", [("Excel", "*.xlsx *.xlsm")])
        if not path:
            sys.exit("沒有選擇成績 Excel，已結束。")
        excel = Path(path)
    SETTINGS.write_text(json.dumps({"excel": str(excel)}, ensure_ascii=False), encoding="utf-8")
    print(f"成績 Excel：{excel}（要換檔案：執行 python grades.py --choose）\n")

    target, report = build(template, excel, mapping, blank_ok)
    for subject, summary, issues in report:
        print(f"【{subject}】{summary}")
        for what, who in issues:
            mark = "ℹ" if "留白" in what else "⚠"
            print(f"   {mark} {what}：{'、'.join(who)}")
    print(f"\n匯入檔已產生：{target}")
    print("回到校務系統「成績管理 → 匯入」，選這個檔案。匯入後請到各科「定期一／定期二」頁面檢查，再自行儲存。")


if __name__ == "__main__":
    main()
