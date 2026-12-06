"""抓全班歷年評語（生活評量 → 獎懲出缺補登）

機器人在「獎懲出缺補登」頁面依序切換每位學生，把各學期的「學生評語」整理成：
  歷年評語.xlsx  —— 給你對照看
  歷年評語.csv   —— 給評語生成器「📥 匯入歷年評語」用（自動帶入最近一學期的評語）

這一頁機器人只讀、不改：不會勾「修改」，也不會按存檔。

用法：雙擊「抓歷年評語.bat」→ 登入 → 生活評量 → 獎懲出缺補登 → 選「一般生」→ 回黑色視窗按 Enter。
"""

import csv
import re
import sys
from pathlib import Path

from playwright.sync_api import sync_playwright

import autofill
from autofill import HERE, STUDENT_OPTION, all_frames, auto_login, open_browser, option_texts, settle, wait_enter

READ_JS = r"""
() => {
  const t = el => (el.innerText || '').replace(/\s+/g, '');
  const cells = [...document.querySelectorAll('td,th')];
  const label = cells.find(c => t(c) === '學生評語');
  if (!label) return null;
  const tr = label.parentElement;
  const kids = [...tr.children];
  const after = kids.slice(kids.indexOf(label) + 1).map(c => (c.innerText || '').trim());
  const years = [];
  for (const c of cells) {
    const m = t(c).match(/^(\d{2,3})學年$/);
    if (m && !years.includes(m[1])) years.push(m[1]);
  }
  const head = (cells.find(c => /\d{2}號/.test(t(c)) && t(c).length < 30) || {}).innerText || '';
  return { years, after, head: head.trim() };
}
"""


def find_page(ctx):
    """找出有學生下拉選單、又有「學生評語」那一列的框架。"""
    for pg, fr in all_frames(ctx):
        try:
            if not fr.get_by_text("學生評語", exact=True).count():
                continue
            for sel in fr.locator("select").all():
                if sum(bool(STUDENT_OPTION.match(o)) for o in option_texts(sel)) >= 2:
                    return pg, fr, sel
        except Exception:
            continue
    return None, None, None


def semesters(years):
    return [f"{y}{t}" for y in years for t in ("上", "下")]


def main():
    out_x, out_c = HERE / "歷年評語.xlsx", HERE / "歷年評語.csv"
    results = []  # (座號, 姓名, {學期: 評語})
    with sync_playwright() as p:
        ctx, page = open_browser(p)
        page.goto(autofill.load_config(HERE / "config.json")["login_url"] if (HERE / "config.json").exists()
                  else "https://esa.ntpc.edu.tw/module/sso2/module/sso2/login-page25/init")
        if not auto_login(page):
            print("1. 在跳出的瀏覽器登入。")
        print("2. 到「生活評量 → 獎懲出缺補登」，選「一般生」，再選任一位學生（看得到「學生評語」那一列）。")
        if wait_enter("3. 好了之後回到這裡按 Enter（輸入 q 離開）… ") == "q":
            ctx.close()
            return
        page, frame, select = find_page(ctx)
        while frame is None:
            if wait_enter("找不到「獎懲出缺補登」的學生頁面。請確認畫面後再按 Enter，輸入 q 離開… ") == "q":
                ctx.close()
                return
            page, frame, select = find_page(ctx)

        options = [o for o in option_texts(select) if STUDENT_OPTION.match(o)]
        print(f"找到 {len(options)} 位學生，開始讀取（只讀不改）…\n")
        for opt in options:
            seat = int(re.match(r"\s*(\d+)", opt).group(1))
            name = re.sub(r"^\s*\d+\s*", "", opt).strip()
            try:
                page, frame, select = find_page(ctx)
                select.select_option(label=next(o for o in select.locator("option").all_inner_texts() if o.strip() == opt.strip()))
                settle(page, 1000)
                page, frame, select = find_page(ctx)
                data = frame.evaluate(READ_JS)
                if not data:
                    raise ValueError("讀不到「學生評語」")
                if name not in data["head"].replace(" ", "").replace("　", ""):
                    raise ValueError(f"畫面上不是 {name}（{data['head']}）")
                sems = semesters(data["years"])
                texts = data["after"]
                comments = {s: t for s, t in zip(sems, texts) if t}
                results.append((seat, name, comments, sems))
                latest = [s for s in sems if comments.get(s)]
                print(f"{seat:02d} {name}：{len(comments)} 學期有評語" + (f"（最近：{latest[-1]}）" if latest else ""))
            except Exception as e:
                print(f"{seat:02d} {name}：沒有讀到（{str(e).splitlines()[0]}）")
                results.append((seat, name, {}, []))
        ctx.close()

    all_sems = []
    for _, _, _, sems in results:
        for s in sems:
            if s not in all_sems:
                all_sems.append(s)
    head = ["座號", "姓名", "參考學期", "參考評語"] + all_sems
    rows = []
    for seat, name, comments, sems in results:
        latest = [s for s in all_sems if comments.get(s)]
        ref = latest[-1] if latest else ""
        rows.append([seat, name, ref, comments.get(ref, "")] + [comments.get(s, "") for s in all_sems])

    with open(out_c, "w", newline="", encoding="utf-8-sig") as f:
        csv.writer(f).writerows([head] + rows)
    try:
        import openpyxl
        from openpyxl.styles import Alignment
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "歷年評語"
        ws.append(head)
        for r in rows:
            ws.append(r)
        for col, w in zip("ABCD", (6, 10, 10, 60)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        wb.save(out_x)
    except Exception as e:
        print(f"（Excel 檔沒有存成功：{e}）")

    got = sum(1 for r in rows if r[3])
    print(f"\n完成：{got} 位學生有參考評語。")
    print(f"對照用：{out_x}")
    print(f"給評語生成器：{out_c}（在生成器按「📥 匯入歷年評語」選這個檔案）")


if __name__ == "__main__":
    main()
