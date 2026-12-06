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
from autofill import HERE, all_frames, auto_login, open_browser, option_texts, settle, wait_enter

READ_JS = r"""
() => {
  // 這頁把左邊的標題和右邊可以左右捲動的內容做成不同的表格，所以用「畫面位置」對應：
  // 和「學生評語」同一高度、在它右邊的格子就是各學期評語；看格子落在哪個「XXX 學年」底下、偏左是上、偏右是下。
  const t = el => (el.innerText || '').replace(/\s+/g, '');
  const rect = el => el.getBoundingClientRect();
  // 評語可能放在文字框（textarea／input）裡，innerText 讀不到，要讀 value
  const textOf = c => {
    const boxes = [...c.querySelectorAll('textarea,input[type=text],input:not([type])')];
    const v = boxes.map(b => b.value || '').join('').trim();
    return v || (c.innerText || '').trim() || (c.textContent || '').trim();
  };
  const all = [...document.querySelectorAll('td,th')];
  const label = all.filter(c => t(c) === '學生評語').find(c => rect(c).height > 0);
  if (!label) return null;
  const L = rect(label);
  const years = [];
  for (const c of all) {
    const m = t(c).match(/^(\d{2,3})學年$/);
    if (!m || years.some(y => y.y === m[1])) continue;
    const r = rect(c);
    if (r.width > 0) years.push({ y: m[1], l: r.left, r: r.right });
  }
  // 右邊和「學生評語」高度有重疊的格子，依「同一列」分組，取重疊最多的那一列
  const rows = {};
  for (const c of all) {
    if (c === label || c.contains(label) || label.contains(c) || c.querySelector('td,th')) continue;
    const r = rect(c);
    if (!(r.width > 0 && r.height > 0 && r.left >= L.right - 2)) continue;
    const ov = Math.min(r.bottom, L.bottom) - Math.max(r.top, L.top);
    if (ov <= 2) continue;
    const key = Math.round(r.top / 4);
    (rows[key] = rows[key] || { score: 0, cells: [] }).cells.push(c);
    rows[key].score = Math.max(rows[key].score, ov / Math.max(r.height, L.height));
  }
  const best = Object.values(rows).sort((a, b) => b.score - a.score)[0];
  const cells = best ? best.cells : [];
  const found = {};
  for (const c of cells) {
    const r = rect(c), x = (r.left + r.right) / 2;
    const y = years.find(y => x >= y.l && x <= y.r);
    if (!y) continue;
    const sem = y.y + (x < (y.l + y.r) / 2 ? '上' : '下');
    const text = textOf(c);
    if (text && !found[sem]) found[sem] = text;
  }
  const head = (all.find(c => /\d{2}號/.test(t(c)) && t(c).length < 30) || {}).innerText || '';
  const debug = {
    label: [Math.round(L.left), Math.round(L.top), Math.round(L.right), Math.round(L.bottom)],
    cells: cells.length,
    sample: cells.slice(0, 3).map(c => { const r = rect(c); return `${c.tagName}@${Math.round(r.left)},${Math.round(r.top)} 字數${textOf(c).length} 框${c.querySelectorAll('textarea,input').length}`; }),
    years: years.slice(0, 2).map(y => `${y.y}:${Math.round(y.l)}-${Math.round(y.r)}`),
  };
  return { years: years.map(y => y.y), found, head: head.trim(), debug };
}
"""


PAGE_JS = r"""
() => {
  const flat = (document.body ? document.body.innerText : '').replace(/\s+/g, '');
  const sels = [...document.querySelectorAll('select')].map((s, i) => ({
    i, opts: [...s.options].map(o => o.textContent.replace(/[\s\u00a0\u3000]+/g, ' ').trim())
  }));
  return { hasLabel: flat.includes('學生評語'), sels };
}
"""
SEAT_OPT = re.compile(r"^\s*\d{1,2}\s*\D")  # 「01 龔品勳」或「01龔品勳」


def find_page(ctx, report=False):
    """找出有學生下拉選單、又有「學生評語」那一列的框架。report=True 時印出各框架的狀況。"""
    lines = []
    for pg, fr in all_frames(ctx):
        try:
            info = fr.evaluate(PAGE_JS)
        except Exception as e:
            lines.append(f"  {fr.url[:80]}：讀取失敗 {str(e).splitlines()[0][:60]}")
            continue
        good = [s for s in info["sels"] if sum(bool(SEAT_OPT.match(o)) for o in s["opts"]) >= 2]
        if report:
            mask = lambda t: re.sub(r"[\u4e00-\u9fff]", "○", t)
            firsts = [mask(" / ".join(s["opts"][:3]))[:40] for s in info["sels"][:3]]
            lines.append(f"  {fr.url[:80]}\n     學生評語：{'有' if info['hasLabel'] else '沒有'}｜下拉選單 {len(info['sels'])} 個 {firsts}")
        if info["hasLabel"] and good:
            return pg, fr, fr.locator("select").nth(good[0]["i"])
    if report:
        print("\n--- 診斷資訊（請截圖給 Claude）---")
        print("\n".join(lines) or "  （沒有任何頁面）")
        print("---------------------------------\n")
    return None, None, None


def pick_option(select, opt):
    """依座號選學生（選項文字的空白寫法可能不同）。"""
    seat = re.match(r"\s*(\d+)", opt).group(1)
    current = select.evaluate("s => s.options[s.selectedIndex] ? s.options[s.selectedIndex].textContent : ''")
    if re.match(rf"\s*0*{int(seat)}\s*\D", current or ""):
        return  # 已經是這位學生，重選會讓網頁重新載入
    for o in select.locator("option").all():
        text = o.text_content() or ""
        if re.match(rf"\s*0*{int(seat)}\s*\D", text):
            select.select_option(value=o.get_attribute("value"))
            return
    raise ValueError("下拉選單裡找不到這位學生")


def semesters(years):
    return [f"{y}{t}" for y in years for t in ("上", "下")]


def default_years(today=None):
    """直接按 Enter 時抓的學年：上學期參考前一學年（五年級寫六上時抓 114），
    下學期（2/11 起）參考這學年的上學期。"""
    import datetime as _dt
    d = today or _dt.date.today()
    roc = d.year - 1911
    if d.month >= 8:
        school_year, sem = roc, 1
    elif d.month == 1 or (d.month == 2 and d.day < 11):
        school_year, sem = roc - 1, 1
    else:
        school_year, sem = roc - 1, 2
    return [str(school_year - 1 if sem == 1 else school_year)]


DEFAULT_YEARS = default_years()


def ask_years():
    ans = wait_enter(f"要抓哪幾個學年的評語？例如 115 或 114,115（直接按 Enter＝{','.join(DEFAULT_YEARS)}，輸入 all＝全部）：")
    if ans == "all":
        return None
    years = re.findall(r"\d{2,3}", ans)
    return years or DEFAULT_YEARS


def main():
    out_x, out_c = HERE / "歷年評語.xlsx", HERE / "歷年評語.csv"
    keep = ask_years()
    print("只抓 " + "、".join(f"{y} 學年" for y in keep) + " 上下學期的評語。\n" if keep else "抓全部學年的評語。\n")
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
            page, frame, select = find_page(ctx, report=True)
            if frame is not None:
                break
            if wait_enter("找不到「獎懲出缺補登」的學生頁面。請確認畫面後再按 Enter，輸入 q 離開… ") == "q":
                ctx.close()
                return
            page, frame, select = find_page(ctx)

        options = [re.sub(r"[\s\u00a0\u3000]+", " ", o).strip() for o in option_texts(select)]
        options = [o for o in options if SEAT_OPT.match(o)]
        print(f"找到 {len(options)} 位學生，開始讀取（只讀不改）…\n")
        for opt in options:
            seat = int(re.match(r"\s*(\d+)", opt).group(1))
            name = re.sub(r"^\s*\d+\s*", "", opt).strip()
            name = re.sub(r"\s+", "", name)
            try:
                page, frame, select = find_page(ctx)
                pick_option(select, opt)
                settle(page, 500)
                # 網頁有時比機器人慢：等到畫面上真的換成這位學生再讀（最多約 15 秒）
                data, seen = None, ""
                for attempt in range(30):
                    page, frame, select = find_page(ctx)
                    if frame is not None and attempt in (10, 20):
                        try:
                            pick_option(select, opt)  # 等太久：再選一次
                        except Exception:
                            pass
                    if frame is not None:
                        try:
                            d = frame.evaluate(READ_JS)
                        except Exception:
                            d = None
                        if d:
                            seen = d["head"]
                            if name in re.sub(r"\s+", "", d["head"]):
                                data = d
                                break
                    ctx.pages[-1].wait_for_timeout(500)
                if not data:
                    raise ValueError(f"等了 15 秒，畫面上還不是 {name}（{seen}）")
                sems = semesters([y for y in data["years"] if keep is None or y in keep])
                comments = {k: v for k, v in data["found"].items() if k in sems}
                results.append((seat, name, comments, sems))
                latest = [s for s in sems if comments.get(s)]
                print(f"{seat:02d} {name}：{len(comments)} 學期有評語" + (f"（最近：{latest[-1]}）" if latest else ""))
                if not comments:
                    print(f"     （診斷：學年 {data['years']}，有內容的格子 {sorted(data['found'])}，{data.get('debug')}）")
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
