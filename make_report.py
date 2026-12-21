# -*- coding: utf-8 -*-
"""
把 run_icl.py 產生的 CSV 整理成 Excel 報表：
  - 「總覽」工作表：每種題型 × 設定的格式正確率、照抄數、平均相似度
  - 每種題型一個工作表：依 zero → one → few 分區排列，並預留人工評分欄位

會用最新的檢查規則，從「原始輸出」重新計算所有自動檢查欄位，
所以舊的 CSV 不用重跑模型，也能套用新規則。

用法：
  python make_report.py --csv results/1129_full_n10.csv --xlsx data/A2.xlsx
  （輸出預設為同檔名的 .xlsx，也可以用 --out 指定）
"""
import argparse
import csv
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from run_icl import analyze_output, load_examples, set_option_case

SETTINGS = ["zero-shot", "one-shot", "few-shot"]
SETTING_FILL = {
    "zero-shot": PatternFill("solid", fgColor="FDECEA"),
    "one-shot": PatternFill("solid", fgColor="FFF6E0"),
    "few-shot": PatternFill("solid", fgColor="E8F4EA"),
}
HEADER_FILL = PatternFill("solid", fgColor="DDE3EA")
BOLD = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")

# 題型工作表的欄位：原始輸出放在題目前面；人工只留「備註」一欄
SHEET_COLS = [
    ("設定", 11), ("範例編號", 9), ("範例題目", 35), ("樣本編號", 9), ("批次編號", 9), ("批內序號", 9),
    ("課文編號", 8), ("課文主題", 12), ("課文", 40), ("課文數量詞", 16),
    ("語法編號", 8), ("語法點", 14), ("語法等級", 8),
    ("原始輸出", 50), ("選項打亂", 10), ("程式挖空", 14),
    ("題目", 45), ("選項／提示", 25), ("參考答案", 22),
    ("格式正確", 9), ("格式問題", 18), ("空格寫法", 15), ("答案在課文中", 9), ("與課文最高相似度", 10),
    ("與範例最高相似度", 10), ("完全照抄範例", 9), ("與同組重複", 9),
    ("【人工】備註", 30),
    ("批次原始輸出", 50), ("模型原始輸出", 50),
]


def load_rows(csv_path, examples):
    rows = []
    with open(csv_path, encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            exs = examples.get(r["題型"], [])
            if exs:
                r.update(analyze_output(r["題型"], r.get("原始輸出", ""), exs, r.get("課文", "")))
            rows.append(r)
    # 用新規則重新計算「與同組重複」
    seen = defaultdict(list)
    for r in sorted(rows, key=lambda r: int(r["樣本編號"])):
        key, q = (r["題型"], r["設定"]), r["題目"]
        r["與同組重複"] = bool(q) and q in seen[key]
        seen[key].append(q)
    return rows


def as_bool(v):
    return v is True or str(v) == "True"


def present_settings(rows):
    """只列出這次真的有跑的設定（例如只跑 few-shot 時，就不顯示 zero／one-shot）。"""
    return [s for s in SETTINGS if any(r["設定"] == s for r in rows)]


def write_summary(wb, rows, types):
    ws = wb.active
    ws.title = "總覽"
    SETS = present_settings(rows)
    metrics = [("格式正確率", "rate"), ("完全照抄（題數）", "copy"), ("平均相似度", "sim")]
    header = ["題型"] + [f"{m}\n{s}" for m, _ in metrics for s in SETS]
    ws.append(header)
    for c in ws[1]:
        c.font, c.fill, c.alignment = BOLD, HEADER_FILL, Alignment(wrap_text=True, horizontal="center")

    def stats(sub):
        n = len(sub) or 1
        return {
            "rate": sum(as_bool(r["格式正確"]) for r in sub) / n,
            "copy": sum(as_bool(r["完全照抄範例"]) for r in sub),
            "sim": sum(float(r["與範例最高相似度"] or 0) for r in sub) / n,
        }

    for t in types + ["全部"]:
        line = [t]
        for _, key in metrics:
            for s in SETS:
                sub = [r for r in rows if r["設定"] == s and (t == "全部" or r["題型"] == t)]
                line.append(stats(sub)[key])
        ws.append(line)
        for i, c in enumerate(ws[ws.max_row][1:], start=0):
            key = metrics[i // len(SETS)][1]
            c.number_format = "0%" if key == "rate" else ("0" if key == "copy" else "0.00")
            c.fill = SETTING_FILL[SETS[i % len(SETS)]]
        if t == "全部":
            for c in ws[ws.max_row]:
                c.font = BOLD
    ws.column_dimensions["A"].width = 12
    for i in range(2, len(header) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 12
    ws.row_dimensions[1].height = 34
    ws.freeze_panes = "B2"


# 只有「一次多題」時才有內容的欄位；舊的結果沒有這些欄位，就不顯示
OPTIONAL_COLS = {"課文數量詞", "與課文最高相似度", "語法編號", "語法點", "語法等級", "答案在課文中", "範例題目", "批次編號", "批內序號", "批次原始輸出", "選項打亂", "程式挖空", "模型原始輸出",
                 "課文編號", "課文主題", "課文"}


def write_formula_summary(wb):
    """
    建立（或重建）「總覽」頁：所有數字都是公式，直接讀各題型頁的欄位，
    所以人工修改 ✓／✗ 或備註之後，總覽會自動更新。
    會自動找出各頁的欄位位置，也只列出實際有跑的設定。
    """
    from openpyxl.utils import get_column_letter as L
    types = [n for n in wb.sheetnames if n != "總覽"]
    need = ["設定", "格式正確", "完全照抄範例", "【人工】備註", "與範例最高相似度", "是否可用"]
    cols, sets = {}, set()
    for t in types:
        ws = wb[t]
        header = [c.value for c in ws[1]]
        cols[t] = {k: L(header.index(k) + 1) for k in need if k in header}
        if "設定" in cols[t]:
            ci = header.index("設定")
            sets.update(r[ci] for r in ws.iter_rows(min_row=2, values_only=True) if r[ci] in SETTINGS)
    SETS = [s for s in SETTINGS if s in sets]

    if "總覽" in wb.sheetnames:
        idx = wb.sheetnames.index("總覽")
        wb.remove(wb["總覽"])
    else:
        idx = 0
    ws = wb.create_sheet("總覽", idx)
    wb.active = idx

    metrics = [("格式正確率", "rate"), ("格式正確（題數）", "ok"), ("完全照抄（題數）", "copy"),
               ("有人工備註（題數）", "note"), ("平均相似度", "sim")]
    if any("是否可用" in c for c in cols.values()):  # 人工標註的「是否可用」欄（有才顯示）
        metrics.insert(2, ("是否可用（題數）", "use"))
    ws.append(["題型"] + [f"{m}\n{s}" for m, _ in metrics for s in SETS])
    for c in ws[1]:
        c.font, c.fill = BOLD, HEADER_FILL
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")

    def rng(t, k):
        return f"'{t}'!${cols[t][k]}:${cols[t][k]}"

    def parts(t, key, s):
        """回傳 (分子, 分母)；分母為 None 代表直接顯示題數。缺欄位時回傳 0。"""
        if "設定" not in cols[t]:
            return "0", None
        A, n = rng(t, "設定"), f'COUNTIF({rng(t, "設定")},"{s}")'
        if key in ("rate", "ok"):
            if "格式正確" not in cols[t]:
                return "0", None
            num = f'COUNTIFS({A},"{s}",{rng(t, "格式正確")},"✓")'
            return num, (n if key == "rate" else None)
        if key == "use":
            return (f'COUNTIFS({A},"{s}",{rng(t, "是否可用")},"✓")' if "是否可用" in cols[t] else "0"), None
        if key == "copy":
            return (f'COUNTIFS({A},"{s}",{rng(t, "完全照抄範例")},"✓")' if "完全照抄範例" in cols[t] else "0"), None
        if key == "note":
            return (f'COUNTIFS({A},"{s}",{rng(t, "【人工】備註")},"<>")' if "【人工】備註" in cols[t] else "0"), None
        if key == "sim":
            if "與範例最高相似度" not in cols[t]:
                return "0", n
            return f'SUMIFS({rng(t, "與範例最高相似度")},{A},"{s}")', n

    for t in types + ["全部"]:
        ts = types if t == "全部" else [t]
        row = [t]
        for _, key in metrics:
            for s in SETS:
                ps = [parts(x, key, s) for x in ts]
                num = "+".join(p[0] for p in ps)
                dens = [p[1] for p in ps if p[1]]
                row.append(f"=IFERROR(({num})/({'+'.join(dens)}),0)" if dens else f"={num}")
        ws.append(row)
        for i, c in enumerate(ws[ws.max_row][1:]):
            key = metrics[i // len(SETS)][1]
            c.number_format = {"rate": "0%", "ok": "0", "use": "0", "copy": "0", "note": "0", "sim": "0.00"}[key]
            c.fill = SETTING_FILL[SETS[i % len(SETS)]]
            c.alignment = Alignment(horizontal="center")
        if t == "全部":
            for c in ws[ws.max_row]:
                c.font = BOLD
    ws.column_dimensions["A"].width = 12
    for i in range(2, ws.max_column + 1):
        ws.column_dimensions[L(i)].width = 11
    ws.row_dimensions[1].height = 34
    ws.freeze_panes = "B2"
    note = ws.cell(row=ws.max_row + 2, column=1,
                   value="※ 本頁數字由公式計算，直接讀取各題型頁的「格式正確」「是否可用」「完全照抄範例」「【人工】備註」欄；"
                         "修改各頁的 ✓／✗ 或備註後會自動更新。")
    note.font = Font(italic=True, color="666666")
    wb.calculation.fullCalcOnLoad = True  # 開檔時重新計算


def update_summary(xlsx_path, out_path=None):
    """把已經存在（例如已人工檢查過）的報表，總覽頁換成公式版。其他頁完全不動。"""
    from openpyxl import load_workbook
    wb = load_workbook(xlsx_path)
    write_formula_summary(wb)
    wb.save(out_path or xlsx_path)


def write_type_sheet(wb, t, rows):
    ws = wb.create_sheet(t[:31])
    trows = [r for r in rows if r["題型"] == t]
    cols = [c for c in SHEET_COLS if c[0] not in OPTIONAL_COLS or any(r.get(c[0]) for r in trows)]
    ws.append([name for name, _ in cols])
    for c in ws[1]:
        c.font, c.fill, c.alignment = BOLD, HEADER_FILL, Alignment(wrap_text=True, vertical="center")
    for i, (_, width) in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "D2"

    for s in present_settings(rows):
        sub = sorted((r for r in rows if r["題型"] == t and r["設定"] == s),
                     key=lambda r: int(r["樣本編號"]))
        for r in sub:
            vals = []
            for name, _ in cols:
                v = r.get(name, "")
                if name in ("格式正確", "完全照抄範例", "與同組重複"):
                    v = "✓" if as_bool(v) else ("✗" if name == "格式正確" else "")
                elif name == "與範例最高相似度":
                    v = float(v or 0)
                elif name in ("範例編號",):
                    v = v or "—"
                vals.append(v)
            ws.append(vals)
            for c in ws[ws.max_row]:
                c.alignment = WRAP
                c.fill = SETTING_FILL[s]
        ws.append([])  # 設定之間空一行，方便分區閱讀


def build_report(csv_path, examples_xlsx, out_path, option_case="upper"):
    set_option_case(option_case)
    examples = load_examples(examples_xlsx)
    rows = load_rows(csv_path, examples)
    types = [t for t in examples if any(r["題型"] == t for r in rows)]
    wb = Workbook()
    for t in types:
        write_type_sheet(wb, t, rows)
    wb.remove(wb.active)  # 先移除預設的空白頁，再用公式建立總覽
    write_formula_summary(wb)
    wb.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--csv", help="run_icl.py 產生的結果 CSV")
    ap.add_argument("--xlsx", help="範例題 Excel（用來重新計算照抄、相似度）")
    ap.add_argument("--update", nargs="+",
                    help="只更新已存在報表的總覽頁（換成公式版），例如人工檢查後使用；可一次給多個檔案")
    ap.add_argument("--out", help="輸出 Excel 路徑（預設與 CSV 同名）")
    ap.add_argument("--option-case", choices=["lower", "upper"], default="upper",
                    help="問答配對的選項標號要用哪種大小寫來檢查（要跟跑 run_icl.py 時一致）")
    args = ap.parse_args()
    if args.update:
        for path in args.update:
            update_summary(path)
            print(f"已更新總覽：{path}")
        return
    if not args.csv or not args.xlsx:
        ap.error("產生新報表需要 --csv 和 --xlsx；只更新總覽請用 --update")
    out = args.out or args.csv.rsplit(".", 1)[0] + ".xlsx"
    build_report(args.csv, args.xlsx, out, args.option_case)
    print(f"完成，報表存在 {out}")


if __name__ == "__main__":
    main()