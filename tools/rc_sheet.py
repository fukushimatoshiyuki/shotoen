"""rc_export.js の結果（JSON）から、チームで使うレベニューコントロール表（xlsx）を作る。
使い方: python3 tools/rc_sheet.py 入力.json 出力.xlsx [前回までの更新履歴.json] [前回の入力.json]
"""
import json, sys, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation

r = json.load(open(sys.argv[1], encoding="utf-8"))
out = sys.argv[2]
DOW = "月火水木金土日"
UP, DN, GRAY = PatternFill("solid", fgColor="FDE2E1"), PatternFill("solid", fgColor="DDE9FB"), PatternFill("solid", fgColor="EEEEEE")
asof = f"{r['asOf']['date']} {r['asOf']['time']}"
D = lambda s: dt.date.fromisoformat(s)
dow = lambda s: DOW[D(s).weekday()]
days = r["days"]
MAIN = "スタンダード和室"

def judge(x):
    if not x["N"]: return "休館"
    ch = [m for m in x["rooms"] if m["to"]]
    if x["steps"] > 0 or any(m["steps"] > 0 for m in ch):
        k = max([m["steps"] for m in ch] or [x["steps"]])
        return f"↑{k}段上げ" if ch else "→据え置き（満室・最上位）"
    if x["steps"] < 0:
        return "↓1段下げ" if ch else "↓販促が必要（基本ランク）"
    return "→据え置き"

changes = []
for x in days:
    for m in x["rooms"]:
        if m["to"]:
            changes.append([D(x["d"]), dow(x["d"]), f"↑{m['steps']}段上げ" if m["steps"] > 0 else "↓1段下げ", m["rt"] + (f"（{m['plan']}）" if m.get("alt") else ""), m["cur"], m["to"],
                            m["toYen"], "未対応", None, None, m["price"], "2名1室の1人" if m["pax"] == 2 else "1名1室", f"{m['sold']}/{m['rem']}",
                            "／".join(x["why"] + [m["note"]]) if m.get("alt") else (m["note"] or "／".join(x["why"])), asof])
promo = [x for x in days if judge(x).startswith("↓販促")]
nu = sum(1 for c in changes if c[2].startswith("↑")); nd = len(changes) - nu

wb = Workbook()
def sheet(ws, title, head, rows, name, widths, fmt={}):
    ws.append([title]); ws["A1"].font = Font(bold=True, size=13)
    ws.append(head)
    for row in rows: ws.append(row)
    n = len(rows)
    last = ws.cell(row=2, column=len(head)).column_letter
    t = Table(displayName=name, ref=f"A2:{last}{max(3, n + 2)}"); t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t); ws.freeze_panes = "A3"
    for i, w in enumerate(widths, 1): ws.column_dimensions[ws.cell(row=2, column=i).column_letter].width = w
    for col, f in fmt.items():
        for rr in range(3, n + 3): ws[f"{col}{rr}"].number_format = f
    return ws

ws = wb.active; ws.title = "ランク変更"
sheet(ws, f"ランク変更リスト　{asof} 時点　{len(changes)}件（上げ {nu}・下げ {nd}）",
      ["宿泊日", "曜日", "判定", "TLネット室タイプ", "現在ランク", "推奨ランク", "推奨料金（目安）", "対応状況", "担当", "メモ", "現在料金", "料金の基準", "販売/残室", "理由", "データ時点"],
      changes, "RankChanges", [9, 5, 10, 26, 10, 10, 13, 12, 10, 24, 10, 12, 9, 60, 16], {"A": "m/d", "G": "#,##0", "K": "#,##0"})
for i, c in enumerate(changes, 3): ws[f"C{i}"].fill = UP if c[2].startswith("↑") else DN
def dv(ws, col, opts, n):
    v = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=True); ws.add_data_validation(v); v.add(f"{col}3:{col}{n + 2}")
dv(ws, "H", ["未対応", "TL反映済み", "見送り"], len(changes))
for row in ws.iter_rows(min_row=3, min_col=14, max_col=14):
    for c in row: c.alignment = Alignment(wrap_text=True, vertical="top")

ws2 = wb.create_sheet("日別の状況")
rows = []
for x in days:
    m = next((y for y in x["rooms"] if y["name"] == MAIN), {})
    pace = None if x["pace"] is None else x["pace"] - 1
    rows.append([D(x["d"]), dow(x["d"]), x["g"], judge(x), x["lead"], x["sold"], x["rem"], x["N"], x["fc"], x["fOcc"],
                 x["lyAt"], x["lyFin"], pace, m.get("cur"), m.get("price"), m.get("to"), x["gap"], "／".join(x["why"])])
sheet(ws2, f"日別の予約状況と判定　{asof} 時点（予測最終＝標準ブッキングカーブによる見込み）",
      ["宿泊日", "曜日", "区分", "判定", "残日数", "販売済み", "残室", "販売可能", "予測最終", "予測稼働率", "前年 同時点", "前年 最終", "前年比",
       f"{MAIN} ランク", f"{MAIN} 料金", f"{MAIN} 推奨ランク", "自社単価のエリア比", "理由"],
      rows, "Daily", [9, 5, 7, 22, 7, 8, 6, 8, 8, 10, 10, 9, 8, 12, 12, 12, 12, 70],
      {"A": "m/d", "J": "0%", "M": "+0%;-0%;0%", "O": "#,##0", "Q": "+0%;-0%;0%"})
for i, x in enumerate(rows, 3):
    j = x[3]; ws2[f"D{i}"].fill = UP if j.startswith("↑") else DN if j.startswith("↓") else GRAY if j == "休館" else PatternFill()

ws3 = wb.create_sheet("販促が必要な日")
prow = [[D(x["d"]), dow(x["d"]), x["g"], x["lead"], x["sold"], x["N"], x["fOcc"], None if x["pace"] is None else x["pace"] - 1,
         "／".join(x["why"]), None, None, "未対応"] for x in promo]
ws3_ = sheet(ws3, f"値下げしたいがランクが「基本」の日（{len(promo)}日）　販促・プランで対応",
      ["宿泊日", "曜日", "区分", "残日数", "販売済み", "販売可能", "予測稼働率", "前年比", "理由", "対応策", "担当", "対応状況"],
      prow, "Promo", [9, 5, 7, 7, 8, 8, 10, 8, 60, 30, 10, 12], {"A": "m/d", "G": "0%", "H": "+0%;-0%;0%"})

dv(ws3, "L", ["未対応", "実施中", "済み"], len(promo))
ws4 = wb.create_sheet("更新履歴")
hist = json.load(open(sys.argv[3], encoding="utf-8")) if len(sys.argv) > 3 else []
sold = sum(x["sold"] for x in days); fc = sum(x["fc"] for x in days); N = sum(x["N"] for x in days)
# 前回の推奨がTLで反映されたか（前回データと今回データのランクを比較）
applied, prevN = [], None
if len(sys.argv) > 4:
    pv = json.load(open(sys.argv[4], encoding="utf-8")); prevN = 0
    now = {(x["d"], m.get("rt")): m.get("cur") for x in days for m in x["rooms"]}
    for x in pv["days"]:
        for m in x["rooms"]:
            if not m.get("to"): continue
            prevN += 1; c = now.get((x["d"], m.get("rt")))
            if c is not None and c != m["cur"]:
                applied.append([D(x["d"]), dow(x["d"]), m.get("rt"), m["cur"], m["to"], c, "推奨どおり" if c == m["to"] else "推奨と異なる変更"])
hist.append([asof, f"{days[0]['d']}～{days[-1]['d']}", sold, round(fc), fc / N if N else None, nu, nd, len(promo),
             None if prevN is None else f"{sum(1 for a in applied if a[6]=='推奨どおり')}/{prevN}件"])
sheet(ws4, "更新履歴（データを取り込むたびに1行追加）",
      ["データ時点", "対象期間", "販売済み室泊", "予測最終室泊", "予測稼働率", "値上げ件数", "値下げ件数", "販促が必要な日", "前回推奨の反映"],
      [h + [None] * (9 - len(h)) for h in hist], "History", [16, 24, 12, 12, 10, 10, 10, 14, 14], {"E": "0%"})
if prevN is not None:
    ws6 = wb.create_sheet("前回推奨の反映")
    sheet(ws6, f"前回（{pv['asOf']['date']} {pv['asOf']['time']}）の推奨 {prevN}件のうち、TLでランクが変わったもの {len(applied)}件",
          ["宿泊日", "曜日", "TLネット室タイプ", "前回のランク", "前回の推奨", "今回のランク", "結果"], applied, "Applied", [9, 5, 26, 12, 12, 12, 16], {"A": "m/d"})

ws5 = wb.create_sheet("使い方")
lines = ["使い方",
 "1. 週3回ほど、TL-リンカーンの在庫データ（InventoryData）とプラン・料金データ（PriceData）をClaudeに送ると、最新のExcelが届きます。チームの共有フォルダに置いて使ってください。",
 "2. 「ランク変更」シートの推奨に沿って、TL-リンカーンのランクカレンダーでネット室タイプごとにランクを変更します。",
 "3. 変更したら「対応状況」を「TL反映済み」に、変更しない場合は「見送り」にして、担当とメモを残してください。",
 "4. 「販促が必要な日」は、ランクがすでに「基本」で下げられない日です。プラン追加・露出・SNSなどの対応策を記入してください。",
 "5. 「日別の状況」で、日ごとの販売済み・予測・前年比を確認できます。各表の見出しの右端のボタンで絞り込みができます。",
 "",
 "判定のルール（予測稼働率＝標準ブッキングカーブから見た最終稼働率の見込み）",
 "・2段上げ：14日以上前に予測稼働率95%以上",
 "・1段上げ：予測稼働率85%以上、残り3室以下（7日以上前）、前年同時点の1.3倍以上のペース、室タイプだけ先に8割以上埋まっている",
 "・1段下げ：予測稼働率45%以下で45日前以内、前年同時点の7割以下のペース、自社単価がエリアより20%以上高く前年並み以下のペース",
 "・前年より速いペースの日は様子見。満室・販売停止・プラン停止中の室タイプは対象外",
 "・推奨料金は、現在の料金にランクの上乗せ額の差を足した目安です",
 "",
 "ランクと上乗せ額（料金データから算出、1人あたり）"]
for l in lines: ws5.append([l])
ws5["A1"].font = Font(bold=True, size=13); ws5["A8"].font = Font(bold=True); ws5["A15"].font = Font(bold=True)
ws5.append(["ランク", "基本との差（円）"])
for x in r["ladder"]: ws5.append([x["rank"], x["yen"]])
ws5.column_dimensions["A"].width = 14; ws5.column_dimensions["B"].width = 16
wb.save(out)
json.dump(hist, open(out.replace(".xlsx", "_history.json"), "w", encoding="utf-8"), ensure_ascii=False)
print(f"{asof} 変更{len(changes)}件（上げ{nu}・下げ{nd}） 販促{len(promo)}日 → {out}")
