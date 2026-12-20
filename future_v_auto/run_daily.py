"""フューチャーV 予約売上状況表 自動作成（毎朝 6:30 にタスクスケジューラから実行）

1. デスクトップの 千年亭・清流荘・松涛園（フロントシステムV）を順に起動
2. 予約[F1]→31 日別売上予測・実績表 で、当月から3か月 / 4か月目から3か月 × 宿泊・日帰 を
   F5 印刷（Microsoft Print to PDF）し、
3. PDF をデスクトップの「フューチャーV予約売上状況表」フォルダへ保存
4. 各PDFの「合計」行（確定の 組数・人数・金額）を読み取り、集計表エクセルの
   「R8.12月」「R8.12休憩」… シートの実行日の行に 件数・人数・売上 として入力して保存

使い方:
  python run_daily.py                    本番
  python run_daily.py --dry-run          画面操作なしで流れだけ確認
  python run_daily.py --excel-only       保存済みPDFから集計表だけ更新
  python run_daily.py --excel-only --pdf-dir フォルダ --date 2026-12-20   見本で試す
"""
from __future__ import annotations

import argparse
import datetime as dt
import glob
import logging
import os
import re
import sys
import time
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
log = logging.getLogger("futurev")
ITEMS = [("組数", "件数"), ("人数", "人数"), ("金額", "売上")]  # PDF の列 → エクセルの列


# ======================================================== 共通
def desktop_candidates(cfg) -> list[Path]:
    """デスクトップになりうる場所（OneDrive / 通常 / 全ユーザー共通）"""
    home = Path(os.environ.get("USERPROFILE", Path.home()))
    public = Path(os.environ.get("PUBLIC", r"C:\Users\Public"))
    cands = [Path(cfg["paths"]["desktop"])] if cfg["paths"].get("desktop") else []
    cands += [home / "OneDrive" / "デスクトップ", home / "OneDrive" / "Desktop",
              home / "Desktop", home / "デスクトップ", public / "Desktop", public / "デスクトップ"]
    seen, out = set(), []
    for c in cands:
        if c.is_dir() and str(c).lower() not in seen:
            seen.add(str(c).lower())
            out.append(c)
    return out or [home / "Desktop"]


def find_on_desktop(cfg, name: str, is_dir: bool = False) -> Path:
    """デスクトップ上のファイル/フォルダを探す（名前の一部一致も可）"""
    p = Path(name)
    if p.is_absolute():
        return p
    cands = desktop_candidates(cfg)
    for d in cands:
        if (d / name).exists():
            return d / name
    stem = p.stem if not is_dir else name
    for d in cands:
        hits = [h for h in d.glob(f"*{stem}*{'' if is_dir else p.suffix}") if h.is_dir() == is_dir]
        if hits:
            return sorted(hits, key=lambda h: len(h.name))[0]
    raise FileNotFoundError(f"デスクトップに「{name}」が見つかりません。探した場所: " + " / ".join(map(str, cands)))


def add_months(d: dt.date, n: int) -> dt.date:
    y, m = divmod(d.month - 1 + n, 12)
    return dt.date(d.year + y, m + 1, 1)


def periods(cfg, today: dt.date):
    first = today.replace(day=1)
    for p in cfg["periods"]:
        s = add_months(first, p["start"])
        yield s, add_months(s, p["months"] - 1)


def reiwa(y: int) -> int:
    return y - 2018


def fill(text: str, ctx: dict) -> str:
    for k, v in ctx.items():
        text = text.replace(f"<<{k}>>", str(v))
    return text


# ======================================================== 画面操作
class Robot:
    def __init__(self, cfg, dry: bool):
        self.cfg, self.dry = cfg, dry
        self.win = None
        if not dry:
            from pywinauto import keyboard, mouse  # Windows のみ
            self.keyboard, self.mouse = keyboard, mouse

    def run(self, steps_name: str, ctx: dict, dest: Path | None = None):
        for step in self.cfg.get(steps_name) or []:
            if isinstance(step, str):
                op, val = step, None
            else:
                (op, val), = step.items()
            val = fill(val, ctx) if isinstance(val, str) else val
            log.info("  [%s] %s: %s", steps_name, op, dest.name if op == "save_dialog" else (ctx.get("区分") if op == "category" else val))
            if self.dry:
                continue
            if op == "keys":
                self.keyboard.send_keys(val, pause=0.05)
            elif op == "type":
                self.keyboard.send_keys(val, with_spaces=True, pause=0.05)
            elif op == "click":
                self.mouse.click(coords=tuple(val))
            elif op == "wait":
                time.sleep(float(val))
            elif op == "window":
                self.win = self.focus(val)
            elif op == "category":
                self.set_category(ctx["区分"])
            elif op == "save_dialog":
                self.save_dialog(dest)
            else:
                raise ValueError(f"不明な操作: {op}")
            time.sleep(0.3)

    def focus(self, title: str, timeout: int = 60):
        from pywinauto import Desktop
        win = Desktop(backend="win32").window(title_re=f".*{re.escape(title)}.*", visible_only=True)
        win.wait("exists visible enabled", timeout=timeout)
        win.set_focus()
        return win

    def set_category(self, cat: str):
        """利用区分のチェックボックスを、今回の区分だけ ON にする"""
        want = self.cfg["category_checks"]
        for c, label in want.items():
            box = self.win.child_window(title=label)
            on = (c == cat)
            try:
                if bool(box.get_check_state()) != on:
                    box.click()
            except Exception:  # 普通のチェックボックスでない場合: 状態を見てクリック
                box.click_input()
                if on is False:
                    log.warning("  %s のチェック状態が読めません。画面を確認してください", label)
            time.sleep(0.3)

    def save_dialog(self, dest: Path):
        dlg = self.focus("保存", timeout=60)  # 「印刷結果を名前を付けて保存」
        time.sleep(1)
        if dest.exists():
            dest.unlink()
        self.keyboard.send_keys("%n", pause=0.05)  # ファイル名欄へ
        self.keyboard.send_keys("^a", pause=0.05)
        self.keyboard.send_keys(str(dest), with_spaces=True, pause=0.01)
        self.keyboard.send_keys("{ENTER}")
        deadline = time.time() + 120
        while time.time() < deadline:
            if dest.exists() and dest.stat().st_size > 0:
                size = -1
                while size != dest.stat().st_size:  # 書き込み完了待ち
                    size = dest.stat().st_size
                    time.sleep(1.5)
                return
            time.sleep(1)
        raise TimeoutError(f"PDF が保存されません: {dest.name}")


class PdfPrinter:
    """実行中だけ通常使うプリンターを PDF に切り替える"""
    def __init__(self, name, dry):
        self.name, self.dry, self.old = name, dry, None

    def __enter__(self):
        if self.name and not self.dry:
            import win32print
            self.old = win32print.GetDefaultPrinter()
            win32print.SetDefaultPrinter(self.name)
            log.info("プリンター切替: %s → %s", self.old, self.name)

    def __exit__(self, *exc):
        if self.old:
            import win32print
            win32print.SetDefaultPrinter(self.old)
            log.info("プリンターを戻しました: %s", self.old)


def download_all(cfg, today, out_dir: Path, dry: bool) -> list[Path]:
    robot = Robot(cfg, dry)
    out_dir.mkdir(parents=True, exist_ok=True)
    pdfs = []
    with PdfPrinter(cfg.get("pdf_printer"), dry):
        for fac in cfg["facilities"]:
            lnk = find_on_desktop(cfg, cfg["shortcuts"][fac])
            log.info("■ %s 起動: %s", fac, lnk)
            if not dry:
                os.startfile(str(lnk))  # type: ignore[attr-defined]
            robot.run("launch", {"館": fac})
            for s, e in periods(cfg, today):
                for cat in cfg["categories"]:
                    ctx = {
                        "館": fac, "区分": cat, "実行日": f"{today:%Y%m%d}",
                        "開始年": s.year, "開始月": s.month, "終了年": e.year, "終了月": e.month,
                        "開始年月": f"{s:%Y%m}", "終了年月": f"{e:%Y%m}",
                        "開始年月短": f"{s:%y%m}", "終了年月短": f"{e:%y%m}",
                    }
                    dest = out_dir / fill(cfg["pdf_name"], ctx)
                    robot.run("run_report", ctx, dest=dest)
                    pdfs.append(dest)
            robot.run("close_facility", {"館": fac})
    return pdfs


# ======================================================== PDF 読み取り
def parse_pdf(path: Path):
    """日別売上予測・実績表 PDF → (区分, {(年, 月): {"組数","部屋","人数","金額"}})  ※確定分"""
    import pdfplumber
    out = {}
    with pdfplumber.open(str(path)) as pdf:
        p = pdf.pages[0]
        words = p.extract_words()
        title = "".join(w["text"] for w in words if w["top"] < 40)
        kind = "宿泊" if "宿" in title else ("休憩" if ("帰" in title or "休" in title) else None)
        months = [w for w in words if re.fullmatch(r"\d\d年\d\d月", w["text"])]
        top_m = min(w["top"] for w in months)
        months = sorted([w for w in months if abs(w["top"] - top_m) < 3], key=lambda w: w["x0"])
        hdr_top = min(w["top"] for w in words if w["text"] == "組数")
        hdrs = sorted([w for w in words if w["text"] in ("組数", "部屋", "人数", "金額")
                       and abs(w["top"] - hdr_top) < 3], key=lambda w: w["x0"])
        total = next(w for w in words if w["text"] == "合計")
        ymid = (total["top"] + total["bottom"]) / 2
        # 罫線で列の境目を決める
        vx = sorted({round(e["x0"], 1) for e in p.edges
                     if e["orientation"] == "v" and e["top"] - 2 <= ymid <= e["bottom"] + 2})
        bounds = []
        for h in hdrs:
            cx = (h["x0"] + h["x1"]) / 2
            bounds.append((max([x for x in vx if x < cx], default=-1e9),
                           min([x for x in vx if x > cx], default=1e9)))
        cols = [""] * len(hdrs)
        for c in sorted(p.chars, key=lambda c: c["x0"]):
            if abs((c["top"] + c["bottom"]) / 2 - ymid) > 4 or c["x0"] <= total["x1"]:
                continue
            if not re.fullmatch(r"[\d,]", c["text"]):
                continue
            x = (c["x0"] + c["x1"]) / 2
            for i, (l, r) in enumerate(bounds):
                if l <= x < r:
                    cols[i] += c["text"]
                    break
        for i, m in enumerate(months):
            y, mo = map(int, re.fullmatch(r"(\d\d)年(\d\d)月", m["text"]).groups())
            nxt = months[i + 1]["x0"] if i + 1 < len(months) else 1e9
            blk = [j for j, h in enumerate(hdrs) if m["x0"] < h["x0"] < nxt][:4]  # 最初の4列 = 確定
            out[(2000 + y, mo)] = {hdrs[j]["text"]: int(cols[j].replace(",", "") or 0) for j in blk}
    return kind, out


# ======================================================== 集計表エクセル
def sheet_name(y: int, m: int, cat: str) -> str:
    return f"R{reiwa(y)}.{m}" + ("月" if cat == "宿泊" else "休憩")


def find_cells(get, max_col: int, max_row: int, today: dt.date, fac: str, label: str):
    """(行, 件数の列) を返す。get(row, col) はセルの値"""
    serial = (today - dt.date(1899, 12, 30)).days
    row = None
    for r in range(5, max_row + 1):
        v = get(r, 1)
        if v == serial or (hasattr(v, "year") and (v.year, v.month, v.day) == (today.year, today.month, today.day)):
            row = r
            break
    # 2行目の館名 → その館のブロック内で 3行目が「R8.12月」の列
    starts = [(c, get(2, c)) for c in range(1, max_col + 1) if get(2, c)]
    col = None
    for i, (c0, name) in enumerate(starts):
        if str(name).strip() != fac:
            continue
        c1 = starts[i + 1][0] if i + 1 < len(starts) else max_col + 1
        for c in range(c0, c1):
            if str(get(3, c) or "").strip() == label and str(get(4, c) or "").strip() == "件数":
                col = c
                break
    return row, col


def write_summary(cfg, xlsx: Path, today: dt.date, data: dict, use_com: bool):
    """data = {(館, 区分): {(年, 月): {...}}}"""
    if use_com:
        import win32com.client as win32
        app = win32.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        wb = app.Workbooks.Open(str(xlsx))
        names = [ws.Name for ws in wb.Worksheets]
        sheet = lambda n: wb.Worksheets(n)
        getter = lambda ws: (lambda r, c: ws.Cells(r, c).Value)
        setter = lambda ws, r, c, v: setattr(ws.Cells(r, c), "Value", v)
        size = lambda ws: (ws.UsedRange.Column + ws.UsedRange.Columns.Count, ws.UsedRange.Row + ws.UsedRange.Rows.Count)
    else:
        import openpyxl
        wb = openpyxl.load_workbook(xlsx)
        names = wb.sheetnames
        sheet = lambda n: wb[n]
        getter = lambda ws: (lambda r, c: ws.cell(r, c).value)
        setter = lambda ws, r, c, v: setattr(ws.cell(r, c), "value", v)
        size = lambda ws: (ws.max_column, ws.max_row)
    try:
        for (fac, cat), months in data.items():
            for (y, m), vals in sorted(months.items()):
                name = sheet_name(y, m, cat)
                if name not in names:
                    log.warning("シート %s がありません（スキップ）", name)
                    continue
                ws = sheet(name)
                mc, mr = size(ws)
                row, col = find_cells(getter(ws), mc, mr, today, fac, f"R{reiwa(y)}.{m}月")
                if not row or not col:
                    log.warning("%s: %s %s の入力場所が見つかりません（行=%s 列=%s）", name, fac, today, row, col)
                    continue
                for k, (pdf_key, _xl) in enumerate(ITEMS):
                    setter(ws, row, col + k, vals[pdf_key])
                log.info("  %-8s %s 行%d: 件数%s 人数%s 売上%s", name, fac, row,
                         vals["組数"], vals["人数"], f"{vals['金額']:,}")
        if use_com:
            wb.Save()
        else:
            wb.save(xlsx)
    finally:
        if use_com:
            wb.Close(SaveChanges=False)
            app.Quit()


def find_summary_excel(cfg, out_dir: Path) -> Path:
    files = [Path(f) for f in glob.glob(str(out_dir / cfg["paths"]["summary_excel"]))
             if not Path(f).name.startswith("~$")]
    if not files:
        raise FileNotFoundError(f"集計表エクセルが見つかりません: {out_dir / cfg['paths']['summary_excel']}")
    return max(files, key=lambda f: f.stat().st_mtime)


# ======================================================== main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--excel-only", action="store_true")
    ap.add_argument("--pdf-dir", help="--excel-only で読むPDFのフォルダ（省略時は保存先フォルダ）")
    ap.add_argument("--excel", help="集計表エクセルを直接指定")
    ap.add_argument("--date", help="実行日 YYYY-MM-DD（テスト用）")
    args = ap.parse_args()

    cfg = yaml.safe_load((HERE / "config.yaml").read_text(encoding="utf-8"))
    dry = args.dry_run or cfg.get("dry_run", False)
    today = dt.date.fromisoformat(args.date) if args.date else dt.date.today()
    out_dir = find_on_desktop(cfg, cfg["paths"]["output_folder"], is_dir=True)

    logs = HERE / "logs"
    logs.mkdir(exist_ok=True)
    logging.basicConfig(
        level=logging.INFO, format="%(asctime)s %(message)s",
        handlers=[logging.FileHandler(logs / f"{today:%Y%m%d}.log", encoding="utf-8"),
                  logging.StreamHandler(sys.stdout)])
    log.info("===== 開始 %s %s=====", today, "(dry-run) " if dry else "")

    try:
        if args.excel_only:
            pdf_dir = Path(args.pdf_dir) if args.pdf_dir else out_dir
            pdfs = sorted(pdf_dir.glob(f"*{today:%Y%m%d}*.pdf")) or sorted(pdf_dir.glob("*.pdf"))
        else:
            pdfs = download_all(cfg, today, out_dir, dry)
        if dry:
            log.info("dry-run のため集計表の入力は省略（PDF %d 件の予定）", len(pdfs))
            return

        data: dict = {}
        for pdf in pdfs:
            fac = next((f for f in cfg["facilities"] if f in pdf.name), None)
            kind, months = parse_pdf(pdf)
            if not fac or not kind:
                log.warning("館・区分が判別できないPDF: %s（スキップ）", pdf.name)
                continue
            log.info("読取 %s: %s", pdf.name, {f"{y}/{m}": v for (y, m), v in months.items()})
            data.setdefault((fac, kind), {}).update(months)

        xlsx = Path(args.excel) if args.excel else find_summary_excel(cfg, out_dir)
        log.info("集計表に入力: %s", xlsx.name)
        write_summary(cfg, xlsx, today, data, use_com=(os.name == "nt"))
        log.info("===== 正常終了 =====")
    except Exception:
        log.exception("エラーで停止しました")
        try:
            from PIL import ImageGrab
            ImageGrab.grab().save(logs / f"{today:%Y%m%d}_error.png")
        except Exception:
            pass
        sys.exit(1)


if __name__ == "__main__":
    main()
