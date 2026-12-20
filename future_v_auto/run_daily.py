"""フューチャーV 予約売上状況表 自動作成（毎朝 6:30 にタスクスケジューラから実行）

1. フロントシステム060 を起動
2. 千年亭・清流荘・松涛園ごとに 予約→F1→31 日別売上予測・実績表 を開き、
   2期間 × 宿泊/休憩 をダウンロード
3. ダウンロードしたデータを PDF にして「フューチャーV予約売上状況表」へ保存
4. 各月の合計を集計表エクセルの「実行日」の行に入力して保存

使い方:  python run_daily.py            本番
         python run_daily.py --dry-run  画面操作なしで流れだけ確認
         python run_daily.py --excel-only  ダウンロード済みデータから集計表だけ更新
"""
from __future__ import annotations

import argparse
import datetime as dt
import logging
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

import pandas as pd
import yaml

HERE = Path(__file__).resolve().parent
log = logging.getLogger("futurev")


# ----------------------------------------------------------------- 共通
def desktop_dir(cfg) -> Path:
    if cfg["paths"].get("desktop"):
        return Path(cfg["paths"]["desktop"])
    home = Path(os.environ.get("USERPROFILE", Path.home()))
    for cand in (home / "OneDrive" / "デスクトップ", home / "OneDrive" / "Desktop",
                 home / "Desktop", home / "デスクトップ"):
        if cand.is_dir():
            return cand
    return home / "Desktop"


def add_months(d: dt.date, n: int) -> dt.date:
    y, m = divmod(d.month - 1 + n, 12)
    return dt.date(d.year + y, m + 1, 1)


def periods(cfg, today: dt.date):
    first = today.replace(day=1)
    for p in cfg["periods"]:
        s = add_months(first, p["start"])
        e = add_months(s, p["months"] - 1)
        yield s, e


def reiwa(y: int) -> int:
    return y - 2018


def fill(text: str, ctx: dict) -> str:
    for k, v in ctx.items():
        text = text.replace(f"<<{k}>>", str(v))
    return text


# ----------------------------------------------------------------- 画面操作
class Robot:
    def __init__(self, cfg, dry: bool, work: Path):
        self.cfg, self.dry, self.work = cfg, dry, work
        self.saved: list[Path] = []
        if not dry:
            from pywinauto import keyboard, mouse  # noqa: F401  (Windows のみ)
            self.keyboard, self.mouse = keyboard, mouse

    def run(self, steps_name: str, ctx: dict, save_as: str | None = None):
        for step in self.cfg.get(steps_name) or []:
            if step == "download":
                self.download(save_as)
                continue
            (op, val), = step.items()
            val = fill(val, ctx) if isinstance(val, str) else val
            log.info("  [%s] %s: %s", steps_name, op, val)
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
                self.focus(val)
            else:
                raise ValueError(f"不明な操作: {op}")
            time.sleep(0.3)

    def focus(self, title_re: str, timeout: int = 60):
        from pywinauto import Desktop
        win = Desktop(backend="win32").window(title_re=f".*{title_re}.*")
        win.wait("exists visible", timeout=timeout)
        win.set_focus()

    def download(self, save_as: str | None):
        cfg = self.cfg["paths"]
        ddir = Path(cfg.get("download_dir") or Path(os.environ.get("USERPROFILE", Path.home())) / "Downloads")
        dest = self.work / save_as
        log.info("  ダウンロード待ち: %s → %s", ddir, dest.name)
        if self.dry:
            return
        start = time.time() - 2
        deadline = time.time() + 120
        while time.time() < deadline:
            files = [f for f in ddir.glob(cfg["download_pattern"])
                     if f.stat().st_mtime >= start and not f.name.endswith((".tmp", ".crdownload"))]
            if files:
                f = max(files, key=lambda x: x.stat().st_mtime)
                time.sleep(2)  # 書き込み完了待ち
                dest = dest.with_suffix(f.suffix)
                shutil.move(str(f), dest)
                self.saved.append(dest)
                return
            time.sleep(1)
        raise TimeoutError("ダウンロードされたファイルが見つかりません（download_dir / download_pattern を確認）")


def download_all(cfg, today, work: Path, dry: bool) -> list[tuple]:
    robot = Robot(cfg, dry, work)
    lnk = Path(cfg["paths"]["front_system"])
    if not lnk.is_absolute():
        lnk = desktop_dir(cfg) / lnk
    log.info("フロントシステム起動: %s", lnk)
    if not dry:
        os.startfile(str(lnk))  # type: ignore[attr-defined]
    robot.run("launch", {})

    jobs = []
    for fac in cfg["facilities"]:
        log.info("■ %s", fac)
        robot.run("open_facility", {"館": fac})
        robot.run("open_report", {"館": fac})
        for s, e in periods(cfg, today):
            for cat in cfg["categories"]:
                ctx = {
                    "館": fac, "区分": cat, "区分キー": cfg["category_keys"][cat],
                    "開始年": s.year, "開始月": s.month, "終了年": e.year, "終了月": e.month,
                    "開始年月": f"{s:%Y%m}", "終了年月": f"{e:%Y%m}",
                    "開始和暦年": reiwa(s.year), "終了和暦年": reiwa(e.year),
                }
                name = f"{today:%Y%m%d}_{fac}_{cat}_{s:%Y%m}-{e:%Y%m}"
                robot.run("run_report", ctx, save_as=name + ".dat")
                jobs.append((fac, cat, s, e, name))
        robot.run("close_report", {"館": fac})
        robot.run("close_facility", {"館": fac})
    return jobs


# ----------------------------------------------------------------- Excel
def excel_app():
    import win32com.client as win32
    app = win32.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    return app


def to_pdf(app, src: Path, pdf: Path):
    wb = app.Workbooks.Open(str(src))
    try:
        for ws in wb.Worksheets:  # 1ページ幅に収める
            ws.PageSetup.Zoom = False
            ws.PageSetup.FitToPagesWide = 1
            ws.PageSetup.FitToPagesTall = False
            ws.PageSetup.Orientation = 2  # 横
        wb.ExportAsFixedFormat(0, str(pdf))
    finally:
        wb.Close(SaveChanges=False)


def read_data(cfg, path: Path) -> pd.DataFrame:
    d = cfg["data"]
    hdr = d["header_row"] - 1
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path, encoding=d["encoding"], header=hdr)
    else:
        df = pd.read_excel(path, header=hdr)
    df.columns = [str(c).strip() for c in df.columns]
    df["_date"] = pd.to_datetime(df[d["date_column"]], errors="coerce")
    df = df.dropna(subset=["_date"])  # 小計・合計行を除外
    for c in d["value_columns"]:
        df[c] = pd.to_numeric(df[c].astype(str).str.replace(",", ""), errors="coerce").fillna(0)
    return df


def monthly_totals(cfg, files: list[Path]) -> dict:
    """{(年, 月): {列: 合計}}"""
    out: dict = {}
    for f in files:
        df = read_data(cfg, f)
        g = df.groupby([df["_date"].dt.year, df["_date"].dt.month])[cfg["data"]["value_columns"]].sum()
        for (y, m), row in g.iterrows():
            out.setdefault((int(y), int(m)), {}).update({k: float(v) for k, v in row.items()})
    return out


def header_month(v):
    """見出しセルの値 → (年 or None, 月)"""
    if v is None:
        return None
    if isinstance(v, (dt.date, dt.datetime)) or hasattr(v, "year"):
        return (v.year, v.month)
    s = str(v)
    m = re.search(r"R\s*(\d+)[.\-/年](\d+)", s)
    if m:
        return (int(m.group(1)) + 2018, int(m.group(2)))
    m = re.search(r"(20\d\d)[.\-/年](\d+)", s)
    if m:
        return (int(m.group(1)), int(m.group(2)))
    m = re.search(r"(\d+)\s*月", s)
    if m:
        return (None, int(m.group(1)))
    return None


def write_summary(cfg, app, today: dt.date, totals: dict):
    xcfg = cfg["excel"]
    path = desktop_dir(cfg) / cfg["paths"]["output_folder"] / cfg["paths"]["summary_excel"]
    log.info("集計表に入力: %s", path)
    wb = app.Workbooks.Open(str(path))
    try:
        for (fac, cat), months in totals.items():
            ws = wb.Worksheets(fill(xcfg["sheet"], {"館": fac, "区分": cat}))
            # 実行日の行を探す
            r0, r1 = xcfg["date_rows"]
            row = None
            for r in range(r0, r1 + 1):
                v = ws.Range(f"{xcfg['date_column']}{r}").Value
                if v is not None and hasattr(v, "year") and (v.year, v.month, v.day) == (today.year, today.month, today.day):
                    row = r
                    break
            if row is None:
                raise LookupError(f"{ws.Name}: {today} の行が見つかりません")
            # 月見出しの列を探す
            hr = xcfg["month_header_row"]
            used = ws.UsedRange.Columns.Count + ws.UsedRange.Column
            col_of = {}
            for c in range(1, used + 1):
                hm = header_month(ws.Cells(hr, c).Value)
                if hm and hm not in col_of:
                    col_of[hm] = c
            for (y, m), vals in months.items():
                col = col_of.get((y, m)) or col_of.get((None, m))
                if col is None:
                    log.warning("%s: %d年%d月の列なし（スキップ）", ws.Name, y, m)
                    continue
                for item, off in xcfg["column_offset"][cat].items():
                    if item in vals:
                        ws.Cells(row, col + off).Value = vals[item]
                        log.info("  %s %s %d/%d %s = %s", fac, cat, y, m, item, vals[item])
        wb.Save()
    finally:
        wb.Close(SaveChanges=False)


# ----------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--excel-only", action="store_true")
    ap.add_argument("--date", help="実行日を指定 YYYY-MM-DD（テスト用）")
    args = ap.parse_args()

    cfg = yaml.safe_load((HERE / "config.yaml").read_text(encoding="utf-8"))
    dry = args.dry_run or cfg.get("dry_run", False)
    today = dt.date.fromisoformat(args.date) if args.date else dt.date.today()

    out_dir = desktop_dir(cfg) / cfg["paths"]["output_folder"]
    work = out_dir / "ダウンロードデータ" / f"{today:%Y%m%d}"
    logs = HERE / "logs"
    logs.mkdir(exist_ok=True)
    if not dry:
        work.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO, format="%(asctime)s %(message)s",
        handlers=[logging.FileHandler(logs / f"{today:%Y%m%d}.log", encoding="utf-8"),
                  logging.StreamHandler(sys.stdout)])
    log.info("===== 開始 %s %s =====", today, "(dry-run)" if dry else "")

    try:
        if args.excel_only:
            jobs = []
            for f in sorted(work.glob(f"{today:%Y%m%d}_*")):
                fac, cat = f.stem.split("_")[1:3]
                jobs.append((fac, cat, None, None, f.stem))
        else:
            jobs = download_all(cfg, today, work, dry)
        if dry:
            log.info("dry-run のため PDF化・集計表入力は省略（%d 件のダウンロード予定）", len(jobs))
            return
        app = excel_app()
        try:
            grouped: dict = {}
            for fac, cat, _s, _e, name in jobs:
                src = next(work.glob(name + ".*"))
                pdf = out_dir / f"{name}.pdf"
                log.info("PDF作成: %s", pdf.name)
                to_pdf(app, src, pdf)
                grouped.setdefault((fac, cat), []).append(src)
            totals = {k: monthly_totals(cfg, v) for k, v in grouped.items()}
            write_summary(cfg, app, today, totals)
        finally:
            app.Quit()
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
