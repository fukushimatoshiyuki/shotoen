"""リモートデスクトップ（フロントシステム060）の操作

- 元の .rdp は変えずに、「このPCの C ドライブを使う」設定を入れたコピーで接続する
- リモート画面の中は、calibrate.py で記録した座標（points.yaml）をクリックして操作する
- PDF はリモートから \\\\tsclient\\C\\... （このPCの C ドライブ）へ直接保存する
"""
from __future__ import annotations

import ctypes
import logging
import os
import re
import subprocess
import time
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
POINTS_FILE = HERE / "points.yaml"
log = logging.getLogger("futurev")

if os.name == "nt":  # 画面の拡大率に左右されない座標を使う
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


# ------------------------------------------------------------ .rdp
def read_rdp(path: Path) -> list[str]:
    raw = path.read_bytes()
    for enc in ("utf-16", "utf-8-sig", "cp932"):
        try:
            text = raw.decode(enc)
            if "full address" in text or "screen mode" in text:
                return text.splitlines()
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-16", errors="ignore").splitlines()


def make_rdp_copy(src: Path, dst: Path) -> Path:
    """C ドライブのリダイレクトを入れた .rdp のコピーを作る（元ファイルは変えない）"""
    drop = ("drivestoredirect:", "redirectdrives:", "signature:", "signscope:")
    lines = [l for l in read_rdp(src) if l.strip() and not l.lower().startswith(drop)]
    lines += ["drivestoredirect:s:C:\\;", "redirectdrives:i:1"]
    dst.write_text("\r\n".join(lines) + "\r\n", encoding="utf-16")
    return dst


def tsclient_path(local: Path) -> str:
    """このPCのパス → リモートから見たパス（\\\\tsclient\\C\\...）"""
    s = os.path.abspath(str(local))
    drive, rest = s[0], s[2:]
    return f"\\\\tsclient\\{drive}{rest}"


# ------------------------------------------------------------ 座標
def load_points() -> dict:
    if not POINTS_FILE.exists():
        raise FileNotFoundError("points.yaml がありません。先に「2_クリック位置の記録.bat」を実行してください")
    return yaml.safe_load(POINTS_FILE.read_text(encoding="utf-8")) or {}


def save_points(points: dict):
    POINTS_FILE.write_text(yaml.safe_dump(points, allow_unicode=True, sort_keys=False), encoding="utf-8")


# ------------------------------------------------------------ 操作
class Remote:
    def __init__(self, cfg, dry: bool = False):
        self.cfg, self.dry = cfg, dry
        self.r = cfg["remote"]
        self.proc = None
        if not dry:
            import pyautogui
            from pywinauto import keyboard
            pyautogui.FAILSAFE = True   # マウスを画面の左上の角へ動かすと緊急停止
            pyautogui.PAUSE = 0.15
            self.gui, self.kb = pyautogui, keyboard

    # --- 接続 / 切断
    def connect(self):
        src = Path(self.r["rdp_file"])
        dst = HERE / "shotoen_auto.rdp"
        log.info("リモートデスクトップ接続: %s（コピー %s）", src, dst.name)
        if self.dry:
            return
        make_rdp_copy(src, dst)
        self.proc = subprocess.Popen(["mstsc.exe", str(dst)])
        self._accept_prompts(timeout=20)
        self.focus(timeout=60)
        time.sleep(float(self.r.get("logon_wait", 20)))

    def _accept_prompts(self, timeout: int):
        """「このリモート接続を信頼しますか」などの確認画面で［接続］を押す"""
        from pywinauto import Desktop
        end = time.time() + timeout
        while time.time() < end:
            for w in Desktop(backend="win32").windows(visible_only=True):
                try:
                    if w.class_name() == "TscShellContainerClass":
                        return
                    if "リモート デスクトップ" not in w.window_text():
                        continue
                    for b in w.descendants(class_name="Button"):
                        if re.match(r"^(接続|はい|Connect|Yes)", b.window_text().replace("&", "")):
                            log.info("  確認画面: %s を押しました", b.window_text())
                            b.click()
                            time.sleep(1)
                except Exception:
                    pass
            time.sleep(1)

    def focus(self, timeout: int = 30):
        if self.dry:
            return
        from pywinauto import Desktop
        win = Desktop(backend="win32").window(class_name="TscShellContainerClass")
        win.wait("exists visible", timeout=timeout)
        try:
            win.set_focus()
        except Exception:
            pass
        time.sleep(0.5)

    def disconnect(self):
        log.info("リモートデスクトップを閉じます")
        if self.proc and self.proc.poll() is None:
            self.proc.terminate()

    # --- 基本操作
    def click(self, pt, double=False, name=""):
        log.info("  %sクリック %s %s", "ダブル" if double else "", name, pt)
        if self.dry:
            return
        x, y = pt
        self.gui.moveTo(x, y, duration=0.2)
        (self.gui.doubleClick if double else self.gui.click)(x, y)

    def keys(self, k):
        log.info("  キー %s", k)
        if not self.dry:
            self.kb.send_keys(k, pause=0.08)

    def type(self, text):
        log.info("  入力 %s", text)
        if not self.dry:
            self.kb.send_keys(text, with_spaces=True, pause=0.05)

    def wait(self, key):
        time.sleep(0 if self.dry else float(self.r["waits"][key]))

    # --- チェックボックス
    def is_checked(self, pt) -> bool:
        """チェックボックスの中心付近に、黒いチェックの印があるか"""
        x, y = pt
        img = self.gui.screenshot(region=(x - 4, y - 4, 9, 9)).convert("L")
        dark = sum(1 for v in img.getdata() if v < 110)
        return dark >= 4

    def set_check(self, pt, on: bool, name: str):
        if self.dry:
            log.info("  %s を %s", name, "ON" if on else "OFF")
            return
        for _ in range(2):
            if self.is_checked(pt) == on:
                log.info("  %s: %s", name, "ON" if on else "OFF")
                return
            self.click(pt, name=name)
            time.sleep(0.6)
        if self.is_checked(pt) != on:
            raise RuntimeError(f"{name} のチェックを {'ON' if on else 'OFF'} にできません（クリック位置を記録し直してください）")


def run_facility(rm: Remote, pts: dict, fac: str, jobs: list[dict], tmp_dir: Path):
    """1館分: 起動 → 31 → (年月・区分ごとに) 印刷 → PDF保存 → 終了"""
    r, p = rm.r, pts[fac]
    rm.focus()
    rm.click(p["アイコン"], double=True, name=f"{fac}アイコン")
    rm.wait("menu")
    rm.click(p["予約タブ"], name="予約[F1]") if "予約タブ" in p else rm.keys("{F1}")
    rm.wait("short")
    rm.click(p["31"], name="31 日別売上予測・実績表")
    rm.wait("report")
    current = None
    for job in jobs:
        if job["開始年月短"] != current:
            rm.click(p["対象年月"], name="対象年月")
            rm.keys("{END}" + "{BACKSPACE}" * 6)
            rm.type(job["開始年月短"])
            rm.keys("{TAB}")
            current = job["開始年月短"]
        rm.set_check(p["宿泊"], job["区分"] == "宿泊", "宿泊")
        rm.set_check(p["日帰"], job["区分"] == "休憩", "日帰")
        tmp = tmp_dir / job["tmp_name"]
        if tmp.exists():
            tmp.unlink()
        rm.keys("{F5}")            # 印刷 → 印刷設定
        rm.wait("dialog")
        rm.keys("{F5}")            # 印刷開始 → 印刷範囲の指定
        rm.wait("dialog")
        rm.keys(r["ok_key"])       # OK[+] → 名前を付けて保存
        rm.wait("save")
        rm.type(tsclient_path(tmp))
        rm.keys("{ENTER}")
        wait_file(tmp, timeout=int(r["waits"]["pdf_timeout"]), dry=rm.dry)
        rm.focus()
        rm.wait("short")
    rm.keys(r["close_key"])        # 帳票画面 終了
    rm.wait("short")
    rm.keys(r["close_key"])        # 業務メニュー 終了
    rm.wait("menu_close")


def wait_file(path: Path, timeout: int, dry: bool):
    if dry:
        return
    end = time.time() + timeout
    while time.time() < end:
        if path.exists() and path.stat().st_size > 0:
            size = -1
            while size != path.stat().st_size:  # 書き込み完了待ち
                size = path.stat().st_size
                time.sleep(1.5)
            log.info("  PDF 保存OK: %s (%d KB)", path.name, size // 1024)
            return
        time.sleep(1)
    raise TimeoutError(f"PDF が保存されません: {path}")
