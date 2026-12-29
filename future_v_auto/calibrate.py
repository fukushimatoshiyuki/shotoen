"""クリック位置の記録（最初に1回だけ）

リモートデスクトップを開き、画面の上に出る案内に従ってマウスを置いていくと、
カウントダウンが 0 になった時のマウスの位置を points.yaml に記録します。
（記録の瞬間に「ピッ」と鳴ります。クリックはしなくて大丈夫です）

  py calibrate.py            3館とも記録
  py calibrate.py 清流荘      1館だけ記録し直す
"""
import logging
import sys
import tkinter as tk
from pathlib import Path

import pyautogui
import yaml

import remote

HERE = Path(__file__).resolve().parent
logging.basicConfig(level=logging.INFO, format="%(message)s")

RECORD_SEC = 8   # マウスを合わせる時間
ACTION_SEC = 20  # 画面を開くなどの操作をする時間


def beep(long=False):
    try:
        import winsound
        winsound.Beep(1500 if long else 1000, 400 if long else 120)
    except Exception:
        pass


def build_steps(fac):
    return [
        ("action", None, f"これから「{fac}」の位置を記録します。何もせずお待ちください", 5),
        ("record", "アイコン", f"リモート画面の「{fac}」アイコンの上にマウスを置いてください", RECORD_SEC),
        ("action", None, f"「{fac}」をダブルクリックして、業務メニューを開いてください", ACTION_SEC),
        ("record", "31", "「31 日別売上予測・実績表」のアイコンの上にマウスを置いてください", RECORD_SEC),
        ("action", None, "31 をクリックして、日別売上予測・実績表 の画面を開いてください", ACTION_SEC),
        ("record", "対象年月", "「対象年月」の入力欄（2612 などの数字の所）にマウスを置いてください", RECORD_SEC),
        ("record", "宿泊", "「宿泊」の □（チェックボックス）の真ん中にマウスを置いてください", RECORD_SEC),
        ("record", "日帰", "「日帰」の □（チェックボックス）の真ん中にマウスを置いてください", RECORD_SEC),
        ("action", None, "＋（終了）で、日別売上予測・実績表 と 業務メニュー を閉じてください", ACTION_SEC),
    ]


def main():
    cfg = yaml.safe_load((HERE / "config.yaml").read_text(encoding="utf-8"))
    facs = sys.argv[1:] or cfg["facilities"]
    points = remote.load_points() if remote.POINTS_FILE.exists() else {}

    rm = remote.Remote(cfg)
    rm.connect()

    steps = [(fac, *s) for fac in facs for s in build_steps(fac)]
    root = tk.Tk()
    root.overrideredirect(True)
    root.attributes("-topmost", True)
    sw = root.winfo_screenwidth()
    w, h = min(1100, sw - 40), 110
    root.geometry(f"{w}x{h}+{(sw - w) // 2}+0")
    root.configure(bg="#fff3b0")
    msg = tk.Label(root, font=("Meiryo", 18, "bold"), bg="#fff3b0", wraplength=w - 20, justify="center")
    msg.pack(expand=True, fill="both")
    cnt = tk.Label(root, font=("Meiryo", 14), bg="#fff3b0", fg="#c00000")
    cnt.pack()
    state = {"i": 0, "left": None}

    def tick():
        i = state["i"]
        if i >= len(steps):
            remote.save_points(points)
            msg.config(text="記録が終わりました。points.yaml に保存しました")
            cnt.config(text="")
            beep(long=True)
            root.after(4000, root.destroy)
            return
        fac, kind, key, text, sec = steps[i]
        if state["left"] is None:
            state["left"] = sec
            beep()
        msg.config(text=f"【{fac}】 {text}")
        cnt.config(text=f"あと {state['left']} 秒" + ("（この時のマウスの位置を記録します）" if kind == "record" else ""))
        if state["left"] <= 0:
            if kind == "record":
                x, y = pyautogui.position()
                points.setdefault(fac, {})[key] = [int(x), int(y)]
                logging.info("%s %s = (%d, %d)", fac, key, x, y)
                beep(long=True)
            state["i"] += 1
            state["left"] = None
            root.after(600, tick)
            return
        state["left"] -= 1
        root.after(1000, tick)

    root.after(500, tick)
    root.mainloop()
    rm.disconnect()
    print("\n記録した位置:")
    print(yaml.safe_dump(points, allow_unicode=True, sort_keys=False))


if __name__ == "__main__":
    main()
