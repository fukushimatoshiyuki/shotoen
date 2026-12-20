"""開いているウィンドウの部品（ボタン・入力欄・チェックボックス）の一覧を書き出す。
使い方: 日別売上予測・実績表 の画面を開いた状態で
    py inspect_window.py 日別売上予測
→ window_info.txt ができるので、うまく動かないときに送ってください。"""
import re
import sys
from pywinauto import Desktop

title = sys.argv[1] if len(sys.argv) > 1 else "業務メニュー"
win = Desktop(backend="win32").window(title_re=f".*{re.escape(title)}.*", visible_only=True)
win.print_control_identifiers(filename="window_info.txt")
print("window_info.txt に書き出しました")
