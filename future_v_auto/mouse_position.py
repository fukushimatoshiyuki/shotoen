"""マウスの座標を1秒ごとに表示（config.yaml の click: [x, y] を調べる用）。Ctrl+C で終了"""
import time
import pyautogui

print("調べたい場所にマウスを置いてください。Ctrl+C で終了")
while True:
    x, y = pyautogui.position()
    print(f"click: [{x}, {y}]", end="\r", flush=True)
    time.sleep(1)
