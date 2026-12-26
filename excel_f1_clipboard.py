# -*- coding: utf-8 -*-
"""
Excel 选区逐行复制工具
======================

工作流：
  1. 在 Excel 中框选要逐条复制的单元格区域，按普通 Ctrl+C 复制。
  2. 程序识别到来自 Excel 的复制后，自动把“第一行”写入剪贴板。
  3. 到目标窗口按 Ctrl+V 粘贴第一行；松开 V 后程序自动把“第二行”装入剪贴板。
  4. 再次 Ctrl+V 粘贴第二行；松开 V 后自动装入第三行……
  5. 重复直到全部行粘贴完，弹出“全部复制完成”提示。

说明：
  - 只需两个按键：Ctrl+C 开始，之后反复 Ctrl+V 即可。
  - 程序在“V 键松开后”才替换剪贴板，保证本次粘贴的是当前行。
  - 多列选区中，一行内的各列内容以制表符(Tab)分隔。
  - 非 Excel 的复制（浏览器/IDE 等）会被自动忽略，不干扰。
  - 按 Ctrl+空格 退出程序。

依赖安装：
  pip install pywin32 pyperclip keyboard

打包成单个 exe（PyInstaller）：
  pip install pyinstaller
  pyinstaller -F -n Excel逐行复制 excel_f1_clipboard.py
  注意：exe 必须以“管理员身份运行”！
        因为 keyboard 库注册全局热键需要管理员权限，
        普通权限下热键不会生效（或启动时报权限错误）。
"""

import time
import ctypes
import threading

import win32clipboard     # pywin32：枚举剪贴板格式，识别 Excel 复制
import pyperclip          # 读写系统剪贴板文本
import keyboard           # 全局热键


# Excel 复制时写入剪贴板的“注册格式”名，用来确认复制来源确实是 Excel
EXCEL_FORMAT_MARKERS = {"Csv", "Biff12", "Biff8", "Biff5", "XML Spreadsheet"}


def clipboard_has_excel_data():
    """检查剪贴板当前是否包含 Excel 复制产生的特征格式。"""
    try:
        win32clipboard.OpenClipboard(0)
        fmt = 0
        while True:
            fmt = win32clipboard.EnumClipboardFormats(fmt)
            if fmt == 0:
                break
            # 注册格式 ID >= 0xC000，才有可读的格式名
            if fmt >= 0xC000:
                try:
                    if win32clipboard.GetClipboardFormatName(fmt) in EXCEL_FORMAT_MARKERS:
                        return True
                except Exception:
                    pass
    except Exception:
        return False
    finally:
        try:
            win32clipboard.CloseClipboard()
        except Exception:
            pass
    return False


def split_excel_rows(text):
    """把 Excel 复制的文本拆成“行”列表。

    Excel 的行分隔符是 \\r\\n，且选区数据末尾通常还有一个多余换行。
    """
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    rows = text.split("\n")
    if rows and rows[-1] == "":
        rows.pop()
    return rows


class RowFeeder:
    """管理“逐行喂给剪贴板”的状态机。

    状态：
      armed=False  → 尚未开始，Ctrl+V 不干预
      armed=True   → 已通过 Ctrl+C 装载，current 指向剪贴板里当前那行
    """

    def __init__(self):
        self.lock = threading.Lock()
        self.busy = False            # 正在处理上一次 Ctrl+V（等待 V 松开）
        self.armed = False
        self.rows = []
        self.total = 0
        self.current = 0             # 剪贴板里现在是第几行（1-based）
        self.done_event = threading.Event()

    def arm(self, rows):
        """装载一轮新数据：第一行写入剪贴板，其余待命。"""
        with self.lock:
            self.rows = rows
            self.total = len(rows)
            self.current = 1
            self.armed = True
            self.busy = False
        pyperclip.copy(rows[0])

    def on_paste(self):
        """Ctrl+V 回调（V 键按下时触发，运行在 keyboard 监听线程）。

        不拦截按键（suppress=False），目标窗口照常粘贴当前行；
        这里只启动后台线程，等 V 松开后再替换为下一行。
        """
        if not self.armed:
            return                      # 未开始，普通粘贴，不干预
        with self.lock:
            if self.busy:
                return                  # 上一次还没处理完，忽略连按
            self.busy = True
        t = threading.Thread(target=self._after_v_release, daemon=True)
        t.start()

    def _after_v_release(self):
        """等 V 键松开 → 粘贴已完成 → 把下一行写入剪贴板。"""
        try:
            # 等待 V 键松开（最多等 2 秒，避免卡死）
            deadline = time.time() + 2.0
            released = False
            while time.time() < deadline:
                if not keyboard.is_pressed("v"):
                    released = True
                    break
                time.sleep(0.02)
            if not released:
                return                  # V 一直没松开，放弃本次

            # 再等一小会儿，确保目标窗口的粘贴消息处理完毕
            time.sleep(0.15)

            with self.lock:
                if self.current < self.total:
                    self.current += 1
                    text = self.rows[self.current - 1]
                    pyperclip.copy(text)
                    print(f"[Ctrl+V] 第 {self.current}/{self.total} 行 -> {text!r}")
                else:
                    # 最后一行也已粘贴完
                    self.armed = False
                    self.done_event.set()
        finally:
            with self.lock:
                self.busy = False


def arm_from_clipboard(feeder):
    """Ctrl+C 后：等待 Excel 数据就绪 → 拆行 → 第一行写入剪贴板。"""
    # Excel 处理复制需要一点时间，轮询等待 Excel 特征格式出现
    deadline = time.time() + 1.5
    text = ""
    while time.time() < deadline:
        if clipboard_has_excel_data():
            text = pyperclip.paste()
            if text:
                break
        time.sleep(0.05)

    if not text:
        print("[提示] 未检测到 Excel 复制内容，忽略本次 Ctrl+C。")
        return

    rows = split_excel_rows(text)
    if not rows:
        print("[提示] 复制的内容为空，忽略本次 Ctrl+C。")
        return

    feeder.arm(rows)
    print(f"[Ctrl+C] 已就绪，共 {len(rows)} 行；第 1 行 -> {rows[0]!r}")
    if len(rows) > 1:
        print("现在到目标窗口反复按 Ctrl+V 逐行粘贴；全部完成后弹出提示。\n")
    else:
        print("只有 1 行，按 Ctrl+V 粘贴后将弹出完成提示。\n")


def main():
    feeder = RowFeeder()
    copy_event = threading.Event()
    quit_event = threading.Event()

    # Ctrl+C：不拦截，Excel 照常复制，这里只取触发信号
    keyboard.add_hotkey("ctrl+c", copy_event.set)
    # Ctrl+V：不拦截，目标窗口照常粘贴；后台等 V 松开后替换下一行
    keyboard.add_hotkey("ctrl+v", feeder.on_paste)
    # Ctrl+空格：拦截，作为退出热键（避免同时触发输入法切换）
    keyboard.add_hotkey("ctrl+space", quit_event.set, suppress=True)

    print("程序已启动：在 Excel 框选区域后按 Ctrl+C，第一行即进入剪贴板；")
    print("之后到目标窗口反复按 Ctrl+V 逐行粘贴即可（程序自动切换下一行）。")
    print("按 Ctrl+空格 退出程序。\n")

    try:
        while not quit_event.wait(0.2):
            if copy_event.is_set():
                copy_event.clear()
                arm_from_clipboard(feeder)
            if feeder.done_event.is_set():
                feeder.done_event.clear()
                # 主线程弹窗（MB_OK = 0x0 | MB_ICONINFORMATION = 0x40）
                ctypes.windll.user32.MessageBoxW(0, "全部复制完成", "提示", 0x40)
                print("全部复制完成。可继续在 Excel 中框选并 Ctrl+C 开始新一轮。\n")
        print("\n收到 Ctrl+空格，正在退出……")
    except KeyboardInterrupt:
        print("\n正在退出……")
    finally:
        keyboard.unhook_all_hotkeys()
        print("程序已退出。")


if __name__ == "__main__":
    main()
