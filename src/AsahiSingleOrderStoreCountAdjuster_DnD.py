"""Windowsのドラッグ＆ドロップからSelector用Excelの店舗数を調整します。"""

from pathlib import Path

import win32api
import win32con
import win32gui

from AsahiSingleOrderStoreCountAdjuster_Cmd import WORKBOOK_ERRORS, adjust_file

WINDOW_TITLE = "Selector用Excelの店舗数調整"
WINDOW_CLASS = "AsahiSingleOrderStoreCountAdjusterDnd"
DROP_PROMPT = "Selector用Excel（.xlsx）をここにドラッグ＆ドロップすると、週全体と曜日別の発注あり店舗数を調整できます。"


def show_message(handle: int, text: str, *, error: bool = False) -> None:
    icon = win32con.MB_ICONERROR if error else win32con.MB_ICONINFORMATION
    win32gui.MessageBox(handle, text, WINDOW_TITLE, win32con.MB_OK | icon)


def window_proc(handle: int, message: int, wparam: int, lparam: int) -> int:
    if message == win32con.WM_DROPFILES:
        try:
            count = win32api.DragQueryFile(wparam, -1)
            paths = [Path(win32api.DragQueryFile(wparam, index)) for index in range(count)]
        finally:
            win32api.DragFinish(wparam)
        win32gui.DragAcceptFiles(handle, False)
        try:
            for path in paths:
                try:
                    output = adjust_file(path)
                except WORKBOOK_ERRORS as error:
                    show_message(handle, f"{path.name}\n{error}", error=True)
                    continue
                if output is not None:
                    show_message(handle, f"保存先\n{output}")
        finally:
            win32gui.DragAcceptFiles(handle, True)
        return 0
    if message == win32con.WM_PAINT:
        context, paint = win32gui.BeginPaint(handle)
        try:
            _, _, right, bottom = win32gui.GetClientRect(handle)
            win32gui.DrawText(
                context, DROP_PROMPT, -1, (16, 16, right - 16, bottom - 16),
                win32con.DT_LEFT | win32con.DT_TOP | win32con.DT_WORDBREAK,
            )
        finally:
            win32gui.EndPaint(handle, paint)
        return 0
    if message == win32con.WM_DESTROY:
        win32gui.PostQuitMessage(0)
        return 0
    return win32gui.DefWindowProc(handle, message, wparam, lparam)


def main() -> None:
    instance = win32api.GetModuleHandle(None)
    window_class = win32gui.WNDCLASS()
    window_class.hInstance = instance
    window_class.lpszClassName = WINDOW_CLASS
    window_class.lpfnWndProc = window_proc
    window_class.hCursor = win32gui.LoadCursor(0, win32con.IDC_ARROW)
    window_class.hbrBackground = win32con.COLOR_WINDOW + 1
    win32gui.RegisterClass(window_class)

    handle = win32gui.CreateWindowEx(
        win32con.WS_EX_ACCEPTFILES,
        WINDOW_CLASS,
        WINDOW_TITLE,
        win32con.WS_OVERLAPPED | win32con.WS_CAPTION | win32con.WS_SYSMENU | win32con.WS_MINIMIZEBOX,
        win32con.CW_USEDEFAULT, win32con.CW_USEDEFAULT, 420, 160,
        0, 0, instance, None,
    )
    win32gui.DragAcceptFiles(handle, True)
    win32gui.ShowWindow(handle, win32con.SW_SHOWNORMAL)
    win32gui.UpdateWindow(handle)
    win32gui.PumpMessages()


if __name__ == "__main__":
    main()
