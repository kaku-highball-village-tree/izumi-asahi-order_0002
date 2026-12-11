"""Windowsの受付ウィンドウに対応表をドロップして、地区別の追加件数を指定します。"""

import sys
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

import win32api
import win32con
import win32gui

from AsahiOrderAreaStoreMappingAddTestStores_Cmd import (
    DEFAULT_COUNT,
    DISTRICTS,
    MAPPING_FILE_NAME,
    MAX_DISTRICT_COUNT,
    MAX_TOTAL_COUNT,
    add_test_stores,
    parse_count,
    validate_counts,
    validate_input_path,
)


WINDOW_TITLE = "テスト店舗入り対応表の作成"
WINDOW_CLASS = "AsahiOrderAreaStoreMappingAddTestStoresDnd"
DROP_PROMPT = f"{MAPPING_FILE_NAME} をここにドラッグ＆ドロップしてください。"


def configure_window(root: tk.Tk, source: Path) -> None:
    form = ttk.Frame(root, padding=16)
    form.grid(sticky="nsew")
    ttk.Label(form, text=source.name).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))
    fields = []
    total_text = tk.StringVar(master=root)
    error_text = tk.StringVar(master=root)

    def refresh(*_args: str) -> None:
        counts = []
        errors = []
        for area, value, down, up in fields:
            try:
                count = parse_count(value.get(), area)
            except ValueError as error:
                errors.append(str(error))
                down.state(["disabled"])
                up.state(["disabled"])
            else:
                counts.append(count)
                down.state(["disabled" if count == 0 else "!disabled"])
                up.state(["disabled" if count == MAX_DISTRICT_COUNT else "!disabled"])
        if not errors:
            try:
                validate_counts(counts)
            except ValueError as error:
                errors.append(str(error))
        total = f"{sum(counts)}件" if len(counts) == len(DISTRICTS) else "—"
        total_text.set(f"追加予定 {total}（上限 {MAX_TOTAL_COUNT}件）")
        error_text.set("\n".join(errors))
        create_button.state(["disabled" if errors else "!disabled"])

    def change_count(area: str, value: tk.StringVar, step: int) -> None:
        value.set(str(parse_count(value.get(), area) + step))

    def create() -> None:
        try:
            counts = [parse_count(value.get(), area) for area, value, _, _ in fields]
            output = add_test_stores(source, counts)
        except (OSError, ValueError) as error:
            messagebox.showerror(WINDOW_TITLE, str(error), parent=root)
            return
        messagebox.showinfo(WINDOW_TITLE, f"追加件数 {sum(counts)}件\n保存先 {output.resolve()}", parent=root)
        root.quit()

    for row, (_, _, area, _) in enumerate(DISTRICTS, start=1):
        value = tk.StringVar(master=root, value=str(DEFAULT_COUNT))
        ttk.Label(form, text=area).grid(row=row, column=0, sticky="w", padx=(0, 12))
        down = ttk.Button(
            form, text="▼", width=3,
            command=lambda area=area, value=value: change_count(area, value, -1),
        )
        down.grid(row=row, column=1, pady=2)
        ttk.Entry(form, textvariable=value, width=5, justify="right").grid(row=row, column=2)
        up = ttk.Button(
            form, text="▲", width=3,
            command=lambda area=area, value=value: change_count(area, value, 1),
        )
        up.grid(row=row, column=3, pady=2)
        fields.append((area, value, down, up))

    summary_row = len(DISTRICTS) + 1
    ttk.Label(form, textvariable=total_text).grid(
        row=summary_row, column=0, columnspan=4, sticky="w", pady=(8, 0),
    )
    ttk.Label(form, textvariable=error_text, foreground="#a12622", wraplength=360).grid(
        row=summary_row + 1, column=0, columnspan=4, sticky="w",
    )
    create_button = ttk.Button(form, text="作成", command=create)
    create_button.grid(row=summary_row + 2, column=0, columnspan=4, sticky="e", pady=(8, 0))
    for _, value, _, _ in fields:
        value.trace_add("write", refresh)
    refresh()


def open_count_window(source: Path) -> None:
    root = tk.Tk()
    try:
        root.withdraw()
        root.title(WINDOW_TITLE)
        root.protocol("WM_DELETE_WINDOW", root.quit)
        configure_window(root, source)
        root.deiconify()
        root.mainloop()
    finally:
        root.destroy()


def window_proc(handle: int, message: int, wparam: int, lparam: int) -> int:
    if message == win32con.WM_DROPFILES:
        try:
            count = win32api.DragQueryFile(wparam, -1)
            source = Path(win32api.DragQueryFile(wparam, 0)) if count == 1 else None
        finally:
            win32api.DragFinish(wparam)

        win32gui.DragAcceptFiles(handle, False)
        try:
            if source is None:
                raise ValueError(f"{MAPPING_FILE_NAME} を1ファイルだけドロップしてください。")
            validate_input_path(source)
            win32gui.EnableWindow(handle, False)
            try:
                open_count_window(source)
            finally:
                win32gui.EnableWindow(handle, True)
        except (OSError, ValueError, tk.TclError) as error:
            win32gui.MessageBox(handle, str(error), WINDOW_TITLE, win32con.MB_OK | win32con.MB_ICONERROR)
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


def main() -> int:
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
        win32con.CW_USEDEFAULT, win32con.CW_USEDEFAULT, 480, 150,
        0, 0, instance, None,
    )
    win32gui.DragAcceptFiles(handle, True)
    win32gui.ShowWindow(handle, win32con.SW_SHOWNORMAL)
    win32gui.UpdateWindow(handle)
    win32gui.PumpMessages()
    return 0


if __name__ == "__main__":
    sys.exit(main())
