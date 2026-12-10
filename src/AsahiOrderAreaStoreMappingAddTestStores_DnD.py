"""ドロップ時に受け取った対応表について、地区別の追加件数を指定します。"""

import sys
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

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
        root.destroy()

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


def main() -> int:
    root = tk.Tk()
    root.withdraw()
    root.title(WINDOW_TITLE)
    try:
        if len(sys.argv) != 2:
            raise ValueError(f"このPythonファイルに {MAPPING_FILE_NAME} を1ファイルだけドロップしてください。")
        source = Path(sys.argv[1])
        validate_input_path(source)
    except (OSError, ValueError) as error:
        messagebox.showerror(WINDOW_TITLE, str(error), parent=root)
        root.destroy()
        return 1

    configure_window(root, source)
    root.deiconify()
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
