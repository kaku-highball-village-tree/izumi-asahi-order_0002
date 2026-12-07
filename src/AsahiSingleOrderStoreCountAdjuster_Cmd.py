"""Selector用Excelの地区内の各枠で、発注あり店舗数を調整します。"""

import argparse
import os
import random
import re
import sys
import tempfile
import tkinter as tk
from dataclasses import dataclass, replace
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import messagebox, ttk
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet

from AsahiSingleOrderTemplateMaker_Cmd import (
    MINIMUM_ORDER_AREA_NAMES,
    ORDER_QUANTITY_MODES,
    SELECTOR_HEADERS,
    STEP0008_DISTRICT_AREAS,
    STORE_DEFINITIONS,
    WEEKDAYS,
    get_default_mapping_file_path,
    get_order_quantity,
    get_step0008_area,
    normalize_step0005_cell,
    read_product_store_mapping,
    validate_step0005_table,
)

FIRST_STORE_COLUMN = len(SELECTOR_HEADERS) + 1
FIRST_DELIVERY_ROW = 3
SELECTOR_SUFFIX = "_Selector用"
AREA_LABELS = {area: label for label, area in MINIMUM_ORDER_AREA_NAMES.items()}
WORKBOOK_ERRORS = (OSError, ValueError, InvalidFileException, BadZipFile, tk.TclError)


@dataclass(frozen=True)
class Store:
    code: str
    name: str
    area: str
    quantities: tuple[Decimal | int | float, ...] = ()

    @property
    def has_order(self) -> bool:
        return any(self.quantities)


@dataclass(frozen=True)
class OrderTable:
    category: str
    district: str
    stores: list[Store]
    candidates: list[Store]

    @property
    def areas(self) -> tuple[str, ...]:
        return STEP0008_DISTRICT_AREAS[self.district]


@dataclass(frozen=True)
class StoreAdjustment:
    added: list[Store]
    removed: list[Store]


def normalize_store_code(value: str) -> str:
    match = re.fullmatch(r"([0-9]+)(?:\.0+)?", value.strip())
    if match is None:
        raise ValueError(f"店舗コードが不正です。店舗コード = {value}")
    return str(int(match[1]))


def read_quantity(value: str, category: str, address: str) -> Decimal:
    if not value.strip():
        return Decimal(0)
    try:
        quantity = Decimal(value.strip())
    except InvalidOperation as error:
        raise ValueError(f"発注数量が数値ではありません。セル = {address}") from error
    if not quantity.is_finite() or quantity < 0:
        raise ValueError(f"発注数量は0以上の有限値で入力してください。セル = {address}")
    integer = quantity.to_integral_value()
    if quantity != integer and (category == "定貫" or abs(quantity - integer) != Decimal("0.5")):
        unit = "整数" if category == "定貫" else "0.5刻み"
        raise ValueError(f"{category}の発注数量は{unit}で入力してください。セル = {address}")
    return quantity


def read_order_table(sheet: Worksheet, mapping_path: Path) -> OrderTable:
    rows = [
        [normalize_step0005_cell(cell.value, index) for index, cell in enumerate(row)]
        for row in sheet.iter_rows()
    ]
    if len(rows) != FIRST_DELIVERY_ROW - 1 + len(WEEKDAYS):
        raise ValueError("Selector用Excelにはヘッダー2行と納品日7行が必要です。")
    category = rows[0][0].strip()
    if category not in ORDER_QUANTITY_MODES.values():
        raise ValueError("A1に「定貫」または「不定貫」を入力してください。")
    rows[0][0] = ""
    validate_step0005_table(rows, "Selector用Excel", SELECTOR_HEADERS)
    if not rows[2][4].strip() or not rows[2][5].strip():
        raise ValueError("E3のAPEX品番とF3の商品名が必要です。")
    try:
        delivery_dates = [datetime.strptime(row[0], "%Y/%m/%d").date() for row in rows[2:]]
    except ValueError as error:
        raise ValueError("納品日を確認してください。") from error
    monday = delivery_dates[0]
    if monday.weekday() != 0 or any(
        day != monday + timedelta(days=index) or rows[index + 2][1].strip() != WEEKDAYS[index]
        for index, day in enumerate(delivery_dates)
    ):
        raise ValueError("納品日は月曜から日曜までの連続した7日間が必要です。")

    locations: dict[str, tuple[str, str | None, str]] = {}
    for center, area, raw_code, name in read_product_store_mapping(mapping_path):
        code = normalize_store_code(raw_code)
        if code in locations:
            raise ValueError(f"店舗対応表で店舗コードが重複しています。店舗コード = {code}")
        locations[code] = (center, area, name)

    stores: list[Store] = []
    seen: set[str] = set()
    for column in range(FIRST_STORE_COLUMN, len(rows[0]) + 1):
        code = normalize_store_code(rows[0][column - 1])
        if code in seen:
            raise ValueError(f"店舗コードが重複しています。店舗コード = {code}")
        seen.add(code)
        name = rows[1][column - 1].strip()
        if not name:
            raise ValueError(f"店舗名が空欄です。店舗コード = {code}")
        if code not in locations:
            raise ValueError(f"店舗対応表に店舗コードがありません。店舗コード = {code}")
        center, mapped_area, _ = locations[code]
        area = get_step0008_area(center, mapped_area, code)
        if area is None:
            raise ValueError(f"店舗の地区を判定できません。店舗コード = {code}")
        quantities = tuple(
            read_quantity(rows[row - 1][column - 1], category, sheet.cell(row, column).coordinate)
            for row in range(FIRST_DELIVERY_ROW, FIRST_DELIVERY_ROW + len(WEEKDAYS))
        )
        stores.append(Store(code, name, area, quantities))
    if not stores:
        raise ValueError("地区判定に必要な店舗列がありません。")
    used_areas = {store.area for store in stores}
    districts = [district for district, areas in STEP0008_DISTRICT_AREAS.items() if used_areas.intersection(areas)]
    if len(districts) != 1:
        raise ValueError("広島地区と九州地区の店舗が混在しています。地区ごとに分けてください。")

    district = districts[0]
    areas = STEP0008_DISTRICT_AREAS[district]
    existing = {store.code: store for store in stores}
    candidates: list[Store] = []
    for code, _ in STORE_DEFINITIONS:
        if code not in locations:
            continue
        if code in existing:
            if not existing[code].has_order:
                candidates.append(existing[code])
            continue
        center, mapped_area, name = locations[code]
        if (center in STEP0008_DISTRICT_AREAS["九州地区"]) != (district == "九州地区"):
            continue
        area = get_step0008_area(center, mapped_area, code)
        if area in areas:
            candidates.append(Store(code, name, area))
    return OrderTable(category, district, stores, candidates)


def store_counts(table: OrderTable) -> dict[str, tuple[int, int]]:
    counts = {}
    for area in table.areas:
        current = sum(store.area == area and store.has_order for store in table.stores)
        available = sum(store.area == area for store in table.candidates)
        counts[area] = (current, current + available)
    return counts


def plan_adjustment(table: OrderTable, targets: dict[str, int], generator: random.Random) -> StoreAdjustment:
    added: list[Store] = []
    removed: list[Store] = []
    variable = table.category == "不定貫"
    counts = store_counts(table)
    for area, (_, maximum) in counts.items():
        target = targets[area]
        if not 0 <= target <= maximum:
            raise ValueError(f"{AREA_LABELS[area]}は0～{maximum}店舗で指定してください。")
    if sum(targets[area] for area in table.areas) == 0:
        raise ValueError("地区全体で1店舗以上の発注あり店舗が必要です。")

    for area, (current, _) in counts.items():
        change = targets[area] - current
        if change < 0:
            active = [store for store in table.stores if store.area == area and store.has_order]
            removed.extend(generator.sample(active, -change))
        elif change > 0:
            available = [store for store in table.candidates if store.area == area]
            for store in generator.sample(available, change):
                # 1～127を均等に選ぶと、7日を独立に抽選して全て0なら引き直す場合と同じ分布になります。
                days = generator.randrange(1, 1 << len(WEEKDAYS))
                quantities = tuple(
                    get_order_quantity(generator.randrange(10 if variable else 12), variable)
                    if days & (1 << day) else 0
                    for day in range(len(WEEKDAYS))
                )
                added.append(replace(store, quantities=quantities))
    return StoreAdjustment(added, removed)


def apply_adjustment(sheet: Worksheet, table: OrderTable, adjustment: StoreAdjustment) -> None:
    stores = table.stores.copy()
    removed_codes = {store.code for store in adjustment.removed}
    for index in reversed(range(len(stores))):
        if stores[index].code in removed_codes:
            sheet.delete_cols(FIRST_STORE_COLUMN + index)
            del stores[index]

    for store in adjustment.added:
        existing_index = next((index for index, other in enumerate(stores) if other.code == store.code), None)
        if existing_index is None:
            area_indices = [index for index, other in enumerate(stores) if other.area == store.area]
            if area_indices:
                index = area_indices[-1] + 1
            else:
                area_order = table.areas.index(store.area)
                index = next(
                    (i for i, other in enumerate(stores) if table.areas.index(other.area) > area_order),
                    len(stores),
                )
            column = FIRST_STORE_COLUMN + index
            sheet.insert_cols(column)
            code_cell = sheet.cell(1, column, store.code)
            code_cell.number_format = "@"
            name_cell = sheet.cell(2, column, store.name)
            name_cell.data_type = "s"
            stores.insert(index, store)
        else:
            column = FIRST_STORE_COLUMN + existing_index
        for row, quantity in enumerate(store.quantities, start=FIRST_DELIVERY_ROW):
            sheet.cell(row, column).value = quantity if quantity else None


def next_output_path(path: Path) -> Path:
    stem = re.sub(rf"{re.escape(SELECTOR_SUFFIX)}(?:_[0-9]+)?$", "", path.stem)
    if stem != path.stem:
        stem = re.sub(r"_[0-9]{4,}$", "", stem)
    pattern = re.compile(rf"{re.escape(stem)}_([0-9]{{4,}}){re.escape(SELECTOR_SUFFIX)}\.xlsx", re.IGNORECASE)
    number = max(
        (int(match[1]) for entry in path.parent.iterdir() if (match := pattern.fullmatch(entry.name))),
        default=0,
    ) + 1
    return path.with_name(f"{stem}_{number:04d}{SELECTOR_SUFFIX}.xlsx")


def save_adjusted_workbook(workbook: Workbook, source_path: Path) -> Path:
    descriptor, name = tempfile.mkstemp(prefix="selector_adjuster_", suffix=".xlsx", dir=source_path.parent)
    os.close(descriptor)
    temporary_path = Path(name)
    try:
        workbook.save(temporary_path)
        while True:
            output_path = next_output_path(source_path)
            try:
                with output_path.open("xb"):
                    pass
                break
            except FileExistsError:
                continue
        try:
            os.replace(temporary_path, output_path)
        except OSError:
            output_path.unlink(missing_ok=True)
            raise
        return output_path
    finally:
        temporary_path.unlink(missing_ok=True)


def show_preview(parent: tk.Tk, adjustment: StoreAdjustment) -> bool:
    dialog = tk.Toplevel(parent)
    dialog.title("変更内容の確認")
    dialog.transient(parent)
    dialog.columnconfigure(0, weight=1)
    dialog.rowconfigure(1, weight=1)
    ttk.Label(dialog, text="追加・削除する店舗と曜日別の数量を確認してください。").grid(
        row=0, column=0, columnspan=2, sticky="w", padx=12, pady=8,
    )
    headings = ("操作", "枠", "店舗コード", "店舗名", *WEEKDAYS)
    tree = ttk.Treeview(dialog, columns=headings, show="headings", height=12)
    for heading, width in zip(headings, (55, 60, 75, 145, *(43 for _ in WEEKDAYS))):
        tree.heading(heading, text=heading)
        tree.column(heading, anchor="center", width=width)
    scrollbar = ttk.Scrollbar(dialog, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)
    tree.grid(row=1, column=0, sticky="nsew", padx=(12, 0))
    scrollbar.grid(row=1, column=1, sticky="ns", padx=(0, 12))
    if adjustment.added or adjustment.removed:
        for label, stores in (("追加", adjustment.added), ("削除", adjustment.removed)):
            for store in stores:
                quantities = [str(quantity) if quantity else "" for quantity in store.quantities]
                tree.insert("", "end", values=(label, AREA_LABELS[store.area], store.code, store.name, *quantities))
    else:
        tree.insert("", "end", values=("変更なし",))

    confirmed = False

    def confirm() -> None:
        nonlocal confirmed
        confirmed = True
        dialog.destroy()

    buttons = ttk.Frame(dialog, padding=8)
    buttons.grid(row=2, column=0, columnspan=2)
    ttk.Button(buttons, text="戻る", command=dialog.destroy).pack(side=tk.LEFT, padx=4)
    save_button = ttk.Button(buttons, text="保存", command=confirm)
    save_button.pack(side=tk.LEFT, padx=4)
    dialog.bind("<Escape>", lambda _event: dialog.destroy())
    dialog.update_idletasks()
    dialog.grab_set()
    save_button.focus_set()
    parent.wait_window(dialog)
    return confirmed


def select_adjustment(table: OrderTable) -> StoreAdjustment | None:
    root = tk.Tk()
    root.title("Selector用Excelの店舗数調整")
    root.resizable(False, False)
    frame = ttk.Frame(root, padding=12)
    frame.pack()
    ttk.Label(frame, text=f"{table.district}　{table.category}").grid(row=0, columnspan=6, sticky="w", pady=(0, 8))
    for column, heading in ((0, "枠"), (1, "現在"), (2, "調整後"), (5, "上限")):
        ttk.Label(frame, text=heading).grid(row=1, column=column, padx=6)
    values: dict[str, tuple[tk.StringVar, ttk.Entry]] = {}
    counts = store_counts(table)
    result = None
    generator = random.Random()

    def adjust(area: str, change: int) -> None:
        value, _ = values[area]
        try:
            target = int(value.get().strip())
        except ValueError:
            return
        value.set(str(min(counts[area][1], max(0, target + change))))

    for row, (area, (current, maximum)) in enumerate(counts.items(), start=2):
        ttk.Label(frame, text=AREA_LABELS[area]).grid(row=row, column=0, sticky="w", padx=6, pady=3)
        ttk.Label(frame, text=f"{current}店舗").grid(row=row, column=1, padx=6)
        value = tk.StringVar(root, value=str(current))
        entry = ttk.Entry(frame, width=5, textvariable=value, justify="right")
        entry.grid(row=row, column=2)
        values[area] = (value, entry)
        for column, (arrow, change) in enumerate((("▲", 1), ("▼", -1)), start=3):
            ttk.Button(
                frame, text=arrow, width=3, command=lambda a=area, c=change: adjust(a, c),
            ).grid(row=row, column=column, padx=1)
        ttk.Label(frame, text=f"{maximum}店舗").grid(row=row, column=5, padx=6)

    def preview() -> None:
        nonlocal result
        targets: dict[str, int] = {}
        for area, (value, entry) in values.items():
            text = value.get().strip()
            maximum = counts[area][1]
            if not re.fullmatch(r"[0-9０-９]+", text) or int(text) > maximum:
                messagebox.showerror("店舗数", f"{AREA_LABELS[area]}は0～{maximum}店舗で指定してください。", parent=root)
                entry.focus_set()
                return
            targets[area] = int(text)
        try:
            adjustment = plan_adjustment(table, targets, generator)
        except ValueError as error:
            messagebox.showerror("店舗数", str(error), parent=root)
            return
        if show_preview(root, adjustment):
            result = adjustment
            root.quit()

    buttons = ttk.Frame(frame, padding=(0, 8, 0, 0))
    buttons.grid(columnspan=6)
    ttk.Button(buttons, text="キャンセル", command=root.quit).pack(side=tk.LEFT, padx=4)
    ttk.Button(buttons, text="確認", command=preview).pack(side=tk.LEFT, padx=4)
    root.protocol("WM_DELETE_WINDOW", root.quit)
    root.bind("<Escape>", lambda _event: root.quit())
    root.lift()
    root.attributes("-topmost", True)
    root.update_idletasks()
    root.attributes("-topmost", False)
    try:
        root.mainloop()
    finally:
        root.destroy()
    return result


def adjust_file(input_path: Path, mapping_path: Path | None = None) -> Path | None:
    input_path = input_path.expanduser().resolve()
    if input_path.suffix.lower() != ".xlsx" or not input_path.is_file():
        raise ValueError(f"入力にはSelector用Excel（.xlsx）を指定してください。\n{input_path}")
    workbook = load_workbook(input_path)
    try:
        if len(workbook.worksheets) != 1:
            raise ValueError("入力Excelのワークシートは1枚にしてください。")
        sheet = workbook.active
        table = read_order_table(sheet, mapping_path or get_default_mapping_file_path())
        adjustment = select_adjustment(table)
        if adjustment is None:
            return None
        apply_adjustment(sheet, table, adjustment)
        return save_adjusted_workbook(workbook, input_path)
    finally:
        workbook.close()


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Selector用Excelのパス")
    parser.add_argument("--mapping-file", type=Path, help="配送センター・店舗対応表のパス")
    arguments = parser.parse_args()
    try:
        output = adjust_file(arguments.input, arguments.mapping_file)
    except WORKBOOK_ERRORS as error:
        print(f"エラー: {error}", file=sys.stderr)
        return 1
    print(f"保存先: {output}" if output is not None else "キャンセルしました。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
