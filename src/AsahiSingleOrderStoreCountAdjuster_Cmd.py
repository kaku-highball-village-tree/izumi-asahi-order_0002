"""Selector用Excelの地区内の各枠で、週全体と曜日別の発注あり店舗数を調整します。"""

import argparse
import os
import random
import re
import sys
import tempfile
import tkinter as tk
from collections import deque
from dataclasses import dataclass, field, replace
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
    updated: list[tuple[Store, Store]] = field(default_factory=list)


@dataclass
class ScheduleEdge:
    destination: int
    reverse_index: int
    capacity: int
    cost: int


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

    locations: dict[str, tuple[str, str]] = {}
    for center, mapped_area, raw_code, name in read_product_store_mapping(mapping_path):
        code = normalize_store_code(raw_code)
        if code in locations:
            raise ValueError(f"店舗対応表で店舗コードが重複しています。店舗コード = {code}")
        locations[code] = (get_step0008_area(center, mapped_area, code), name)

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
        area, _ = locations[code]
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
    for code, (area, name) in locations.items():
        if area not in areas:
            continue
        store = existing.get(code)
        if store is None:
            candidates.append(Store(code, name, area))
        elif not store.has_order:
            candidates.append(store)
    return OrderTable(category, district, stores, candidates)


def store_counts(table: OrderTable) -> dict[str, tuple[int, int]]:
    counts = {}
    for area in table.areas:
        current = sum(store.area == area and store.has_order for store in table.stores)
        available = sum(store.area == area for store in table.candidates)
        counts[area] = (current, current + available)
    return counts


def assign_weekday_orders(
    stores: list[Store], daily_targets: tuple[int, ...], generator: random.Random,
) -> list[set[int]]:
    """店舗を1日以上に割り当て、既存の発注を最も多く残す曜日別の店舗集合を返します。"""
    store_count = len(stores)
    day_count = len(WEEKDAYS)
    first_day = store_count
    first_new_order = first_day + day_count
    source = first_new_order + day_count
    sink = source + 1
    graph: list[list[ScheduleEdge]] = [[] for _ in range(sink + 1)]

    def add_edge(start: int, end: int, capacity: int, cost: int = 0) -> ScheduleEdge:
        edge = ScheduleEdge(end, len(graph[end]), capacity, cost)
        graph[end].append(ScheduleEdge(start, len(graph[start]), 0, -cost))
        graph[start].append(edge)
        return edge

    existing = [
        {index for index, store in enumerate(stores) if day < len(store.quantities) and store.quantities[day]}
        for day in range(day_count)
    ]
    assignments: list[list[tuple[int, ScheduleEdge]]] = [[] for _ in WEEKDAYS]
    for day, target in enumerate(daily_targets):
        add_edge(first_day + day, sink, target)
        # 空き枠への新規発注は既存数量を消さず、空き枠を超える分だけ既存発注を押し出します。
        free_slots = max(0, target - len(existing[day]))
        add_edge(first_new_order + day, first_day + day, free_slots)
        add_edge(first_new_order + day, first_day + day, target - free_slots, 1)
    for index in generator.sample(range(store_count), store_count):
        add_edge(source, index, 1)
        for day in generator.sample(range(day_count), day_count):
            destination = (first_day if index in existing[day] else first_new_order) + day
            assignments[day].append((index, add_edge(index, destination, 1)))

    for _ in stores:
        # 先に割り当てた曜日も変更できるよう、逆向きの辺を含む最小費用経路を探します。
        costs = [float("inf")] * len(graph)
        costs[source] = 0
        previous: dict[int, tuple[int, ScheduleEdge]] = {}
        pending = deque([source])
        queued = {source}
        while pending:
            start = pending.popleft()
            queued.remove(start)
            for edge in graph[start]:
                cost = costs[start] + edge.cost
                end = edge.destination
                if edge.capacity and cost < costs[end]:
                    costs[end] = cost
                    previous[end] = (start, edge)
                    if end not in queued:
                        queued.add(end)
                        pending.append(end)
        if sink not in previous:
            raise ValueError("週全体と曜日別の店舗数を同時に満たせません。")
        end = sink
        while end != source:
            start, edge = previous[end]
            edge.capacity -= 1
            graph[end][edge.reverse_index].capacity += 1
            end = start

    # 各店舗の発注を1日以上確保したあと、残りの曜日枠も既存発注から優先して埋めます。
    schedules: list[set[int]] = []
    for day, target in enumerate(daily_targets):
        scheduled = {index for index, edge in assignments[day] if edge.capacity == 0}
        preferred = sorted(existing[day] - scheduled)
        scheduled.update(generator.sample(preferred, min(len(preferred), target - len(scheduled))))
        remaining = sorted(set(range(store_count)) - scheduled)
        scheduled.update(generator.sample(remaining, target - len(scheduled)))
        schedules.append(scheduled)
    return schedules


def plan_adjustment(
    table: OrderTable, targets: dict[str, int], generator: random.Random,
    daily_targets: dict[str, tuple[int, ...]],
) -> StoreAdjustment:
    added: list[Store] = []
    removed: list[Store] = []
    updated: list[tuple[Store, Store]] = []
    variable = table.category == "不定貫"
    counts = store_counts(table)
    for area, (_, maximum) in counts.items():
        target = targets[area]
        if not 0 <= target <= maximum:
            raise ValueError(f"{AREA_LABELS[area]}は0～{maximum}店舗で指定してください。")
        daily = daily_targets[area]
        if len(daily) != len(WEEKDAYS):
            raise ValueError(f"{AREA_LABELS[area]}は月曜～日曜の7日分を指定してください。")
        for weekday, count in zip(WEEKDAYS, daily):
            if not 0 <= count <= target:
                raise ValueError(f"{AREA_LABELS[area]}の{weekday}曜は0～{target}店舗で指定してください。")
        if sum(daily) < target:
            raise ValueError(f"{AREA_LABELS[area]}の曜日別店舗数の合計は、週全体の{target}店舗以上にしてください。")
    if sum(targets[area] for area in table.areas) == 0:
        raise ValueError("地区全体で1店舗以上の発注あり店舗が必要です。")

    for area, (current, _) in counts.items():
        change = targets[area] - current
        active = [store for store in table.stores if store.area == area and store.has_order]
        if change == 0 and all(
            sum(bool(store.quantities[day]) for store in active) == count
            for day, count in enumerate(daily_targets[area])
        ):
            continue
        new_stores: list[Store] = []
        if change < 0:
            selected = generator.sample(active, -change)
            removed.extend(selected)
            active = [store for store in active if store not in selected]
        elif change > 0:
            available = [store for store in table.candidates if store.area == area]
            new_stores = generator.sample(available, change)
        stores = active + new_stores
        schedules = assign_weekday_orders(stores, daily_targets[area], generator)
        for index, store in enumerate(stores):
            prior = store.quantities or (0,) * len(WEEKDAYS)
            quantities = tuple(
                (prior[day] or get_order_quantity(generator.randrange(10 if variable else 12), variable))
                if index in scheduled else 0
                for day, scheduled in enumerate(schedules)
            )
            if index >= len(active):
                added.append(replace(store, quantities=quantities))
            elif quantities != prior:
                updated.append((store, replace(store, quantities=quantities)))
    return StoreAdjustment(added, removed, updated)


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

    columns = {store.code: column for column, store in enumerate(stores, FIRST_STORE_COLUMN)}
    for before, after in adjustment.updated:
        for row, (prior, quantity) in enumerate(zip(before.quantities, after.quantities), FIRST_DELIVERY_ROW):
            if prior != quantity:
                sheet.cell(row, columns[after.code]).value = quantity if quantity else None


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
    ttk.Label(dialog, text="追加・削除・変更する店舗と、曜日ごとの数量（変更前 → 変更後）を確認してください。").grid(
        row=0, column=0, columnspan=2, sticky="w", padx=12, pady=8,
    )
    headings = ("操作", "枠", "店舗コード", "店舗名", *WEEKDAYS)
    tree = ttk.Treeview(dialog, columns=headings, show="headings", height=12)
    for heading, width in zip(headings, (55, 60, 75, 145, *(78 for _ in WEEKDAYS))):
        tree.heading(heading, text=heading)
        tree.column(heading, anchor="center", width=width)
    scrollbar = ttk.Scrollbar(dialog, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)
    tree.grid(row=1, column=0, sticky="nsew", padx=(12, 0))
    scrollbar.grid(row=1, column=1, sticky="ns", padx=(0, 12))
    no_orders = (0,) * len(WEEKDAYS)
    changes = [
        *(("追加", store, no_orders, store.quantities) for store in adjustment.added),
        *(("削除", store, store.quantities, no_orders) for store in adjustment.removed),
        *(("変更", after, before.quantities, after.quantities) for before, after in adjustment.updated),
    ]
    for label, store, prior, quantities in changes:
        differences = [f"{old or '—'} → {new or '—'}" if old != new else "" for old, new in zip(prior, quantities)]
        tree.insert("", "end", values=(label, AREA_LABELS[store.area], store.code, store.name, *differences))
    if not changes:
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
    ttk.Label(frame, text=f"{table.district}　{table.category}").pack(anchor="w", pady=(0, 8))
    weekly = ttk.LabelFrame(frame, text="週全体の発注あり店舗数", padding=8)
    weekly.pack(fill="x")
    for column, heading in ((0, "枠"), (1, "現在"), (2, "調整後"), (5, "上限")):
        ttk.Label(weekly, text=heading).grid(row=0, column=column, padx=6)
    values: dict[str, tuple[tk.StringVar, ttk.Entry]] = {}
    daily_values: dict[str, list[tuple[tk.StringVar, ttk.Entry]]] = {}
    counts = store_counts(table)
    result = None
    generator = random.Random()

    def add_controls(
        container: ttk.Frame | ttk.LabelFrame, row: int, column: int,
        current: int, maximum: int, weekly_value: tk.StringVar | None = None,
    ) -> tuple[tk.StringVar, ttk.Entry]:
        value = tk.StringVar(root, value=str(current))
        entry = ttk.Entry(container, width=5, textvariable=value, justify="right")
        entry.grid(row=row, column=column)

        def adjust(change: int) -> None:
            try:
                target = int(value.get().strip())
            except ValueError:
                return
            if weekly_value is None:
                value.set(str(min(maximum, max(0, target + change))))
                return
            try:
                limit = min(maximum, int(weekly_value.get().strip()))
            except ValueError:
                limit = maximum
            if (change < 0 and target > 0) or (change > 0 and 0 <= target < limit):
                value.set(str(target + change))

        for offset, (arrow, change) in enumerate((("▲", 1), ("▼", -1)), start=1):
            ttk.Button(
                container, text=arrow, width=3, command=lambda c=change: adjust(c),
            ).grid(row=row, column=column + offset, padx=1)
        return value, entry

    for row, (area, (current, maximum)) in enumerate(counts.items(), start=1):
        ttk.Label(weekly, text=AREA_LABELS[area]).grid(row=row, column=0, sticky="w", padx=6, pady=3)
        ttk.Label(weekly, text=f"{current}店舗").grid(row=row, column=1, padx=6)
        values[area] = add_controls(weekly, row, 2, current, maximum)
        ttk.Label(weekly, text=f"{maximum}店舗").grid(row=row, column=5, padx=6)

    daily = ttk.LabelFrame(frame, text="曜日別の発注あり店舗数", padding=8)
    daily.pack(fill="x", pady=(8, 0))
    total_row = len(WEEKDAYS) + 2
    ttk.Label(daily, text="曜日別合計").grid(row=total_row, column=0, padx=(0, 8), pady=2)

    def display_count(value: tk.StringVar) -> int | None:
        content = value.get().strip()
        if re.fullmatch(r"[0-9０-９]+", content):
            try:
                return int(content)
            except ValueError:
                pass
        return None

    def add_daily_summary(area: str, column: int, current_total: int) -> None:
        total_text = tk.StringVar(root)
        shortage_text = tk.StringVar(root)
        ttk.Label(daily, text=str(current_total)).grid(row=total_row, column=column, padx=4)
        ttk.Label(daily, textvariable=total_text).grid(row=total_row, column=column + 1)
        ttk.Label(daily, textvariable=shortage_text).grid(
            row=total_row + 1, column=column, columnspan=4, pady=(2, 0),
        )
        weekly_value = values[area][0]
        weekday_values = [value for value, _ in daily_values[area]]

        def update_summary(*_args: str) -> None:
            counts_by_day = [display_count(value) for value in weekday_values]
            if any(count is None for count in counts_by_day):
                total_text.set("—")
                shortage_text.set("")
                return
            total = sum(count for count in counts_by_day if count is not None)
            total_text.set(str(total))
            weekly_target = display_count(weekly_value)
            shortage_text.set(
                f"週間目標 {weekly_target}店舗 ／ あと{weekly_target - total}"
                if weekly_target is not None and weekly_target > total else ""
            )

        for value in [weekly_value, *weekday_values]:
            value.trace_add("write", update_summary)
        update_summary()

    for group, (area, (_, maximum)) in enumerate(counts.items()):
        column = 1 + group * 4
        ttk.Label(daily, text=AREA_LABELS[area]).grid(row=0, column=column, columnspan=4)
        ttk.Label(daily, text="現在").grid(row=1, column=column, padx=4)
        ttk.Label(daily, text="調整後").grid(row=1, column=column + 1)
        daily_values[area] = []
        current_total = 0
        for day, weekday in enumerate(WEEKDAYS):
            row = day + 2
            if group == 0:
                ttk.Label(daily, text=f"{weekday}曜").grid(row=row, column=0, padx=(0, 8), pady=2)
            current = sum(
                bool(store.quantities[day]) for store in table.stores if store.area == area
            )
            current_total += current
            ttk.Label(daily, text=str(current)).grid(row=row, column=column, padx=4)
            daily_values[area].append(add_controls(daily, row, column + 1, current, maximum, values[area][0]))
        add_daily_summary(area, column, current_total)

    def read_target(field: tuple[tk.StringVar, ttk.Entry], maximum: int, label: str) -> int | None:
        value, entry = field
        content = value.get().strip()
        if re.fullmatch(r"[0-9０-９]+", content):
            try:
                target = int(content)
            except ValueError:
                target = maximum + 1
            if target <= maximum:
                return target
        messagebox.showerror("店舗数", f"{label}は0～{maximum}店舗で指定してください。", parent=root)
        entry.focus_set()
        return None

    def preview() -> None:
        nonlocal result
        targets: dict[str, int] = {}
        daily_targets: dict[str, tuple[int, ...]] = {}
        for area, field in values.items():
            target = read_target(field, counts[area][1], f"{AREA_LABELS[area]}の週全体")
            if target is None:
                return
            targets[area] = target
            weekdays = []
            for weekday, daily_field in zip(WEEKDAYS, daily_values[area]):
                count = read_target(daily_field, target, f"{AREA_LABELS[area]}の{weekday}曜")
                if count is None:
                    return
                weekdays.append(count)
            daily_targets[area] = tuple(weekdays)
        try:
            adjustment = plan_adjustment(table, targets, generator, daily_targets)
        except ValueError as error:
            messagebox.showerror("店舗数", str(error), parent=root)
            return
        if show_preview(root, adjustment):
            result = adjustment
            root.quit()

    buttons = ttk.Frame(frame, padding=(0, 8, 0, 0))
    buttons.pack()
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
