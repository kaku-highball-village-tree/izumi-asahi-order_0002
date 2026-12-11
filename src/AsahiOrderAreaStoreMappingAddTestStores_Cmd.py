"""対応表のコピーに、指定件数のテスト店舗を追加します。"""

import argparse
import csv
import io
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile


MAPPING_FILE_NAME = "AsahiOrderAreaStoreMapping_対応表.txt"
OUTPUT_FOLDER_NAME = "テスト用"
HEADERS = ("配送センター名", "エリア名", "店舗コード", "店舗略称")
DEFAULT_COUNT = 1
MAX_DISTRICT_COUNT = 20
FIRST_TEST_CODE = 901
LAST_TEST_CODE = 999
MAX_TOTAL_COUNT = LAST_TEST_CODE - FIRST_TEST_CODE + 1

# CLIオプション、配送センター名、エリア名、店舗略称の接頭辞
DISTRICTS = (
    ("kyushu", "九州センター", "九州センター", "テスト九州店"),
    ("kumamoto", "熊本チルドセンター", "熊本チルドセンター", "テスト熊本店"),
    ("kitakyushu", "北九州チルドセンター", "北九州チルドセンター", "テスト北九州店"),
    ("hiroshima", "広島センター", "広島", "テスト広島店"),
    ("okayama", "広島センター(岡山・四国転送分)", "岡山", "テスト岡山店"),
    ("shikoku", "広島センター(岡山・四国転送分)", "四国", "テスト四国店"),
)


def validate_input_path(source: Path) -> None:
    if source.name != MAPPING_FILE_NAME:
        raise ValueError(f"入力ファイル名は {MAPPING_FILE_NAME} にしてください。")
    if not source.is_file():
        raise ValueError(f"入力ファイルが見つかりません。\n{source}")


def parse_count(value: str, area: str) -> int:
    value = value.strip()
    if value.isdecimal():
        try:
            count = int(value)
        except ValueError:
            pass
        else:
            if count <= MAX_DISTRICT_COUNT:
                return count
    raise ValueError(f"{area}の追加件数は0〜{MAX_DISTRICT_COUNT}件の整数で指定してください。")


def validate_counts(counts: list[int]) -> None:
    if len(counts) != len(DISTRICTS):
        raise ValueError("6地区の追加件数を指定してください。")
    for (_, _, area, _), count in zip(DISTRICTS, counts):
        if type(count) is not int or not 0 <= count <= MAX_DISTRICT_COUNT:
            raise ValueError(f"{area}の追加件数は0〜{MAX_DISTRICT_COUNT}件の整数で指定してください。")
    total = sum(counts)
    if total > MAX_TOTAL_COUNT:
        raise ValueError(f"追加件数の合計は{MAX_TOTAL_COUNT}件までです。現在は{total}件です。")


def decode_mapping(original: bytes) -> tuple[str, str]:
    """本文を読み取り、追記に使う文字コードを返します。元のBOMはバイト列側に残します。"""
    try:
        return original.decode("utf-8-sig"), "utf-8"
    except UnicodeDecodeError:
        try:
            return original.decode("cp932"), "cp932"
        except UnicodeDecodeError as error:
            raise ValueError("対応表の文字コードを判定できません。") from error


def read_store_codes(contents: str) -> set[int]:
    rows = csv.reader(io.StringIO(contents, newline=""), delimiter="\t", strict=True)
    codes: set[int] = set()
    try:
        headers = next((row for row in rows if any(cell.strip() for cell in row)), [])
        if tuple(cell.strip() for cell in headers) != HEADERS:
            raise ValueError("対応表のヘッダーが仕様どおりの4列ではありません。")
        for row in rows:
            if not any(cell.strip() for cell in row):
                continue
            if len(row) != len(HEADERS):
                raise ValueError(f"対応表の{rows.line_num}行目が4列ではありません。")
            code_text = row[2].strip()
            if not code_text.isdecimal():
                raise ValueError(f"対応表の{rows.line_num}行目の店舗コードが整数ではありません。")
            code = int(code_text)
            if code in codes:
                raise ValueError(f"店舗コードが重複しています。コード {code}")
            codes.add(code)
    except csv.Error as error:
        raise ValueError(f"対応表の{rows.line_num}行目付近のTSV形式が不正です。") from error
    return codes


def add_test_stores(source: Path, counts: list[int]) -> Path:
    """元ファイルを保持し、検証済みのテスト用対応表を同名で保存します。"""
    validate_input_path(source)
    validate_counts(counts)
    original = source.read_bytes()
    contents, encoding = decode_mapping(original)
    existing_codes = read_store_codes(contents)

    code = FIRST_TEST_CODE
    added_rows = []
    for (_, center, area, name), count in zip(DISTRICTS, counts):
        for number in range(1, count + 1):
            if code in existing_codes:
                raise ValueError(f"店舗コードが重複しています。コード {code}")
            added_rows.append(f"{center}\t{area}\t{code}\t{name}{number:02d}")
            code += 1

    output = source.parent / OUTPUT_FOLDER_NAME / MAPPING_FILE_NAME
    if output.resolve() == source.resolve():
        raise ValueError("出力先が元の対応表を指しています。")

    data = original
    if added_rows:
        match = re.search(r"\r\n|\n|\r", contents)
        newline = match.group() if match else "\n"
        separator = "" if contents.endswith(("\r", "\n")) else newline
        data += (separator + newline.join(added_rows) + newline).encode(encoding)

    output.parent.mkdir(exist_ok=True)
    temporary_path = None
    try:
        with NamedTemporaryFile(dir=output.parent, delete=False) as temporary:
            temporary_path = Path(temporary.name)
            temporary.write(data)
        os.replace(temporary_path, output)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)

    return output


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="元の対応表のパス")
    for option, _, area, _ in DISTRICTS:
        parser.add_argument(
            f"--{option}", default=str(DEFAULT_COUNT), metavar="件数",
            help=f"{area}の追加件数（0〜{MAX_DISTRICT_COUNT}、初期値 {DEFAULT_COUNT}）",
        )
    args = parser.parse_args()
    try:
        counts = [parse_count(getattr(args, option), area) for option, _, area, _ in DISTRICTS]
        output = add_test_stores(args.source, counts)
    except (OSError, ValueError) as error:
        parser.error(str(error))
    print(f"追加件数 {sum(counts)}件\n保存先 {output.resolve()}")


if __name__ == "__main__":
    main()
