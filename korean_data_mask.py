"""CSV와 XLSX에서 한국어 개인 식별 정보를 로컬로 가립니다."""
import argparse
import csv
import io
import os
from pathlib import Path
import re
import sys
from collections import Counter
from zipfile import ZipFile

MAX_BYTES = 20 * 1024 * 1024
MAX_CELLS = 500_000
PATTERNS = (
    ("이메일", re.compile(r"(?<![\w.!#$%&'*+/=?^_\x60{|}~-])[\w.!#$%&'*+/=?^_\x60{|}~-]+@(?:[\w-]+\.)+[a-zA-Z]{2,}", re.ASCII)),
    ("주민번호", re.compile(r"(?<!\d)\d{6}[ \t]*-?[ \t]*\d{7}(?!\d)")),
    ("전화", re.compile(
        r"(?<!\d)(?:\+?82[ .-]*(?:\(0\)[ .-]*)?|0)"
        r"(?:1[016789]|2|[3-6][1-5]|70|50[2-8]?|80)[ .-]*"
        r"\d{3,4}[ .-]*\d{4}(?!\d)"
    )),
)


class MaskError(ValueError):
    """원본 값 없이 표시할 수 있는 오류."""


def mask(value, force, counts):
    if value is None or value == "":
        return value
    if force:
        counts["지정열"] += 1
        return "[지정열]"
    if isinstance(value, (int, float)) and 10**7 <= abs(value) < 10**13 and int(value) == value:
        # 엑셀 숫자 셀에서는 전화번호의 첫 0이나 표시 서식이 사라질 수 있다.
        counts["숫자셀"] += 1
        return "[숫자셀]"
    if not isinstance(value, str):
        return value
    for label, pattern in PATTERNS:
        value, n = pattern.subn(f"[{label}]", value)
        counts[label] += n
    return value


def indexes(header, columns):
    names = [str(name).strip() if name is not None else "" for name in header]
    result = set()
    for name in columns:
        if not name or names.count(name) != 1:
            raise MaskError("지정 열이 없거나 중복됩니다. 모든 시트의 첫 행을 확인하세요.")
        result.add(names.index(name))
    return result


def mask_csv(data, columns, counts, encoding):
    for codec in (("utf-8-sig", "cp949") if encoding == "auto" else (encoding,)):
        try:
            text = data.decode(codec)
            break
        except UnicodeDecodeError:
            pass
    else:
        raise MaskError("UTF-8 또는 CP949 파일을 사용하세요.")
    if "\x00" in text:
        raise MaskError("NUL 문자를 발견했습니다. UTF-16 또는 바이너리 파일인지 확인하세요.")
    reader = csv.reader(io.StringIO(text, newline=""), strict=True)
    result = io.StringIO(newline="")
    writer = csv.writer(result)
    width = 0
    try:
        for n, row in enumerate(reader, 1):
            if n == 1:
                width = len(row)
                selected = indexes(row, columns)
            if not width or len(row) != width:
                raise MaskError(f"CSV {reader.line_num}행의 열 수가 다르거나 첫 행이 비어 있습니다.")
            if n * width > MAX_CELLS:
                raise MaskError("셀 수가 제한을 초과했습니다.")
            for i, value in enumerate(row):
                value = mask(value, n > 1 and i in selected, counts)
                if value.lstrip(" \t\r\n\ufeff").startswith(("=", "+", "-", "@")):
                    value = "'" + value
                    counts["수식방지"] += 1
                row[i] = value
            writer.writerow(row)
    except csv.Error:
        raise MaskError(f"CSV {reader.line_num}행 근처의 따옴표와 필드 길이를 확인하세요.") from None
    if not width:
        raise MaskError("CSV가 비어 있습니다.")
    return result.getvalue().encode("utf-8-sig")


def mask_xlsx(data, columns, counts):
    try:
        import openpyxl
        from openpyxl.cell import WriteOnlyCell
    except ImportError:
        raise MaskError("XLSX 처리에는 python -m pip install -r requirements.txt 가 필요합니다.") from None
    if not openpyxl.DEFUSEDXML:
        raise MaskError("defusedxml 설치와 설정을 확인하세요.")
    with ZipFile(io.BytesIO(data)) as archive:
        if sum(item.file_size for item in archive.infolist()) > MAX_BYTES * 2:
            raise MaskError("XLSX 압축 해제 크기가 제한을 초과했습니다.")
    source = openpyxl.load_workbook(io.BytesIO(data), keep_links=False)
    sheets = [sheet for sheet in source.worksheets if sheet.sheet_state == "visible"]
    if not sheets or sum(s.max_row * s.max_column for s in sheets) > MAX_CELLS:
        raise MaskError("보이는 시트가 없거나 셀 수가 제한을 초과했습니다.")
    selections = []
    for sheet in sheets:
        if (any(d.hidden for d in sheet.row_dimensions.values())
                or any(d.hidden for d in sheet.column_dimensions.values())
                or sheet.sheet_format.zeroHeight):
            raise MaskError("숨긴 행 또는 열이 있습니다. 공유할 데이터만 별도 파일로 복사하세요.")
        selections.append(indexes([c.value for c in sheet[1]], columns))
    # 새 엑셀 문서를 만들어 원래 메모, 링크, 시트명, 서식을 복사하지 않는다.
    target = openpyxl.Workbook(write_only=True)
    for number, (sheet, selected) in enumerate(zip(sheets, selections), 1):
        dest = target.create_sheet(f"Sheet{number}")
        for n, row in enumerate(sheet.iter_rows(), 1):
            values = []
            for i, cell in enumerate(row):
                if cell.data_type == "f":
                    value = "[수식]"
                    counts["수식"] += 1
                else:
                    value = mask(cell.value, n > 1 and i in selected, counts)
                output = WriteOnlyCell(dest, value=value)
                if isinstance(value, str):
                    output.data_type = "s"
                values.append(output)
            dest.append(values)
    result = io.BytesIO()
    target.save(result)
    return result.getvalue()


def run(src, dst, columns=(), encoding="auto"):
    ext = src.suffix.lower()
    if ext not in (".csv", ".xlsx") or dst.suffix.lower() != ext:
        raise MaskError("입력과 출력은 같은 형식(.csv 또는 .xlsx)이어야 합니다.")
    if dst.exists() or dst.is_symlink():
        raise MaskError("출력 경로가 이미 있습니다. 새 파일명을 지정하세요.")
    if not src.is_file() or src.stat().st_size > MAX_BYTES:
        raise MaskError("입력이 없거나 20 MiB를 초과했습니다.")
    counts = Counter()
    data = src.read_bytes()
    if ext == ".csv":
        result = mask_csv(data, columns, counts, encoding)
    else:
        if encoding != "auto":
            raise MaskError("--encoding은 CSV 전용입니다.")
        result = mask_xlsx(data, columns, counts)
    # 검사 후 다른 파일이 생겨도 덮어쓸 수 없도록 배타적으로 연다.
    flags = os.O_CREAT | os.O_EXCL | os.O_WRONLY | getattr(os, "O_BINARY", 0)
    with os.fdopen(os.open(dst, flags, 0o600), "wb") as stream:
        stream.write(result)
    return counts


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="원본 CSV 또는 XLSX")
    parser.add_argument("output", type=Path, help="새로 만들 같은 형식의 파일")
    parser.add_argument("--column", action="append", default=[], help="추가로 가릴 열 이름, 반복 가능")
    parser.add_argument("--encoding", choices=("auto", "utf-8-sig", "cp949"), default="auto", help="CSV 입력 인코딩")
    args = parser.parse_args(argv)
    try:
        counts = run(args.source, args.output, [s.strip() for s in args.column], args.encoding)
    except MaskError as exc:
        print(f"오류 · {exc}", file=sys.stderr)
        return 2
    except OSError:
        print("오류 · 경로, 권한, 남은 용량을 확인하세요.", file=sys.stderr)
        return 2
    except Exception:
        # 라이브러리의 오류 메시지에는 셀 원문이나 경로가 포함될 수 있다.
        print("오류 · 파일 형식과 손상 또는 암호화 여부를 확인하세요.", file=sys.stderr)
        return 2
    print("처리 완료 · " + (" / ".join(f"{k} {n}건" for k, n in counts.items() if n) or "치환 없음"))
    print("자동 검출은 누락될 수 있습니다. 공유 전 결과를 직접 검토하세요.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
