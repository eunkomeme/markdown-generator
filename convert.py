#!/usr/bin/env python3
"""
convert.py — Excel / CSV → Markdown 변환 CLI 도구

사용법:
  python convert.py data.xlsx
  python convert.py data.xlsx -o output.md
  python convert.py data.csv --encoding cp949
  python convert.py report.xlsx --sheet "매출현황"
  python convert.py data.xlsx --no-header
"""
import argparse
import csv
import datetime
import io
import math
import sys
from pathlib import Path


# ── 변환 핵심 로직 ─────────────────────────────────────────────────────────────

def _cell(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float):
        try:
            if math.isnan(value) or math.isinf(value):
                text = str(value)
            elif value == int(value):
                text = str(int(value))
            else:
                text = str(value)
        except (OverflowError, ValueError):
            text = str(value)
    else:
        text = str(value)
    text = text.strip()
    text = text.replace("|", "\\|").replace("\n", " ").replace("\r", "")
    return text


def rows_to_md(rows, use_header=True) -> str:
    if not rows:
        return ""
    rows = [[_cell(c) for c in r] for r in rows]
    n = max(len(r) for r in rows)
    rows = [r + [""] * (n - len(r)) for r in rows]
    widths = [max(max(len(r[i]) for r in rows), 3) for i in range(n)]

    def fmt(row):
        return "|" + "|".join(f" {row[i].ljust(widths[i])} " for i in range(n)) + "|"

    sep = "|" + "|".join("-" * (w + 2) for w in widths) + "|"

    if use_header:
        return "\n".join([fmt(rows[0]), sep] + [fmt(r) for r in rows[1:]])
    auto_hdr = [f"Col{i+1}" for i in range(n)]
    return "\n".join([fmt(auto_hdr), sep] + [fmt(r) for r in rows])


def _drop_empty(rows):
    return [r for r in rows if any(v is not None and str(v).strip() for v in r)]


def convert_file(path, use_header, encoding, sheet=None):
    ext = path.suffix.lower()

    if ext in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError:
            sys.exit("오류: pip install openpyxl 을 먼저 실행해 주세요.")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = [sheet] if sheet and sheet in wb.sheetnames else wb.sheetnames
        if sheet and sheet not in wb.sheetnames:
            sys.exit(f'오류: 시트 "{sheet}"를 찾을 수 없습니다.\n사용 가능한 시트: {", ".join(wb.sheetnames)}')
        results = []
        for name in names:
            rows = _drop_empty([list(r) for r in wb[name].iter_rows(values_only=True)])
            if rows:
                results.append((name, rows_to_md(rows, use_header)))
        wb.close()
        return results

    elif ext == ".xls":
        try:
            import xlrd
        except ImportError:
            sys.exit("오류: pip install xlrd 을 먼저 실행해 주세요.")
        wb = xlrd.open_workbook(str(path))
        sheet_names = wb.sheet_names()
        if sheet:
            if sheet not in sheet_names:
                sys.exit(f'오류: 시트 "{sheet}"를 찾을 수 없습니다.\n사용 가능한 시트: {", ".join(sheet_names)}')
            indices = [sheet_names.index(sheet)]
        else:
            indices = range(wb.nsheets)
        results = []
        for i in indices:
            ws = wb.sheet_by_index(i)
            rows = _drop_empty([ws.row_values(r) for r in range(ws.nrows)])
            if rows:
                results.append((ws.name, rows_to_md(rows, use_header)))
        return results

    elif ext == ".csv":
        content = path.read_text(encoding=encoding, errors="replace")
        rows = _drop_empty(list(csv.reader(io.StringIO(content))))
        return [(None, rows_to_md(rows, use_header))]

    else:
        sys.exit(f"오류: 지원하지 않는 파일 형식입니다 ({ext}).\n지원 형식: .xlsx, .xls, .csv")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Excel / CSV 파일을 Markdown 테이블로 변환합니다.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
예시:
  python convert.py data.xlsx                        # 화면 출력
  python convert.py data.xlsx -o output.md           # 파일 저장
  python convert.py data.csv --encoding cp949        # 한글 CSV
  python convert.py report.xlsx --sheet "매출현황"   # 특정 시트
  python convert.py data.xlsx --no-header            # 헤더 없음
        """,
    )
    parser.add_argument("input", help="변환할 파일 경로 (.xlsx, .xls, .csv)")
    parser.add_argument("-o", "--output", help="저장할 .md 파일 경로 (없으면 화면 출력)")
    parser.add_argument("--no-header", action="store_true", help="첫 번째 행을 헤더로 사용하지 않음")
    parser.add_argument("--encoding", default="utf-8-sig",
                        metavar="ENC",
                        help="CSV 파일 인코딩 (기본: utf-8-sig, 한글: cp949)")
    parser.add_argument("--sheet", metavar="NAME", help="변환할 시트 이름 (xlsx 전용, 기본: 전체)")

    args = parser.parse_args()
    path = Path(args.input)

    if not path.exists():
        sys.exit(f"오류: 파일을 찾을 수 없습니다: {path}")

    results = convert_file(
        path=path,
        use_header=not args.no_header,
        encoding=args.encoding,
        sheet=args.sheet,
    )

    if not results:
        sys.exit("변환할 데이터가 없습니다.")

    parts = []
    for name, md in results:
        parts.append(f"## {name}\n\n{md}" if name else md)
    output = "\n\n".join(parts)

    if args.output:
        out = Path(args.output)
        out.write_text(output, encoding="utf-8")
        rows = output.count("\n") + 1
        print(f"저장 완료: {out}  ({rows}줄, {len(output):,} 바이트)")
    else:
        print(output)


if __name__ == "__main__":
    main()
