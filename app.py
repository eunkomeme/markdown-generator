"""
app.py — Excel / CSV → Markdown 변환기 (Flask 웹앱)

실행:  python app.py
주소:  http://127.0.0.1:5000  (브라우저 자동 실행)
종료:  Ctrl+C
"""
import csv
import datetime
import io
import math
import os
import threading
import webbrowser
from flask import Flask, jsonify, render_template, request

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB


# ── 변환 핵심 로직 ─────────────────────────────────────────────────────────────

def _cell(value) -> str:
    """셀 값을 마크다운 테이블에 안전한 문자열로 변환."""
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
    # 마크다운 테이블 구분자·줄바꿈 이스케이프
    text = text.replace("|", "\\|").replace("\n", " ").replace("\r", "")
    return text


def rows_to_md(rows: list, use_header: bool = True) -> str:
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


def _xlsx(stream, use_header):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(stream.read()), read_only=True, data_only=True)
    out = []
    for name in wb.sheetnames:
        rows = _drop_empty([list(r) for r in wb[name].iter_rows(values_only=True)])
        if rows:
            out.append({"name": name, "markdown": rows_to_md(rows, use_header)})
    wb.close()
    return out


def _xls(stream, use_header):
    import xlrd
    wb = xlrd.open_workbook(file_contents=stream.read())
    out = []
    for i in range(wb.nsheets):
        ws = wb.sheet_by_index(i)
        rows = _drop_empty([ws.row_values(r) for r in range(ws.nrows)])
        if rows:
            out.append({"name": ws.name, "markdown": rows_to_md(rows, use_header)})
    return out


def _csv(stream, use_header, encoding):
    content = stream.read().decode(encoding, errors="replace")
    rows = _drop_empty(list(csv.reader(io.StringIO(content))))
    return [{"name": None, "markdown": rows_to_md(rows, use_header)}]


# ── 라우트 ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/convert", methods=["POST"])
def convert():
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify({"error": "파일을 선택해 주세요."}), 400

    use_header = request.form.get("first_row_header", "true").lower() == "true"
    encoding = request.form.get("encoding", "utf-8-sig")
    ext = file.filename.rsplit(".", 1)[-1].lower() if "." in file.filename else ""

    try:
        if ext in ("xlsx", "xlsm"):
            tables = _xlsx(file.stream, use_header)
        elif ext == "xls":
            tables = _xls(file.stream, use_header)
        elif ext == "csv":
            tables = _csv(file.stream, use_header, encoding)
        else:
            return jsonify({"error": ".xlsx / .xls / .csv 파일만 지원합니다."}), 400

        if not tables or all(not t["markdown"] for t in tables):
            return jsonify({"error": "변환할 데이터가 없습니다."}), 400

        return jsonify({"tables": tables})

    except ImportError as e:
        lib = "openpyxl" if "openpyxl" in str(e) else "xlrd"
        return jsonify({"error": f"pip install {lib} 를 먼저 실행해 주세요."}), 500
    except Exception as e:
        return jsonify({"error": f"변환 오류: {e}"}), 500


@app.errorhandler(413)
def too_large(_):
    return jsonify({"error": "파일이 너무 큽니다 (최대 50 MB)."}), 413


# ── 실행 ──────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    url = f"http://127.0.0.1:{port}"

    print("\n" + "=" * 42)
    print("   Excel / CSV → Markdown 변환기")
    print("=" * 42)
    print(f"  주소 : {url}")
    print("  종료 : Ctrl+C")
    print("=" * 42 + "\n")

    def _open():
        import time
        time.sleep(0.9)
        webbrowser.open(url)

    threading.Thread(target=_open, daemon=True).start()
    app.run(host="127.0.0.1", port=port, debug=False)
