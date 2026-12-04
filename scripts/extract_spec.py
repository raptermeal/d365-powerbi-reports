"""D365 리포트 사양 엑셀 -> spec/reports.json

엑셀 구조 (리포트별 시트):
  Report Name | <이름>
  Purpose / (Mục đích)          -> 다음 줄들: 영문 설명, 베트남어 설명
  Filter / (Điều kiện lọc)      -> Field | Description | Chú thích ...
  Result / (Kết quả)            -> 첫 줄 = 결과 컬럼 헤더, 이후 = 샘플 행
  Description / (Mô tả chi tiết) -> Field Name | Description | ...
REPORT_LIST 시트: 카테고리 행(Stt=A, Sheet=카테고리명) 아래에 리포트 행들.
"""
import datetime as dt
import json
import re
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "D365 Report Description Management.xlsx"
OUT = ROOT / "spec" / "reports.json"

# 화면 노출용 영문 매핑 (베트남어/기타 표기 -> 영문)
FILTER_NAME_EN = {
    "từ / đến ngày": "From/To Date",
    "tháng / năm": "Month/Year",
    "nhà vận chuyển": "Carrier",
    "nhân viên": "Employee",
    "nhóm theo": "Group by",
    "mẫu báo cáo": "Report Template",
    "30 ngày": "30 Days",
    "60 ngày": "60 Days",
}


# 결과 컬럼 헤더 영문화 (엑셀 Description 열 + 의미 기준)
HEADER_EN = {
    "Driver’s phone number": "Driver's Phone Number",
    "Nhà máy": "Plant", "Ngày": "Date", "Số phiếu nhập kho": "Receipt Voucher No",
    "Số PO/TO": "PO/TO No", "Số phiếu xuất kho": "Issue Voucher No", "Số SO/TO": "SO/TO No",
    "Tên hàng": "Item Name", "Số lượng (Kg)": "Quantity (Kg)",
    "Nợ trong hạn": "Current", "1-90 ngày": "1-90 Days", "91-120 ngày": "91-120 Days",
    "121-180 ngày": "121-180 Days", "181-360 ngày": "181-360 Days", ">360 ngày": "Over 360 Days",
    "Mã mặt hàng": "Item Number",
    "Tên 20 mặt hàng có doanh thu tiêu thụ lớn nhất của doanh nghiệp": "Top 20 Product Name",
    "Đơn vị tính": "Unit", "Sản phẩm, hàng hóa sản xuất nhập kho": "Produced Qty Received",
    "Sản phẩm, hàng hóa tiêu thụ": "Sold Qty",
    "Phí rớt điểm": "Drop Point Fee", "Phí chờ": "Waiting Fee", "Phí thả": "Unloading Fee",
    "Mã": "Code", "Tên": "Name", "Trạng thái": "Status",
    "Số xe": "Vehicle Plate", "Tài xế": "Driver", "Mã ncc": "Carrier Code", "Tên ncc": "Carrier Name",
    "Tải trọng (Kg)": "Capacity (Kg)", "Hoạt động": "Active", "Hình thức vận chuyển": "Transport Method",
}


def clean(v):
    if v is None:
        return None
    if isinstance(v, str):
        v = re.sub(r"\s+", " ", v).strip()
        return v or None
    return v


def snake(name):
    s = re.sub(r"[^0-9a-zA-Z]+", "_", name).strip("_").lower()
    return s or "col"


def json_value(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    return v


# 샘플값이 모두 비어 있을 때 헤더 단어로 타입 추정
TEXT_WORDS = {"number", "no", "id", "name", "code", "status", "type", "group", "note", "description", "address",
              "by", "user", "account", "voucher", "unit", "uom", "currency", "location", "site", "warehouse", "plate"}
NUM_WORDS = {"qty", "quantity", "amount", "balance", "value", "price", "cost", "weight", "kg", "bag", "rate", "fee",
             "total", "vat", "in", "out", "return", "production", "consumption", "receiving", "transfer",
             "adjustment", "sales", "scrap", "receipt", "issue", "discount", "tax", "mst"}


# 헤더가 이 단어로 끝나면 식별자(텍스트)
ID_WORDS = {"number", "no", "code", "id", "account", "phone", "tel", "batch", "serial", "lot", "barcode", "voucher"}


def infer_type(values, header=""):
    """샘플값으로 컬럼 타입 추론: date / number / text"""
    vals = [v for v in values if v is not None and str(v).strip() != ""]
    if not vals:
        words = set(re.split(r"[^a-z]+", header.lower()))
        if "date" in words:
            return "date"
        if words & TEXT_WORDS:
            return "text"
        return "number" if words & NUM_WORDS else "text"
    if all(isinstance(v, (dt.datetime, dt.date)) or (isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}.*", v))
           for v in vals):
        return "date"
    def is_num(v):
        if isinstance(v, bool):
            return False
        if isinstance(v, (int, float)):
            return True
        return isinstance(v, str) and re.fullmatch(r"-?[\d,]+(\.\d+)?", v.strip()) is not None
    if all(is_num(v) for v in vals):
        # 식별자: 헤더 마지막 단어가 번호/코드/계정 등이면 숫자 모양이어도 텍스트 (합계 대상 아님, 앞자리 0 유지)
        # 예: Bank account number, Main Account, Item Number, Salesman Code, Primary Phone, No.
        last = [w for w in re.split(r"[^a-z]+", header.lower()) if w][-1:]
        if last and last[0] in ID_WORDS:
            return "text"
        if any(isinstance(v, str) and re.fullmatch(r"0\d+", v.strip()) for v in vals):   # 앞자리 0 = 코드
            return "text"
        # 헤더에 'date'가 있고 값이 엑셀 날짜 일련번호 범위(1954~2119년)면 날짜 (예: Pag Approved Date = 46118)
        if "date" in set(re.split(r"[^a-z]+", header.lower())) and all(
                20000 <= float(str(v).replace(",", "")) <= 80000 for v in vals):
            return "date"
        return "number"
    return "text"


def excel_serial_to_date(v):
    """엑셀 날짜 일련번호 -> 'YYYY-MM-DD' (1900 날짜 체계, 기준 1899-12-30)"""
    return (dt.date(1899, 12, 30) + dt.timedelta(days=int(float(str(v).replace(",", ""))))).isoformat()


def parse_sheet(ws):
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    spec = {"title": None, "purpose": None, "filters": [], "columns": [], "samples": []}
    section, header_idx = None, None
    col_desc = {}
    for r in rows:
        cells = [clean(c) for c in r]
        first_i = next((i for i, c in enumerate(cells) if c is not None), None)
        if first_i is None:
            continue
        first = str(cells[first_i])
        low = first.lower()
        if low.startswith("report name"):
            spec["title"] = next((c for c in cells[first_i + 1:] if c), None)
            section = None
            continue
        if low.startswith("purpose"):
            section = "purpose"; continue
        if low.startswith("filter"):
            section = "filter"; continue
        if low.startswith("result"):
            section = "result"; continue
        if low.startswith("description"):
            section = "desc"; continue
        if section == "purpose" and spec["purpose"] is None:
            spec["purpose"] = first
        elif section == "filter":
            if low in ("field", "field name"):
                continue
            spec["filters"].append({"name": FILTER_NAME_EN.get(low, first),
                                    "description": clean(cells[first_i + 1]) if first_i + 1 < len(cells) else None})
        elif section == "result":
            if header_idx is None:
                header_idx = [i for i, c in enumerate(cells) if c is not None]
                spec["columns"] = [{"header": str(cells[i])} for i in header_idx]
            else:
                spec["samples"].append([json_value(r[i]) if i < len(r) else None for i in header_idx])
        elif section == "desc" and low not in ("field name", "field"):
            col_desc[low] = clean(cells[first_i + 1]) if first_i + 1 < len(cells) else None

    # 컬럼 정리: 모델명(snake, 중복 시 번호), 타입, 설명
    seen = {}
    for i, c in enumerate(spec["columns"]):
        c["source_header"] = c["header"]
        c["header"] = HEADER_EN.get(c["header"], c["header"])
        base = snake(c["header"])
        seen[base] = seen.get(base, 0) + 1
        c["name"] = base if seen[base] == 1 else f"{base}_{seen[base]}"
        c["type"] = infer_type([s[i] for s in spec["samples"]], c["header"])
        if c["type"] == "date":  # 숫자로 들어온 엑셀 날짜 샘플은 날짜 문자열로
            for s in spec["samples"]:
                if isinstance(s[i], (int, float)) and not isinstance(s[i], bool):
                    s[i] = excel_serial_to_date(s[i])
        c["description"] = col_desc.get(c["source_header"].lower())
    return spec


def main():
    wb = openpyxl.load_workbook(SRC, data_only=True)
    categories, current = [], None
    for r in wb["REPORT_LIST"].iter_rows(min_row=2, values_only=True):
        stt, sheet, typ, loc, name = (clean(v) for v in r[:5])
        desc = clean(r[6])
        if sheet and not name:  # 카테고리 행
            current = {"code": str(stt), "name": sheet, "reports": []}
            categories.append(current)
            continue
        if not (sheet and name):
            continue
        code = sheet.replace("R_", "")
        s = parse_sheet(wb[sheet]) if sheet in wb.sheetnames else {"filters": [], "columns": [], "samples": []}
        report_name = re.sub(r"^D365\s+", "", name)
        current["reports"].append({
            "sheet": sheet, "code": code, "name": report_name, "type": typ, "location": loc,
            "purpose": desc or s.get("purpose"),
            "filters": s["filters"], "columns": s["columns"], "samples": s["samples"],
            "pending": len(s["columns"]) == 0 or not s["samples"],
        })
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(json.dumps({"source": SRC.name, "categories": categories}, ensure_ascii=False, indent=1),
                   encoding="utf-8")
    n = sum(len(c["reports"]) for c in categories)
    pending = [r["code"] for c in categories for r in c["reports"] if r["pending"]]
    print(f"categories={len(categories)} reports={n} pending={pending} -> {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
