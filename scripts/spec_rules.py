"""사양(엑셀 Filter 필드) -> 화면 필터 / 모델 관계 결정 규칙. build_model.py, build_report.py 공용.

필터 종류:
  period   From/To 날짜 -> Start Date / End Date 슬라이서 (2칸, 기본 = 이번 달). 리포트당 1개
  between  두 번째 From/To 날짜 -> 해당 날짜 컬럼 Between 슬라이서 (2칸)
  before   단일 기준일 (Balance Date, As on ...) -> 기준 날짜 컬럼 Before 슬라이서
  datepart Month / Year -> dim_date 드롭다운 (기준 날짜 컬럼과 관계 필요)
  dim      Legal / Site / Warehouse / Item / Customer / Vendor -> 공용 차원 드롭다운 (관계 필요)
  fact     그 외: 결과 컬럼에 같은 이름이 있으면 그 컬럼 드롭다운
옵션성 항목(Report Template, Summary, Group by ...)과 매칭 안 되는 항목은 제외. 최대 8칸.
"""
import re


# 조회기간 프리셋 (순서 = 드롭다운 순서, 첫 번째 = 기본값). 조건은 DAX (_y = 전일, _m1 = 당월 1일, _lm1/_lm_end = 전월)
PERIOD_PRESETS = [
    ("This month (to yesterday)", "dim_date[date] >= _m1 && dim_date[date] <= _y"),
    ("Yesterday", "dim_date[date] = _y"),
    ("Last 7 days", "dim_date[date] >= _y - 6 && dim_date[date] <= _y"),
    ("Last month", "dim_date[date] >= _lm1 && dim_date[date] <= _lm_end"),
    ("This year (to yesterday)", "dim_date[date] >= DATE ( YEAR ( _y ), 1, 1 ) && dim_date[date] <= _y"),
    ("All dates (to yesterday)", "dim_date[date] <= _y"),
]
CUSTOM_PRESET = PERIOD_PRESETS[-1][0]   # Custom 버튼 = 이 프리셋 + Date range 입력 (build_report._period_cells)

MAX_CELLS = 8  # 필터 최대 칸 수

DIM_TABLE = {"legal": "dim_legal_entity", "site": "dim_site", "warehouse": "dim_warehouse", "item": "dim_item",
             "customer": "dim_customer", "vendor": "dim_vendor"}
DIM_KEY = {"legal": "legal", "site": "site", "warehouse": "warehouse", "item": "item_number",
           "customer": "customer_account", "vendor": "vendor_account"}

# 필터명(정규화) -> (차원, 차원 컬럼, 화면 라벨)
DIM_FILTERS = {
    "legal": ("legal", "legal", "Legal"), "company": ("legal", "legal", "Company"),
    "siteid": ("site", "site", "Site"), "site": ("site", "site", "Site"), "fromsiteid": ("site", "site", "From Site"),
    "sitegroup": ("site", "site_group", "Site Group"),
    "warehouse": ("warehouse", "warehouse", "Warehouse"), "fromwarehouse": ("warehouse", "warehouse", "From Warehouse"),
    "itemgroup": ("item", "item_group", "Item Group"), "itemid": ("item", "item_number", "Item"),
    "itemnumber": ("item", "item_number", "Item"),
    "customergroup": ("customer", "customer_group", "Customer Group"),
    "customerid": ("customer", "customer_account", "Customer"), "customeraccount": ("customer", "customer_account", "Customer"),
    "customername": ("customer", "customer_name", "Customer Name"),
    "vendorgroup": ("vendor", "vendor_group", "Vendor Group"), "vendor": ("vendor", "vendor_account", "Vendor"),
    "vendorid": ("vendor", "vendor_account", "Vendor"), "vendoraccount": ("vendor", "vendor_account", "Vendor"),
    "vendorname": ("vendor", "vendor_name", "Vendor Name"),
}
SKIP = re.compile(r"^(reporttemplate|summary|groupby.*|reporttype|agingperiod|include.*|negativebalance|exclude.*|"
                  r"criteriaaccount|\d+days|financialdimensionset|realtion|topitem|todate)$")
SINGLE_DATE = {"balancedate", "agingasdate", "ason"}


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower())


def is_date_filter(n):
    return ("fromto" in n or n in ("fromdate", "from", "transfromdate") or n.endswith("fromdate")
            or n in SINGLE_DATE or n in ("month", "year", "monthyear"))


def required_context(report):
    """엑셀 필터가 요구하는 차원/날짜 -> (차원 집합, 날짜 필요 여부).
    결과 컬럼에 키가 없으면 샘플 데이터 생성 시 '기술 컬럼'(표에는 안 보임)으로 추가됨"""
    dims, need_date = set(), False
    for f in report["filters"]:
        n = norm(f["name"])
        if SKIP.match(n):
            continue
        if n in DIM_FILTERS:
            dims.add(DIM_FILTERS[n][0])
        if is_date_filter(n):
            need_date = True
    return dims, need_date


def export_params(report, fact):
    """화면 필터 -> Paginated Report 매개변수 정의 (RDL 생성 + Export URL 측정값 공용).
    type: date / text(여러 값은 '|'로 연결), op: >= / <= / in, source: URL에 넣을 값의 출처"""
    plan, _, _ = plan_filters(report, fact)
    ent, params, used = fact["entity"], [], {"StartDate", "EndDate"}

    def pname(label):
        base = re.sub(r"[^A-Za-z0-9]", "", label.title()) or "Param"
        if base[0].isdigit():
            base = "P" + base
        name, i = base, 2
        while name in used:
            name, i = f"{base}{i}", i + 1
        used.add(name)
        return name

    for f in plan:
        k = f["kind"]
        if k == "period":
            params += [{"name": "StartDate", "type": "date", "op": ">=", "table": "dim_date", "column": "date",
                        "source": "period_start", "label": "Start Date"},
                       {"name": "EndDate", "type": "date", "op": "<=", "table": "dim_date", "column": "date",
                        "source": "period_end", "label": "End Date"}]
        elif k == "between":
            n = pname(f["label"])
            params += [{"name": n + "From", "type": "date", "op": ">=", "table": ent, "column": f["column"],
                        "source": "min", "label": f["label"] + " From"},
                       {"name": n + "To", "type": "date", "op": "<=", "table": ent, "column": f["column"],
                        "source": "max", "label": f["label"] + " To"}]
        elif k == "before":
            params.append({"name": pname(f["label"]), "type": "date", "op": "<=", "table": ent,
                           "column": f["column"], "source": "max", "label": f["label"]})
        else:
            table = {"datepart": "dim_date", "dim": f.get("table"), "fact": ent}[k]
            params.append({"name": pname(f["label"]), "type": "text", "op": "in", "table": table,
                           "column": f["column"], "source": "values", "label": f["label"]})
    return params


def column_ref(fact, c):
    """결과 컬럼의 (테이블, 컬럼): 차원 속성이면 차원 테이블, 아니면 사실 테이블"""
    if c.get("from_dim"):
        return DIM_TABLE[c["dim"]], c["attr"]
    return fact["entity"], c["name"]


BALANCE = re.compile(r"^(opening|closing|balance)_")


def balance_measures(code, fact, primary):
    """잔액 컬럼 -> 측정값 {컬럼명: (측정값명, MIN|MAX)}. 잔액은 날짜끼리 더하면 안 됨 (반가산):
    opening_* = 기간 첫날 값, closing_*/balance_* = 마지막 날 값. 기준 날짜(primary)가 없으면 없음"""
    if not primary:
        return {}
    return {c["name"]: (f"{c['name']}_{code.lower()}", "MIN" if c["name"].startswith("opening_") else "MAX")
            for c in fact["columns"]
            if c["kind"] == "number" and not c.get("from_dim") and not c["technical"] and BALANCE.match(c["name"])}


def dim_links(fact):
    """사실 테이블의 차원 관계: {차원: 키 컬럼명} (차원 키 속성을 가진 첫 컬럼)"""
    links = {}
    for c in fact["columns"]:
        if c.get("dim") and c.get("attr") == DIM_KEY[c["dim"]] and c["dim"] not in links:
            links[c["dim"]] = c["name"]
    return links


def date_columns(fact):
    return [c for c in fact["columns"] if c["kind"] == "date"]


def match_date_column(filter_name, fact, used):
    """기간 필터명 키워드로 날짜 컬럼 선택 (created/expected/requested/po ...), 없으면 첫 날짜 컬럼"""
    dates = [c for c in date_columns(fact) if c["name"] not in used]
    if not dates:
        return None
    n = filter_name.lower()
    for kw in ("created", "expected", "requested", "po", "invoice", "posting", "trans"):
        if kw in n:
            hit = next((c for c in dates if kw in c["header"].lower()), None)
            if hit:
                return hit
    return dates[0]


def match_fact_column(filter_name, fact):
    f = norm(filter_name)
    cands = {f, f.removesuffix("id"), f.replace("id", "number"), f + "number", f.replace("num", "number")}
    return next((c for c in fact["columns"] if norm(c["header"]) in cands and c["kind"] != "date"), None)


def plan_filters(report, fact):
    """-> (filters, primary_date_column, skipped)"""
    links = dim_links(fact)
    out, skipped, used_dates = [], [], set()
    primary = None
    cells = 0
    names = [f["name"] for f in report["filters"]]
    for name in names:
        n = norm(name)
        item = None
        if SKIP.match(n):
            skipped.append(name); continue
        if "fromto" in n or n in ("fromdate", "from") or n.endswith("fromdate"):
            col = match_date_column(name, fact, used_dates)
            if col:
                used_dates.add(col["name"])
                if primary is None:
                    primary = col["name"]
                    item = {"kind": "period", "column": col["name"], "label": name, "cells": 2}
                else:
                    item = {"kind": "between", "column": col["name"], "label": col["header"], "cells": 2}
        elif n in SINGLE_DATE:
            col = match_date_column(name, fact, used_dates)
            if col:
                used_dates.add(col["name"])
                primary = primary or col["name"]
                item = {"kind": "before", "column": col["name"], "label": name, "cells": 1}
        elif n in ("month", "year", "monthyear"):
            if n == "monthyear":
                for part, label in (("year", "Year"), ("month_name", "Month")):
                    out.append({"kind": "datepart", "column": part, "label": label, "cells": 1})
                    cells += 1
                continue
            item = {"kind": "datepart", "column": "month_name" if n == "month" else "year",
                    "label": name.title(), "cells": 1}
        elif n in DIM_FILTERS and DIM_FILTERS[n][0] in links:
            dim, col, label = DIM_FILTERS[n]
            item = {"kind": "dim", "table": DIM_TABLE[dim], "column": col, "label": label, "cells": 1}
        else:
            col = match_fact_column(name, fact)
            if col and col.get("from_dim"):   # 차원 속성 -> 차원 테이블 컬럼
                item = {"kind": "dim", "table": DIM_TABLE[col["dim"]], "column": col["attr"],
                        "label": col["header"], "cells": 1}
            elif col:
                item = {"kind": "fact", "column": col["name"], "label": col["header"], "cells": 1}
        if item is None:
            skipped.append(name); continue
        if cells + item["cells"] > MAX_CELLS:
            skipped.append(name); continue
        out.append(item)
        cells += item["cells"]
    if primary is None and date_columns(fact):
        primary = date_columns(fact)[0]["name"]
    # 기준 날짜 컬럼이 없으면 Month/Year 필터는 쓸 수 없음
    if primary is None:
        for f in [f for f in out if f["kind"] == "datepart"]:
            out.remove(f); skipped.append(f["label"])
    # 같은 필드 중복 제거 (예: CustomerID + Customer Account)
    seen, uniq = set(), []
    for f in out:
        key = (f["kind"], f.get("table"), f["column"])
        if key in seen:
            skipped.append(f["label"]); continue
        seen.add(key); uniq.append(f)
    return uniq, primary, skipped
