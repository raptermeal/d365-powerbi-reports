"""spec/reports.json -> data/<entity>.csv (Databricks 테이블 흉내: 엔티티당 파일 1개, 파일명 = 테이블명)

스타 스키마 (공용 차원 + 리포트별 사실 테이블):
  dim_legal_entity, dim_site, dim_warehouse, dim_item, dim_customer, dim_vendor, dim_date
  fact_<code>_<report>  (리포트 1개 = 사실 테이블 1개, 컬럼 = 엑셀 Result 컬럼)

샘플값 규칙 (화면에 노출되므로 모두 영문/ASCII):
  - 차원 키/속성 컬럼(동의어 매핑) -> 행마다 고른 차원 레코드에서 일관되게 채움
  - 날짜 -> 2017-01-01 ~ 오늘. 거래 리포트는 월 30~55행 밀도 유지 (기본 조회기간 = 이번 달에도 데이터가 보이도록)
  - 숫자 -> 엑셀 샘플값 크기 기준 랜덤 (없으면 헤더 키워드 기준)
  - 그 외 텍스트 -> 엑셀 샘플값이 ASCII면 재사용, 아니면 "<헤더> 001" 형태
seed 고정이라 재실행해도 동일.
"""
import csv
import datetime as dt
import json
import random
import re
from pathlib import Path

from spec_rules import DIM_KEY, required_context

ROOT = Path(__file__).resolve().parent.parent
SPEC = ROOT / "spec" / "reports.json"
OUT = ROOT / "data"
TODAY = dt.date(2026, 11, 28)        # 샘플 데이터 기준일 (기본 조회기간 = 이 달)
DATA_START = dt.date(2017, 1, 1)
DIM_DATE_RANGE = (dt.date(2017, 1, 1), dt.date(2026, 12, 31))
BASE_SPAN_DAYS = 331                 # 행 수 기준 기간 (예전 2026-01-01 ~ 11-28): 기간이 늘면 행 수도 비례
MASTER_REPORTS = {"MD01", "MD02", "MD03", "MD04", "MD05", "FA01", "FA03", "GL04", "GC03", "GC04", "PC03", "AR11", "AR12"}

rng = random.Random(42)
ASCII = re.compile(r"^[\x20-\x7e]+$")


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower())


def is_ascii(v):
    return v is not None and isinstance(v, str) and v.strip() != "" and ASCII.match(v.strip()) is not None


# ---------------------------------------------------------------------
# 공용 차원
# ---------------------------------------------------------------------
LEGALS = [("dhv", "De Heus Vietnam"), ("dgd", "De Heus Genetics"), ("gcn", "Green Chicken Nutrition"),
          ("dbd", "De Heus Binh Dinh")]
SITES = [("DBD", "Binh Dinh Plant", "dbd", "Feed Mill"), ("DHN", "Ha Nam Plant", "dhv", "Feed Mill"),
         ("DLA", "Long An Plant", "dhv", "Feed Mill"), ("DTN", "Tay Ninh Plant", "dhv", "Premix"),
         ("GGC", "Genetics Center", "dgd", "Farm"), ("GCN", "Green Chicken Processing", "gcn", "Processing"),
         ("GVA", "Green Chicken Distribution", "gcn", "Distribution")]
ITEM_GROUPS = {
    "FG": ["Gilt Feed 45kg+", "Gestation Sow Feed", "Lactation Sow Feed", "Piglet Starter", "Grower Pig Feed",
           "Finisher Pig Feed", "Layer Feed", "Broiler Starter", "Broiler Finisher", "Duck Feed", "Shrimp Feed",
           "Fish Feed 3mm"],
    "FG-CP": ["Chicken Breast Fillet 2kg", "Chicken Quarter Leg 10kg", "Whole Chicken Fresh", "Chicken Wings 5kg",
              "Chicken Drumstick 5kg", "Chicken Thigh Boneless 2kg"],
    "RM": ["Corn Import Grade A", "Soybean Meal 46%", "Barley", "Wheat Bran", "Rice Bran", "Fish Meal 60%",
           "Limestone Powder", "DCP 18%", "Salt", "Soybean Oil", "Lysine HCl", "DL-Methionine"],
    "PKG": ["PP Bag 25kg", "PP Bag 40kg", "Carton Box 10kg", "Vacuum Bag 2kg", "Label Roll"],
    "MED": ["Duroc Boar Semen", "Landrace Boar Semen", "Vitamin Premix A", "Vaccine PRRS", "Antibiotic Feed Additive"],
}
UNITS = {"FG": "Kg", "FG-CP": "Kg", "RM": "Kg", "PKG": "Pcs", "MED": "Dose"}
CUSTOMER_GROUPS = ["Farm", "Dealer", "Retail", "Key Account", "Export", "Intercompany"]
CUSTOMER_NAMES = ["Sunrise Farm", "Green Valley Agri", "Mekong Livestock", "Hanoi Fresh Foods", "Saigon Food Mart",
                  "Blue Ocean Aqua", "Golden Field Trading", "Red River Feed Store", "Highland Pig Farm",
                  "Central Poultry", "Pearl Kitchen", "Lotus Retail", "Harbor Seafood", "Delta Agri Supply",
                  "Phoenix Restaurants", "Evergreen Market", "Silver Lake Farm", "Northern Feed Dealer",
                  "Coastal Shrimp Co", "Bamboo Grocery"]
VENDOR_GROUPS = ["Raw Material", "Packaging", "Logistics", "Services", "Medicine", "Intercompany"]
VENDOR_NAMES = ["Global Grain Trading", "Pacific Soy Supply", "Asia Pack Industries", "Fast Freight Logistics",
                "VetCare Pharma", "Prime Mineral Co", "Ocean Fish Meal", "Saigon Transport", "Bright Label Print",
                "Agri Machinery Services", "Delta Corn Export", "Sunshine Oils"]
USERS = ["anna.nguyen", "brian.tran", "chris.le", "diana.pham", "eric.vo", "fiona.hoang", "george.do", "hana.bui"]
STATUS_DEFAULT = ["Open", "Posted", "Completed", "Invoiced", "Cancelled"]


def build_dims():
    dims = {}
    dims["dim_legal_entity"] = [{"legal": c, "legal_name": n} for c, n in LEGALS]
    dims["dim_site"] = [{"site": s, "site_name": n, "legal": l, "site_group": g} for s, n, l, g in SITES]
    dims["dim_warehouse"] = [{"warehouse": f"{s}{i}", "warehouse_name": f"{n} WH{i}", "site": s}
                             for s, n, _, _ in SITES for i in (0, 1)]
    items, k = [], 0
    for grp, names in ITEM_GROUPS.items():
        for name in names:
            k += 1
            items.append({"item_number": f"{grp.split('-')[0]}{k:04d}", "item_name": name, "product_name": name,
                          "search_name": name.split()[0].upper() + f"-{k:03d}", "item_group": grp,
                          "unit": UNITS[grp]})
    dims["dim_item"] = items
    dims["dim_customer"] = [{"customer_account": f"FO{100 + i:06d}", "customer_name": f"{n} Co., Ltd",
                             "customer_group": CUSTOMER_GROUPS[i % len(CUSTOMER_GROUPS)]}
                            for i, n in enumerate(CUSTOMER_NAMES)]
    dims["dim_vendor"] = [{"vendor_account": f"VDH{i + 1:03d}", "vendor_name": f"{n} Ltd",
                           "vendor_group": VENDOR_GROUPS[i % len(VENDOR_GROUPS)]}
                          for i, n in enumerate(VENDOR_NAMES)]
    d0, d1 = DIM_DATE_RANGE
    days = [d0 + dt.timedelta(n) for n in range((d1 - d0).days + 1)]
    dims["dim_date"] = [{"date": d.isoformat(), "year": d.year, "quarter": f"Q{(d.month - 1) // 3 + 1}",
                         "month_no": d.month, "month_name": d.strftime("%b"), "year_month": d.strftime("%Y-%m")}
                        for d in days]
    return dims


# 결과 컬럼 헤더(정규화) -> (차원, 속성). 키 컬럼은 관계(relationship)에 사용
DIM_COLUMNS = {
    "legal": ("legal", "legal"), "legalentity": ("legal", "legal"),
    "site": ("site", "site"), "siteid": ("site", "site"), "fromsite": ("site", "site"), "fromsiteid": ("site", "site"),
    "sitegroup": ("site", "site_group"), "plant": ("site", "site_name"),
    "warehouse": ("warehouse", "warehouse"), "fromwarehouse": ("warehouse", "warehouse"),
    "itemnumber": ("item", "item_number"), "itemcode": ("item", "item_number"), "itemid": ("item", "item_number"),
    "itemname": ("item", "item_name"), "productname": ("item", "product_name"), "searchname": ("item", "search_name"),
    "top20productname": ("item", "product_name"), "itemgroup": ("item", "item_group"),
    "uom": ("item", "unit"), "unit": ("item", "unit"), "inventoryunit": ("item", "unit"),
    "customercode": ("customer", "customer_account"), "customeraccount": ("customer", "customer_account"),
    "customerid": ("customer", "customer_account"), "customer": ("customer", "customer_account"),
    "customername": ("customer", "customer_name"), "customergroup": ("customer", "customer_group"),
    "vendorcode": ("vendor", "vendor_account"), "vendoraccount": ("vendor", "vendor_account"),
    "vendorid": ("vendor", "vendor_account"), "vendor": ("vendor", "vendor_account"),
    "vendorname": ("vendor", "vendor_name"), "vendorgroup": ("vendor", "vendor_group"),
}
def column_role(col, report):
    """컬럼 역할: ('dim', 차원, 속성) / ('date',) / ('number',) / ('text',)"""
    n = norm(col["header"])
    if n == "company":  # Company 필터가 있으면 법인, 아니면 거래처 회사명
        has_company_filter = any(norm(f["name"]) == "company" for f in report["filters"])
        return ("dim", "legal", "legal") if has_company_filter else ("dim", "customer", "customer_name")
    if n in DIM_COLUMNS:
        return ("dim",) + DIM_COLUMNS[n]
    if col["type"] == "date" or (n.endswith("date") and col["type"] == "text"):
        return ("date",)
    if col["type"] == "number":
        return ("number",)
    return ("text",)


# ---------------------------------------------------------------------
# 값 생성기
# ---------------------------------------------------------------------
NUM_HINTS = [("rate", (0.5, 1.5)), ("percent", (0, 100)), ("%", (0, 100)), ("day", (0, 120)),
             ("qty", (10, 5000)), ("quantity", (10, 5000)), ("kg", (10, 5000)), ("weight", (100, 30000)),
             ("bag", (1, 400)), ("price", (5000, 80000)), ("amount", (1e5, 5e8)), ("value", (1e5, 5e8)),
             ("balance", (1e5, 9e8)), ("cost", (1e5, 3e8)), ("fee", (1e4, 5e6))]
NO_SUM_HINTS = {"rate", "price", "percent", "percentage", "referenceid", "day", "days", "year", "month", "no", "level", "line", "capacity"}


def number_spec(col, samples):
    vals = []
    for v in samples:
        try:
            vals.append(float(str(v).replace(",", "").strip()))
        except (TypeError, ValueError):
            pass
    is_int = bool(vals) and all(float(v).is_integer() for v in vals)
    if vals and max(abs(v) for v in vals) > 0:
        m = max(abs(v) for v in vals)
        neg = all(v <= 0 for v in vals)
        lo, hi = (-2 * m, 0) if neg else (0, 2 * m)
    else:
        h = col["header"].lower()
        lo, hi = next((r for k, r in NUM_HINTS if k in h), (1, 1000))
        is_int = hi > 1000
    return lo, hi, is_int


def summable(header):
    """표 합계에 더해도 되는 숫자인지 (단가·환율·비율·일수 등은 제외)"""
    h = header.lower()
    return "%" not in h and not (set(re.split(r"[^a-z]+", h)) & NO_SUM_HINTS)


DOC_HINTS = ("number", "no", "id", "voucher", "invoice", "order", "journal", "receipt", "lot", "batch", "plate", "code")


def text_generator(col, samples, report_code):
    """텍스트 컬럼 값 생성 함수 반환"""
    h = col["header"]
    hl = h.lower()
    ascii_samples = sorted({v.strip() for v in samples if is_ascii(v)})
    words = set(re.split(r"[^a-z]+", hl))
    if "status" in words:
        pool = ascii_samples or STATUS_DEFAULT
        return lambda i: rng.choice(pool)
    if "currency" in words:
        return lambda i: "VND"
    if words & {"user", "by", "worker", "requester", "employee", "driver", "sales", "approver"}:
        return lambda i: rng.choice(USERS)
    if words & set(DOC_HINTS):
        sample = next((s for s in ascii_samples if re.search(r"\d", s)), None)
        if sample:  # 엑셀 샘플의 번호 패턴 유지 (끝 숫자만 증가)
            m = re.search(r"(\d+)(\D*)$", sample)
            head, digits, tail = sample[:m.start(1)], m.group(1), m.group(2)
            base = int(digits)
            return lambda i: f"{head}{base + i:0{len(digits)}d}{tail}"
        prefix = re.sub(r"[^A-Z]", "", h.title())[:3] or "DOC"
        return lambda i: f"{report_code}-{prefix}-{i + 1:06d}"
    if ascii_samples:
        return lambda i: rng.choice(ascii_samples)
    label = re.sub(r"[^A-Za-z0-9 /()&.-]", "", h).strip() or "Value"
    return lambda i: f"{label} {rng.randint(1, 12):03d}"


def pick_context(dims, report_code):
    """행 하나에 쓸 차원 레코드 묶음 (법인-사이트-창고 일관성 유지)"""
    site = rng.choice(dims["dim_site"])
    return {
        "legal": next(l for l in dims["dim_legal_entity"] if l["legal"] == site["legal"]),
        "site": site,
        "warehouse": rng.choice([w for w in dims["dim_warehouse"] if w["site"] == site["site"]]),
        "item": rng.choice(dims["dim_item"]),
        "customer": rng.choice(dims["dim_customer"]),
        "vendor": rng.choice(dims["dim_vendor"]),
    }


def technical_columns(report, roles):
    """필터에 필요하거나 차원 속성 컬럼이 있는데 결과 컬럼에 없는 차원 키/날짜 -> 기술 컬럼 추가 (표에는 표시 안 함)
    (차원 속성은 사실 테이블에 저장하지 않고 키 관계로 차원에서 가져오므로 키가 반드시 있어야 함)"""
    need_dims, need_date = required_context(report)
    need_dims = set(need_dims) | {r[1] for r in roles if r[0] == "dim" and r[2] != DIM_KEY[r[1]]}
    present = {r[1] for r in roles if r[0] == "dim" and r[2] == DIM_KEY[r[1]]}
    names = {c["name"] for c in report["columns"]}
    extra = []
    for d in sorted(need_dims - present):
        key = DIM_KEY[d]
        name = key if key not in names else f"{key}_key"
        extra.append(({"header": key, "name": name, "type": "text", "technical": True}, ("dim", d, key)))
    if need_date and not any(r[0] == "date" for r in roles):
        name = "posting_date" if "posting_date" not in names else "posting_date_key"
        extra.append(({"header": "Posting Date", "name": name, "type": "date", "technical": True}, ("date",)))
    return extra


def build_fact(report, dims):
    roles = [column_role(c, report) for c in report["columns"]]
    extra = technical_columns(report, roles)
    cols = report["columns"] + [c for c, _ in extra]
    roles += [r for _, r in extra]
    samples = [[s[i] for s in report["samples"]] for i in range(len(report["columns"]))] + [[] for _ in extra]
    gens, meta, seen_attrs = [], [], set()
    for c, role, smp in zip(cols, roles, samples):
        if role[0] == "number":
            lo, hi, is_int = number_spec(c, smp)
            gens.append(("number", lo, hi, is_int))
            meta.append({"kind": "number", "int": is_int, "summable": summable(c["header"])})
        elif role[0] == "text":
            gens.append(("text", text_generator(c, smp, report["code"])))
            meta.append({"kind": "text"})
        elif role[0] == "date":
            gens.append(("date",))
            meta.append({"kind": "date"})
        else:
            gens.append(role)
            # from_dim: 차원 속성 -> 사실 테이블(CSV/모델)엔 없고 차원 테이블 컬럼을 사용
            # 같은 차원 속성이 여러 번 나오면(예: AP04 Item Name x3) 첫 번째만 차원에서, 나머지는 사실 테이블에 저장
            # (반복 컬럼은 다른 품목일 수 있고, 표 하나에 같은 차원 컬럼을 두 번 넣을 수 없음)
            attr_key = (role[1], role[2])
            from_dim = role[2] != DIM_KEY[role[1]] and attr_key not in seen_attrs
            seen_attrs.add(attr_key)
            meta.append({"kind": "text", "dim": role[1], "attr": role[2], "from_dim": from_dim})
    for c, m in zip(cols, meta):
        m["technical"] = bool(c.get("technical"))
    span = (TODAY - DATA_START).days
    n_rows = (rng.randint(60, 120) if report["code"] in MASTER_REPORTS
              else rng.randint(350, 600) * span // BASE_SPAN_DAYS)   # 거래: 월 밀도 유지
    rows = []
    for i in range(n_rows):
        ctx = pick_context(dims, report["code"])
        base_date = DATA_START + dt.timedelta(rng.randint(0, span))
        row, first_date = [], True
        for g in gens:
            if g[0] == "dim":
                row.append(ctx[g[1]][g[2]])
            elif g[0] == "date":
                d = base_date if first_date else base_date + dt.timedelta(rng.randint(-3, 30))
                d = min(max(d, DIM_DATE_RANGE[0]), DIM_DATE_RANGE[1])   # 날짜 차원 범위 안으로
                first_date = False
                row.append(d.isoformat())
            elif g[0] == "number":
                _, lo, hi, is_int = g
                v = rng.uniform(lo, hi)
                row.append(int(round(v)) if is_int else round(v, 2))
            else:
                row.append(g[1](i))
        rows.append(row)
    return cols, rows, meta


def entity_name(report):
    slug = re.sub(r"[^a-z0-9]+", "_", report["name"].lower()).strip("_")
    return f"fact_{report['code'].lower()}_{slug}"[:60].rstrip("_")


def write_csv(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def main():
    spec = json.loads(SPEC.read_text(encoding="utf-8"))
    OUT.mkdir(exist_ok=True)
    for old in OUT.glob("*.csv"):  # 이전 데이터(판매 데모 등) 정리
        old.unlink()
    dims = build_dims()
    for name, recs in dims.items():
        write_csv(OUT / f"{name}.csv", list(recs[0].keys()), [list(r.values()) for r in recs])
    catalog = {"dims": {n: list(r[0].keys()) for n, r in dims.items()}, "facts": {}}
    for cat in spec["categories"]:
        for rep in cat["reports"]:
            if rep["pending"]:
                continue
            cols, rows, meta = build_fact(rep, dims)
            ent = entity_name(rep)
            keep = [i for i, m in enumerate(meta) if not m.get("from_dim")]   # 차원 속성 컬럼 제외
            write_csv(OUT / f"{ent}.csv", [cols[i]["name"] for i in keep], [[r[i] for i in keep] for r in rows])
            catalog["facts"][rep["code"]] = {"entity": ent, "rows": len(rows), "columns": [
                {**{"name": c["name"], "header": c["header"]}, **m} for c, m in zip(cols, meta)]}
    (ROOT / "spec" / "catalog.json").write_text(json.dumps(catalog, ensure_ascii=False, indent=1), encoding="utf-8")
    total = sum(f["rows"] for f in catalog["facts"].values())
    print(f"dims={len(dims)} facts={len(catalog['facts'])} fact_rows={total:,} -> data/")


if __name__ == "__main__":
    main()
