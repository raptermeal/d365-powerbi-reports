"""생성물 검증: python scripts/validate.py
  - CSV <-> TMDL 컬럼 일치, 사실 테이블 차원 키 무결성(관계)
  - 리포트 필드 참조 <-> 모델, 페이지 이동/책갈피 링크
  - 화면 노출 텍스트에 한글/베트남어 없음, 배치 범위, 필터 칸 수
"""
import csv
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEF_M = ROOT / "SalesDashboard.SemanticModel/definition"
DEF_R = ROOT / "SalesDashboard.Report/definition"
LOCAL_SCRIPT = re.compile(r"[À-ɏḀ-ỿ가-힣]")  # 베트남어(라틴 확장) + 한글
problems = []


def check(cond, msg):
    if not cond:
        problems.append(msg)


# --- 모델 ---
model = {}
for f in (DEF_M / "tables").glob("*.tmdl"):
    t = f.read_text(encoding="utf-8")
    tbl = re.search(r"^table (\S+)", t, re.M).group(1)
    names = [m.strip("'") for m in re.findall(r"^\t(?:column|measure) ('[^']+'|\S+)", t, re.M)]
    model[tbl] = set(names)
    csv_path = ROOT / "data" / f"{tbl}.csv"
    if csv_path.exists():
        header = next(csv.reader(open(csv_path, encoding="utf-8")))
        cols = [m.strip("'") for m in re.findall(r"^\tcolumn ('[^']+'|\S+)", t, re.M)]  # 측정값 제외
        check(header == cols, f"CSV/TMDL column mismatch: {tbl}")

rels = re.findall(r"fromColumn: (\S+)\.'([^']+)'\s+toColumn: (\S+)\.'([^']+)'",
                  (DEF_M / "relationships.tmdl").read_text(encoding="utf-8"))
for ft, fc, dt_, dc in rels:
    def values(table, column):
        with open(ROOT / "data" / f"{table}.csv", encoding="utf-8") as fh:
            return {r[column] for r in csv.DictReader(fh)}
    if (ROOT / "data" / f"{dt_}.csv").exists() and (ROOT / "data" / f"{ft}.csv").exists():   # 계산 테이블은 CSV 없음
        missing = values(ft, fc) - values(dt_, dc) - {""}
        check(not missing, f"orphan keys {ft}.{fc} -> {dt_}: {sorted(missing)[:3]}")
    check(fc in model.get(ft, ()) and dc in model.get(dt_, ()), f"relationship column missing: {ft}.{fc}")

data_local = [f.name for f in (ROOT / "data").glob("*.csv") if LOCAL_SCRIPT.search(f.read_text(encoding="utf-8"))]
check(not data_local, f"non-English data values: {data_local}")

# --- 리포트 ---
pages_meta = json.loads((DEF_R / "pages/pages.json").read_text(encoding="utf-8"))
pages = set(pages_meta["pageOrder"])
bm_meta = json.loads((DEF_R / "bookmarks/bookmarks.json").read_text(encoding="utf-8"))
bookmarks = {i["name"] for i in bm_meta["items"]}
nav, bm_used, n_json = set(), set(), 0
for f in (ROOT / "SalesDashboard.Report").rglob("*.json"):
    txt = f.read_text(encoding="utf-8")
    json.loads(txt)
    n_json += 1
    for m in re.finditer(r'"Entity": "([^"]+)"\s*\}\s*\},\s*"Property": "([^"]+)"', txt):
        check(m.group(2) in model.get(m.group(1), ()), f"unknown field {m.group(1)}.{m.group(2)} in {f.parent.name}")
    refs = re.findall(r'"queryRef": "([^"]+)"', txt)
    check(len(refs) == len(set(refs)), f"duplicate queryRef in {f.parent.name}: {sorted({r for r in refs if refs.count(r) > 1})}")
    nav |= set(re.findall(r'"navigationSection": \{\s*"expr": \{\s*"Literal": \{\s*"Value": "\'([^\']+)\'"', txt))
    bm_used |= set(re.findall(r'"bookmark": \{\s*"expr": \{\s*"Literal": \{\s*"Value": "\'([^\']+)\'"', txt))
    check(not LOCAL_SCRIPT.search(txt), f"Korean/Vietnamese text in {f.relative_to(ROOT)}")
check(nav <= pages, f"navigation to missing pages: {nav - pages}")
check(bm_used == bookmarks, f"bookmark mismatch: unused={bookmarks - bm_used} broken={bm_used - bookmarks}")

for page in pages_meta["pageOrder"]:
    pj = json.loads((DEF_R / f"pages/{page}/page.json").read_text(encoding="utf-8"))
    for f in (DEF_R / f"pages/{page}/visuals").glob("*/visual.json"):
        v = json.loads(f.read_text(encoding="utf-8"))
        p = v["position"]
        check(p["x"] >= 0 and p["y"] >= 0 and p["x"] + p["width"] <= pj["width"] and p["y"] + p["height"] <= pj["height"],
              f"out of page: {page}/{v['name']}")
    n_filters = len([f for f in (DEF_R / f"pages/{page}/visuals").glob("sl_*/visual.json")   # 슬라이서만 (라벨·버튼 제외)
                     if json.loads(f.read_text(encoding="utf-8"))["visual"]["visualType"] == "slicer"])
    check(n_filters <= 8, f"too many filters: {page} ({n_filters})")

print(f"model tables={len(model)} relationships={len(rels)} | report pages={len(pages)} json={n_json} "
      f"bookmarks={len(bookmarks)} nav targets={len(nav)}")
if problems:
    print(f"PROBLEMS ({len(problems)}):")
    for p in problems[:40]:
        print("  -", p)
    sys.exit(1)
print("OK: all checks passed")
