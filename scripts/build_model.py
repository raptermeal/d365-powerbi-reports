"""spec + 샘플 데이터 카탈로그 -> TMDL 시맨틱 모델 생성

생성: definition/tables/*.tmdl, relationships.tmdl, model.tmdl
유지: definition/expressions.tmdl (DataFolder 파라미터 + fnGetTable 함수 = Databricks 전환 지점), database.tmdl
      단, DataFolder 값은 실행할 때마다 이 레포의 data 폴더 경로로 다시 채움

모델 구조 (스타 스키마, 사실 테이블 여러 개가 공용 차원을 공유):
  fact_<리포트> --(다:1)--> dim_legal_entity / dim_site / dim_warehouse / dim_item / dim_customer / dim_vendor
  fact_<리포트>.<기준 날짜> --(다:1)--> dim_date
  period_preset : 조회기간 프리셋 (This month (to yesterday) 등). 새로 고침 때 TODAY()로 날짜 재계산,
                  dim_date와 양방향 관계 -> 프리셋 선택이 날짜 -> 사실 테이블로 바로 필터 (전체 조회 후 거르기 없음)
"""
import json
import re
from pathlib import Path

from spec_rules import (DIM_KEY, DIM_TABLE, PERIOD_PRESETS, balance_measures, column_ref, dim_links, export_params,
                        plan_filters)

ROOT = Path(__file__).resolve().parent.parent
PAGINATED = json.loads((ROOT / "config" / "powerbi.json").read_text(encoding="utf-8"))["paginated"]
DEF = ROOT / "SalesDashboard.SemanticModel" / "definition"
T = "\t"


def q(name):
    """TMDL 이름: 항상 작은따옴표로 감쌈 (예약어/숫자 시작 이름 대비)"""
    return "'" + name.replace("'", "''") + "'"


def m_type(kind, is_int=False):
    return {"date": "type date", "text": "type text"}.get(kind, "Int64.Type" if is_int else "type number")


def column_tmdl(name, kind, is_int=False, summable=False, hidden=False, key=False, sort_by=None, desc=None,
                mdx=True):
    """mdx=False: 엑셀(MDX)용 내부 계층(인덱스)을 만들지 않음 -> 새로 고침 시간·메모리 절약 (보고서 표시용 컬럼)"""
    lines = []
    if desc:
        lines.append(f"{T}/// {desc}")
    lines.append(f"{T}column {q(name)}")
    data_type = {"date": "dateTime", "text": "string"}.get(kind, "int64" if is_int else "double")
    lines.append(f"{T}{T}dataType: {data_type}")
    if key:
        lines.append(f"{T}{T}isKey")
    if hidden:
        lines.append(f"{T}{T}isHidden")
    if kind == "date":
        lines.append(f"{T}{T}formatString: yyyy-mm-dd")
    elif kind == "number":
        lines.append(f"{T}{T}formatString: {'#,##0' if is_int else '#,##0.00'}")
    lines.append(f"{T}{T}summarizeBy: {'sum' if summable else 'none'}")
    if not mdx:
        lines.append(f"{T}{T}isAvailableInMdx: false")
    lines.append(f"{T}{T}sourceColumn: {name}")
    if sort_by:
        lines.append(f"{T}{T}sortByColumn: {q(sort_by)}")
    return "\n".join(lines)


def m_partition(table, cols):
    types = ", ".join(f'{{"{n}", {m_type(k, i)}}}' for n, k, i in cols)
    return (f"{T}partition {table} = m\n{T}{T}mode: import\n{T}{T}source =\n"
            f"{T}{T}{T}{T}let\n"
            f"{T}{T}{T}{T}{T}Source = fnGetTable(\"{table}\"),\n"
            f"{T}{T}{T}{T}{T}Typed = Table.TransformColumnTypes(Source, {{{types}}}, \"en-US\")\n"
            f"{T}{T}{T}{T}in\n{T}{T}{T}{T}{T}Typed\n\n{T}annotation PBI_ResultType = Table\n")


def dim_table(name, columns):
    out = [f"/// 공용 차원: {name}", f"table {name}"]
    cols = []
    if name == "dim_date":
        out.append(f"{T}dataCategory: Time")
    for c in columns:
        if name == "dim_date" and c == "date":
            kind, is_int = "date", False
        elif name == "dim_date" and c in ("year", "month_no"):
            kind, is_int = "number", True
        else:
            kind, is_int = "text", False
        cols.append((c, kind, is_int))
        out.append("")
        out.append(column_tmdl(c, kind, is_int, key=(name == "dim_date" and c == "date"),
                               hidden=(c == "month_no"), sort_by="month_no" if c == "month_name" else None))
    out.append("")
    return "\n".join(out) + "\n" + m_partition(name, cols)


def balance_measure_tmdl(ent, fact, primary, balances):
    """잔액 측정값: 행 묶음(문자 컬럼 조합)마다 기간 첫날/마지막 날 값만 더함 -> 날짜별 행이 겹쳐 더해지지 않음"""
    grain = ", ".join(f"{ent}[{c['name']}]" for c in fact["columns"]
                      if c["kind"] == "text" and not c.get("from_dim"))
    out = []
    for c in fact["columns"]:
        if c["name"] not in balances:
            continue
        name, agg = balances[c["name"]]
        when = "기간 첫날" if agg == "MIN" else "기간 마지막 날"
        out.append(
            f"{T}/// {c['header']} ({when} 값)\n{T}measure {q(name)} =\n"
            f"{T}{T}{T}SUMX (\n{T}{T}{T}    SUMMARIZE ( {ent}, {grain} ),\n"
            f"{T}{T}{T}    VAR _d = CALCULATE ( {agg} ( {ent}[{primary}] ) )\n"
            f"{T}{T}{T}    RETURN CALCULATE ( SUM ( {ent}[{c['name']}] ), {ent}[{primary}] = _d )\n{T}{T}{T})\n"
            f"{T}{T}formatString: {'#,##0' if c.get('int') else '#,##0.00'}\n")
    return "\n".join(out)


def fact_table(report, fact, primary, export_measure="", balances=None):
    ent = fact["entity"]
    out = [f"/// {report['code']} {report['name']} (엑셀 시트 {report['sheet']})", f"table {ent}", ""]
    if export_measure:
        out.append(export_measure)
    if balances:
        out.append(balance_measure_tmdl(ent, fact, primary, balances))
    cols = []
    keys = set(dim_links(fact).values()) | ({primary} if primary else set())
    for c in fact["columns"]:
        if c.get("from_dim"):   # 차원 속성은 차원 테이블에 (관계로 조회)
            continue
        kind = c["kind"]
        cols.append((c["name"], kind, c.get("int", False)))
        desc = "기술 컬럼 (필터/관계용, 표에는 표시 안 함)" if c["technical"] else c["header"]
        is_key = c["name"] in keys   # 관계 키 / 기준 날짜는 MDX 계층 유지
        out.append(column_tmdl(c["name"], kind, c.get("int", False), summable=c.get("summable", False),
                               desc=desc, mdx=is_key))
        out.append("")
    return "\n".join(out) + m_partition(ent, cols)


PERIOD_MEASURES = f"""
{T}/// 적용 시작일 = 프리셋 + Date range 선택으로 걸러진 날짜의 처음 (Export 매개변수 등)
{T}measure 'Period Start' = MIN ( dim_date[date] )
{T}{T}formatString: yyyy-mm-dd

{T}/// 적용 종료일
{T}measure 'Period End' = MAX ( dim_date[date] )
{T}{T}formatString: yyyy-mm-dd

{T}/// 표 제목에 표시하는 적용 기간
{T}measure 'Period Label' = "Period: " & FORMAT ( [Period Start], "yyyy-mm-dd" ) & " ~ " & FORMAT ( [Period End], "yyyy-mm-dd" )
"""


def column_labels(fact):
    """결과 컬럼(기술 컬럼 제외) -> 화면 이름 (같은 헤더 반복 시 'Item Name (2)')"""
    seen, out = {}, []
    for c in (c for c in fact["columns"] if not c["technical"]):
        seen[c["header"]] = seen.get(c["header"], 0) + 1
        out.append((c, c["header"] if seen[c["header"]] == 1 else f"{c['header']} ({seen[c['header']]})"))
    return out


def field_parameter_table(code, fact, balances=None):
    """컬럼 선택용 필드 매개 변수 cols_<code>: 결과 표는 이 매개 변수를 값으로 사용.
    필터 팝업의 Columns 체크박스에서 고른 컬럼만 표에 나타남 (아무것도 안 고르면 전체)"""
    name = f"cols_{code.lower()}"
    rows = []
    balances = balances or {}
    for i, (c, label) in enumerate(column_labels(fact)):
        t, cname = column_ref(fact, c)   # 차원 속성은 차원 테이블 컬럼
        if c["name"] in balances and not c.get("from_dim"):   # 잔액은 컬럼 대신 측정값
            cname = balances[c["name"]][0]
        rows.append(f'{T}{T}{T}{T}("{label.replace(chr(34), chr(34) * 2)}", NAMEOF ( {t}[{cname}] ), {i})')
    body = ",\n".join(rows)
    return (f"/// {code} 표시 컬럼 선택 (필드 매개 변수)\ntable {name}\n\n"
            f"{T}column {name}\n{T}{T}dataType: string\n{T}{T}summarizeBy: none\n{T}{T}sourceColumn: [Value1]\n"
            f"{T}{T}sortByColumn: {name}_order\n\n{T}{T}relatedColumnDetails\n{T}{T}{T}groupByColumn: {name}_fields\n\n"
            f"{T}column {name}_fields\n{T}{T}dataType: string\n{T}{T}isHidden\n{T}{T}summarizeBy: none\n"
            f"{T}{T}sourceColumn: [Value2]\n{T}{T}sortByColumn: {name}_order\n\n"
            f"{T}{T}extendedProperty ParameterMetadata =\n{T}{T}{T}{T}{{\n{T}{T}{T}{T}  \"version\": 3,\n"
            f"{T}{T}{T}{T}  \"kind\": 2\n{T}{T}{T}{T}}}\n\n"
            f"{T}column {name}_order\n{T}{T}dataType: int64\n{T}{T}isHidden\n{T}{T}formatString: 0\n"
            f"{T}{T}summarizeBy: none\n{T}{T}sourceColumn: [Value3]\n\n"
            f"{T}partition {name} = calculated\n{T}{T}mode: import\n{T}{T}source =\n{T}{T}{T}{T}{{\n{body}\n{T}{T}{T}{T}}}\n")


URL_ENCODE = ['"%", "%25"', '"&", "%26"', '" ", "%20"', '"#", "%23"', '"+", "%2B"']


def url_encode(expr):
    for pair in URL_ENCODE:
        expr = f"SUBSTITUTE ( {expr}, {pair} )"
    return expr


def export_url_measure(code, fact, params, base, formats):
    """Export 팝업 버튼 URL: 게시된 Paginated Report를 현재 필터값으로 다운로드
    'Export Params <code>' = 매개변수 부분(&rp:...), 'Export <형식> <code>' = 형식별 전체 URL"""
    parts = ['""']
    for p in params:
        ref = f"{p['table']}[{p['column']}]"
        key = f'"&rp:{p["name"]}="'
        if p["source"] == "period_start":
            parts.append(f'{key} & FORMAT ( [Period Start], "yyyy-MM-dd" )')
        elif p["source"] == "period_end":
            parts.append(f'{key} & FORMAT ( [Period End], "yyyy-MM-dd" )')
        elif p["source"] in ("min", "max"):
            agg = p["source"].upper()
            parts.append(f'IF ( ISFILTERED ( {ref} ), {key} & FORMAT ( {agg} ( {ref} ), "yyyy-MM-dd" ) )')
        else:
            joined = url_encode(f'CONCATENATEX ( VALUES ( {ref} ), {ref} & "", "|" )')
            parts.append(f"IF ( ISFILTERED ( {ref} ), {key} & {joined} )")
    body = f"\n{T}{T}{T}& ".join(parts)
    out = (f"{T}/// 다운로드 URL 매개변수 부분 (Paginated Report {code}, 현재 필터값)\n"
           f"{T}measure {q('Export Params ' + code)} =\n{T}{T}{T}{body}\n{T}{T}isHidden\n\n")
    for fmt in formats:
        out += (f"{T}/// 다운로드 URL ({fmt})\n"
                f"{T}measure {q(f'Export {fmt} {code}')} = \"{base}?rdl:format={fmt}\" & [{'Export Params ' + code}]\n"
                f"{T}{T}dataCategory: WebUrl\n\n")
    return out


def period_preset_table():
    """조회기간 프리셋: (preset, preset_order, date). 계산 테이블이라 새로 고침 때마다 TODAY() 기준으로 다시 계산
    -> 필터 기본값 'This month (to yesterday)'(글자)는 고정이지만 가리키는 날짜는 매일 자동으로 바뀜"""
    parts = []
    for order, (label, cond) in enumerate(PERIOD_PRESETS, 1):
        parts.append(f'{T}{T}{T}{T}SELECTCOLUMNS ( FILTER ( dim_date, {cond} ), '
                     f'"preset", "{label}", "preset_order", {order}, "date", dim_date[date] )')
    union = ",\n".join(parts)
    return (f"/// 조회기간 프리셋 (dim_date와 양방향 관계). 필터 팝업의 Period 드롭다운\ntable period_preset\n"
            f"{PERIOD_MEASURES}\n"
            f"{T}column preset\n{T}{T}dataType: string\n{T}{T}summarizeBy: none\n{T}{T}isNameInferred\n"
            f"{T}{T}sourceColumn: [preset]\n{T}{T}sortByColumn: preset_order\n\n"
            f"{T}column preset_order\n{T}{T}dataType: int64\n{T}{T}isHidden\n{T}{T}formatString: 0\n"
            f"{T}{T}summarizeBy: none\n{T}{T}isNameInferred\n{T}{T}sourceColumn: [preset_order]\n\n"
            f"{T}column date\n{T}{T}dataType: dateTime\n{T}{T}isHidden\n{T}{T}formatString: yyyy-mm-dd\n"
            f"{T}{T}summarizeBy: none\n{T}{T}isNameInferred\n{T}{T}sourceColumn: [date]\n\n"
            f"{T}partition period_preset = calculated\n{T}{T}mode: import\n{T}{T}source =\n"
            f"{T}{T}{T}{T}VAR _y = TODAY () - 1\n"
            f"{T}{T}{T}{T}VAR _m1 = DATE ( YEAR ( _y ), MONTH ( _y ), 1 )\n"
            f"{T}{T}{T}{T}VAR _lm_end = _m1 - 1\n"
            f"{T}{T}{T}{T}VAR _lm1 = DATE ( YEAR ( _lm_end ), MONTH ( _lm_end ), 1 )\n"
            f"{T}{T}{T}{T}RETURN UNION (\n{union}\n{T}{T}{T}{T})\n")


def main():
    spec = json.loads((ROOT / "spec" / "reports.json").read_text(encoding="utf-8"))
    catalog = json.loads((ROOT / "spec" / "catalog.json").read_text(encoding="utf-8"))
    tables_dir = DEF / "tables"
    tables_dir.mkdir(parents=True, exist_ok=True)
    for old in tables_dir.glob("*.tmdl"):
        old.unlink()

    tables, rels, query_order = [], [], ["DataFolder", "fnGetTable"]
    for name, columns in catalog["dims"].items():
        (tables_dir / f"{name}.tmdl").write_text(dim_table(name, columns), encoding="utf-8")
        tables.append(name); query_order.append(name)

    for cat in spec["categories"]:
        for rep in cat["reports"]:
            fact = catalog["facts"].get(rep["code"])
            if not fact:
                continue
            _, primary, _ = plan_filters(rep, fact)
            ent = fact["entity"]
            report_id = PAGINATED["report_ids"].get(rep["code"])
            export = (export_url_measure(rep["code"], fact, export_params(rep, fact),
                                         f"{PAGINATED['report_url_base']}{report_id}", PAGINATED["formats"])
                      if report_id else "")
            balances = balance_measures(rep["code"], fact, primary)
            (tables_dir / f"{ent}.tmdl").write_text(fact_table(rep, fact, primary, export, balances), encoding="utf-8")
            tables.append(ent); query_order.append(ent)
            cols_name = f"cols_{rep['code'].lower()}"
            (tables_dir / f"{cols_name}.tmdl").write_text(field_parameter_table(rep["code"], fact, balances),
                                                          encoding="utf-8")
            tables.append(cols_name)
            for dim, col in dim_links(fact).items():
                rels.append(f"relationship {ent}__{dim}\n{T}fromColumn: {ent}.{q(col)}\n"
                            f"{T}toColumn: {DIM_TABLE[dim]}.{q(DIM_KEY[dim])}\n")
            if primary:
                rels.append(f"relationship {ent}__date\n{T}fromColumn: {ent}.{q(primary)}\n"
                            f"{T}toColumn: dim_date.{q('date')}\n")

    (tables_dir / "period_preset.tmdl").write_text(period_preset_table(), encoding="utf-8")
    tables.append("period_preset")
    # 프리셋 -> 날짜: 양방향 (프리셋 선택이 dim_date를 거르고, dim_date가 각 사실 테이블 기준 날짜를 거름)
    rels.append(f"relationship period_preset__date\n{T}crossFilteringBehavior: bothDirections\n"
                f"{T}fromColumn: period_preset.{q('date')}\n{T}toColumn: dim_date.{q('date')}\n")

    (DEF / "relationships.tmdl").write_text("\n".join(rels), encoding="utf-8")
    # DataFolder = 이 레포의 data 폴더 (M은 상대 경로가 없어 클론 위치마다 다시 채움)
    exp = DEF / "expressions.tmdl"
    data_dir = str(ROOT / "data") + "\\"
    exp.write_text(re.sub(r'(expression DataFolder = )"[^"]*"', lambda m: f'{m.group(1)}"{data_dir}"',
                          exp.read_text(encoding="utf-8")), encoding="utf-8")
    refs = "\n".join(f"ref table {t}" for t in tables)
    (DEF / "model.tmdl").write_text(
        f"model Model\n{T}culture: en-US\n{T}defaultPowerBIDataSourceVersion: powerBI_V3\n"
        f"{T}sourceQueryCulture: en-US\n{T}dataAccessOptions\n{T}{T}legacyRedirects\n{T}{T}returnErrorValuesAsNull\n\n"
        f"annotation PBI_QueryOrder = {json.dumps(query_order)}\n\n"
        # 자동 날짜/시간 끄기: 켜져 있으면 날짜 컬럼마다 숨김 날짜 테이블이 생김 (날짜 컬럼 90여 개 -> 테이블 90여 개)
        f"annotation __PBI_TimeIntelligenceEnabled = 0\n\n{refs}\n", encoding="utf-8")
    print(f"tables={len(tables)} relationships={len(rels)} -> {DEF.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
