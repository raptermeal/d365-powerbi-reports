"""리포트별 Paginated Report(.rdl) 생성 -> paginated/<code> <name>.rdl

용도: 엑셀 다운로드. Power BI 리포트의 Export 버튼이 아래 URL로 이 보고서를 열면 바로 XLSX가 내려받아짐
  https://app.powerbi.com/groups/<작업공간>/rdlreports/<보고서ID>?rdl:format=XLSX&rp:StartDate=...&rp:Legal=a|b
- 데이터 원본: 게시된 Power BI 시맨틱 모델 (DAX 쿼리) -> 실제 데이터가 Databricks/Fabric이어도 동일
- 매개변수: 화면 필터와 같은 규칙(spec_rules.export_params). 텍스트 다중 선택은 'a|b|c' 문자열, 비우면 전체
- 표: 엑셀 Result 컬럼 순서/이름 그대로 (기술 컬럼 제외)
"""
import json
import re
import uuid
from pathlib import Path
from xml.etree import ElementTree
from xml.sax.saxutils import escape

from spec_rules import column_ref, export_params

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "paginated"
CONFIG = json.loads((ROOT / "config" / "powerbi.json").read_text(encoding="utf-8"))["paginated"]
# 연결 문자열 미설정 시 자리표시자. Report Builder에서 한 번 시맨틱 모델로 다시 연결한 뒤 그 값을 config에 넣으면 됨
PLACEHOLDER_CONNECT = "Data Source=pbiazure://api.powerbi.com;Initial Catalog=SalesDashboard"
COL_WIDTH_IN = 1.3


def dax_query(fact, params, columns):
    ent = fact["entity"]
    def expr(c):  # 차원 속성은 관계로 가져옴
        if c.get("from_dim"):
            t, col = column_ref(fact, c)
            return f"RELATED ( {t}[{col}] )"
        return f"{ent}[{c['name']}]"
    select = ",\n        ".join(f'"c{i}", {expr(c)}' for i, c in enumerate(columns))
    filters = []
    for p in params:
        ref = f"{p['table']}[{p['column']}]"
        if p["type"] == "date":
            filters.append(f"FILTER ( ALL ( {ref} ), ISBLANK ( @{p['name']} ) || {ref} {p['op']} @{p['name']} )")
        else:
            filters.append(f'FILTER ( ALL ( {ref} ), @{p["name"]} = "" || PATHCONTAINS ( @{p["name"]}, {ref} & "" ) )')
    args = "".join(f",\n    {f}" for f in filters)
    return f"EVALUATE\nCALCULATETABLE (\n    SELECTCOLUMNS (\n        {ent},\n        {select}\n    ){args}\n)"


def report_parameter(p):
    if p["type"] == "date":
        default = {"period_start": '=DateSerial(Year(DateAdd("d", -1, Today())), Month(DateAdd("d", -1, Today())), 1)',
                   "period_end": '=DateAdd("d", -1, Today())'}.get(p["source"])
        default_xml = (f"<DefaultValue><Values><Value>{escape(default)}</Value></Values></DefaultValue>" if default
                       else '<DefaultValue><Values><Value xsi:nil="true" /></Values></DefaultValue>')
        return (f'<ReportParameter Name="{p["name"]}"><DataType>DateTime</DataType><Nullable>true</Nullable>'
                f'{default_xml}<Prompt>{escape(p["label"])}</Prompt></ReportParameter>')
    return (f'<ReportParameter Name="{p["name"]}"><DataType>String</DataType><Nullable>true</Nullable>'
            f'<AllowBlank>true</AllowBlank><DefaultValue><Values><Value>=""</Value></Values></DefaultValue>'
            f'<Prompt>{escape(p["label"])} (a|b|c, blank = all)</Prompt></ReportParameter>')


def textbox(name, value, header=False, fmt=None):
    style = "<FontWeight>Bold</FontWeight>" if header else ""
    box_style = "<Border><Color>#DCDCDC</Color><Style>Solid</Style></Border>"
    if header:
        box_style += "<BackgroundColor>#F2F2F2</BackgroundColor>"
    if fmt:
        box_style += f"<Format>{escape(fmt)}</Format>"
    return (f'<Textbox Name="{name}"><CanGrow>true</CanGrow><KeepTogether>true</KeepTogether><Paragraphs><Paragraph>'
            f'<TextRuns><TextRun><Value>{escape(value)}</Value><Style><FontFamily>Segoe UI</FontFamily>'
            f'<FontSize>9pt</FontSize>{style}</Style></TextRun></TextRuns><Style /></Paragraph></Paragraphs>'
            f'<Style>{box_style}<PaddingLeft>2pt</PaddingLeft><PaddingRight>2pt</PaddingRight>'
            f'<PaddingTop>2pt</PaddingTop><PaddingBottom>2pt</PaddingBottom></Style></Textbox>')


def build_rdl(report, fact):
    params = export_params(report, fact)
    columns = [c for c in fact["columns"] if not c["technical"]]
    n = len(columns)
    width = n * COL_WIDTH_IN
    type_name = {"date": "System.DateTime", "number": "System.Decimal"}
    fields = "".join(f'<Field Name="c{i}"><DataField>[c{i}]</DataField>'
                     f'<rd:TypeName>{type_name.get(c["kind"], "System.String")}</rd:TypeName></Field>'
                     for i, c in enumerate(columns))
    qparams = "".join(f'<QueryParameter Name="{p["name"]}"><Value>=Parameters!{p["name"]}.Value</Value></QueryParameter>'
                      for p in params)
    fmt = {"date": "yyyy-MM-dd"}
    header_cells = "".join(f"<TablixCell><CellContents>{textbox(f'h{i}', c['header'], header=True)}</CellContents></TablixCell>"
                           for i, c in enumerate(columns))
    detail_cells = "".join(
        f"<TablixCell><CellContents>{textbox(f'd{i}', f'=Fields!c{i}.Value', fmt=fmt.get(c['kind'], '#,##0.##' if c['kind'] == 'number' else None))}</CellContents></TablixCell>"
        for i, c in enumerate(columns))
    tablix = (
        '<Tablix Name="Result"><TablixBody><TablixColumns>'
        + "".join(f"<TablixColumn><Width>{COL_WIDTH_IN}in</Width></TablixColumn>" for _ in columns)
        + f"</TablixColumns><TablixRows><TablixRow><Height>0.3in</Height><TablixCells>{header_cells}</TablixCells></TablixRow>"
        f"<TablixRow><Height>0.25in</Height><TablixCells>{detail_cells}</TablixCells></TablixRow></TablixRows></TablixBody>"
        "<TablixColumnHierarchy><TablixMembers>" + "<TablixMember />" * n + "</TablixMembers></TablixColumnHierarchy>"
        '<TablixRowHierarchy><TablixMembers><TablixMember><KeepWithGroup>After</KeepWithGroup><RepeatOnNewPage>true</RepeatOnNewPage></TablixMember>'
        '<TablixMember><Group Name="Details" /></TablixMember></TablixMembers></TablixRowHierarchy>'
        f"<DataSetName>Result</DataSetName><Top>0in</Top><Left>0in</Left><Height>0.55in</Height><Width>{width}in</Width>"
        "<Style><Border><Style>None</Style></Border></Style></Tablix>")
    connect = CONFIG.get("dataset_connect_string") or PLACEHOLDER_CONNECT
    return f"""<?xml version="1.0" encoding="utf-8"?>
<Report xmlns="http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition" xmlns:rd="http://schemas.microsoft.com/SQLServer/reporting/reportdesigner" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <AutoRefresh>0</AutoRefresh>
  <DataSources><DataSource Name="SemanticModel"><ConnectionProperties><DataProvider>PBIDATASET</DataProvider><ConnectString>{escape(connect)}</ConnectString></ConnectionProperties><rd:DataSourceID>{uuid.uuid5(uuid.NAMESPACE_URL, report['code'])}</rd:DataSourceID></DataSource></DataSources>
  <DataSets><DataSet Name="Result"><Query><DataSourceName>SemanticModel</DataSourceName><QueryParameters>{qparams}</QueryParameters><CommandText>{escape(dax_query(fact, params, columns))}</CommandText></Query><Fields>{fields}</Fields></DataSet></DataSets>
  <ReportSections><ReportSection><Body><ReportItems>{tablix}</ReportItems><Height>0.55in</Height><Style /></Body><Width>{width}in</Width>
    <Page><PageHeight>8.5in</PageHeight><PageWidth>{max(11, width + 0.5)}in</PageWidth><LeftMargin>0.25in</LeftMargin><RightMargin>0.25in</RightMargin><TopMargin>0.25in</TopMargin><BottomMargin>0.25in</BottomMargin><Style /></Page>
  </ReportSection></ReportSections>
  <ReportParameters>{"".join(report_parameter(p) for p in params)}</ReportParameters>
  <rd:ReportUnitType>Inch</rd:ReportUnitType>
  <rd:ReportID>{uuid.uuid5(uuid.NAMESPACE_DNS, 'rdl-' + report['code'])}</rd:ReportID>
</Report>
"""


def file_name(report):
    return re.sub(r'[\\/:*?"<>|]', "-", f"{report['code']} {report['name']}") + ".rdl"


def main():
    spec = json.loads((ROOT / "spec" / "reports.json").read_text(encoding="utf-8"))
    catalog = json.loads((ROOT / "spec" / "catalog.json").read_text(encoding="utf-8"))
    OUT.mkdir(exist_ok=True)
    for old in OUT.glob("*.rdl"):
        old.unlink()
    n = 0
    for cat in spec["categories"]:
        for rep in cat["reports"]:
            fact = catalog["facts"].get(rep["code"])
            if not fact:
                continue
            xml = build_rdl(rep, fact)
            ElementTree.fromstring(xml.encode("utf-8"))  # XML 형식 검사
            (OUT / file_name(rep)).write_text(xml, encoding="utf-8")
            n += 1
    state = "configured" if CONFIG.get("dataset_connect_string") else "PLACEHOLDER (set dataset_connect_string)"
    print(f"rdl={n} data source={state} -> {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
