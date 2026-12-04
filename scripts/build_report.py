"""PBIR 리포트 생성기 -> SalesDashboard.Report/

구성 (위에서 아래로만 의존):
  1. 디자인 토큰   COLOR / FONT / LAYOUT        - 색·글꼴·치수 원본 값. 디자인 변경은 여기만 고치면 됨
  2. 스타일 프리셋  STYLE                        - 토큰을 조합한 "역할별" 스타일
  3. 비주얼 빌더    Page.chart / table / filter_popup / top_bar ... - 프리셋만 참조해서 PBIR JSON 생성
  4. 페이지 정의    page_home, page_report     - 사양(spec/reports.json)에서 자동 생성

화면 구조: Home(메뉴 선택) -> 각 리포트 페이지 -> 좌상단 Home 버튼으로 복귀
스타일 참고: Microsoft 샘플 Corporate Spend (회색 배경 + 흰 패널, Solar 팔레트, Segoe UI)
화면에 노출되는 글자는 영문, 코드 주석은 한글.

실행: python scripts/build_report.py  ->  Power BI Desktop에서 SalesDashboard.pbip 다시 열기
(주의: 실행할 때마다 definition/ 폴더를 통째로 다시 만듦 -> Desktop에서 손으로 바꾼 레이아웃은 덮어써짐)
"""
import csv
import itertools
import json
import re
import shutil
from pathlib import Path

import datetime

from spec_rules import CUSTOM_PRESET, PERIOD_PRESETS, balance_measures, column_ref, dim_links, plan_filters

ROOT = Path(__file__).resolve().parent.parent
REPORT = ROOT / "SalesDashboard.Report"
DEF = REPORT / "definition"
SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"

# 메뉴/페이지는 사양(spec/reports.json, 엑셀에서 추출)에서 자동 구성
SPEC = json.loads((ROOT / "spec" / "reports.json").read_text(encoding="utf-8"))
CATALOG = json.loads((ROOT / "spec" / "catalog.json").read_text(encoding="utf-8"))
REPORTS = {r["code"]: r for c in SPEC["categories"] for r in c["reports"]}
PAGINATED = json.loads((ROOT / "config" / "powerbi.json").read_text(encoding="utf-8"))["paginated"]


def page_id(code):
    return "r_" + code.lower()


HOME = ("home", "Home")
# 메뉴 = 카테고리 > 페이지 (name: 폴더명/내부 ID, display: 화면 표시명)
MENU = [(f"{c['code']} · {c['name']}", [(page_id(r["code"]), f"{r['code']}  {r['name']}") for r in c["reports"]])
        for c in SPEC["categories"]]
PAGES = [HOME] + [page for _, pages in MENU for page in pages]
DISPLAY = dict(PAGES)
CATEGORY_OF = {name: cat for cat, pages in MENU for name, _ in pages}
CODE_OF = {page_id(code): code for code in REPORTS}


# =====================================================================
# 1. 디자인 토큰
# =====================================================================
COLOR = {
    "page_bg": "#EAEAEA",        # 페이지 배경 (연한 회색)
    "surface": "#FFFFFF",        # 패널/차트/표 배경
    "border": "#DCDCDC",         # 패널 테두리
    "grid": "#EDEDED",           # 표 격자선
    "text": "#1A1A1A",           # 기본 글자
    "text_muted": "#6B6B6B",     # 보조 글자 (필터 이름, 축 레이블)
    "accent": "#FFAC00",         # 강조 (Home 버튼, 대메뉴) - Solar 팔레트 첫 색
    "accent_dark": "#E87200",    # 강조 진한색 (메뉴 hover 글자)
    "accent_light": "#FFF1D1",   # 강조 옅은색 (hover 배경)
    "overlay": "#1A1A1A",
    "band": "#FFF4E0",           # 표 짝수 행 배경 (흰색 / 연한 오렌지 교차)        # 필터 팝업 뒤 어둡게 깔리는 배경
    # 차트 데이터 색상 (Corporate Spend 샘플의 Solar 테마 기반)
    "data": ["#FFAC00", "#E87200", "#E13102", "#D3004C", "#9B0065", "#5C0001", "#FFCD66", "#F1AA66"],
}

FONT = {  # 단위: pt. 글자는 역할별 4단계만 사용 (크기 조정은 여기 한 줄씩)
    "family": "Segoe UI",
    "title": 14,   # 제목: 리포트명, 팝업 제목, 홈 카테고리 머리글
    "body": 13,    # 본문: 버튼, 홈 리포트 목록, 안내 문구
    "label": 11,   # 라벨: 필터 이름
    "data": 10,    # 데이터: 표, 필터 선택값, 보조 설명
}
# 글상자 최소 높이(px): 글상자 안쪽 여백 때문에 글자보다 넉넉해야 스크롤바가 안 생김
TEXT_H = {"title": 44, "body": 40, "label": 34, "data": 30}
# 안쪽 여백 0인 글상자의 한 줄 높이(px): 글자 크기(pt) x 1.333(px 환산) x 1.33(Segoe UI 줄 간격) + 여유 2
LINE_H = {k: round(v * 1.333 * 1.33) + 2 for k, v in FONT.items() if k != "family"}

LAYOUT = {
    "page_w": 1280, "page_h": 720,
    "margin": 12,             # 페이지 가장자리 여백
    "gutter": 10,             # 패널 사이 간격
    "radius": 10,             # 패널 모서리 라운드
    # 상단 바 (Home 버튼 + 페이지 제목 + Export)
    "top_y": 12, "top_h": 52,
    "export_w": 116, "top_btn_gap": 8,
    # Export 팝업 (Export 버튼으로 열림): 형식별 다운로드 버튼 세로 목록
    "xpop_w": 460, "xpop_item_h": 40, "xpop_gap": 8,
    # 필터 사이드바 (왼쪽): 필터를 세로로, 각 칸 = 이름(위) + 선택창(아래)
    # 필터 팝업 (상단 Search 버튼으로 열림): 2열 x 최대 4행, 모든 칸 같은 높이 = 이름(위) + 선택창(아래)
    "fpop_w": 860, "fpop_cols": 2, "fpop_max_rows": 4, "fpop_pad": 20, "fpop_head_h": 58, "fpop_foot_h": 60,
    "overlay_transparency": 55, "popup_border_w": 3,  # 팝업 뒤 오버레이 투명도(%), 팝업 테두리 두께
    "cpop_w": 460, "cpop_item_h": 26, "cpop_max_h": 560,   # 컬럼 선택 팝업 (체크박스 목록)
    "fpop_label_h": TEXT_H["label"], "fpop_control_h": 44, "fpop_row_gap": 12, "fpop_col_gap": 20,
    # 조회/초기화 버튼 (상단 바 오른쪽, Export 왼쪽)
    "action_btn_w": 132, "action_btn_h": 42,  # 버튼 크기 (글자 13pt, 보통 굵기)
    # 홈 화면: 카테고리 카드 3열 (세로로 길면 페이지 높이 자동 확장 + 화면 폭 맞춤 스크롤)
    "home_cols": 3, "home_margin": 24, "home_col_gap": 16, "home_pad": 12,
    "home_cat_h": TEXT_H["title"], "home_btn_h": 30, "home_btn_gap": 2, "home_card_gap": 16,
}
LAYOUT["content_x"] = LAYOUT["margin"]
LAYOUT["content_w"] = LAYOUT["page_w"] - 2 * LAYOUT["margin"]
LAYOUT["content_r"] = LAYOUT["content_x"] + LAYOUT["content_w"]
# 메뉴 경로 바 (상단 바 아래, 별도 흰 패널) -> 그 아래부터 본문(결과 영역)
LAYOUT["crumb_y"] = LAYOUT["top_y"]   # 리포트 이름 바 = 맨 위 (오른쪽에 Search / Export / Home)
LAYOUT["crumb_h"] = 66
LAYOUT["filter_y"] = LAYOUT["crumb_y"] + LAYOUT["crumb_h"] + LAYOUT["gutter"]
LAYOUT["bottom"] = LAYOUT["page_h"] - LAYOUT["margin"]


# =====================================================================
# 2. 스타일 프리셋 (토큰 조합)
# =====================================================================
STYLE = {
    "page": {"background": COLOR["page_bg"]},
    "panel": {"background": COLOR["surface"], "border": COLOR["border"], "radius": LAYOUT["radius"]},
    # 글자 스타일 (FONT 4단계 x 색). 같은 역할은 항상 같은 스타일
    "title": {"size": FONT["title"], "color": COLOR["text"], "bold": True},          # 리포트명, 팝업 제목
    "breadcrumb": {"size": FONT["title"], "color": COLOR["text_muted"], "bold": False},  # 경로의 카테고리 부분
    "body": {"size": FONT["body"], "color": COLOR["text"], "bold": False},
    "note": {"size": FONT["body"], "color": COLOR["text_muted"], "bold": False},     # 안내 문구
    "label": {"size": FONT["label"], "color": COLOR["text"], "bold": True},          # 필터 이름, 팝업 카테고리
    "data_note": {"size": FONT["data"], "color": COLOR["text_muted"], "bold": False},  # 보조 설명
    "table": {  # 샘플처럼 흰 머리글 + 굵은 글자 + 옅은 격자
        "header_bg": COLOR["surface"], "header_font": COLOR["text"],
        "filtered_header_font": COLOR["accent_dark"],   # 필터 팝업에 필터가 있는 컬럼의 헤더 글자색
        "font_size": FONT["data"], "font": COLOR["text"], "grid": COLOR["grid"],
    },
    "filter": {
        "value_size": FONT["data"], "value_color": COLOR["text"],
    },
    "menu_button": {  # 리포트 이름 바 오른쪽 끝, 홈(리포트 목록)으로 이동
        "label": "Home", "tooltip": "Back to the report list", "size": FONT["body"], "background": COLOR["surface"],
        "border": COLOR["border"], "font": COLOR["text"],
    },
    # 조회 버튼: 필터 변경을 모아뒀다가 누를 때 한 번에 적용 (Power BI 'Apply all slicers')
    "search_button": {"label": "Search", "size": FONT["body"], "background": COLOR["surface"],
                      "border": COLOR["border"], "font": COLOR["text"],
                      "tooltip": "Set filters and load data"},
    # 필터 팝업 안 컬럼 선택 버튼 / 컬럼 선택 팝업의 완료 버튼
    "columns_button": {"label": "Columns", "size": FONT["body"], "background": COLOR["surface"],
                       "border": COLOR["border"], "font": COLOR["text"],
                       "tooltip": "Choose the columns to show (none selected = all)"},
    "done_button": {"label": "Done", "size": FONT["body"], "background": COLOR["surface"],
                    "border": COLOR["border"], "font": COLOR["text"], "tooltip": "Close the column list"},
    # 필터 팝업 안 확인 및 조회 버튼
    "apply_button": {"label": "Search", "size": FONT["body"], "background": COLOR["surface"],
                     "border": COLOR["border"], "font": COLOR["text"],
                     "tooltip": "Apply the filters and load data"},
    # 초기화 버튼: 모든 필터 해제 -> 기본 조회기간(당월 1일 ~ 전일)으로 복귀 ('Clear all slicers')
    "reset_button": {"label": "Reset", "size": FONT["body"], "background": COLOR["surface"],
                     "border": COLOR["border"], "font": COLOR["text"],
                     "tooltip": "Clear all filters (back to default period: 1st of month ~ yesterday)"},
    # 기간 칸: [Custom] = 날짜 직접 입력 모드, [Presets] = 프리셋 드롭다운으로 복귀
    "custom_button": {"custom_label": "Custom", "presets_label": "Presets", "size": FONT["body"],
                      "background": COLOR["surface"], "border": COLOR["border"], "font": COLOR["text"],
                      "custom_tooltip": "Choose your own start and end dates",
                      "presets_tooltip": "Back to preset periods (This month, Yesterday, ...)",
                      "custom_text": "Custom dates",
                      "date_off_text": "Click Custom to choose dates"},
    "popup": {  # 팝업 공통 (Filters / Export)
        "item_size": FONT["body"],
        "close_label": "✕",
    },
    "export": {  # Search/Reset/Home과 같은 흰 바탕 + 테두리 버튼
        "label": "Export", "size": FONT["body"], "background": COLOR["surface"],
        "border": COLOR["border"], "font": COLOR["text"],
        "help_url": "https://learn.microsoft.com/en-us/power-bi/visuals/power-bi-visualization-export-data",
        "tooltip": "Download the result",
        "download_tooltip": "Download with the current filters (all columns)",
        "popup_note": "Download the result with the current filters (all columns). Choose a format:",
        "popup_not_ready": "Not available yet: the download reports must be published to the Power BI service "
                           "first (see README: Export setup).",
    },
    "menu": {  # 홈 화면
        "category": {"size": FONT["title"], "color": COLOR["text"], "bold": True,
                     "background": COLOR["accent"]},
        "button": {
            "size": FONT["body"], "align": "left", "prefix": "›  ",  # 메뉴명 앞에 붙는 화살표
            "default": {"font": COLOR["text"], "bold": False},
            "hover":   {"font": COLOR["accent_dark"], "bold": False},
            "press":   {"font": COLOR["accent_dark"], "bold": False},
        },
    },
}


# =====================================================================
# PBIR 표현식 헬퍼
# =====================================================================
def lit(v):
    """PBIR 리터럴: 문자열 'x', 숫자 12D, bool true"""
    if isinstance(v, bool):
        s = "true" if v else "false"
    elif isinstance(v, (int, float)):
        s = f"{v}D"
    else:
        s = "'" + str(v).replace("'", "''") + "'"
    return {"expr": {"Literal": {"Value": s}}}


def color(hex_):
    return {"solid": {"color": lit(hex_)}}


def props(**kw):
    """{"properties": {...}} - 값은 자동으로 리터럴 변환 (color()로 감싼 건 그대로)"""
    return {"properties": {k: (v if isinstance(v, dict) else lit(v)) for k, v in kw.items()}}


def slicer_filter(entity, column, values):
    """목록 슬라이서 선택 상태 (objects.general). 슬라이서 기본값과 데이터 책갈피가 같이 씀"""
    ref = {"Column": {"Expression": {"SourceRef": {"Source": "s"}}, "Property": column}}
    cond = {"In": {"Expressions": [ref], "Values": [[lit(v)["expr"]] for v in values]}}
    return [{"properties": {"filter": {"filter": {
        "Version": 2, "From": [{"Name": "s", "Entity": entity, "Type": 0}], "Where": [{"Condition": cond}]}}}}]


def with_state(entry, state):
    return {**entry, "selector": {"id": state}}


def col(table, column, label):
    """컬럼 필드. label = 화면에 보이는 이름 (모델 컬럼명은 Databricks식 snake_case)"""
    return {"field": {"Column": {"Expression": {"SourceRef": {"Entity": table}}, "Property": column}},
            "queryRef": f"{table}.{column}", "nativeQueryRef": column, "displayName": label}


def measure(name, label=None, table="period_preset"):
    p = {"field": {"Measure": {"Expression": {"SourceRef": {"Entity": table}}, "Property": name}},
         "queryRef": f"{table}.{name}", "nativeQueryRef": name}
    if label:
        p["displayName"] = label
    return p


# 프리셋 -> PBIR 객체 변환
def measure_expr(name, table="period_preset"):
    """측정값 결과를 속성 값으로 쓰는 식 (예: 동적 제목)"""
    return {"expr": {"Measure": {"Expression": {"SourceRef": {"Entity": table}}, "Property": name}}}


def panel_objects(title_text=None, framed=True, subtitle=None):
    """흰 라운드 패널 (visual container). framed=False면 배경/테두리 없음
    title_text: 고정 글자 또는 measure_expr(...) (측정값으로 동적 제목), subtitle: 제목 아래 설명"""
    s, t = STYLE["panel"], STYLE["title"]
    if not framed:
        return {"background": [props(show=False)], "border": [props(show=False)], "title": [props(show=False)]}
    o = {
        "background": [props(show=True, color=color(s["background"]), transparency=0)],
        "border": [props(show=True, color=color(s["border"]), radius=s["radius"])],
    }
    if title_text:
        o["title"] = [props(show=True, text=title_text, fontSize=t["size"], fontColor=color(t["color"]),
                            bold=t["bold"], fontFamily=FONT["family"], alignment="left")]
    if subtitle:
        st = STYLE["data_note"]
        o["subTitle"] = [props(show=True, text=subtitle, fontSize=st["size"], fontColor=color(st["color"]),
                               fontFamily=FONT["family"], alignment="left")]
    return o


def text_run(value, style):
    return {"value": value, "textStyle": {"fontWeight": "bold" if style["bold"] else "normal",
                                          "fontSize": f"{style['size']}pt", "color": style["color"],
                                          "fontFamily": FONT["family"]}}


# =====================================================================
# 3. 비주얼 빌더
# =====================================================================
class Page:
    def __init__(self, name, display):
        self.name, self.display, self.visuals, self.z = name, display, [], 0
        self.bookmarks = []          # 이 페이지 전용 책갈피 (팝업 열기/닫기)
        self._hidden_group = None    # 팝업 구성 중이면 여기에 비주얼 이름이 모임 (그룹으로 묶임)
        self._group_name = None
        self.groups = []             # 이 페이지의 팝업 그룹 (페이지 이동 시 모두 닫음)

    def add(self, vid, pos, visual):
        x, y, w, h = (round(v) for v in pos)
        self.z += 1
        container = {
            "$schema": f"{SCHEMA}/visualContainer/1.0.0/schema.json",
            "name": vid,
            "position": {"x": x, "y": y, "z": self.z * 1000, "width": w, "height": h, "tabOrder": self.z * 1000},
            "visual": visual,
        }
        if self._hidden_group is not None:
            container["parentGroupName"] = self._group_name
            self._hidden_group.append(container)
        self.visuals.append(container)

    def _open_group(self, name):
        """팝업 구성 시작: 이후 add되는 비주얼은 그룹 name의 자식"""
        self._group_name, self._hidden_group = name, []

    def _close_group(self, display):
        """팝업 그룹 컨테이너 생성 (처음엔 숨김). 반환 = 책갈피 대상 [(그룹, 'group')]
        책갈피가 그룹만 숨기거나 보이므로 안의 슬라이서 선택값(기본 기간 등)은 그대로 유지"""
        kids, name = self._hidden_group, self._group_name
        self._hidden_group = self._group_name = None
        x0 = min(k["position"]["x"] for k in kids); y0 = min(k["position"]["y"] for k in kids)
        x1 = max(k["position"]["x"] + k["position"]["width"] for k in kids)
        y1 = max(k["position"]["y"] + k["position"]["height"] for k in kids)
        z = kids[0]["position"]["z"] - 500
        self.visuals.append({
            "$schema": f"{SCHEMA}/visualContainer/1.0.0/schema.json",
            "name": name,
            "position": {"x": x0, "y": y0, "z": z, "width": x1 - x0, "height": y1 - y0, "tabOrder": z},
            "visualGroup": {"displayName": display, "groupMode": "ScaleMode"},
            "isHidden": True,
        })
        self.groups.append(name)
        return [(name, "group")]

    # --- 기본 요소 ---
    def text(self, vid, pos, runs, background=None, radius=0, padding=None):
        """텍스트박스. runs = [(글자, 스타일), ...]
        텍스트박스는 기본 흰 배경이 켜져 있으므로 항상 명시적으로 끄거나 지정
        padding: 컨테이너 안쪽 여백(px). 글자를 정확히 배치(세로 가운데 등)할 때 0"""
        bg = ([props(show=True, color=color(background), transparency=0)] if background
              else [props(show=False)])
        border = [props(show=True, color=color(background), radius=radius)] if radius else [props(show=False)]
        self.add(vid, pos, {
            "visualType": "textbox",
            "objects": {"general": [{"properties": {"paragraphs": [
                {"textRuns": [text_run(v, s) for v, s in runs]}]}}]},
            "visualContainerObjects": {"background": bg, "border": border,
                                       **({"padding": [props(top=padding, bottom=padding, left=padding,
                                                             right=padding)]} if padding is not None else {})},
        })

    def panel(self, vid, pos):
        """흰 라운드 패널 (다른 비주얼의 배경판). 빈 텍스트박스 + 컨테이너 배경/테두리"""
        s = STYLE["panel"]
        self.add(vid, pos, {
            "visualType": "textbox",
            "objects": {"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": ""}]}]}}]},
            "visualContainerObjects": {
                "background": [props(show=True, color=color(s["background"]), transparency=0)],
                "border": [props(show=True, color=color(s["border"]), radius=s["radius"])],
            },
        })

    def button(self, vid, pos, label, link, size, states, align="center", background=None, radius=0,
               border=None):
        """액션 버튼. link = visualLink 속성(dict). states = {상태: {font, bold}}
        상태와 무관한 속성(show)은 selector 없는 항목에, 상태별 속성은 selector 항목에 (Desktop 저장 형식과 동일)"""
        vco = {"visualLink": [props(show=True, **link)] if link else [props(show=False)]}
        fill = [props(show=False)]
        if background:  # 바탕 있는 버튼: 회색 테두리 + 상태별 채우기 (기본 = background, hover/press = 오렌지)
            vco["background"] = [props(show=True, color=color(background), transparency=0)]
            vco["border"] = [props(show=True, color=color(border or COLOR["border"]), radius=radius)]
            hover = COLOR["accent_light"] if link else background   # 연한 오렌지. 비활성 버튼은 색 변화 없음
            fill = [props(show=True)] + [with_state(props(fillColor=color(c), transparency=0), st)
                                         for st, c in (("default", background), ("hover", hover), ("press", hover))]
        self.add(vid, pos, {
            "visualType": "actionButton",
            "objects": {
                "icon": [props(show=False), with_state(props(shapeType="blank"), "default")],
                "text": [props(show=bool(label))] + [
                    with_state(props(text=label, fontColor=color(st["font"]), fontSize=size,
                                     fontFamily=FONT["family"], bold=st["bold"], horizontalAlignment=align), state)
                    for state, st in states.items()] if label else [props(show=False)],
                "fill": fill,
                "outline": [props(show=False)],
                "shape": [props(tileShape="rectangleRounded", roundEdge=radius)],
            },
            "visualContainerObjects": vco,
        })

    # --- 데이터 비주얼 ---
    def chart(self, vid, pos, vtype, roles, title_text=None, objects=None, framed=True, subtitle=None):
        self.add(vid, pos, {
            "visualType": vtype,
            "query": {"queryState": {r: {"projections": p} for r, p in roles.items()}},
            "objects": objects or {},
            "visualContainerObjects": panel_objects(title_text, framed, subtitle),
            "drillFilterOtherVisuals": True,
        })

    def table(self, vid, pos, roles, title_text=None, vtype="tableEx", subtitle=None, filters=None, framed=True,
              widths=None, highlight=None, field_param=None):
        """표(tableEx) / 매트릭스(pivotTable) - STYLE['table'] 적용. filters = 비주얼 레벨 필터 목록
        widths = {queryRef: px} 컬럼 너비 (헤더는 줄바꿈되므로 값 기준으로 좁게)"""
        s = STYLE["table"]
        objects = {
            "columnHeaders": [props(fontColor=color(s["header_font"]), backColor=color(s["header_bg"]),
                                    fontSize=s["font_size"], bold=True, fontFamily=FONT["family"],
                                    wordWrap=True)],   # 헤더 줄바꿈 (최대 2줄 기준으로 너비 계산)
            "values": [props(fontSize=s["font_size"], fontColor=color(s["font"]), fontFamily=FONT["family"],
                             backColorPrimary=color(COLOR["surface"]), backColorSecondary=color(COLOR["band"]),
                             fontColorPrimary=color(s["font"]), fontColorSecondary=color(s["font"]),
                             wordWrap=False)],   # 값은 항상 한 줄 (줄바꿈은 헤더만)
            "grid": [props(gridHorizontal=True, gridHorizontalColor=color(s["grid"]),
                           gridVertical=True, gridVerticalColor=color(s["grid"]), outlineColor=color(s["grid"]))],
        }
        if vtype == "pivotTable":
            objects["rowHeaders"] = [props(fontSize=s["font_size"], fontFamily=FONT["family"])]
        for ref in highlight or ():   # 필터 대상 컬럼: 헤더 글자색 강조
            objects["columnHeaders"].append({"properties": {"fontColor": color(s["filtered_header_font"])},
                                             "selector": {"metadata": ref}})
        if widths:
            objects["columnWidth"] = [{"properties": {"value": lit(w)}, "selector": {"metadata": ref}}
                                      for ref, w in widths.items()]
        self.chart(vid, pos, vtype, roles, title_text, objects, framed=framed, subtitle=subtitle)
        if filters:
            self.visuals[-1]["filterConfig"] = {"filters": filters}
        if field_param:   # Values 역할의 컬럼들이 필드 매개 변수로 바뀜
            self.visuals[-1]["visual"]["query"]["queryState"]["Values"]["fieldParameters"] = [field_param]

    # --- 필터 ---
    def slicer(self, vid, pos, field, mode="Dropdown", defaults=None, filter_column=None):
        """defaults: 처음 선택된 값 목록 (저장된 슬라이서 선택 상태)
        filter_column: 선택 상태를 저장할 컬럼 (필드 매개 변수는 숨김 '_fields' 컬럼의 NAMEOF 값으로 저장)"""
        s = STYLE["filter"]
        value = props(textSize=s["value_size"], fontColor=color(s["value_color"]), fontFamily=FONT["family"])
        single = mode == "Single"   # 단일 선택 강제 드롭다운 (Reset 등으로 비면 첫 항목 자동 선택)
        mode = "Dropdown" if single else mode
        objects = {"data": [props(mode=mode)], "header": [props(show=False)]}
        if mode in ("Between", "Before", "After"):  # 날짜: 입력칸만 (아래 슬라이더 숨김 -> 모든 필터 같은 높이)
            objects["slider"] = [props(show=False)]
        else:  # 드롭다운 / 목록(Basic)
            objects["items"] = [value]
        if single:
            objects["selection"] = [props(singleSelect=True, strictSingleSelect=True)]
        elif mode in ("Dropdown", "Basic"):  # 다중 선택 허용 (체크박스 + Select all)
            objects["selection"] = [props(singleSelect=False, selectAllCheckboxEnabled=True)]
        if defaults:
            src = field["field"]["Column"]
            entity, prop = src["Expression"]["SourceRef"]["Entity"], filter_column or src["Property"]
            ref = {"Column": {"Expression": {"SourceRef": {"Source": "s"}}, "Property": prop}}
            if mode == "Between":  # 날짜 범위 (start, end): start <= 날짜 < end + 1일 (Desktop 저장 형식)
                start, end = defaults
                dt = lambda d: {"Literal": {"Value": f"datetime'{d.isoformat()}T00:00:00'"}}
                # 슬라이서 칸에 보이는 시작/끝 날짜는 data.startDate/endDate, 실제 적용은 general.filter (둘 다 필요)
                objects["data"] = [props(mode=mode, startDate={"expr": dt(start)}, endDate={"expr": dt(end)})]
                cond = {"And": {
                    "Left": {"Comparison": {"ComparisonKind": 2, "Left": ref, "Right": dt(start)}},
                    "Right": {"Comparison": {"ComparisonKind": 3, "Left": ref,
                                             "Right": dt(end + datetime.timedelta(days=1))}}}}
                objects["general"] = [{"properties": {"filter": {"filter": {
                    "Version": 2, "From": [{"Name": "s", "Entity": entity, "Type": 0}],
                    "Where": [{"Condition": cond}]}}}}]
            else:  # 목록 선택
                objects["general"] = slicer_filter(entity, prop, defaults)
        self.chart(vid, pos, "slicer", {"Values": [field]}, objects=objects, framed=False)

    def filter_popup(self, filters, columns_field=None):
        """필터 팝업: 상단 Search 버튼으로 열림. 2열 격자, 모든 칸 같은 높이 (이름 위 + 선택창 아래)
        filters: [(vid, field, 이름, mode[, span[, defaults]])] (span 무시, 모두 1칸)
        숨겨진 슬라이서도 선택값은 계속 적용됨. 팝업이 열려 있는 동안 결과 표는 숨김 -> 필터 바꾸는 중엔 조회 안 함
        책갈피: filters_open(팝업 표시 + 표 숨김), search(팝업 닫기 + 표 표시), filters_close(팝업 닫기, 안내 표시)"""
        L, s = LAYOUT, STYLE["filter"]
        cols, pad, w = L["fpop_cols"], L["fpop_pad"], L["fpop_w"]
        lh, ch, rg, cg = L["fpop_label_h"], L["fpop_control_h"], L["fpop_row_gap"], L["fpop_col_gap"]
        n_rows = -(-len(filters) // cols)
        assert n_rows <= L["fpop_max_rows"], f"필터는 최대 {cols * L['fpop_max_rows']}개까지: {self.name}"
        x0, y0 = (L["page_w"] - w) / 2, L["crumb_y"] + L["crumb_h"] + 6
        h = L["fpop_head_h"] + n_rows * (lh + ch) + (n_rows - 1) * rg + L["fpop_foot_h"]
        cell_w = (w - 2 * pad - cg * (cols - 1)) / cols

        self._open_group("grp_filters")
        self.popup_frame("fpop", (x0, y0, w, h), "Filters", f"bm_filters_close_{self.name}")
        self._filter_cells(filters, x0, y0, cell_w)
        self._filter_footer(x0, y0, w, h, with_columns=columns_field is not None)
        group = self._close_group("Filter popup")
        extra = []
        if columns_field is not None:  # 필터 팝업 위에 열리는 컬럼 선택 팝업 (별도 그룹, Columns 버튼으로만 열림)
            extra = self.columns_popup(columns_field)
        self._filter_bookmarks(group, extra)

    def columns_popup(self, field):
        """Columns 버튼으로 여는 체크박스 목록 (필드 매개 변수 슬라이서). 선택한 컬럼만 표에 표시, 없으면 전체.
        Done = 이 팝업만 닫기 (필터 팝업으로 복귀). 실제 반영은 필터 팝업의 Search"""
        L = LAYOUT
        pad, w = L["fpop_pad"], L["cpop_w"]
        n = int(field.get("count", 20))
        list_h = min(L["cpop_max_h"] - L["fpop_head_h"] - L["fpop_foot_h"], n * L["cpop_item_h"] + 36)
        h = L["fpop_head_h"] + list_h + L["fpop_foot_h"]
        x0, y0 = (L["page_w"] - w) / 2, L["crumb_y"] + L["crumb_h"] + 6
        close = f"bm_columns_close_{self.name}"
        self._open_group("grp_columns")
        self.popup_frame("cpop", (x0, y0, w, h), "Columns", close)
        # 처음엔 모든 컬럼 체크. 필드 매개 변수 슬라이서의 선택은 숨김 '<매개변수>_fields' 컬럼에
        # NAMEOF 값('테이블'[컬럼])으로 저장됨 (화면 이름이 아님)
        tbl = field["field"]["field"]["Column"]["Expression"]["SourceRef"]["Entity"]
        self.slicer("cpop_list", (x0 + pad, y0 + L["fpop_head_h"], w - 2 * pad, list_h), field["field"], "Basic",
                    defaults=field.get("refs"), filter_column=f"{tbl}_fields")
        st = STYLE["done_button"]
        bw, bh = L["action_btn_w"], L["action_btn_h"]
        bstate = {"font": st["font"], "bold": False}
        self.button("cpop_done", (x0 + w - pad - bw, y0 + h - (L["fpop_foot_h"] + bh) / 2, bw, bh), st["label"],
                    {"type": "Bookmark", "bookmark": close, "tooltip": st["tooltip"]}, st["size"],
                    {"default": bstate, "hover": bstate, "press": bstate},
                    background=st["background"], radius=L["radius"], border=st["border"])
        group = self._close_group("Columns popup")
        for action, hidden in (("open", False), ("close", True)):
            self.bookmarks.append(self.bookmark_json(
                f"bm_columns_{action}_{self.name}", f"{action.title()} columns - {self.display}",
                [(vid, vtype, hidden) for vid, vtype in group]))
        return group

    def popup_frame(self, prefix, pos, title, close_bookmark):
        """팝업 공통 틀: 뒤 배경 어둡게 + 강조 테두리 창 + 제목 + 닫기(✕). _hidden_group 안에서 호출"""
        L = LAYOUT
        x0, y0, w, h = pos
        # 뒤 배경 어둡게 (Power BI엔 블러가 없어 반투명 오버레이로 대신). 페이지 전체를 덮어 팝업 밖 클릭도 막음
        empty = {"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": ""}]}]}}]}
        self.add(f"{prefix}_overlay", (0, 0, L["page_w"], L["page_h"]), {
            "visualType": "textbox", "objects": empty,
            "visualContainerObjects": {
                "background": [props(show=True, color=color(COLOR["overlay"]), transparency=L["overlay_transparency"])],
                "border": [props(show=False)],
            },
        })
        # 팝업 창: 강조 테두리 (accent 색, 두껍게) + 그림자
        self.add(f"{prefix}_panel", (x0, y0, w, h), {
            "visualType": "textbox", "objects": empty,
            "visualContainerObjects": {
                "background": [props(show=True, color=color(STYLE["panel"]["background"]), transparency=0)],
                "border": [props(show=True, color=color(COLOR["accent"]), radius=L["radius"], width=L["popup_border_w"])],
                "dropShadow": [props(show=True)],
            },
        })
        pad = L["fpop_pad"]
        self.text(f"{prefix}_title", (x0 + pad, y0 + 8, 300, TEXT_H["title"]), [(title, STYLE["title"])])
        close = {"font": COLOR["text_muted"], "bold": True}
        self.button(f"{prefix}_close", (x0 + w - 44, y0 + 10, 28, 28), STYLE["popup"]["close_label"],
                    {"type": "Bookmark", "bookmark": close_bookmark}, STYLE["popup"]["item_size"],
                    {"default": close, "hover": {"font": COLOR["text"], "bold": True}, "press": close})

    def _filter_cells(self, filters, x0, y0, cell_w):
        L, s = LAYOUT, STYLE["filter"]
        cols, pad = L["fpop_cols"], L["fpop_pad"]
        lh, ch, rg, cg = L["fpop_label_h"], L["fpop_control_h"], L["fpop_row_gap"], L["fpop_col_gap"]
        cells = {}
        for i, (vid, field, label, mode, *rest) in enumerate(filters):
            r, c = divmod(i, cols)
            x = x0 + pad + c * (cell_w + cg)
            y = y0 + L["fpop_head_h"] + r * (lh + ch + rg)
            cells[vid] = (x, y + lh)
            self.text(f"{vid}_label", (x, y, cell_w, lh), [(label, STYLE["label"])])
            if field is PRESET_FIELD:   # Period + Custom 버튼 (Date range 칸은 아래 DATE_FIELD에서)
                self._period_cell(vid, (x, y + lh, cell_w, ch), rest[1])
            elif field is DATE_FIELD and self._period_vids:
                self._date_cell(vid, (x, y + lh, cell_w, ch))
            else:
                self.slicer(vid, (x, y + lh, cell_w, ch), field, mode, defaults=rest[1] if len(rest) > 1 else None)
        if self._period_vids:
            self._period_bookmarks()

    # --- 기간: 프리셋 드롭다운 + [Custom] 버튼. Date range는 Custom일 때만 보이고 적용됨 ---
    # 숨겨진 슬라이서도 선택값은 적용되므로, 모드를 바꿀 때 책갈피가 두 슬라이서 선택값도 함께 맞춤:
    #   presets 모드 = 드롭다운 표시 + 첫 프리셋 선택, Date range 숨김 + 선택 해제
    #   custom  모드 = 'Custom dates' 표시 + CUSTOM_PRESET(전체 기간) 선택, Date range 표시 (사용자가 입력)
    _period_vids = None

    def _period_cell(self, vid, pos, defaults):
        L, st = LAYOUT, STYLE["custom_button"]
        x, y, w, h = pos
        bw = L["action_btn_w"]
        self.slicer(vid, (x, y, w - bw - 8, h), PRESET_FIELD, "Single", defaults=defaults)
        self.text(f"{vid}_custom_text", (x, y, w - bw - 8, h), [(st["custom_text"], STYLE["body"])])
        bstate = {"font": st["font"], "bold": False}
        for key in ("custom", "presets"):
            self.button(f"{vid}_{key}_btn", (x + w - bw, y + (h - L["action_btn_h"]) / 2, bw, L["action_btn_h"]),
                        st[f"{key}_label"],
                        {"type": "Bookmark", "bookmark": f"bm_period_{key}_{self.name}", "tooltip": st[f"{key}_tooltip"]},
                        st["size"], {"default": bstate, "hover": bstate, "press": bstate},
                        background=st["background"], radius=L["radius"], border=st["border"])
        self._period_vids = {"preset": vid}
        self._set_hidden(f"{vid}_custom_text", f"{vid}_presets_btn")

    def _date_cell(self, vid, pos):
        self.slicer(vid, pos, DATE_FIELD, "Between")
        x, y, w, h = pos
        self.text(f"{vid}_off", (x, y, w, h), [(STYLE["custom_button"]["date_off_text"], STYLE["note"])])
        self._period_vids["date"] = vid
        self._set_hidden(vid)

    def _set_hidden(self, *vids):
        for v in self.visuals:
            if v["name"] in vids:
                v["isHidden"] = True

    def _period_bookmarks(self):
        p, d = self._period_vids["preset"], self._period_vids.get("date")
        preset_filter = lambda value: slicer_filter("period_preset", "preset", [value])
        for mode in ("presets", "custom"):
            custom = mode == "custom"
            show = {p: not custom, f"{p}_custom_btn": not custom, f"{p}_custom_text": custom,
                    f"{p}_presets_btn": custom}
            if d:
                show.update({d: custom, f"{d}_off": not custom})
            vtype = {p: "slicer", **({d: "slicer"} if d else {})}
            states = [(v, vtype.get(v, "actionButton" if v.endswith("_btn") else "textbox"), not s)
                      for v, s in show.items()]
            data = {p: preset_filter(CUSTOM_PRESET if custom else PERIOD_PRESETS[0][0])}
            if d:
                data[d] = None   # 선택 해제 (custom 모드에서도 빈 상태로 시작 -> 사용자가 날짜 입력)
            self.bookmarks.append(self.bookmark_json(f"bm_period_{mode}_{self.name}",
                                                     f"Period {mode} - {self.display}", states, data=data))
    def _filter_footer(self, x0, y0, w, h, with_columns=False):
        """하단: 왼쪽 [Columns] (컬럼 선택 팝업), 오른쪽 [Search] [Reset]  (Search = 확인 및 조회)"""
        L, pad = LAYOUT, LAYOUT["fpop_pad"]
        bw, bh = L["action_btn_w"], L["action_btn_h"]
        by = y0 + h - (L["fpop_foot_h"] + bh) / 2
        rx = x0 + w - pad - bw
        buttons = [("fpop_columns", "columns_button", x0 + pad,
                    {"type": "Bookmark", "bookmark": f"bm_columns_open_{self.name}"})] if with_columns else []
        for vid, key, bx, link in buttons + [
                ("fpop_reset", "reset_button", rx, {"type": "ClearAllSlicers"}),
                ("fpop_search", "apply_button", rx - 8 - bw, {"type": "Bookmark", "bookmark": self.search_bookmark})]:
            st = STYLE[key]
            bstate = {"font": st["font"], "bold": False}
            self.button(vid, (bx, by, bw, bh), st["label"], {**link, "tooltip": st["tooltip"]}, st["size"],
                        {"default": bstate, "hover": bstate, "press": bstate},
                        background=st["background"], radius=L["radius"], border=st.get("border"))

    def _filter_bookmarks(self, group, always_closed=()):
        """always_closed: 필터 팝업 열기/닫기/조회 때 항상 닫혀 있어야 하는 그룹 (컬럼 선택 팝업)"""
        hint = [("search_hint_text", "textbox")]
        def states(popup_hidden, result_hidden):
            return ([(v, t, popup_hidden) for v, t in group] + [(v, t, True) for v, t in always_closed]
                    + [(v, t, result_hidden) for v, t in self.gate_results]
                    + [(v, t, not result_hidden) for v, t in hint])
        self.bookmarks += [
            self.bookmark_json(f"bm_filters_open_{self.name}", f"Open filters - {self.display}", states(False, True)),
            self.bookmark_json(f"bm_filters_close_{self.name}", f"Close filters - {self.display}", states(True, True)),
            self.bookmark_json(self.search_bookmark, f"Search - {self.display}", states(True, False)),
        ]

    # --- 상단 바 ---
    def top_bar(self, with_export=False, with_search=False):
        """맨 위 리포트 이름 바: 왼쪽 = 카테고리 › 코드 리포트명, 오른쪽 = [Search] [Export] [Home]
        Search = 필터 팝업 (팝업 안 Search = 확인 및 조회, Reset = 모든 필터 해제)
        Export = 다운로드 형식 팝업, Home = 홈(리포트 목록)으로 이동 (열려 있던 팝업은 모두 닫힘)
        버튼 자리는 모든 페이지에서 같은 위치 (없는 버튼은 빈칸)"""
        L = LAYOUT
        x0, y0, w, h = L["content_x"], L["crumb_y"], L["content_w"], L["crumb_h"]
        self.panel("crumb_panel", (x0, y0, w, h))
        bw, bh, g = L["action_btn_w"], L["action_btn_h"], L["top_btn_gap"]
        by = y0 + (h - bh) / 2
        mx = x0 + w - 12 - bw          # Home (맨 오른쪽)
        ex = mx - g - bw               # Export
        sx = ex - g - bw               # Search
        self.crumb("page_crumb", (x0, y0, sx - 16 - x0, h))
        for vid, key, x, show, link in (
                ("btn_search", "search_button", sx, with_search,
                 {"type": "Bookmark", "bookmark": f"bm_filters_open_{self.name}"}),
                ("btn_export", "export", ex, with_export,
                 {"type": "Bookmark", "bookmark": f"bm_export_open_{self.name}"}),
                ("btn_menu", "menu_button", mx, True, goto_link(HOME[0]))):
            if not show:
                continue
            st = STYLE[key]
            bstate = {"font": st["font"], "bold": False}
            self.button(vid, (x, by, bw, bh), st["label"], {**link, "tooltip": st.get("tooltip", st["label"])},
                        st["size"], {"default": bstate, "hover": bstate, "press": bstate},
                        background=st["background"], radius=L["radius"], border=st.get("border"))

    # --- 책갈피 ---
    @property
    def search_bookmark(self):
        return f"bm_search_{self.name}"

    def crumb(self, vid, panel_pos):
        """메뉴 경로 바 안의 글자 (카테고리 › 코드 리포트명). 바의 정확히 세로 가운데:
        글상자는 글자를 위에서부터 그리므로 안쪽 여백 0 + 글자 한 줄 높이(LINE_H)로 만들고 바 가운데에 배치"""
        x, y, w, h = panel_pos
        lh = LINE_H["title"]
        self.text(vid, (x + 16, y + (h - lh) / 2, w - 24, lh), [
            (CATEGORY_OF[self.name] + "  ›  ", STYLE["breadcrumb"]), (self.display, STYLE["title"])], padding=0)

    def search_gate(self, result_vids, pos):
        """조회 전에는 결과를 숨기고 안내만 표시. 숨겨진 비주얼은 쿼리를 실행하지 않으므로
        메뉴로 들어와도 조회가 일어나지 않음. Search 버튼 = 결과 표시 + 안내 숨김 책갈피"""
        hidden = [v for v in self.visuals if v["name"] in result_vids]
        for v in hidden:
            v["isHidden"] = True
        x, y, w, h = pos
        self.text("search_hint_text", (x + 24, y + 24, w - 48, 60),
                  [("Click Search to set the filters and load data.", STYLE["note"])])
        self.gate_results = [(v["name"], v["visual"]["visualType"]) for v in hidden]  # 책갈피는 filter_popup에서

    def bookmark_json(self, name, display, states, navigate=False, data=None):
        """표시 책갈피: states = [(비주얼, 타입, 숨김여부)]. 대상 비주얼에만 적용
        data = {슬라이서: objects.general 또는 None(선택 해제)} -> 그 슬라이서 선택값도 바꿈. 없으면 필터/데이터는 안 건드림"""
        data = data or {}
        names = [vid for vid, _, _ in states]
        containers, groups = {}, {}
        for vid, vtype, hidden in states:
            if vtype == "group":  # 그룹(팝업) 표시 상태는 visualContainerGroups에
                groups[vid] = {"isHidden": hidden}
                continue
            sv = {"visualType": vtype, "objects": {}}
            if vid in data:   # Desktop 책갈피 형식: 선택값 = objects.merge.general, 해제 = objects.remove.general
                sv["objects"] = ({"merge": {"general": data[vid]}} if data[vid] is not None
                                 else {"remove": {"general": [{"properties": {"filter": {}}}]}})
            if hidden:
                sv["display"] = {"mode": "hidden"}
            containers[vid] = {"singleVisual": sv}
        return {
            "$schema": f"{SCHEMA}/bookmark/1.0.0/schema.json",
            "displayName": display,
            "name": name,
            "options": {"targetVisualNames": names, "applyOnlyToTargetVisuals": True,
                        "suppressData": not data, "suppressActiveSection": not navigate},
            "explorationState": {
                "version": "1.3",
                "activeSection": self.name,
                "sections": {self.name: {"visualContainers": containers,
                                         **({"visualContainerGroups": groups} if groups else {})}},
            },
        }

    def export_popup(self, measures=None):
        """Export 버튼으로 여는 다운로드 팝업: 형식별 버튼 (Excel, CSV, PDF, Word, PowerPoint)
        measures = [(형식 이름, 테이블, 측정값)] - 게시된 Paginated Report URL (config/powerbi.json 설정 시)
        None이면 설정 전: 버튼 비활성 + 안내 문구"""
        L, s = LAYOUT, STYLE["export"]
        pad, w = L["fpop_pad"], L["xpop_w"]
        items = measures or [(label, None, None) for label in PAGINATED["formats"].values()]
        note_h = 30 if measures else 64
        h = L["fpop_head_h"] + note_h + len(items) * (L["xpop_item_h"] + L["xpop_gap"]) + pad
        x0, y0 = (L["page_w"] - w) / 2, L["crumb_y"] + L["crumb_h"] + 6
        self._open_group("grp_export")
        self.popup_frame("xpop", (x0, y0, w, h), "Export", f"bm_export_close_{self.name}")
        note = s["popup_note"] if measures else s["popup_not_ready"]
        self.text("xpop_note", (x0 + pad, y0 + L["fpop_head_h"] - 6, w - 2 * pad, note_h), [(note, STYLE["data_note"])])
        y = y0 + L["fpop_head_h"] + note_h
        for i, (label, table, m) in enumerate(items):
            on = m is not None
            st = {"font": s["font"] if on else COLOR["text_muted"], "bold": False}
            link = {"type": "WebUrl", "webUrl": measure_expr(m, table), "tooltip": s["download_tooltip"]} if on else None
            self.button(f"xpop_fmt{i}", (x0 + pad, y, w - 2 * pad, L["xpop_item_h"]), label, link, s["size"],
                        {"default": st, "hover": st, "press": st},
                        align="left", background=s["background"] if on else COLOR["page_bg"], radius=L["radius"], border=COLOR["border"])
            y += L["xpop_item_h"] + L["xpop_gap"]
        group = self._close_group("Export popup")
        for action, hidden in (("open", False), ("close", True)):
            self.bookmarks.append(self.bookmark_json(
                f"bm_export_{action}_{self.name}", f"{action.title()} export - {self.display}",
                [(vid, vtype, hidden) for vid, vtype in group]))

    def to_json(self):
        L = LAYOUT
        height = getattr(self, "height", L["page_h"])
        return {
            "$schema": f"{SCHEMA}/page/1.0.0/schema.json",
            "name": self.name, "displayName": self.display,
            # 모든 페이지 화면 폭에 맞춤: 창 비율이 16:9가 아닐 때 페이지 위/아래에 생기는 회색 여백 제거
            # (페이지 안쪽 여백은 상하좌우 모두 margin 12px로 동일)
            "displayOption": "FitToWidth",
            "height": height, "width": L["page_w"],
            "objects": {"background": [props(color=color(STYLE["page"]["background"]), transparency=0)]},
        }


# =====================================================================
# 4. 페이지 정의 (사양 기반 자동 생성)
# =====================================================================
L = LAYOUT
X0, CW, G, BOTTOM = L["content_x"], L["content_w"], L["gutter"], L["bottom"]
PRESET_FIELD = col("period_preset", "preset", "Period")   # 기간 프리셋 드롭다운 (기본 = 첫 항목)
DATE_FIELD = col("dim_date", "date", "Date range")         # 시작일 ~ 종료일 (프리셋 범위 안에서, Custom이면 전체)


# --- 표 컬럼 너비: 값 폭과 '헤더 2줄' 폭 중 큰 값 ---
CHAR_PX = {"data": 7.0, "header": 7.4}   # 10pt Segoe UI 평균 글자 폭(px): 보통 / 굵게
COL_PAD, COL_MIN, COL_MAX = 18, 48, 360
_csv_cache = {}


def csv_column(table, column):
    """data/<table>.csv의 한 컬럼 값 목록 (캐시)"""
    if table not in _csv_cache:
        with open(ROOT / "data" / f"{table}.csv", encoding="utf-8") as f:
            _csv_cache[table] = list(csv.DictReader(f))
    return [r.get(column, "") for r in _csv_cache[table]]


def display_len(v, kind):
    """화면에 보이는 글자 수 (숫자는 천 단위 쉼표 + 소수 2자리)"""
    if kind == "number" and v not in ("", None):
        try:
            x = float(v)
            return len(f"{x:,.0f}" if x == int(x) else f"{x:,.2f}")
        except ValueError:
            pass
    return len(str(v))


def header_two_lines(header):
    """헤더를 두 줄로 나눌 때 긴 줄의 글자 수 (가장 균형 있게 나누는 지점)"""
    words = header.split()
    if len(words) < 2:
        return len(header)
    return min(max(len(" ".join(words[:i])), len(" ".join(words[i:]))) for i in range(1, len(words)))


def column_width(table, column, header, kind):
    vals = csv_column(table, column)
    value_px = max((display_len(v, kind) for v in vals), default=0) * CHAR_PX["data"]
    header_px = header_two_lines(header) * CHAR_PX["header"]
    return int(min(COL_MAX, max(COL_MIN, value_px, header_px) + COL_PAD))


def filtered_columns(fact, plan):
    """필터 팝업의 필터가 걸리는 결과 컬럼의 queryRef 목록 (헤더 강조용)
    기간/날짜 = 해당 날짜 컬럼, 차원 필터 = 같은 차원·속성의 결과 컬럼, 결과 컬럼 필터 = 그 컬럼"""
    from spec_rules import DIM_TABLE as _DT
    refs = []
    shown = [c for c in fact["columns"] if not c["technical"]]
    for f in plan:
        k = f["kind"]
        if k in ("period", "between", "before", "fact"):
            hits = [c for c in shown if c["name"] == f["column"] and not c.get("from_dim")]
        elif k == "dim":   # 차원 키는 관계로 연결된 컬럼만 실제로 필터됨 (같은 차원 키가 여러 개면 첫 번째)
            links = dim_links(fact)
            hits = [c for c in shown if c.get("dim") and _DT[c["dim"]] == f["table"] and c.get("attr") == f["column"]
                    and (c.get("from_dim") or links.get(c["dim"]) == c["name"])]
        else:   # Month / Year: 결과 컬럼에 없음
            hits = []
        for c in hits:
            t, cname = column_ref(fact, c)
            if f"{t}.{cname}" not in refs:
                refs.append(f"{t}.{cname}")
    return refs


def goto_link(target):
    """페이지 이동 버튼 동작 = goto 책갈피 (이동하면서 모든 리포트 페이지의 팝업을 닫음). 홈 포함"""
    return {"type": "Bookmark", "bookmark": f"bm_goto_{target}"}


def first_sentence(text, limit=220):
    s = re.split(r"(?<=\.)\s", (text or "").strip())[0]
    return s if len(s) <= limit else s[:limit - 1].rstrip() + "…"


def filter_entries(report, fact, plan):
    """spec_rules.plan_filters 결과 -> filter_popup 입력 [(vid, field, 라벨, 모드[, 칸수])]"""
    ent, out = fact["entity"], []
    for i, f in enumerate(plan):
        vid = f"sl_{i}"
        if f["kind"] == "period":
            # Period = 프리셋 (단일 선택 강제, 기본 This month (to yesterday)), Date range = 시작일 ~ 종료일
            out.append((f"{vid}_preset", PRESET_FIELD, "Period", "Single", 1, [PERIOD_PRESETS[0][0]]))
            out.append((vid, DATE_FIELD, "Date range", "Between"))
        elif f["kind"] == "between":
            out.append((vid, col(ent, f["column"], f["label"]), f["label"], "Between", 2))
        elif f["kind"] == "before":
            out.append((vid, col(ent, f["column"], f["label"]), f["label"], "Before"))
        elif f["kind"] == "datepart":
            out.append((vid, col("dim_date", f["column"], f["label"]), f["label"], "Dropdown"))
        elif f["kind"] == "dim":
            out.append((vid, col(f["table"], f["column"], f["label"]), f["label"], "Dropdown"))
        else:
            out.append((vid, col(ent, f["column"], f["label"]), f["label"], "Dropdown"))
    # 기간 필터(Period 프리셋 + Date range)는 첫 줄에 나란히
    period = [e for e in out if e[2] in ("Period", "Date range") and e[1] in (PRESET_FIELD, DATE_FIELD)]
    return period + [e for e in out if e not in period]


def page_report(name):
    """리포트 1개 = 상단 바 + 필터 패널(엑셀 Filter) + 결과 표(엑셀 Result 컬럼 순서)"""
    code = CODE_OF[name]
    report, fact = REPORTS[code], CATALOG["facts"].get(code)
    p = Page(name, DISPLAY[name])
    if fact is None:  # 엑셀에 결과 컬럼이 아직 없는 리포트
        p.top_bar()
        y = L["filter_y"]
        p.panel("pending_panel", (X0, y, CW, 160))
        p.text("pending_text", (X0 + 24, y + 24, CW - 48, 120), [
            ("Specification pending. ", STYLE["title"]),
            (f"Result columns for {code} are not defined yet in {SPEC['source']} (sheet {report['sheet']}).",
             STYLE["note"])])
        return p
    plan, primary, _ = plan_filters(report, fact)
    balances = balance_measures(code, fact, primary)
    ent = fact["entity"]
    entries = filter_entries(report, fact, plan)
    # 결과 표 = 엑셀 Result 컬럼 전체 (순서/이름 그대로, 기술 컬럼 제외)
    seen, widths, labels, fields = {}, {}, [], []
    cols_tbl = f"cols_{code.lower()}"   # 컬럼 선택 필드 매개 변수 (build_model.field_parameter_table)
    for c in (c for c in fact["columns"] if not c["technical"]):
        seen[c["header"]] = seen.get(c["header"], 0) + 1
        label = c["header"] if seen[c["header"]] == 1 else f"{c['header']} ({seen[c['header']]})"
        labels.append(label)
        t, cname = column_ref(fact, c)   # 차원 속성은 차원 테이블 컬럼
        if c["name"] in balances and not c.get("from_dim"):   # 잔액 = 측정값 (build_model.balance_measure_tmdl)
            mname = balances[c["name"]][0]
            widths[f"{t}.{mname}"] = column_width(t, c["name"], label, c["kind"])
            fields.append(measure(mname, label, table=t))
            continue
        widths[f"{t}.{cname}"] = column_width(t, cname, label, c["kind"])
        fields.append(col(t, cname, label))
    n_cols = len(widths)
    # 표 = 실제 컬럼 전체 + '이 범위는 필드 매개 변수(cols_<code>)가 결정' 표시 (Desktop 저장 형식)
    #  -> Columns 체크박스에서 고른 컬럼만 표시
    values = fields
    field_param = {"parameterExpr": {"Column": {"Expression": {"SourceRef": {"Entity": cols_tbl}}, "Property": cols_tbl}},
                   "index": 0, "length": len(fields)}
    report_id = PAGINATED["report_ids"].get(code)
    p.top_bar(with_export=True, with_search=True)  # Search = 필터 팝업, Export = 다운로드 팝업
    # 결과 영역 = 흰 패널(항상 표시) + 좌측 상단 메뉴 경로(항상 표시, 조회 전후 같은 스타일) + 그 아래 표
    x, y, tw, th = X0, L["filter_y"], CW, BOTTOM - L["filter_y"]
    p.panel("result_panel", (x, y, tw, th))
    p.table("tbl_result", (x + 8, y + 8, tw - 16, th - 16), {"Values": values}, framed=False, widths=widths,
            highlight=filtered_columns(fact, plan), field_param=field_param)
    p.search_gate({"tbl_result"}, (x, y, tw, th))  # Search 누르기 전엔 표 숨김(조회 안 함), 안내 문구만
    p.filter_popup(entries, {"field": col(cols_tbl, cols_tbl, "Columns"), "count": n_cols,
                               "refs": [f"'{f['Expression']['SourceRef']['Entity']}'[{f['Property']}]"
                                        for f in (next(iter(fp["field"].values())) for fp in fields)]})  # Column 또는 Measure; 처음엔 숨김, 상단 Search로 열기
    p.export_popup([(label, ent, f"Export {fmt} {code}") for fmt, label in PAGINATED["formats"].items()]
                   if report_id else None)
    return p


def page_home():
    """홈: 카테고리 카드를 3열로 (위에서부터 가장 짧은 열에 채움). 카드 안 버튼 클릭 -> 리포트"""
    p = Page(*HOME)
    s = STYLE["menu"]
    m, gap, pad = L["home_margin"], L["home_col_gap"], L["home_pad"]
    cat_h, btn_h, btn_gap, card_gap = L["home_cat_h"], L["home_btn_h"], L["home_btn_gap"], L["home_card_gap"]
    n_cols = L["home_cols"]
    col_w = (L["page_w"] - 2 * m - (n_cols - 1) * gap) / n_cols
    col_y = [m] * n_cols
    b = s["button"]
    # 알파벳 순서 유지: 위->아래, 왼쪽->오른쪽으로 이어서 채우고, 열 높이가 가장 고르게 되는 지점에서 끊음
    heights = [pad + cat_h + 8 + len(pages) * (btn_h + btn_gap) + pad + card_gap for _, pages in MENU]
    best = None
    for cuts in itertools.combinations(range(1, len(MENU)), n_cols - 1):
        bounds = (0, *cuts, len(MENU))
        tallest = max(sum(heights[a:z]) for a, z in zip(bounds, bounds[1:]))
        if best is None or tallest < best[0]:
            best = (tallest, bounds)
    bounds = best[1]
    col_of = {i: k for k in range(n_cols) for i in range(bounds[k], bounds[k + 1])}
    for ci, (category, pages) in enumerate(MENU):
        k = col_of[ci]
        x, y = m + k * (col_w + gap), col_y[k]
        card_h = pad + cat_h + 8 + len(pages) * (btn_h + btn_gap) + pad
        p.panel(f"menu_panel{ci}", (x, y, col_w, card_h))
        p.text(f"menu_cat{ci}", (x + pad, y + pad, col_w - 2 * pad, cat_h), [(category, s["category"])],
               background=s["category"]["background"], radius=L["radius"])
        by = y + pad + cat_h + 8
        for target, label in pages:
            p.button(f"menu_{target}", (x + pad, by, col_w - 2 * pad, btn_h), b["prefix"] + label,
                     goto_link(target), b["size"],
                     {st: b[st] for st in ("default", "hover", "press")}, align=b["align"])
            by += btn_h + btn_gap
        col_y[k] = y + card_h + card_gap
    p.height = max(L["page_h"], round(max(col_y) - card_gap + m))
    return p


# =====================================================================
# 파일 쓰기
# =====================================================================
def write(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def main():
    if DEF.exists():
        shutil.rmtree(DEF)
    pages = [page_home()] + [page_report(name) for name, _ in PAGES[1:]]  # Home + 엑셀 카테고리 순서
    # 페이지 이동 책갈피: 이동 + 모든 리포트 페이지의 팝업(Filters/Export) 닫기
    # (떠나온 페이지의 팝업도 닫아야, 나중에 페이지 탭 등으로 돌아왔을 때 팝업이 남아 있지 않음)
    all_closed = {q.name: {"visualContainers": {},
                           "visualContainerGroups": {g: {"isHidden": True} for g in q.groups}}
                  for q in pages[1:]}
    group_names = sorted({g for q in pages[1:] for g in q.groups})
    for p in pages:  # 홈 포함
        b = p.bookmark_json(f"bm_goto_{p.name}", f"Go to {p.display}",
                            [(g, "group", True) for g in p.groups], navigate=True)
        b["options"]["targetVisualNames"] = group_names
        b["explorationState"]["sections"] = all_closed
        p.bookmarks.append(b)
    bookmarks = [b for p in pages for b in p.bookmarks]

    write(REPORT / "definition.pbir", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/1.0.0/schema.json",
        "version": "4.0",
        "datasetReference": {"byPath": {"path": "../SalesDashboard.SemanticModel"}},
    })
    write(DEF / "version.json", {"$schema": f"{SCHEMA}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
    write(DEF / "report.json", {
        "$schema": f"{SCHEMA}/report/1.0.0/schema.json",
        "themeCollection": {"baseTheme": {"name": "CY24SU10", "reportVersionAtImport": "5.59",
                                          "type": "SharedResources"}},
        "layoutOptimization": "None",
        "resourcePackages": [{"name": "SharedResources", "type": "SharedResources", "items": [
            {"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]}],
    })
    # 차트 기본 색상 팔레트도 같은 토큰에서 생성
    write(REPORT / "StaticResources/SharedResources/BaseThemes/CY24SU10.json", {
        "name": "CY24SU10",
        "dataColors": COLOR["data"],
        "foreground": COLOR["text"], "background": COLOR["surface"], "tableAccent": COLOR["accent"],
    })
    write(DEF / "pages/pages.json", {"$schema": f"{SCHEMA}/pagesMetadata/1.0.0/schema.json",
                                     "pageOrder": [p.name for p in pages], "activePageName": HOME[0]})
    write(DEF / "bookmarks/bookmarks.json", {"$schema": f"{SCHEMA}/bookmarksMetadata/1.0.0/schema.json",
                                             "items": [{"name": b["name"]} for b in bookmarks]})
    for b in bookmarks:
        write(DEF / f"bookmarks/{b['name']}.bookmark.json", b)
    for p in pages:
        write(DEF / f"pages/{p.name}/page.json", p.to_json())
        for v in p.visuals:
            write(DEF / f"pages/{p.name}/visuals/{v['name']}/visual.json", v)
    print(f"wrote {len(pages)} pages, {sum(len(p.visuals) for p in pages)} visuals -> {REPORT}")


if __name__ == "__main__":
    main()
