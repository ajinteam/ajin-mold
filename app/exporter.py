"""금형 출고 요청서/승인서/보고서 엑셀 생성 (입출고 양식)

시트 3개(= 인쇄 시 각각 별도 페이지)
  1) 출고요청서  : 금형 목록 (用途=직접 입력용 공란, 무게 표시, 업체별 합계)
  2) 출고승인서
  3) 출고보고서
"""
import io
import re
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

KST = timezone(timedelta(hours=9))
THIN = Side(style="thin", color="000000")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GRAY = PatternFill("solid", fgColor="EAEAEA")
FONT = "맑은 고딕"


def fmt_ajin(a: Any) -> str:
    """아진번호는 # 이 이미 있으면 그대로, 없으면 하나만 붙임"""
    s = str(a or "").strip()
    if not s:
        return ""
    return s if "#" in s else "#" + s


def natural_key(s: Any):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(s or ""))]


def weight_of(details: Any) -> Any:
    """상세정보(E~P열)에서 무게(WEIGHT KG) 값을 찾음"""
    if isinstance(details, str):
        try:
            import json
            details = json.loads(details)
        except Exception:
            details = []
    for d in details or []:
        if re.search(r"weight|중량|무게", str(d.get("label", "")), re.I):
            v = str(d.get("value", "")).strip().replace(",", "")
            try:
                f = float(v)
                return int(f) if f.is_integer() else f
            except ValueError:
                return v
    return ""


def sort_items(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """모델명1 오름차순 → 같은 모델은 엑셀 번호 순서"""
    return sorted(items, key=lambda m: (natural_key(m.get("model_name")), m.get("sort_order") or 0, natural_key(m.get("ajin_no"))))


def _cell(ws, ref, value=None, size=10, bold=False, align="left", valign="center", border=False, fill=None, wrap=False, underline=None):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = Font(name=FONT, size=size, bold=bold, underline=underline)
    c.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
    if border:
        c.border = BOX
    if fill:
        c.fill = fill
    return c


def _page(ws, landscape=False):
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False


def build_outbound_workbook(items: List[Dict[str, Any]]) -> bytes:
    items = sort_items(items)
    now = datetime.now(KST)
    d_en = now.strftime("%b %d,%Y")
    d_sl = now.strftime("%Y /%m/%d")

    wb = Workbook()

    # ------------------------------------------------------------ 1. 요청서
    ws = wb.active
    ws.title = "출고요청서"
    _page(ws)
    widths = {"A": 1.5, "B": 5, "C": 14, "D": 11, "E": 15, "F": 30, "G": 9, "H": 8, "I": 7, "J": 16, "K": 26, "L": 12, "M": 9}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    ws.row_dimensions[3].height = 30
    ws.merge_cells("C3:I3")
    _cell(ws, "C3", "金型　入庫・出庫　要請書", size=18, bold=True, underline="single")
    _cell(ws, "J3", "区分", size=10, align="right")
    _cell(ws, "K3", "出庫", size=14, bold=True, align="center", border=True)
    _cell(ws, "L3", d_en, size=10, align="right")
    ws.merge_cells("L3:M3")
    _cell(ws, "C5", "TO: TOMYTEC", size=12, bold=True)
    _cell(ws, "J6", "倉庫", size=10, align="right")
    _cell(ws, "K6", None, size=11, bold=True, align="left", border=True)      # 요청 번호는 직접 입력

    heads = {"B": "主型", "C": "MODEL Name\nCPH #", "D": "AJIN\nMold #", "E": "TOMYTEC\nMold #", "F": "PART",
             "G": "モデル\nコード", "H": "Ref\nNo.", "I": "搬出\n搬入", "J": "入出庫 希望日\n20YY/MM/DD",
             "K": "用途", "L": "移動處", "M": "무게(kg)"}
    ws.row_dimensions[7].height = 36
    for col, txt in heads.items():
        _cell(ws, f"{col}7", txt, size=9, bold=True, align="center", border=True, fill=GRAY, wrap=True)

    r = 8
    start = r
    prev_model = None
    no = 0
    for m in items:
        no += 1
        ws.row_dimensions[r].height = 18
        model = m.get("model_name") or ""
        show_model = model != prev_model
        prev_model = model
        vals = {
            "B": no,
            "C": model if show_model else "",
            "D": fmt_ajin(m.get("ajin_no")),
            "E": m.get("mold_no") or "",
            "F": m.get("part_description") or "",
            "G": "", "H": "",
            "I": "搬出",
            "J": "",
            "K": "",                                   # 금형 사용처: 직접 입력
            "L": m.get("current_warehouse") or "",
            "M": weight_of(m.get("details")),
        }
        for col, v in vals.items():
            c = _cell(ws, f"{col}{r}", v, size=10, bold=(col == "C"), align="center" if col in "BGHIJLM" else "left", border=True)
        r += 1
    end = r - 1
    # 합계
    _cell(ws, f"L{r}", "합계", size=10, bold=True, align="center", border=True, fill=GRAY)
    c = _cell(ws, f"M{r}", f"=SUM(M{start}:M{end})" if end >= start else 0, size=10, bold=True, align="center", border=True, fill=GRAY)
    r += 2

    _cell(ws, f"C{r}", "※金型数が多い時は、行を追加してご使用下さい。", size=9)
    r += 2

    # 업체별 합계
    by_vendor: Dict[str, int] = {}
    for m in items:
        v = m.get("current_warehouse") or "(미지정)"
        by_vendor[v] = by_vendor.get(v, 0) + 1
    sum_top = r
    _cell(ws, f"G{r}", "업체", size=10, bold=True, align="center", border=True, fill=GRAY)
    ws.merge_cells(f"G{r}:H{r}")
    _cell(ws, f"H{r}", None, border=True, fill=GRAY)
    _cell(ws, f"I{r}", "금형", size=10, bold=True, align="center", border=True, fill=GRAY)
    _cell(ws, f"J{r}", "CORE BOX #", size=10, bold=True, align="center", border=True, fill=GRAY)
    r += 1
    first_v = r
    for v in sorted(by_vendor):
        ws.merge_cells(f"G{r}:H{r}")
        _cell(ws, f"G{r}", v, size=10, align="center", border=True)
        _cell(ws, f"H{r}", None, border=True)
        _cell(ws, f"I{r}", by_vendor[v], size=10, align="center", border=True)
        _cell(ws, f"J{r}", None, size=10, align="center", border=True)
        r += 1
    ws.merge_cells(f"G{r}:H{r}")
    _cell(ws, f"G{r}", "합계", size=10, bold=True, align="center", border=True, fill=GRAY)
    _cell(ws, f"H{r}", None, border=True, fill=GRAY)
    _cell(ws, f"I{r}", f"=SUM(I{first_v}:I{r-1})", size=10, bold=True, align="center", border=True, fill=GRAY)
    _cell(ws, f"J{r}", None, border=True, fill=GRAY)

    # 서명
    sr = sum_top
    _cell(ws, f"K{sr}", f"Date: {d_sl}", size=10, align="left")
    _cell(ws, f"K{sr+3}", "AJIN Precision MFG.", size=11, bold=True)
    _cell(ws, f"K{sr+4}", "조 무 연", size=11)
    _cell(ws, f"K{sr+5}", "CHO MOO YEUN", size=10)
    ws.print_title_rows = "7:7"

    # ------------------------------------------------------------ 2. 승인서
    ws2 = wb.create_sheet("출고승인서")
    _page(ws2)
    for k, v in {"A": 3, "B": 5, "C": 14, "D": 12, "E": 16, "F": 22, "G": 12, "H": 12, "I": 12, "J": 12, "K": 22}.items():
        ws2.column_dimensions[k].width = v
    ws2.row_dimensions[4].height = 36
    _cell(ws2, "C4", "金型入出庫承認書", size=24, bold=True)
    _cell(ws2, "C7", "TO: AJIN PRECISION MFG.", size=14, bold=True, underline="single")
    _cell(ws2, "D11", "上記金型の移送を承認いたします。", size=13)
    _cell(ws2, "D14", "移送に関する日時等は、別途　Orient Shipping　担当者とご相談下さい。", size=12)
    _cell(ws2, "K20", f"Date: {now.year}/     /", size=12)
    _cell(ws2, "K22", "TOMYTEC", size=14, bold=True)
    _cell(ws2, "K25", "Masanori Yamazaki", size=12)

    # ------------------------------------------------------------ 3. 보고서
    ws3 = wb.create_sheet("출고보고서")
    _page(ws3)
    for k, v in {"A": 3, "B": 5, "C": 14, "D": 12, "E": 16, "F": 22, "G": 12, "H": 12, "I": 12, "J": 12, "K": 22}.items():
        ws3.column_dimensions[k].width = v
    ws3.row_dimensions[4].height = 36
    _cell(ws3, "C4", "金型入出庫報告書", size=24, bold=True)
    _cell(ws3, "C7", "TO: TOMYTEC", size=14, bold=True, underline="single")
    _cell(ws3, "D11", "上記金型の移送を　　　年　月　日　完了いたしました。", size=13)
    _cell(ws3, "K16", "Date: ", size=12)
    _cell(ws3, "K18", "AJIN Precision MFG.", size=14, bold=True)
    _cell(ws3, "K21", "조 무 연", size=12)
    _cell(ws3, "K22", "CHO MOO YEUN", size=11)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
