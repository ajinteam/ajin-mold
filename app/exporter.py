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


def build_outbound_workbook(items: List[Dict[str, Any]], hide_weight: bool = False) -> bytes:
    items = sort_items(items)
    now = datetime.now(KST)
    d_en = now.strftime("%b %d,%Y")
    d_sl = now.strftime("%Y /%m/%d")

    wb = Workbook()

    # ------------------------------------------------------------ 1. 요청서
    ws = wb.active
    ws.title = "入庫 出庫 要請書"
    _page(ws)
    widths = {"A": 1.5, "B": 5, "C": 14, "D": 11, "E": 15, "F": 30, "G": 9, "H": 8, "I": 7, "J": 16, "K": 26, "L": 12, "M": 9}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    ws.row_dimensions[3].height = 30
    ws.merge_cells("C3:I3")
    _cell(ws, "C3", "金型　入庫・出庫　要請書", size=18, bold=True, underline="single")
    _cell(ws, "J3", "区分", size=10, align="right")
    _cell(ws, "K3", "出庫", size=14, bold=True, align="center", border=True)
    _cell(ws, "C5", "TO: TOMYTEC", size=12, bold=True)
    ws.merge_cells("J5:L5")
    _cell(ws, "J5", d_en, size=10, align="right")                    # 날짜는 L열 안쪽에 두어 M열(무게)을 숨겨도 보이게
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
            "L": m.get("dest") or m.get("current_warehouse") or "",
            "M": weight_of(m.get("details")),
        }
        for col, v in vals.items():
            c = _cell(ws, f"{col}{r}", v, size=10, bold=(col == "C"), align="center" if col in "BGHIJLM" else "left", border=True)
        r += 1
    end = r - 1
    # 합계
    c = _cell(ws, f"M{r}", f"=SUM(M{start}:M{end})" if end >= start else 0, size=10, bold=True, align="center", border=True, fill=GRAY)
    c.number_format = '"합계 "#,##0.##'
    r += 2

    _cell(ws, f"C{r}", "※金型数が多い時は、行を追加してご使用下さい。", size=9)
    r += 2

    # 업체별 합계
    by_vendor: Dict[str, int] = {}
    for m in items:
        v = m.get("dest") or m.get("current_warehouse") or "(미지정)"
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

    if hide_weight:
        ws.column_dimensions["M"].hidden = True            # 무게 열 숨김 (엑셀에서 열 숨김 취소로 다시 표시 가능)

    def _doc_sheet(title, heading, to, body_lines, date_txt, org, name_kr=None, name_en=None, to_rows=None):
        w = wb.create_sheet(title)
        _page(w)
        for k, v in {"A": 3, "B": 5, "C": 14, "D": 12, "E": 16, "F": 22, "G": 12, "H": 12, "I": 12, "J": 12, "K": 22}.items():
            w.column_dimensions[k].width = v
        w.row_dimensions[4].height = 36
        _cell(w, "C4", heading, size=24 if len(heading) < 12 else 20, bold=True)
        _cell(w, "C7", to, size=14, bold=True, underline="single")
        row = 11
        for ln, sz in body_lines:
            _cell(w, f"D{row}", ln, size=sz)
            row += 3
        row += 2
        _cell(w, f"K{row}", date_txt, size=12)
        _cell(w, f"K{row + 2}", org, size=14, bold=True)
        if name_kr:
            _cell(w, f"K{row + 5}", name_kr, size=12)
        if name_en:
            _cell(w, f"K{row + 6 if name_kr else row + 5}", name_en, size=11)
        return w

    # 2. 入出庫承認書
    _doc_sheet("入出庫承認書", "金型入出庫承認書", "TO: AJIN PRECISION MFG.",
               [("上記金型の移送を承認いたします。", 13), ("移送に関する日時等は、別途　Orient Shipping　担当者とご相談下さい。", 12)],
               f"Date: {now.year}/     /", "TOMYTEC", None, "Masanori Yamazaki")
    # 3. 入出庫報告書
    _doc_sheet("入出庫報告書", "金型入出庫報告書", "TO: TOMYTEC",
               [("上記金型の移送を　　　年　月　日　完了いたしました。", 13)],
               "Date: ", "AJIN Precision MFG.", "조 무 연", "CHO MOO YEUN")
    # 4. 入出庫報告書 (返却用)
    _doc_sheet("入出庫報告書(返却用)", "金型入出庫報告書　（返却用）", "TO: TOMYTEC",
               [("上記金型の返却を　　　　年　　月　　日　完了いたしました。", 13)],
               "Date: ", "AJIN Precision MFG.", "조 무 연", "CHO MOO YEUN")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------- 조회 결과 엑셀 (요약 + 목록) ----------------
NO_LOC = "(보관위치 미지정)"


def is_core(ajin: Any) -> bool:
    """아진번호에 '-' 가 있으면 코어 (예: #1-1), 없으면 금형 (예: #1)"""
    return "-" in str(ajin or "")


def summarize(rows: List[Dict[str, Any]]):
    """모델1별 / 업체별(모델1별) 금형·코어 수량 집계"""
    by_model: Dict[str, List[int]] = {}
    by_loc: Dict[str, Dict[str, List[int]]] = {}
    for r in rows:
        mdl = str(r.get("model_name") or "").strip() or "(모델 없음)"
        loc = str(r.get("current_warehouse") or "").strip() or NO_LOC
        i = 1 if is_core(r.get("ajin_no")) else 0
        by_model.setdefault(mdl, [0, 0])[i] += 1
        by_loc.setdefault(loc, {}).setdefault(mdl, [0, 0])[i] += 1
    return by_model, by_loc


def build_query_workbook(rows: List[Dict[str, Any]], scope: str = "전체", parts: Dict[Any, List[Dict[str, Any]]] = None) -> bytes:
    parts = parts or {}
    by_model, by_loc = summarize(rows)
    now = datetime.now(KST).strftime("%Y-%m-%d %H:%M")
    wb = Workbook()
    ws = wb.active
    ws.title = "요약"
    _cell(ws, "A1", f"금형 조회 요약 · {scope}", size=14, bold=True)
    _cell(ws, "A2", f"조회 {len(rows)}건 · {now}", size=9)

    r = 4
    _cell(ws, f"A{r}", "모델1별", size=11, bold=True)
    r += 1
    for c, h in zip("ABCD", ["모델1", "금형", "코어", "합계"]):
        _cell(ws, f"{c}{r}", h, bold=True, align="center", border=True, fill=GRAY)
    r += 1
    tm = tc = 0
    for mdl in sorted(by_model, key=natural_key):
        m, c = by_model[mdl]
        tm += m; tc += c
        for col, v, al in zip("ABCD", [mdl, m, c, m + c], ["left", "center", "center", "center"]):
            _cell(ws, f"{col}{r}", v, align=al, border=True)
        r += 1
    for col, v in zip("ABCD", ["합계", tm, tc, tm + tc]):
        _cell(ws, f"{col}{r}", v, bold=True, align="center", border=True, fill=GRAY)

    r += 3
    _cell(ws, f"A{r}", "업체(보관위치)별", size=11, bold=True)
    r += 1
    for c, h in zip("ABCDE", ["업체", "모델1", "금형", "코어", "합계"]):
        _cell(ws, f"{c}{r}", h, bold=True, align="center", border=True, fill=GRAY)
    r += 1
    for loc in sorted(by_loc):
        sm = sc = 0
        for mdl in sorted(by_loc[loc], key=natural_key):
            m, c = by_loc[loc][mdl]
            sm += m; sc += c
            for col, v, al in zip("ABCDE", [loc, mdl, m, c, m + c], ["left", "left", "center", "center", "center"]):
                _cell(ws, f"{col}{r}", v, align=al, border=True)
            r += 1
        for col, v in zip("ABCDE", [loc + " 소계", "", sm, sc, sm + sc]):
            _cell(ws, f"{col}{r}", v, bold=True, align="center" if col != "A" else "left", border=True, fill=GRAY)
        r += 1
    for col, w in zip("ABCDE", [26, 18, 10, 10, 10]):
        ws.column_dimensions[col].width = w

    ls = wb.create_sheet("목록")
    heads = ["No", "모델명1", "모델명2", "AJIN No", "구분", "MOLD No", "D.W No", "부품 설명 명세", "보관위치", "금형/코어 상태"]
    for i, h in enumerate(heads):
        _cell(ls, f"{chr(65 + i)}1", h, bold=True, align="center", border=True, fill=GRAY)
    for n, row in enumerate(rows, start=1):
        vals = [n, row.get("model_name"), row.get("model_name2"), fmt_ajin(row.get("ajin_no")),
                "코어" if is_core(row.get("ajin_no")) else "금형", row.get("mold_no"), row.get("dw_no"),
                row.get("part_description"), (row.get("current_warehouse") or "").strip() or NO_LOC, row.get("core_status")]
        for i, v in enumerate(vals):
            _cell(ls, f"{chr(65 + i)}{n + 1}", v, align="center" if i in (0, 3, 4) else "left", border=True)
    for col, w in zip("ABCDEFGHIJ", [6, 14, 22, 10, 7, 14, 16, 34, 16, 14]):
        ls.column_dimensions[col].width = w
    ls.freeze_panes = "A2"
    ls.page_setup.orientation = "landscape"
    ls.page_setup.fitToWidth = 1
    ls.page_setup.fitToHeight = 0
    ls.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ls.print_title_rows = "1:1"

    # 하위 품목 시트: 금형(아진번호) 순서대로 품목 줄을 모두 나열
    ps = wb.create_sheet("하위품목")
    ph = ["아진번호", "구분", "모델명1", "보관위치", "줄", "D.W No", "MOLD No", "부품 설명 명세", "수량"]
    for i, h in enumerate(ph):
        _cell(ps, f"{chr(65 + i)}1", h, bold=True, align="center", border=True, fill=GRAY)
    pr = 2
    for row in rows:
        for p in parts.get(row.get("id"), []):
            vals = [fmt_ajin(row.get("ajin_no")), "코어" if is_core(row.get("ajin_no")) else "금형", row.get("model_name"),
                    (row.get("current_warehouse") or "").strip() or NO_LOC, p.get("line_no"), p.get("dw_no"), p.get("mold_no"),
                    p.get("part_description"), p.get("qty")]
            for i, v in enumerate(vals):
                _cell(ps, f"{chr(65 + i)}{pr}", v, align="center" if i in (0, 1, 4, 8) else "left", border=True)
            pr += 1
    for col, w in zip("ABCDEFGHI", [10, 7, 14, 16, 6, 16, 16, 36, 8]):
        ps.column_dimensions[col].width = w
    ps.freeze_panes = "A2"
    ps.page_setup.orientation = "landscape"
    ps.page_setup.fitToWidth = 1
    ps.page_setup.fitToHeight = 0
    ps.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ps.print_title_rows = "1:1"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
