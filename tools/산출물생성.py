# -*- coding: utf-8 -*-
r"""산출물 생성기 — 주간 마스터 → 작업지시서 + 알레르기·원산지표
사용법: python tools/산출물생성.py 2026-08-24   (해당 주 마스터가 먼저 있어야 함)
"""
import sys, io, os, re, datetime
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(BASE, "산출물")
os.makedirs(OUT_DIR, exist_ok=True)
DAYS = ["월", "화", "수", "목", "금"]

ALLERGENS = {1:"난류",2:"우유",3:"메밀",4:"땅콩",5:"대두",6:"밀",7:"고등어",8:"게",9:"새우",
             10:"돼지고기",11:"복숭아",12:"토마토",13:"아황산류",14:"호두",15:"닭고기",
             16:"쇠고기",17:"오징어",18:"조개류",19:"잣"}
# 게시 필수 원산지 품목(항상 표에 포함)
ORIGIN_BASE = ["쌀", "배추김치(배추)", "배추김치(고춧가루)", "쇠고기", "돼지고기", "닭고기", "콩(두부)"]

F = "맑은 고딕"
HDR_FILL = PatternFill("solid", fgColor="1F4E5F")
HDR_FONT = Font(name=F, bold=True, color="FFFFFF", size=10)
EDIT_FILL = PatternFill("solid", fgColor="FFF7CC")
NEW_FILL = PatternFill("solid", fgColor="FDECEA")
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(*[Side(style="thin", color="BFBFBF")] * 4)

def style_header_cells(cells):
    for c in cells:
        c.fill = HDR_FILL; c.font = HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def load_master(monday):
    path = os.path.join(BASE, "주간마스터", f"{monday}주-마스터.xlsx")
    if not os.path.exists(path):
        print(f"마스터 없음: {path}\n먼저 실행: python tools/주간마스터생성.py {monday}")
        sys.exit(1)
    wb = load_workbook(path, data_only=True)
    ws = wb["요리상세"]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r[0]:
            continue
        rows.append({"요일": r[0], "날짜": r[1], "끼니": r[2], "트랙": r[3], "요리명": r[4],
                     "식수": r[5], "매칭": r[6], "재료": r[7] or "", "포인트": r[8] or "",
                     "알레르기": r[10] or "", "원산지": r[11] or ""})
    return rows

# ---------------- 작업지시서 ----------------
TRACK_ORDER = {"조식": ["조식"],
               "중식": ["한식", "양식", "기본반찬", "비건", "글루텐프리", "메인샐러드", "초등간식", "초등추가반찬"],
               "석식": ["석식"]}

def build_workorder(monday, rows):
    dates = [monday + datetime.timedelta(days=i) for i in range(5)]
    wb = Workbook(); wb.remove(wb.active)
    made = 0
    for i, day in enumerate(DAYS):
        for meal in ("조식", "중식", "석식"):
            day_rows = [r for r in rows if r["요일"] == day and r["끼니"] == meal]
            if not day_rows:
                continue
            title = f"{dates[i]:%y.%m.%d}({day}) {meal}"
            ws = wb.create_sheet(title)
            ws.column_dimensions["A"].width = 20
            ws.column_dimensions["B"].width = 46
            ws.column_dimensions["C"].width = 46
            # 특이사항 리마인더
            c = ws.cell(row=1, column=1, value="* 특수식(비건/코셔/글루텐프리)·알레르기 학생 분량 체크하기")
            c.font = Font(name=F, size=10, bold=True, color="C00000")
            r = 2
            for track in TRACK_ORDER[meal]:
                t_rows = [x for x in day_rows if x["트랙"] == track]
                if not t_rows:
                    continue
                head = t_rows[0]["식수"]
                label = track if track != meal else meal
                hc = ws.cell(row=r, column=1, value=f"{label}({head}명)" if head else label)
                ws.cell(row=r, column=2, value="재료 및 분량")
                ws.cell(row=r, column=3, value="전처리, 조리포인트")
                style_header_cells(ws[r][:3])
                r += 1
                for x in t_rows:
                    name = x["요리명"] + (f" ({x['알레르기']})" if x["알레르기"] else "")
                    ws.cell(row=r, column=1, value=name)
                    if x["매칭"] == "신규":
                        ws.cell(row=r, column=2, value="※ 재료 입력 필요 (사전에 없는 신규 요리)")
                        for ci in (1, 2, 3):
                            ws.cell(row=r, column=ci).fill = NEW_FILL
                    else:
                        ws.cell(row=r, column=2, value=x["재료"])
                        ws.cell(row=r, column=3, value=x["포인트"])
                    for ci in (1, 2, 3):
                        cell = ws.cell(row=r, column=ci)
                        cell.font = Font(name=F, size=9); cell.alignment = WRAP; cell.border = THIN
                    r += 1
                r += 1  # 블록 사이 한 줄
            made += 1
    out = os.path.join(OUT_DIR, f"{monday}주-작업지시서.xlsx")
    wb.save(out)
    return out, made

# ---------------- 알레르기·원산지표 ----------------
def build_notice(monday, rows):
    dates = [monday + datetime.timedelta(days=i) for i in range(5)]
    wb = Workbook()
    # 시트1: 게시용 식단표
    ws = wb.active; ws.title = "게시용 식단표"
    ws.cell(row=1, column=1, value=f"주간 식단표 ({dates[0]:%Y.%m.%d} ~ {dates[4]:%m.%d})  ※ 요리명 옆 숫자는 알레르기 유발물질 번호입니다")
    ws["A1"].font = Font(name=F, size=12, bold=True)
    hdr = ["구분"] + [f"{DAYS[i]} ({dates[i]:%m/%d})" for i in range(5)]
    ws.append(hdr); style_header_cells(ws[2][:6])
    grid_tracks = [("조식", "조식", "조식"), ("중식(한식)", "중식", "한식"), ("중식(양식)", "중식", "양식"),
                   ("기본반찬", "중식", "기본반찬"), ("석식", "석식", "석식")]
    for label, meal, track in grid_tracks:
        vals = [label]
        for i, day in enumerate(DAYS):
            lines = []
            for x in rows:
                if x["요일"] == day and x["끼니"] == meal and x["트랙"] == track:
                    lines.append(x["요리명"] + (f" ({x['알레르기']})" if x["알레르기"] else ""))
            vals.append("\n".join(lines))
        if any(vals[1:]):
            ws.append(vals)
            for c in ws[ws.max_row]:
                c.font = Font(name=F, size=9); c.alignment = WRAP; c.border = THIN
    legend_row = ws.max_row + 2
    ws.cell(row=legend_row, column=1, value="알레르기 유발물질(19종): " +
            "  ".join(f"{k}.{v}" for k, v in ALLERGENS.items()))
    ws.cell(row=legend_row, column=1).font = Font(name=F, size=8.5, color="555555")
    ws.merge_cells(start_row=legend_row, start_column=1, end_row=legend_row, end_column=6)
    ws.cell(row=legend_row, column=1).alignment = WRAP
    ws.row_dimensions[legend_row].height = 28
    ws.column_dimensions["A"].width = 13
    for i in range(2, 7):
        ws.column_dimensions[get_column_letter(i)].width = 26
    # 시트2: 원산지 표시표
    ws2 = wb.create_sheet("원산지 표시표")
    ws2.cell(row=1, column=1, value=f"원산지 표시표 ({dates[0]:%Y.%m.%d} ~ {dates[4]:%m.%d})")
    ws2["A1"].font = Font(name=F, size=12, bold=True)
    ws2.append(["품목", "원산지(기입)", "이번 주 사용 요리(자동)"])
    style_header_cells(ws2[2][:3])
    used = {}
    for x in rows:
        for item in [s.strip() for s in x["원산지"].split(",") if s.strip()]:
            used.setdefault(item, set()).add(x["요리명"])
    base_keys = {b.split("(")[0] for b in ORIGIN_BASE}
    extra = sorted(k for k in used if k not in ORIGIN_BASE and k.split("(")[0] not in base_keys)
    all_items = list(dict.fromkeys(ORIGIN_BASE + extra))
    for item in all_items:
        dishes = ", ".join(sorted(used.get(item, []))[:8])
        key = item.split("(")[0]
        if not dishes:
            dishes = ", ".join(sorted({d for k2, ds in used.items() if key in k2 for d in ds})[:8])
        ws2.append([item, "", dishes])
        r = ws2.max_row
        for c in ws2[r]:
            c.font = Font(name=F, size=9); c.alignment = WRAP; c.border = THIN
        ws2.cell(row=r, column=2).fill = EDIT_FILL
    note = ws2.cell(row=ws2.max_row + 2, column=1,
                    value="※ 집단급식소 원산지 의무표시 품목 기준. 원산지 칸은 납품서 확인 후 기입 (예: 국내산 / 미국산 / 호주산)")
    note.font = Font(name=F, size=8.5, color="C00000")
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 70
    out = os.path.join(OUT_DIR, f"{monday}주-알레르기원산지표.xlsx")
    wb.save(out)
    return out

def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)
    monday = datetime.date.fromisoformat(sys.argv[1])
    if monday.weekday() != 0:
        monday = monday - datetime.timedelta(days=monday.weekday())
    rows = load_master(monday)
    print(f"마스터 로드: {len(rows)}항목")
    wo, sheets = build_workorder(monday, rows)
    print(f"작업지시서 생성: {wo} (시트 {sheets}개)")
    nt = build_notice(monday, rows)
    print(f"알레르기·원산지표 생성: {nt}")
    n_new = sum(1 for r in rows if r["매칭"] == "신규")
    if n_new:
        print(f"⚠ 신규 요리 {n_new}건은 재료가 비어 있음 — 작업지시서에 빨간 표시")

if __name__ == "__main__":
    main()
