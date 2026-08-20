# -*- coding: utf-8 -*-
r"""주간 마스터 생성기
사용법: python tools/주간마스터생성.py 2026-08-24   (월요일 날짜)
식단표에서 해당 주를 파싱 → 요리사전 매칭 → 주간마스터\YYYY-MM-DD주-마스터.xlsx 생성
"""
import sys, io, os, re, json, datetime
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MENU_XLSX = os.path.join(os.path.dirname(BASE), "카카오톡 받은 파일", "달튼", "2024-2026 식단표(8월~).xlsx")
DICT_PATH = os.path.join(BASE, "사전", "요리사전.json")
OUT_DIR = os.path.join(BASE, "주간마스터")
os.makedirs(OUT_DIR, exist_ok=True)

DEFAULT_HEAD = {"조식": 55, "한식": 230, "양식": 230, "비건": 4, "글루텐프리": 1,
                "메인샐러드": 230, "기본반찬": 230, "초등간식": 46, "초등추가반찬": 46,
                "석식": None, "코셔": 2}
CAT_MAP = {  # 식단표 구분 → (끼니, 좌트랙, 우트랙)
    "조식": ("조식", "조식", "조식"),
    "초등간식": ("중식", "초등간식", "초등간식"),
    "초등추가반찬": ("중식", "초등추가반찬", "초등추가반찬"),
    "중식": ("중식", "한식", "양식"),
    "기본반찬": ("중식", "기본반찬", "기본반찬"),
    "베지": ("중식", "비건", "비건"),
    "글루텐프리": ("중식", "글루텐프리", "글루텐프리"),
    "메인샐러드": ("중식", "메인샐러드", "메인샐러드"),
    "석식": ("석식", "석식", "석식"),
}
DAYS = ["월", "화", "수", "목", "금"]

def norm(s):
    return re.sub(r"\s+", "", s or "")

# ---------- 요리사전 로드·색인 ----------
with open(DICT_PATH, encoding="utf-8") as f:
    DIC = json.load(f)
INDEX = {}
for d in DIC:
    INDEX.setdefault(norm(d["요리명"]), []).append(d)

# 기본반찬은 작업지시서에서 한식/양식 블록 안에 기록되어 왔으므로 동등 트랙으로 취급
TRACK_EQUIV = {"기본반찬": ["기본반찬", "한식", "양식"]}

def match(name, meal, track):
    """(항목, 매칭수준) 반환. 수준: 완전 > 끼니 > 이름만 > None"""
    cands = INDEX.get(norm(name))
    if not cands:
        return None, "신규"
    ok = TRACK_EQUIV.get(track, [track])
    for d in cands:
        if d["끼니"] == meal and d["트랙"] in ok:
            return d, "완전"
    for d in cands:
        if d["끼니"] == meal:
            return d, "끼니일치"
    return max(cands, key=lambda d: d["등장횟수"]), "이름만"

# ---------- 식단표 주간 블록 파싱 ----------
def find_week(monday):
    """월 시트에서 monday 날짜의 주 블록을 찾음 → (ws, 구분행)"""
    wb = load_workbook(MENU_XLSX, data_only=True)
    for delta in (0, -1):  # 월요일이 전월 시트에 있는 경우(예: 8/31)
        dt = monday
        name = f"{dt.year}.{dt.month:02d}"
        if delta == -1:
            nxt = (dt.replace(day=1) + datetime.timedelta(days=32)).replace(day=1)
            name = f"{nxt.year}.{nxt.month:02d}"
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        for row in ws.iter_rows(max_col=2):
            a = row[0].value
            if a and str(a).strip() == "날짜":
                b = str(row[1].value or "")
                m = re.match(r"(\d+)", b)
                if m and int(m.group(1)) == monday.day:
                    return ws, row[0].row - 1
    return None, None

def parse_week(ws, top, monday):
    """구분행(top)부터 다음 구분행 전까지 파싱 → 항목 리스트, 메모"""
    # 블록 끝 찾기
    end = ws.max_row
    for r in range(top + 2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v and str(v).strip() == "구분":
            end = r - 1
            break
    date_labels = []
    for i in range(5):
        raw = str(ws.cell(row=top + 1, column=2 + 2 * i).value or "")
        date_labels.append(raw.strip())
    items, notes, headcounts = [], [], {}
    cat = None
    for r in range(top + 2, end + 1):
        a = ws.cell(row=r, column=1).value
        if a is not None and str(a).strip():
            a_s = str(a).strip()
            key = next((k for k in CAT_MAP if a_s.replace(" ", "").startswith(k)), None)
            if key:
                cat = key
            elif "JK" in a_s or "SK" in a_s:
                cat = "JK/SK/G1"
            else:
                cat = None  # 구분/비고 등
            continue_row = True
        if cat is None:
            continue
        for i in range(5):
            for side, col in ((0, 2 + 2 * i), (1, 3 + 2 * i)):
                v = ws.cell(row=r, column=col).value
                if v is None or not str(v).strip():
                    continue
                if cat == "JK/SK/G1":
                    txt = str(v).strip()
                    if txt not in ("JK/SK/G1",):
                        notes.append(f"{DAYS[i]} JK/SK/G1: {txt}")
                    continue
                meal, tl, tr = CAT_MAP[cat]
                track = (tl, tr)[side]
                for line in str(v).split("\n"):
                    line = line.strip()
                    if not line:
                        continue
                    hm = re.search(r"[<＜]\s*식수\s*(\d+)\s*(?:인|명)", line)
                    if hm:
                        headcounts[(i, meal, track)] = int(hm.group(1))
                        continue
                    if line.startswith("[k:") or line.startswith("[K:"):
                        notes.append(f"{DAYS[i]} {meal} Kinder 변형: {line}")
                        continue
                    if line.startswith("<") or line.startswith("＜"):
                        notes.append(f"{DAYS[i]} {meal}/{track}: {line}")
                        continue
                    items.append({"day": i, "meal": meal, "track": track, "name": line})
    # 중복 제거(병합셀로 좌우 동일값이 잡히는 경우)
    seen, uniq = set(), []
    for it in items:
        k = (it["day"], it["meal"], it["track"], norm(it["name"]))
        if k in seen:
            continue
        seen.add(k)
        uniq.append(it)
    return uniq, notes, headcounts, date_labels

# ---------- 마스터 xlsx 생성 ----------
F = "맑은 고딕"
HDR_FILL = PatternFill("solid", fgColor="1F4E5F")
HDR_FONT = Font(name=F, bold=True, color="FFFFFF", size=10)
EDIT_FILL = PatternFill("solid", fgColor="FFF7CC")
NEW_FILL = PatternFill("solid", fgColor="FDECEA")
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(*[Side(style="thin", color="D9D9D9")] * 4)

def style_header(ws, n, row=1):
    for c in range(1, n + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL; cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

HOLIDAY_PAT = re.compile(r"(no ?school|day|substitute|holiday|vacation|half)", re.IGNORECASE)

def expand(items):
    """휴일 표기 제거 + 이름 매칭 실패 시 '/'와 ','로 분리해 개별 요리로 확장"""
    out = []
    for it in items:
        name = it["name"].strip().strip("/")
        if not re.search(r"[가-힣]", name) and HOLIDAY_PAT.search(name):
            continue
        if name.startswith("-"):
            continue
        if norm(name) in INDEX:
            out.append({**it, "name": name})
            continue
        for sep in ("/", ","):
            parts = [p.strip() for p in name.split(sep) if p.strip()]
            if len(parts) >= 2:
                for p in parts:
                    out.append({**it, "name": p, "combined_from": name})
                break
        else:
            out.append({**it, "name": name})
    return out

def build_master(monday, items, notes, headcounts, date_labels):
    dates = [(monday + datetime.timedelta(days=i)) for i in range(5)]
    matched = []
    for it in expand(items):
        d, level = match(it["name"], it["meal"], it["track"])
        head = headcounts.get((it["day"], it["meal"], it["track"])) or DEFAULT_HEAD.get(it["track"])
        matched.append({**it, "dict": d, "level": level, "head": head})

    wb = Workbook()
    # ---- 시트1 주간식단 ----
    ws = wb.active; ws.title = "주간식단"
    ws.append(["구분"] + [f"{DAYS[i]} ({dates[i]:%m/%d})" + (f" {date_labels[i].split()[1]}" if len(date_labels[i].split()) > 1 else "") for i in range(5)])
    style_header(ws, 6)
    order = ["조식", "중식/한식", "중식/양식", "중식/기본반찬", "중식/비건", "중식/글루텐프리",
             "중식/메인샐러드", "중식/초등간식", "중식/초등추가반찬", "석식"]
    for label in order:
        meal, _, track = label.partition("/")
        track = track or meal
        rowvals = [label]
        for i in range(5):
            cell_lines = []
            for m in matched:
                if m["day"] == i and m["meal"] == meal and m["track"] == track:
                    al = m["dict"]["알레르기초안"] if m["dict"] else ""
                    cell_lines.append(m["name"] + (f" ({al})" if al else "") + ("" if m["level"] != "신규" else " ※신규"))
            rowvals.append("\n".join(cell_lines))
        if any(rowvals[1:]):
            ws.append(rowvals)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=F, size=9); c.alignment = WRAP; c.border = THIN
    ws.column_dimensions["A"].width = 16
    for i in range(2, 7):
        ws.column_dimensions[get_column_letter(i)].width = 30
    ws.freeze_panes = "B2"

    # ---- 시트2 요리상세 ----
    ws2 = wb.create_sheet("요리상세")
    cols = ["요일", "날짜", "끼니", "트랙", "요리명", "식수", "사전매칭", "재료 및 분량(사전 최신)",
            "전처리·조리포인트(사전 최신)", "1인환산", "알레르기(초안)", "원산지대상",
            "이전 피드백(자동)", "이번 피드백(기입)"]
    ws2.append(cols); style_header(ws2, len(cols))
    meal_order = {"조식": 0, "중식": 1, "석식": 2}
    matched.sort(key=lambda m: (m["day"], meal_order.get(m["meal"], 9), m["track"], ))
    for m in matched:
        d = m["dict"]
        fb_prev = ""
        if d:
            fbs = d.get("피드백이력") or []
            if fbs:
                fb_prev = " / ".join(f"[{x['date']}] {x['text']}" for x in fbs[-2:])
        row = [DAYS[m["day"]], f"{dates[m['day']]:%m/%d}", m["meal"], m["track"], m["name"],
               m["head"] or "", m["level"],
               d["재료및분량(최신원문)"] if d else "", d["전처리조리포인트(최신)"] if d else "",
               d["1인환산"] if d else "", d["알레르기초안"] if d else "", d["원산지대상"] if d else "",
               fb_prev, ""]
        ws2.append(row)
        r = ws2.max_row
        for c in ws2[r]:
            c.font = Font(name=F, size=9); c.alignment = WRAP; c.border = THIN
        ws2.cell(row=r, column=14).fill = EDIT_FILL
        if m["level"] == "신규":
            for c in ws2[r]:
                c.fill = NEW_FILL
            ws2.cell(row=r, column=8).fill = EDIT_FILL
            ws2.cell(row=r, column=9).fill = EDIT_FILL
    widths = [5, 7, 6, 10, 20, 6, 8, 45, 45, 28, 10, 12, 30, 30]
    for i, w in enumerate(widths, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:N{ws2.max_row}"

    # ---- 시트3 피드백 ----
    ws3 = wb.create_sheet("피드백")
    ws3.append(["요일", "끼니", "요리명", "영양사 피드백", "관리자 피드백", "조치사항"])
    style_header(ws3, 6)
    for m in matched:
        if m["track"] in ("한식", "양식", "조식", "석식"):
            ws3.append([DAYS[m["day"]], m["meal"], m["name"], "", "", ""])
            for c in ws3[ws3.max_row]:
                c.font = Font(name=F, size=9); c.border = THIN
            for ci in (4, 5, 6):
                ws3.cell(row=ws3.max_row, column=ci).fill = EDIT_FILL
    for i, w in enumerate([5, 6, 22, 34, 34, 30], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = "A2"

    # ---- 시트4 주간메모 ----
    ws4 = wb.create_sheet("주간메모")
    ws4.append(["메모(식단표에서 추출)"]); style_header(ws4, 1)
    for n in notes:
        ws4.append([n]); ws4[ws4.max_row][0].font = Font(name=F, size=9)
    ws4.column_dimensions["A"].width = 80

    return wb, matched

def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)
    monday = datetime.date.fromisoformat(sys.argv[1])
    if monday.weekday() != 0:
        monday = monday - datetime.timedelta(days=monday.weekday())
        print(f"※ 월요일로 보정: {monday}")
    ws, top = find_week(monday)
    if ws is None:
        print(f"식단표에서 {monday} 주를 찾지 못함"); sys.exit(1)
    print(f"식단표 시트 '{ws.title}' r{top} 블록에서 파싱")
    items, notes, headcounts, date_labels = parse_week(ws, top, monday)
    wb, matched = build_master(monday, items, notes, headcounts, date_labels)
    out = os.path.join(OUT_DIR, f"{monday}주-마스터.xlsx")
    wb.save(out)
    n_new = sum(1 for m in matched if m["level"] == "신규")
    n_full = sum(1 for m in matched if m["level"] == "완전")
    print(f"항목 {len(matched)}건 → 완전매칭 {n_full}, 끼니일치 {sum(1 for m in matched if m['level']=='끼니일치')}, "
          f"이름만 {sum(1 for m in matched if m['level']=='이름만')}, 신규 {n_new}")
    if n_new:
        print("신규 요리(사전에 없음 — 재료 입력 필요):")
        for m in matched:
            if m["level"] == "신규":
                print(f"  · {DAYS[m['day']]} {m['meal']}/{m['track']} {m['name']}")
    print("saved:", out)

if __name__ == "__main__":
    main()
