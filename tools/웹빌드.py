# -*- coding: utf-8 -*-
r"""웹 에이전트 빌드 — 요리사전 + 식단표 전체 월 + SheetJS를 내장한 단일 HTML 생성
사용법: python tools/웹빌드.py
출력: 웹\급식운영에이전트.html
"""
import sys, io, os, re, json, datetime
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MENU_XLSX = os.path.join(os.path.dirname(BASE), "카카오톡 받은 파일", "달튼", "2024-2026 식단표(8월~).xlsx")
DICT_PATH = os.path.join(BASE, "사전", "요리사전.json")
TEMPLATE = os.path.join(BASE, "웹", "template.html")
VENDOR = os.path.join(BASE, "웹", "vendor", "xlsx-js-style.min.js")  # 스타일 쓰기 지원 SheetJS 포크
OUT = os.path.join(BASE, "웹", "급식운영에이전트.html")

CAT_MAP = {
    "조식": ("조식", "조식", "조식"), "초등간식": ("중식", "초등간식", "초등간식"),
    "초등추가반찬": ("중식", "초등추가반찬", "초등추가반찬"), "중식": ("중식", "한식", "양식"),
    "기본반찬": ("중식", "기본반찬", "기본반찬"), "베지": ("중식", "비건", "비건"),
    "글루텐프리": ("중식", "글루텐프리", "글루텐프리"), "메인샐러드": ("중식", "메인샐러드", "메인샐러드"),
    "코셔": ("중식", "코셔", "코셔"),
    "석식": ("석식", "석식", "석식"),
}

def norm(s):
    return re.sub(r"\s+", "", s or "")

# ---------- 사전 요약 ----------
# 작업지시서에서 학습할 때 섞여 들어온 메모성 항목(식수 변동·행사 공지 등)은 요리가 아니므로 제외.
# 패턴은 2026-08 전수 스캔에서 확인된 52건 전부를 덮고 실제 요리는 하나도 매치하지 않음.
NOTE_PAT = re.compile(
    r"\d+\s*명|식사\s*안|안함|없음\.?$|체험학습|현장학습|견학|중간고사|기말고사|졸업생|"
    r"콘서트|캠핑|외부경기|외부손님|외부교사|확인하기$|체크하기$|식사\s*예정|식사\s*예상|party$", re.I)
with open(DICT_PATH, encoding="utf-8") as f:
    DIC_FULL = json.load(f)
dic = []
_skipped_notes = []
for d in DIC_FULL:
    if NOTE_PAT.search(d["요리명"]):
        _skipped_notes.append(d["요리명"])
        continue
    dic.append({
        "n": d["요리명"], "m": d["끼니"], "t": d["트랙"], "c": d["등장횟수"],
        "d1": d["최초등장"], "d2": d["최근등장"], "h": d["식수(최근)"],
        "ing": d["재료및분량(최신원문)"], "pt": d["전처리조리포인트(최신)"],
        "pp": d["1인환산"], "al": d["알레르기초안"], "og": d["원산지대상"],
        "sv": d["배식지침"], "hist": [x["date"] for x in d["_history"] if x.get("date")],
        "fb": (d.get("피드백이력") or [])[-5:],
    })
print(f"사전 {len(dic)}항목 (메모성 항목 {len(_skipped_notes)}건 제외)")

# ---------- 식단표 파싱 (전체 월) ----------
def add_line(items, notes, heads, i, meal, track, line):
    line = line.strip()
    if not line or re.fullmatch(r"[xX×]+", line):  # 'X' = 메뉴 없음 표기
        return
    hm = re.search(r"[<＜]\s*식수\s*(\d+)", line)
    if hm:
        heads[f"{i}|{meal}|{track}"] = int(hm.group(1))
        return
    if line.startswith(("[k:", "[K:", "<", "＜")):
        notes.append(f"{'월화수목금'[i]} {meal}: {line}")
        return
    items.append({"d": i, "m": meal, "t": track, "n": line})

def parse_regular_block(ws, top):
    """학기용 시트: 요일당 2열"""
    end = ws.max_row
    for r in range(top + 2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v and str(v).strip() == "구분":
            end = r - 1
            break
    items, notes, heads = [], [], {}
    cat = None
    cat_row = -1
    warned = set()
    for r in range(top + 2, end + 1):
        a = ws.cell(row=r, column=1).value
        if a is not None and str(a).strip():
            a_s = str(a).strip()
            key = next((k for k in CAT_MAP if a_s.replace(" ", "").startswith(k)), None)
            cat = key if key else ("JK" if ("JK" in a_s or "SK" in a_s) else None)
            cat_row = r
        for i in range(5):
            for side, col in ((0, 2 + 2 * i), (1, 3 + 2 * i)):
                v = ws.cell(row=r, column=col).value
                if v is None or not str(v).strip():
                    continue
                eff_cat = cat
                # JK 라벨 행 자체만 Kinder 표기로 취급 — 그 아래 라벨 없는 행은 중식 메뉴(병합 누락 보정)
                if cat == "JK" and r == cat_row:
                    txt = str(v).strip()
                    if txt != "JK/SK/G1" and not re.fullmatch(r"[xX×]+", txt):
                        notes.append(f"{'월화수목금'[i]} JK/SK/G1: {txt}")
                    continue
                if (cat == "JK" and r != cat_row) or cat is None:
                    eff_cat = "중식"
                    if r not in warned:
                        warned.add(r)
                        notes.append(f"⚠ 식단표 {r}행: 구분 없는 메뉴를 중식으로 자동 편입 — 확인 필요")
                meal, tl, tr = CAT_MAP[eff_cat]
                for line in str(v).split("\n"):
                    add_line(items, notes, heads, i, meal, (tl, tr)[side], line)
    return items, notes, heads, end

def parse_simple_block(ws, top):
    """방학용 시트: 요일당 1열 (조식/중식/석식/비고)"""
    end = ws.max_row
    for r in range(top + 2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v and str(v).strip() == "구분":
            end = r - 1
            break
    items, notes, heads = [], [], {}
    cat = None
    for r in range(top + 2, end + 1):
        a = ws.cell(row=r, column=1).value
        if a is not None and str(a).strip():
            a_s = str(a).strip().replace(" ", "")
            cat = a_s if a_s in ("조식", "중식", "석식") else None
            if a_s.startswith("비고"):
                cat = None
        if cat is None:
            continue
        for i in range(5):
            v = ws.cell(row=r, column=2 + i).value
            if v is None or not str(v).strip():
                continue
            for line in str(v).split("\n"):
                add_line(items, notes, heads, i, cat, cat, line)
    return items, notes, heads, end

def parse_dates(ws, row, ym, first_block):
    """날짜 행 → (각 col 라벨, 주 시작 ISO)"""
    y, mo = ym
    labels, first = [], None
    for i in range(5):
        # 학기 시트는 2+2i, 방학 시트는 2+i 열 — 둘 다 시도
        v = ws.cell(row=row, column=2 + 2 * i).value
        if v is None or not str(v).strip():
            v2 = ws.cell(row=row, column=2 + i).value
            v = v2 if v2 is not None else v
        labels.append(str(v).strip() if v is not None else "")
    for i, lab in enumerate(labels):
        km = re.match(r"(\d+)월\s*(\d+)일", lab)
        dm = re.match(r"(\d+)", lab)
        if km:
            first = (i, int(km.group(1)), int(km.group(2)))
            break
        if dm:
            day = int(dm.group(1))
            mo2 = mo
            if day > 20 and i == 0 and first_block:  # 전월 이월(예: 09시트의 8/31)은 첫 블록만
                mo2 = mo - 1 if mo > 1 else 12
            first = (i, mo2, day)
            break
    if first is None:
        return labels, None
    i0, m0, d0 = first
    y0 = y if not (mo == 1 and m0 == 12) else y - 1
    try:
        base = datetime.date(y0, m0, d0) - datetime.timedelta(days=i0)
    except ValueError:
        return labels, None
    dates = [(base + datetime.timedelta(days=i)) for i in range(5)]
    labels = [f"{d.month}/{d.day}" + (f" {lab.split(maxsplit=1)[1]}" if (lab := labels[i]) and " " in lab else "")
              for i, d in enumerate(dates)]
    return labels, base.isoformat()

months = []
wb = load_workbook(MENU_XLSX, data_only=True)
for sn in wb.sheetnames:
    sm = re.match(r"^(\d{4})\.(\d{1,2})", sn)
    if not sm or sn.endswith("(2)") or sn == "양식":
        continue
    y, mo = int(sm.group(1)), int(sm.group(2))
    simple = "방학" in sn
    ws = wb[sn]
    weeks = []
    first_block = True
    for row in ws.iter_rows(max_col=2):
        a = row[0].value
        if not (a and str(a).strip() == "날짜"):
            continue
        labels, key = parse_dates(ws, row[0].row, (y, mo), first_block)
        first_block = False
        if simple:
            items, notes, heads, _ = parse_simple_block(ws, row[0].row - 1)
        else:
            items, notes, heads, _ = parse_regular_block(ws, row[0].row - 1)
        if not items:
            continue
        seen, uniq = set(), []
        for it in items:
            k = (it["d"], it["m"], it["t"], norm(it["n"]))
            if k not in seen:
                seen.add(k)
                uniq.append(it)
        weeks.append({"key": key or f"{y}-{mo:02d}-??", "dates": labels,
                      "items": uniq, "notes": notes, "heads": heads})
    if weeks:
        ym = f"{y}.{mo:02d}" + (" (방학)" if simple else "")
        months.append({"ym": ym, "sheet": sn, "weeks": weeks, "vac": simple})
months.sort(key=lambda m: m["ym"])
print(f"월 {len(months)}개, 주 {sum(len(m['weeks']) for m in months)}개")

# 영어메뉴 사전 (영어명·알레르기·원산지 문구)
ENG_PATH = os.path.join(BASE, "사전", "영어메뉴사전.json")
eng = {}
if os.path.exists(ENG_PATH):
    with open(ENG_PATH, encoding="utf-8") as f:
        raw_eng = json.load(f)
    eng = {k: {"en": v.get("en", ""), "al": v.get("al", ""), "origin": v.get("origin", [])}
           for k, v in raw_eng.items()}
    for k, v in raw_eng.items():
        if v.get("alv"):                  # 주마다 값이 달랐던 요리 → 검수 대상 표시용
            eng[k]["alv"] = v["alv"]
        eng[k]["rec"] = 1                 # 영어메뉴 원본에 실제로 기재된 요리 (AI 보완분과 구분)
# AI 추천 보완분 (학습 데이터에 없는 요리의 영문명 — 검수 필요 표시)
AI_PATH = os.path.join(BASE, "사전", "영어메뉴사전-보완.json")
ai_added = 0
if os.path.exists(AI_PATH):
    with open(AI_PATH, encoding="utf-8") as f:
        ai_map = json.load(f)
    for ko, en in ai_map.items():
        k = norm(ko)
        if k in eng and eng[k].get("en"):
            continue
        e = eng.setdefault(k, {"en": "", "al": "", "origin": []})
        e["en"] = en
        e["ai"] = True
        ai_added += 1
FIX_PATH = os.path.join(BASE, "사전", "영어메뉴사전-확정.json")
fix_n = 0
if os.path.exists(FIX_PATH):
    with open(FIX_PATH, encoding="utf-8") as f:
        fix_map = json.load(f)
    for k, en in fix_map.items():
        e = eng.setdefault(k, {"en": "", "al": "", "origin": []})
        e["en"] = en
        e.pop("ai", None)   # 영양사 확정 → AI 표시 제거
        fix_n += 1
print(f"영어메뉴사전 {len(eng)}개 (AI 보완 {ai_added}개, 확정 {fix_n}개)")

CFG_PATH = os.path.join(BASE, "사전", "웹기본설정.json")
cfg = {}
if os.path.exists(CFG_PATH):
    with open(CFG_PATH, encoding="utf-8") as f:
        cfg = json.load(f)

data = {"dic": dic, "months": months, "eng": eng, "cfg": cfg, "built": datetime.date.today().isoformat()}
payload = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
print(f"데이터 {len(payload)//1024}KB")

with open(VENDOR, encoding="utf-8") as f:
    sheetjs = f.read()
with open(os.path.join(BASE, "웹", "vendor", "fflate.umd.js"), encoding="utf-8") as f:
    fflate = f.read()
with open(os.path.join(BASE, "웹", "vendor", "supabase.umd.js"), encoding="utf-8") as f:
    supajs = f.read()
with open(os.path.join(BASE, "사전", "supabase설정.json"), encoding="utf-8") as f:
    supacfg = f.read()
with open(TEMPLATE, encoding="utf-8") as f:
    tpl = f.read()
assert "__DATA__" in tpl and "__SHEETJS__" in tpl and "__FFLATE__" in tpl and "__SUPABASE__" in tpl and "__SUPACFG__" in tpl
html = tpl.replace("__SHEETJS__", sheetjs).replace("__FFLATE__", fflate).replace("__SUPABASE__", supajs).replace("__SUPACFG__", supacfg).replace("__DATA__", payload)
with open(OUT, "w", encoding="utf-8") as f:
    f.write(html)
print("saved:", OUT, f"({os.path.getsize(OUT)//1024}KB)")

# 배포용 사본 (Netlify Drop 등 정적 호스팅용 — index.html 이름이어야 주소 루트에서 열림)
DEPLOY = os.path.join(BASE, "public")
os.makedirs(DEPLOY, exist_ok=True)
with open(os.path.join(DEPLOY, "index.html"), "w", encoding="utf-8") as f:
    f.write(html)
print("saved:", os.path.join(DEPLOY, "index.html"))
