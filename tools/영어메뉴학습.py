# -*- coding: utf-8 -*-
r"""영어메뉴(알러지&원산지) 파일 학습 → 사전\영어메뉴사전.json
추출: 한글요리명 → 영어명 / 알레르기 번호(영양사 기입) / 원산지 대괄호 문구(최신)
사용법: python tools/영어메뉴학습.py
"""
import sys, io, os, re, json, collections
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(os.path.dirname(BASE), "카카오톡 받은 파일", "달튼", "2025 영어메뉴.xlsx")
OUT = os.path.join(BASE, "사전", "영어메뉴사전.json")

LABELS = {"조식", "초등간식", "비건", "글루텐프리", "중식", "석식", "Second Menu", "Main salad"}
norm = lambda s: re.sub(r"\s+", "", s or "")

def parse_line(line):
    """'English name 한글명 1,2,5' → (en, ko, al) / 실패 시 None"""
    line = line.strip()
    if not line or line.startswith(("◈", "★", "[Side")):
        return None
    # 인라인 원산지 대괄호는 분리
    origins = re.findall(r"\[[^\]]*\]", line)
    body = re.sub(r"\[[^\]]*\]", "", line).strip()
    if not body:
        return ("", "", "", origins)
    # 끝의 알레르기 번호 (콤마/마침표 구분)
    m = re.search(r"((?:\d{1,2})(?:\s*[,.]\s*\d{1,2})*)\s*$", body)
    al = ""
    if m and not re.fullmatch(r"\d{4}", m.group(1)):  # 연도 오인 방지
        al = re.sub(r"\s", "", m.group(1)).replace(".", ",")
        body = body[:m.start()].strip()
    # 첫 한글 문자 위치로 영어/한글 분리
    km = re.search(r"[가-힣]", body)
    if km is None:
        return ("", body, al, origins)  # 영어만 (예: milk bread)
    en = body[:km.start()].strip(" -·")
    ko = body[km.start():].strip()
    return (en, ko, al, origins)

wb = load_workbook(SRC, data_only=True)
entries = {}   # norm(ko) → {ko, en, al, origin, n, src}
al_obs = collections.defaultdict(list)   # norm(ko) → 매주 기재된 알레르기 값들
snacks = {}    # 간식류도 동일 사전에 포함되므로 구분 불필요
skipped = []

for sn in wb.sheetnames:
    if sn in ("양식", "Sheet1", "영어메뉴(1Q)"):
        continue
    ws = wb[sn]
    label = None
    for row in ws.iter_rows(max_col=3):
        a = row[0].value
        if a is not None and str(a).strip():
            a_s = str(a).strip()
            label = a_s if a_s in LABELS else (label if a_s in ("구분", "날짜") else None)
            if a_s == "날짜":
                label = None
        if label is None:
            continue
        for cell in (row[1], row[2]):
            v = cell.value
            if v is None or not str(v).strip():
                continue
            last_key = None
            for line in str(v).split("\n"):
                p = parse_line(line)
                if p is None:
                    continue
                en, ko, al, origins = p
                if ko and re.search(r"[가-힣]", ko):
                    key = norm(ko)
                    e = entries.setdefault(key, {"ko": ko, "en": "", "al": "", "origin": [], "n": 0})
                    e["n"] += 1
                    if en:
                        e["en"] = en          # 최신 우선(시트 순회가 시간순)
                    if al:
                        al_obs[key].append(al)
                    if e.get("osrc") != sn:   # 원산지는 '가장 최근 시트'의 것만 유지
                        e["origin"] = []
                        e["osrc"] = sn
                    if origins:
                        e["origin"] = list(dict.fromkeys(e["origin"] + origins))
                    e["src"] = sn
                    last_key = key
                elif origins and last_key:     # 대괄호만 있는 줄 → 직전 요리에 귀속
                    e = entries[last_key]
                    e["origin"] = list(dict.fromkeys(e["origin"] + origins))
                elif ko or en:
                    skipped.append((sn, line.strip()[:40]))

# 알레르기 확정: 최신값은 오기 가능성이 있어 '가장 많이 쓰인 값'을 채택하고,
# 주마다 값이 달랐던 요리는 alv(후보들)로 남겨 앱에서 검수 대상으로 표시한다
n_incons = 0
for k, vals in al_obs.items():
    if k not in entries:
        continue
    cnt = collections.Counter(vals)
    mode, mode_n = cnt.most_common(1)[0]
    entries[k]["al"] = mode
    entries[k]["aln"] = len(vals)
    if len(cnt) > 1:
        entries[k]["alv"] = [f"{v}({c}회)" for v, c in cnt.most_common()]
        n_incons += 1

print(f"학습 완료: 요리 {len(entries)}개")
print(f"  알레르기 값이 주마다 달랐던 요리: {n_incons}개 (최빈값 채택 + 검수 대상 표시)")
with_en = sum(1 for e in entries.values() if e["en"])
with_al = sum(1 for e in entries.values() if e["al"])
with_og = sum(1 for e in entries.values() if e["origin"])
print(f"  영어명 보유: {with_en} | 알레르기 보유: {with_al} | 원산지 보유: {with_og}")
print(f"  파싱 불확실(건너뜀): {len(skipped)}건")

os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w", encoding="utf-8") as f:
    json.dump(entries, f, ensure_ascii=False, indent=1)
print("saved:", OUT)

for k in ["차돌된장찌개", "육개장", "돈까스", "쌀밥", "발사믹토마토"]:
    e = entries.get(norm(k))
    if e:
        print(f"  예시 {k}: en={e['en']!r} al={e['al']!r} origin={e['origin']}")
