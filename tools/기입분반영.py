# -*- coding: utf-8 -*-
r"""웹 기입분(백업 JSON) → 원본 사전 병합
사용법: python tools/기입분반영.py <급식웹-기입분-YYYY-MM-DD.json>
반영 대상:
  feedback   → 요리사전.json 각 요리의 피드백이력 (다음 등장 시 자동 표시)
  dicEdit    → 요리사전.json 재료·조리포인트 갱신 (+이력 기록)
  dicNew     → 요리사전.json 신규 요리 등록
  review     → 요리사전.json 알레르기 확정·검수상태
  engEdit    → 사전\영어메뉴사전-확정.json (영양사 확정 영문명 — 최우선 적용)
  headCfg/noticeDefault → 사전\웹기본설정.json (모든 브라우저의 기본값이 됨)
week 한정 데이터(headOv/noticeOv/etc/origin)는 병합 대상 아님(해당 주에만 의미).
병합 후: python tools/웹빌드.py → git commit·push 하면 배포 반영.
"""
import sys, io, os, json, re
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIC_PATH = os.path.join(BASE, "사전", "요리사전.json")
ENG_FIX = os.path.join(BASE, "사전", "영어메뉴사전-확정.json")
CFG_PATH = os.path.join(BASE, "사전", "웹기본설정.json")

if len(sys.argv) < 2:
    print(__doc__)
    sys.exit(1)

with open(sys.argv[1], encoding="utf-8") as f:
    raw = json.load(f)
delta = raw.get("delta", raw)
exported = raw.get("exported", "")

with open(DIC_PATH, encoding="utf-8") as f:
    dic = json.load(f)
index = {f'{d["요리명"]}|{d["끼니"]}|{d["트랙"]}': d for d in dic}

stat = {"신규": 0, "재료수정": 0, "피드백": 0, "검수": 0, "영문명": 0, "기본설정": 0, "미매칭": []}

# 1) dicNew — 신규 요리
for dk, e in (delta.get("dicNew") or {}).items():
    if dk in index:
        continue
    entry = {"요리명": e.get("n", dk.split("|")[0]), "끼니": e.get("m", ""), "트랙": e.get("t", ""),
             "등장횟수": 0, "최초등장": exported, "최근등장": exported, "식수(최근)": "",
             "재료및분량(최신원문)": "", "전처리조리포인트(최신)": "", "1인환산": "",
             "알레르기초안": "", "원산지대상": "", "배식지침": "", "검수상태": "미검수",
             "_history": [], "피드백이력": []}
    dic.append(entry)
    index[dk] = entry
    stat["신규"] += 1

# 2) dicEdit — 재료·조리포인트
for dk, v in (delta.get("dicEdit") or {}).items():
    d = index.get(dk)
    if not d:
        stat["미매칭"].append(("재료수정", dk))
        continue
    if v.get("ing") is not None:
        d["재료및분량(최신원문)"] = v["ing"]
    if v.get("pt") is not None:
        d["전처리조리포인트(최신)"] = v["pt"]
    d.setdefault("_history", []).append({"date": exported, "sheet": "웹 기입",
                                         "headcount": None,
                                         "ingredients": v.get("ing", ""), "points": v.get("pt", "")})
    stat["재료수정"] += 1

# 3) review — 알레르기 검수
for dk, v in (delta.get("review") or {}).items():
    d = index.get(dk)
    if not d:
        stat["미매칭"].append(("검수", dk))
        continue
    if v.get("al") is not None:
        d["알레르기초안"] = v["al"]
    if v.get("state"):
        d["검수상태"] = v["state"]
    stat["검수"] += 1

# 4) feedback — 주키|요일|끼니|트랙|요리명
for k, txt in (delta.get("feedback") or {}).items():
    if not txt or k.startswith("origin|"):
        continue
    p = k.split("|")
    if len(p) < 5:
        continue
    wk, m, t, n = p[0], p[2], p[3], "|".join(p[4:])
    d = index.get(f"{n}|{m}|{t}")
    if not d:  # 트랙 불일치 시 같은 이름·끼니로 폴백
        d = next((x for x in dic if x["요리명"] == n and x["끼니"] == m), None)
    if not d:
        stat["미매칭"].append(("피드백", k))
        continue
    fb = d.setdefault("피드백이력", [])
    if not any(x["date"] == wk and x["text"] == txt for x in fb):
        fb.append({"date": wk, "text": txt})
        fb.sort(key=lambda x: x["date"])
        stat["피드백"] += 1

# 5) engEdit — 확정 영문명
eng_fix = {}
if os.path.exists(ENG_FIX):
    with open(ENG_FIX, encoding="utf-8") as f:
        eng_fix = json.load(f)
for nk, en in (delta.get("engEdit") or {}).items():
    if en and eng_fix.get(nk) != en:
        eng_fix[nk] = en
        stat["영문명"] += 1
if stat["영문명"]:
    with open(ENG_FIX, "w", encoding="utf-8") as f:
        json.dump(eng_fix, f, ensure_ascii=False, indent=0)

# 6) 기본설정(식수·주의사항 기본값) — 모든 브라우저 공통 기본값으로 승격
cfg = {}
if os.path.exists(CFG_PATH):
    with open(CFG_PATH, encoding="utf-8") as f:
        cfg = json.load(f)
for key in ("headCfg", "noticeDefault"):
    v = delta.get(key) or {}
    if v:
        cfg.setdefault(key, {}).update(v)
        stat["기본설정"] += len(v)
if stat["기본설정"]:
    with open(CFG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=1)

with open(DIC_PATH, "w", encoding="utf-8") as f:
    json.dump(dic, f, ensure_ascii=False, indent=1)

print(f"병합 완료 — 신규 요리 {stat['신규']}, 재료·조리 수정 {stat['재료수정']}, 피드백 {stat['피드백']}, "
      f"알레르기 검수 {stat['검수']}, 영문명 확정 {stat['영문명']}, 기본설정 {stat['기본설정']}")
if stat["미매칭"]:
    print("미매칭(수동 확인 필요):")
    for kind, k in stat["미매칭"][:10]:
        print(f"  [{kind}] {k}")
print("다음: python tools/웹빌드.py → git add -A && git commit && git push")
