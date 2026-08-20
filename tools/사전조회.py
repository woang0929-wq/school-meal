# -*- coding: utf-8 -*-
"""요리사전 조회 도구 — 에이전트/영양사 공용
사용법:
  python tools/사전조회.py 검색어            # 요리명 부분일치 목록
  python tools/사전조회.py 요리명 --상세     # 최신 재료·조리포인트 전문
  python tools/사전조회.py 요리명 --이력     # 전체 등장 이력
  python tools/사전조회.py --통계            # 사전 현황
"""
import sys, io, os, json

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DICT_PATH = os.path.join(BASE, "사전", "요리사전.json")

with open(DICT_PATH, encoding="utf-8") as f:
    DIC = json.load(f)

args = [a for a in sys.argv[1:]]
flags = {a for a in args if a.startswith("--")}
terms = [a for a in args if not a.startswith("--")]

if "--통계" in flags or not args:
    from collections import Counter
    print(f"요리사전 항목: {len(DIC)}건 · 고유 요리명: {len({d['요리명'] for d in DIC})}")
    print("끼니 분포:", dict(Counter(d["끼니"] for d in DIC)))
    print("검수 현황:", dict(Counter(d["검수상태"] for d in DIC)))
    print("최다 등장 10:", [(d['요리명'], d['등장횟수']) for d in DIC[:10]])
    sys.exit(0)

q = " ".join(terms)
exact = [d for d in DIC if d["요리명"] == q]
partial = [d for d in DIC if q in d["요리명"] and d["요리명"] != q]

if not exact and not partial:
    print(f"'{q}' — 사전에 없음 (신규 요리로 등록 필요)")
    sys.exit(0)

if "--상세" in flags or "--이력" in flags:
    targets = exact or partial[:3]
    for d in targets:
        print("=" * 70)
        print(f"■ {d['요리명']}  [{d['끼니']}/{d['트랙']}]  등장 {d['등장횟수']}회 "
              f"({d['최초등장']} ~ {d['최근등장']})  식수 {d['식수(최근)']}  검수:{d['검수상태']}")
        if d["알레르기초안"]: print(f"  알레르기(초안): {d['알레르기초안']}")
        if d["원산지대상"]: print(f"  원산지 대상: {d['원산지대상']}")
        if d["배식지침"]: print(f"  배식지침: {d['배식지침']}")
        if d["1인환산"]: print(f"  1인환산: {d['1인환산']}")
        print("  [재료 및 분량 · 최신]")
        for line in d["재료및분량(최신원문)"].split("\n"):
            print("   ", line)
        if d["전처리조리포인트(최신)"]:
            print("  [전처리·조리포인트 · 최신]")
            for line in d["전처리조리포인트(최신)"].split("\n"):
                print("   ", line)
        if "--이력" in flags:
            print("  [전체 이력]")
            for h in d["_history"]:
                head = f" 식수{h['headcount']}" if h.get("headcount") else ""
                print(f"   · {h['date']} ({h['sheet']}){head}")
                if "--전문" in flags:
                    for line in (h["ingredients"] or "").split("\n"):
                        print("      ", line)
else:
    rows = exact + partial
    print(f"'{q}' 검색 결과 {len(rows)}건:")
    for d in rows[:30]:
        print(f"  {d['요리명']:<24} [{d['끼니']}/{d['트랙']}] {d['등장횟수']}회, 최근 {d['최근등장']}"
              f"{'  알레르기:' + d['알레르기초안'] if d['알레르기초안'] else ''}")
    if len(rows) > 30:
        print(f"  … 외 {len(rows)-30}건")
    print("상세 보기: python tools/사전조회.py \"요리명\" --상세")
