"""검산: make_dashboard.py 를 쓰지 않고 엑셀에서 다시 계산해 docs/index.html 수치와 대조한다.

사용법: python 도구/check_dashboard.py 2026-11-24
"""
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA, HTML = ROOT / "데이터", ROOT / "docs" / "index.html"


def table(name, sheet=None):
    wb = openpyxl.load_workbook(DATA / name, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    h = rows[0]
    return [dict(zip(h, r)) for r in rows[1:]]


def main(day):
    prod = [r for r in table("생산실적_2026-11.xlsx") if r["일자"] == day]
    insp = {r["로트번호"]: r for r in reversed(table("품질검사_2026-11.xlsx", "검사결과"))}
    dfx = table("불량이력_2026-11.xlsx")

    # 합계 포함 행: 생산량 숫자, 계획량 > 0, 로트 달성률 ≤ 150%, 같은 로트는 첫 행만
    keep, used = [], set()
    for r in prod:
        q, p = r["생산량(톤)"], r["계획량(톤)"]
        if not isinstance(q, (int, float)) or not isinstance(p, (int, float)) or p <= 0 or q < 0:
            continue
        if q / p > 1.5 or r["로트번호"] in used:
            continue
        used.add(r["로트번호"])
        keep.append(r)

    expect = {}
    groups = {"total": lambda r: True}
    for ln in sorted({r["라인"] for r in prod}):
        groups[f"line.{ln}"] = lambda r, ln=ln: r["라인"] == ln
    for key, sel in groups.items():
        k = [r for r in keep if sel(r)]
        plan = sum(r["계획량(톤)"] for r in k)
        qty = sum(r["생산량(톤)"] for r in k)
        lots_all = {r["로트번호"] for r in prod if sel(r)}
        verdicts = [insp[l]["판정"] for l in lots_all if l in insp]
        klots = {r["로트번호"] for r in k}
        dwt = sum(d["불량중량(톤)"] for d in dfx if d["로트번호"] in klots)
        expect[f"{key}.plan"] = plan
        expect[f"{key}.qty"] = qty
        expect[f"{key}.ach"] = qty / plan * 100
        expect[f"{key}.pass_rate"] = verdicts.count("합격") / len(verdicts) * 100
        if key.startswith("line."):
            expect[f"{key}.defect_wt"] = dwt
        else:
            expect["total.defect_wt"] = dwt
        expect[f"{key}.defect_rate"] = dwt / qty * 100

    # 교대조·근무별 (합계 포함 행)
    for r in keep:
        k = f"{r['교대조']} {r['근무']}"
        expect[f"shift.{k}.plan"] = expect.get(f"shift.{k}.plan", 0) + r["계획량(톤)"]
        expect[f"shift.{k}.qty"] = expect.get(f"shift.{k}.qty", 0) + r["생산량(톤)"]
    for k in [k[6:-5] for k in list(expect) if k.startswith("shift.") and k.endswith(".plan")]:
        expect[f"shift.{k}.ach"] = expect[f"shift.{k}.qty"] / expect[f"shift.{k}.plan"] * 100
    # 불량유형별 (합계 포함 로트, 소수 둘째 자리)
    klots = {r["로트번호"] for r in keep}
    dtype = {}
    for d in dfx:
        if d["로트번호"] in klots:
            dtype[d["불량유형"]] = dtype.get(d["불량유형"], 0) + d["불량중량(톤)"]

    page = HTML.read_text(encoding="utf-8")
    shown = dict(re.findall(r'data-k="([^"]+)">([^<]+)<', page))

    fails = 0
    print(f"{'항목':<28}{'검산':>12}{'화면':>12}  결과")
    for k, v in expect.items():
        want = f"{v:,.1f}"
        got = shown.get(k, "(없음)")
        ok = got == want
        fails += not ok
        print(f"{k:<28}{want:>12}{got:>12}  {'OK' if ok else '불일치'}")
    for k, v in dtype.items():
        want, got = f"{v:,.2f}", shown.get(f"dtype.{k}.wt", "(없음)")
        ok = want == got
        fails += not ok
        print(f"{'dtype.' + k + '.wt':<28}{want:>12}{got:>12}  {'OK' if ok else '불일치'}")
    if shown.get("day") != day:
        fails += 1
        print("기준일 불일치:", shown.get("day"))

    # 외부 참조 검사
    ext = re.findall(r'(https?://|<script[^>]+src|<link[^>]+href|@import|url\()', page, re.I)
    print("외부 참조:", ext or "없음")
    fails += bool(ext)

    # 이상값 표시 검사
    for lot in ("HR2611-0415", "HR2611-0416", "HR2611-0427"):
        n = len(re.findall(rf'{lot}</td><td class="l">[^<]*</td><td class="l"><span class="tag check">⚠ 데이터 확인 필요', page))
        print(f"이상값 표시 {lot}: {n}행", "OK" if n else "없음")
        fails += not n

    # 인터랙티브 구성 검사: 지표 탭 5개, 라인마다 로트 그래프·표 패널
    lines = sorted({r["라인"] for r in prod})
    n_tab = len(re.findall(r'class="pane[^"]*" data-group="metric"', page))
    print(f"지표 탭 패널: {n_tab}개", "OK" if n_tab == 5 else "부족")
    fails += n_tab != 5
    for ln in lines:
        n = len(re.findall(rf'class="pane[^"]*" data-group="line" data-val="{ln}"', page))
        print(f"로트 상세 패널 {ln}: {n}개", "OK" if n == 2 else "부족")
        fails += n != 2

    print("검산 결과:", "통과 (불일치 0건)" if not fails else f"실패 {fails}건")
    return fails


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(1 if main(sys.argv[1] if len(sys.argv) > 1 else "2026-11-24") else 0)
