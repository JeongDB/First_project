"""생산·품질 하루 현황 대시보드 생성.

사용법: python 도구/make_dashboard.py 2026-11-24  →  docs/index.html

- 데이터/ 의 엑셀은 읽기 전용으로만 연다 (저장하지 않음).
- 이상값은 고치지 않고 '데이터 확인 필요'로 표시한다. 정의는 prd.md §5, §6.
"""
import sys
import html
import math
import datetime
from pathlib import Path
from collections import Counter, defaultdict

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
OUT = ROOT / "docs" / "index.html"

RATIO_LIMIT = 150.0  # 로트 달성률(%) 이 값 초과면 이상값


# ---------------------------------------------------------------- 읽기
def read_sheet(filename, sheet=None, required=()):
    """시트를 dict 행 목록으로 읽는다. 필요한 열이 없으면 멈춘다."""
    path = DATA / filename
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    missing = [c for c in required if c not in header]
    if missing:
        sys.exit(f"[오류] {filename} {sheet or ''} 에 열이 없습니다: {missing}")
    out = []
    for i, r in enumerate(rows[1:], start=2):  # 엑셀 행번호
        if all(v is None for v in r):
            continue
        d = {h: (r[j] if j < len(r) else None) for j, h in enumerate(header)}
        d["_row"] = i
        out.append(d)
    return out


def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def num(v):
    """숫자면 float, 아니면 None (문자열 숫자는 고치지 않고 None 처리 → 이상값으로 잡힘)."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return None


def pct(a, b):
    return a / b * 100 if b else None


# ---------------------------------------------------------------- 집계
def build(day):
    prod_all = read_sheet("생산실적_2026-11.xlsx", required=[
        "일자", "라인", "교대조", "근무", "강종", "로트번호",
        "계획량(톤)", "생산량(톤)", "비가동(분)", "비가동사유"])
    insp_all = read_sheet("품질검사_2026-11.xlsx", "검사결과", required=[
        "로트번호", "검사일", "강종", "목표두께(mm)", "실측두께(mm)", "인장강도(MPa)", "판정"])
    spec_rows = read_sheet("품질검사_2026-11.xlsx", "강종별규격", required=[
        "강종", "두께공차(±mm)", "인장강도_하한(MPa)", "인장강도_상한(MPa)"])
    defect_all = read_sheet("불량이력_2026-11.xlsx", required=[
        "발생일시", "로트번호", "라인", "불량유형", "불량중량(톤)", "조치"])
    crit_rows = read_sheet("관리기준.xlsx", required=[
        "라인", "목표달성률(%)", "목표합격률(%)", "불량률관리한계(%)", "비가동사유필수(분)"])

    crit = {r["라인"]: r for r in crit_rows}
    spec = {r["강종"]: r for r in spec_rows}
    lines = [r["라인"] for r in crit_rows]

    checks = []  # 데이터 확인 필요 목록

    def flag(src, row, lot, line, kind, detail):
        checks.append({"src": src, "row": row, "lot": lot, "line": line,
                       "kind": kind, "detail": detail})

    # --- 생산실적
    lot_count = Counter(r["로트번호"] for r in prod_all)
    prod = [r for r in prod_all if str(r["일자"]).strip() == day]
    if not prod:
        sys.exit(f"[오류] 생산실적에 {day} 데이터가 없습니다.")
    seen = set()
    for r in prod:
        lot = r["로트번호"]
        plan, qty = num(r["계획량(톤)"]), num(r["생산량(톤)"])
        r["_include"] = True
        r["_flags"] = []
        if blank(r["생산량(톤)"]):
            r["_flags"].append("생산량 빈칸")
            r["_include"] = False
        elif qty is None:
            r["_flags"].append("생산량이 숫자가 아님")
            r["_include"] = False
        elif qty < 0:
            r["_flags"].append("생산량 음수")
            r["_include"] = False
        if plan is None or plan <= 0:
            r["_flags"].append("계획량 빈칸·0 이하")
            r["_include"] = False
        elif qty is not None and qty / plan * 100 > RATIO_LIMIT:
            r["_flags"].append(f"달성률 {qty / plan * 100:,.1f}% (150% 초과)")
            r["_include"] = False
        if lot_count[lot] > 1:
            if lot in seen:
                r["_flags"].append(f"같은 로트 중복 ({lot_count[lot]}행) — 이 행은 합계 제외")
                r["_include"] = False
            else:
                r["_flags"].append(f"같은 로트 중복 ({lot_count[lot]}행) — 첫 행만 합계 포함")
            seen.add(lot)
        for f in r["_flags"]:
            flag("생산실적", r["_row"], lot, r["라인"], f,
                 f"계획 {r['계획량(톤)']} / 생산 {r['생산량(톤)'] if r['생산량(톤)'] is not None else '(빈칸)'}")

    included = [r for r in prod if r["_include"]]
    included_lots = {r["로트번호"]: r for r in included}
    day_lots = {}
    for r in prod:
        day_lots.setdefault(r["로트번호"], r)

    # --- 품질검사 (기준일 생산 로트)
    insp_by_lot = defaultdict(list)
    for q in insp_all:
        insp_by_lot[q["로트번호"]].append(q)
    insp = {}
    for lot, pr in day_lots.items():
        qs = insp_by_lot.get(lot, [])
        if not qs:
            flag("품질검사", None, lot, pr["라인"], "검사 기록 없음", "합격률 분모에서 빠짐")
            continue
        if len(qs) > 1:
            flag("품질검사", qs[1]["_row"], lot, pr["라인"], f"같은 로트 검사 중복 ({len(qs)}행)",
                 "첫 행 판정만 사용")
        q = qs[0]
        insp[lot] = q
        s = spec.get(q["강종"])
        t, m, ts = num(q["목표두께(mm)"]), num(q["실측두께(mm)"]), num(q["인장강도(MPa)"])
        if s is None or None in (t, m, ts):
            flag("품질검사", q["_row"], lot, pr["라인"], "규격 대조 불가", f"강종 {q['강종']}")
        else:
            tol = s["두께공차(±mm)"]
            ok = abs(m - t) <= tol + 1e-9 and s["인장강도_하한(MPa)"] <= ts <= s["인장강도_상한(MPa)"]
            if ok != (q["판정"] == "합격"):
                flag("품질검사", q["_row"], lot, pr["라인"], "판정이 규격과 맞지 않음",
                     f"두께 {m} (목표 {t} ±{tol}), 인장 {ts} "
                     f"({s['인장강도_하한(MPa)']}~{s['인장강도_상한(MPa)']}), 판정 '{q['판정']}'")
        if q["판정"] not in ("합격", "불합격"):
            flag("품질검사", q["_row"], lot, pr["라인"], "판정 값 이상", f"'{q['판정']}'")

    # --- 불량이력
    all_prod_lots = set(lot_count)
    defects = []
    for d in defect_all:
        lot = d["로트번호"]
        if lot in included_lots:
            pr = included_lots[lot]
            if d["라인"] != pr["라인"]:
                flag("불량이력", d["_row"], lot, d["라인"], "라인이 생산실적과 다름",
                     f"불량이력 {d['라인']} / 생산실적 {pr['라인']}")
            if num(d["불량중량(톤)"]) is None:
                flag("불량이력", d["_row"], lot, d["라인"], "불량중량이 숫자가 아님", str(d["불량중량(톤)"]))
                continue
            defects.append(d)
        elif lot in day_lots:
            flag("불량이력", d["_row"], lot, d["라인"], "합계 제외 행의 로트 불량",
                 f"{d['불량중량(톤)']}톤 — 불량률에 넣지 않음")
        elif lot not in all_prod_lots and str(d["발생일시"]).startswith(day):
            flag("불량이력", d["_row"], lot, d["라인"], "생산실적에 없는 로트",
                 f"{d['발생일시']} {d['불량유형']} {d['불량중량(톤)']}톤 — 불량률에 넣지 않음")

    # --- 라인별·전체
    def agg(rows_, lots_insp, defs):
        plan = sum(num(r["계획량(톤)"]) for r in rows_)
        qty = sum(num(r["생산량(톤)"]) for r in rows_)
        dt = sum(num(r["비가동(분)"]) or 0 for r in rows_)
        n_insp = len(lots_insp)
        n_pass = sum(1 for q in lots_insp if q["판정"] == "합격")
        dwt = sum(num(d["불량중량(톤)"]) for d in defs)
        return {"rows": len(rows_), "plan": plan, "qty": qty, "ach": pct(qty, plan),
                "insp": n_insp, "pass": n_pass, "pass_rate": pct(n_pass, n_insp),
                "defect_wt": dwt, "defect_n": len(defs), "defect_rate": pct(dwt, qty),
                "downtime": dt}

    by_line = {}
    for ln in lines:
        rows_ = [r for r in included if r["라인"] == ln]
        lots_ln = {r["로트번호"] for r in prod if r["라인"] == ln}
        qs = [q for lot, q in insp.items() if lot in lots_ln]
        ds = [d for d in defects if included_lots[d["로트번호"]]["라인"] == ln]
        by_line[ln] = agg(rows_, qs, ds)
    total = agg(included, list(insp.values()), defects)
    unknown_lines = sorted({r["라인"] for r in prod} - set(lines))
    for ln in unknown_lines:
        flag("생산실적", None, "-", ln, "관리기준에 없는 라인", "라인별 표에 나오지 않음")

    # --- 관리기준 이탈
    breaches = []
    for ln in lines:
        c, a = crit[ln], by_line[ln]
        if a["ach"] is not None and a["ach"] < c["목표달성률(%)"]:
            breaches.append((ln, "달성률", f"{a['ach']:.1f}%", f"목표 {c['목표달성률(%)']}% 이상"))
        if a["pass_rate"] is not None and a["pass_rate"] < c["목표합격률(%)"]:
            breaches.append((ln, "합격률", f"{a['pass_rate']:.1f}%", f"목표 {c['목표합격률(%)']}% 이상"))
        if a["defect_rate"] is not None and a["defect_rate"] > c["불량률관리한계(%)"]:
            breaches.append((ln, "불량률", f"{a['defect_rate']:.1f}%", f"한계 {c['불량률관리한계(%)']}% 이하"))
    for r in prod:
        c = crit.get(r["라인"])
        dt = num(r["비가동(분)"])
        if c and dt is not None and dt >= c["비가동사유필수(분)"] and blank(r["비가동사유"]):
            breaches.append((r["라인"], f"비가동사유 누락 ({r['로트번호']})", f"{dt:.0f}분, 사유 빈칸",
                             f"{c['비가동사유필수(분)']}분 이상이면 사유 필수"))

    # --- 로트별 상세 (화면 표시용, 원본 값 그대로 + 파이썬 계산 달성률)
    defect_by_lot = defaultdict(list)
    for d in defect_all:
        defect_by_lot[d["로트번호"]].append(d)
    for r in prod:
        plan, qty = num(r["계획량(톤)"]), num(r["생산량(톤)"])
        r["_ach"] = qty / plan * 100 if (plan and plan > 0 and qty is not None) else None
        q = insp.get(r["로트번호"])
        r["_verdict"] = q["판정"] if q else None
        r["_defects"] = defect_by_lot.get(r["로트번호"], [])

    # --- 교대조·근무별 (합계 포함 행)
    shift = {}
    for r in included:
        k = f"{r['교대조']} {r['근무']}"
        s = shift.setdefault(k, {"plan": 0.0, "qty": 0.0, "rows": 0, "근무": r["근무"], "교대조": r["교대조"]})
        s["plan"] += num(r["계획량(톤)"])
        s["qty"] += num(r["생산량(톤)"])
        s["rows"] += 1
    for s in shift.values():
        s["ach"] = pct(s["qty"], s["plan"])
    shift = dict(sorted(shift.items(), key=lambda kv: (kv[1]["근무"] != "주간", kv[1]["교대조"])))

    # --- 불량유형별 (불량률에 들어간 불량만)
    dtype = {}
    for d in defects:
        t = dtype.setdefault(d["불량유형"], {"wt": 0.0, "n": 0, "lots": []})
        t["wt"] += num(d["불량중량(톤)"])
        t["n"] += 1
        t["lots"].append(f"{d['로트번호']} {num(d['불량중량(톤)']):.2f}톤 ({d['조치']})")
    dtype = dict(sorted(dtype.items(), key=lambda kv: -kv[1]["wt"]))

    return {"day": day, "lines": lines, "crit": crit, "prod": prod, "by_line": by_line,
            "total": total, "breaches": breaches, "checks": checks, "shift": shift, "dtype": dtype}


# ---------------------------------------------------------------- 그리기
# 모든 수치와 SVG는 여기(파이썬)에서 만든다. 페이지의 JS는 보이기/숨기기·강조·툴팁만 한다.
def f1(v, unit=""):
    return "—" if v is None else f"{v:,.1f}{unit}"


def f2(v):
    return "—" if v is None else f"{v:,.2f}"


def e(s):
    return html.escape(str(s), quote=True)


def _trim(v):
    """24070.0 → 24,070 / 2.5 → 2.5"""
    return f"{v:,.2f}".rstrip("0").rstrip(".")


def nice_scale(vmax):
    """축 최댓값과 눈금 간격 (눈금 6개 이하)."""
    raw = max(vmax, 1e-9) * 1.08
    mag = 10 ** math.floor(math.log10(raw))
    for m in (0.1, 0.2, 0.25, 0.5, 1, 2, 2.5, 5, 10):
        step = m * mag
        if raw / step <= 6:
            break
    return math.ceil(raw / step - 1e-9) * step, step


def svg_bars(items, unit, aria, ref_name=None, top=None, W=520, H=270):
    """단일 계열 막대그래프.

    items: dict(label, sub, value, ref, state(None|'bad'|'check'), tip, line)
      - value None → '빈칸' 표시, top 을 넘는 값 → 막대를 잘라 '축 밖' 표시
      - ref 는 막대 위 점선 기준 표시(목표·계획 등)
      - line 이 있으면 클릭으로 라인을 고를 수 있는 막대가 된다
    """
    ml, mr, mt, mb = 48, 12, 30, (62 if any(i.get("sub") for i in items) else 46)
    pw, ph = W - ml - mr, H - mt - mb
    if top is None:
        vals = [i["value"] for i in items if i["value"] is not None] + \
               [i["ref"] for i in items if i.get("ref") is not None]
        top, step = nice_scale(max(vals) if vals else 1)
    else:
        top, step = nice_scale(top / 1.08)
    y = lambda v: mt + ph - min(v, top) / top * ph
    o = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{e(aria)}">']
    t = 0.0
    while t <= top + 1e-9:
        o.append(f'<line class="grid" x1="{ml}" x2="{W - mr}" y1="{y(t):.1f}" y2="{y(t):.1f}"/>'
                 f'<text class="axis" x="{ml - 6}" y="{y(t) + 4:.1f}" text-anchor="end">{t:,.4g}</text>')
        t += step
    slot = pw / max(len(items), 1)
    bw = min(56, slot * 0.56)
    for i, it in enumerate(items):
        v, ref, st = it["value"], it.get("ref"), it.get("state")
        cx = ml + slot * (i + 0.5)
        cls = "bar" + (f" {st}" if st else "") + (" pick" if it.get("line") else "")
        attrs = f' data-tip="{e(it["tip"])}"'
        if it.get("line"):
            attrs += f' data-line="{e(it["line"])}" tabindex="0" role="button" aria-label="{e(it["line"])} 로트 상세 보기"'
        o.append(f'<g class="{cls}"{attrs}><title>{e(it["tip"])}</title>')
        o.append(f'<rect class="hit" x="{cx - slot / 2:.1f}" y="{mt}" width="{slot:.1f}" height="{ph}"/>')
        # 막대가 좁으면 ⚠ 는 값 라벨이 아니라 x축 이름 앞에 붙인다
        narrow = bw < 48
        mark = "⚠ " if st and not narrow else ""
        xmark = "⚠ " if st and narrow else ""
        if v is None:
            o.append(f'<rect class="empty" x="{cx - bw / 2:.1f}" y="{mt + ph - 24:.1f}" width="{bw:.1f}" height="24" rx="4"/>'
                     f'<text class="val" x="{cx:.1f}" y="{mt + ph - 30:.1f}" text-anchor="middle">{mark}빈칸</text>')
        else:
            clipped = v > top
            h = max(min(v, top) / top * ph, 0)
            x0, y0, r = cx - bw / 2, y(v), min(4, h)
            if h > 0:
                o.append(f'<path d="M{x0:.1f},{mt + ph:.1f} V{y0 + r:.1f} Q{x0:.1f},{y0:.1f} {x0 + r:.1f},{y0:.1f} '
                         f'H{x0 + bw - r:.1f} Q{x0 + bw:.1f},{y0:.1f} {x0 + bw:.1f},{y0 + r:.1f} V{mt + ph:.1f} Z"/>')
            if clipped:  # 축을 벗어난 값: 막대 위쪽을 끊어서 표시
                o.append(f'<path class="cut" d="M{x0 - 3:.1f},{mt + 16:.1f} l{bw / 2 + 3:.1f},-6 l{bw / 2 + 3:.1f},6 v6 '
                         f'l-{bw / 2 + 3:.1f},-6 l-{bw / 2 + 3:.1f},6 Z"/>'
                         f'<text class="val" x="{cx:.1f}" y="{mt - 10}" text-anchor="middle">{mark}{_trim(v)}{unit} 축 밖</text>')
            else:
                inside = h > 34
                o.append(f'<text class="val{" in" if inside else ""}" x="{cx:.1f}" '
                         f'y="{(y0 + 18) if inside else (y0 - 6):.1f}" text-anchor="middle">{mark}{v:,.1f}{unit}</text>')
        if ref is not None:
            o.append(f'<line class="target" x1="{cx - slot * 0.4:.1f}" x2="{cx + slot * 0.4:.1f}" '
                     f'y1="{y(ref):.1f}" y2="{y(ref):.1f}"/>')
        o.append(f'<text class="axis xl" x="{cx:.1f}" y="{mt + ph + 18}" text-anchor="middle">{xmark}{e(it["label"])}</text>')
        if it.get("sub"):
            o.append(f'<text class="axis" x="{cx:.1f}" y="{mt + ph + 34}" text-anchor="middle">{e(it["sub"])}</text>')
        o.append("</g>")
    o.append(f'<line class="base" x1="{ml}" x2="{W - mr}" y1="{mt + ph}" y2="{mt + ph}"/>')
    lx = ml
    if ref_name:
        o.append(f'<line class="target" x1="{lx}" x2="{lx + 22}" y1="{H - 10}" y2="{H - 10}"/>'
                 f'<text class="axis" x="{lx + 28}" y="{H - 6}">{e(ref_name)}</text>')
        lx += 40 + len(ref_name) * 12
    if any(i.get("state") == "bad" for i in items):
        o.append(f'<rect class="lg bad" x="{lx}" y="{H - 16}" width="12" height="12" rx="2"/>'
                 f'<text class="axis" x="{lx + 17}" y="{H - 6}">⚠ 기준 이탈</text>')
        lx += 96
    if any(i.get("state") == "check" for i in items):
        o.append(f'<rect class="lg check" x="{lx}" y="{H - 16}" width="12" height="12" rx="2"/>'
                 f'<text class="axis" x="{lx + 17}" y="{H - 6}">⚠ 데이터 확인 필요</text>')
    o.append("</svg>")
    return "".join(o)


# 지표 탭: (키, 탭 이름, 단위, 관리기준 열, 이탈 판정, 기준 이름)
METRICS = [
    ("ach", "달성률", "%", "목표달성률(%)", lambda v, t: v < t, "목표"),
    ("pass_rate", "합격률", "%", "목표합격률(%)", lambda v, t: v < t, "목표"),
    ("defect_rate", "불량률", "%", "불량률관리한계(%)", lambda v, t: v > t, "관리한계"),
    ("qty", "생산량", "톤", None, None, "계획량"),
    ("downtime", "비가동", "분", None, None, None),
]


def metric_chart(key, name, unit, crit_key, worse, ref_name, lines, L, crit):
    items = []
    for ln in lines:
        a = L[ln]
        v = a[key]
        ref = crit[ln][crit_key] if crit_key else (a["plan"] if key == "qty" else None)
        bad = bool(worse and v is not None and worse(v, ref))
        tip = [f"{ln} · {name} {f1(v)}{unit}"]
        if crit_key:
            tip.append(f"{ref_name} {ref}{unit}" + (" → ⚠ 기준 이탈" if bad else " → 기준 충족"))
        tip.append(f"계획 {f2(a['plan'])}톤 / 생산 {f2(a['qty'])}톤 · 달성률 {f1(a['ach'])}%")
        tip.append(f"합격 {a['pass']}/{a['insp']}로트 · 불량 {f2(a['defect_wt'])}톤 ({a['defect_n']}건)")
        tip.append(f"비가동 {a['downtime']:,.0f}분")
        tip.append("클릭하면 로트 상세")
        items.append({"label": ln, "value": v, "ref": ref, "state": "bad" if bad else None,
                      "tip": "\n".join(tip), "line": ln})
    return svg_bars(items, unit, f"라인별 {name}", ref_name)


def lot_chart(ln, rows):
    items, normal = [], []
    for r in rows:
        qty, plan = num(r["생산량(톤)"]), num(r["계획량(톤)"])
        if not r["_flags"] and qty is not None:
            normal.append(qty)
        if plan is not None:
            normal.append(plan)
        ach = r["_ach"]
        tip = [f"{r['로트번호']} · {r['교대조']} {r['근무']} · {r['강종']}",
               f"계획 {r['계획량(톤)']}톤 / 생산 {r['생산량(톤)'] if r['생산량(톤)'] is not None else '(빈칸)'}톤"
               + (f" · 달성률 {ach:,.1f}%" if ach is not None else ""),
               f"검사 판정 {r['_verdict'] or '기록 없음'}"]
        for d in r["_defects"]:
            tip.append(f"불량 {d['불량유형']} {d['불량중량(톤)']}톤 ({d['조치']})")
        if r["비가동(분)"]:
            tip.append(f"비가동 {r['비가동(분)']}분 · 사유 {r['비가동사유'] or '(빈칸)'}")
        for f in r["_flags"]:
            tip.append(f"⚠ 데이터 확인 필요: {f}")
        if not r["_include"]:
            tip.append("합계에서 제외된 행")
        items.append({"label": r["로트번호"][-4:], "sub": f"{r['교대조']}·{r['근무']}", "value": qty,
                      "ref": plan, "state": "check" if r["_flags"] else None, "tip": "\n".join(tip)})
    top = max(normal) if normal else None
    return svg_bars(items, "", f"{ln} 로트별 생산량", "계획량", top=top)


CSS = """
:root{color-scheme:light;--bg:#f6f6f4;--surface:#fff;--text:#191919;--text2:#666;--line:#e2e2de;
--grid:#ececea;--series:#257de0;--critical:#dc3c3d;--warning:#fbb315;--warn-bg:#fff4d6;--warn-ink:#7a4d00;--warn-bd:#f2a600;
--bad-bg:#fde8e8;--bad-ink:#a11d1e;--sel:#191919;--tip-bg:#191919;--tip-ink:#fff}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--bg:#111;--surface:#191919;--text:#efefef;
--text2:#9c9c9c;--line:#333;--grid:#2a2a2a;--series:#338ced;--warn-bg:#3a2c08;--warn-ink:#ffd27a;
--bad-bg:#3d1717;--bad-ink:#ff9b9b;--sel:#efefef;--tip-bg:#efefef;--tip-ink:#191919}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:15px/1.5 "Malgun Gothic","Apple SD Gothic Neo",system-ui,sans-serif}
main{max-width:1080px;margin:0 auto;padding:28px 20px 60px}
header{display:flex;justify-content:space-between;align-items:flex-end;flex-wrap:wrap;gap:8px;margin-bottom:20px}
h1{font-size:22px;margin:0}
h2{font-size:17px;margin:34px 0 10px}
.sub{color:var(--text2);font-size:13px}
.day{font-size:15px;font-weight:600}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px}
.card{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.card .k{color:var(--text2);font-size:13px}
.card .v{font-size:30px;font-weight:700;font-variant-numeric:tabular-nums;margin-top:2px}
.card .n{color:var(--text2);font-size:12px}
.alert{background:var(--warn-bg);color:var(--warn-ink);border:2px solid var(--warn-bd);border-radius:10px;
padding:12px 16px;margin:16px 0;font-weight:600}
.panel{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:6px 0;overflow-x:auto}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:8px 12px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}
th{color:var(--text2);font-weight:600;font-size:13px}
th:first-child,td:first-child,td.l,th.l{text-align:left}
tr:last-child td{border-bottom:0}
td.wrap{white-space:normal;min-width:240px}
tr.total td{font-weight:700}
td.bad{color:var(--bad-ink);font-weight:700}
.tag{display:inline-block;padding:1px 8px;border-radius:99px;font-size:12px;font-weight:700}
.tag.check{background:var(--warn-bg);color:var(--warn-ink);border:1px solid var(--warn-bd)}
.tag.bad{background:var(--bad-bg);color:var(--bad-ink)}
.tag.muted{border:1px solid var(--line);color:var(--text2)}
tr.check td{background:var(--warn-bg)}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:12px}
.chart{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px}
.chart h3{font-size:14px;margin:0 0 2px}
.chart .hint{color:var(--text2);font-size:12px;margin:0 0 6px}
.seg{display:flex;flex-wrap:wrap;gap:4px;margin:0 0 8px}
.seg button{font:inherit;font-size:13px;padding:4px 12px;border-radius:99px;border:1px solid var(--line);
background:transparent;color:var(--text2);cursor:pointer}
.seg button:hover{color:var(--text)}
.seg button[aria-selected=true]{background:var(--sel);border-color:var(--sel);color:var(--surface);font-weight:700}
.seg button:focus-visible,svg .pick:focus-visible{outline:2px solid var(--series);outline-offset:2px}
.js .pane:not(.on){display:none}
.pane+.pane{margin-top:14px}
.js .pane+.pane{margin-top:0}
.nojs-title{font-size:13px;font-weight:700;margin:0}
.js .nojs-title{display:none}
tr[data-line]{cursor:pointer}
tr[data-line]:hover td{background:var(--bg)}
tr.sel td:first-child{box-shadow:inset 4px 0 var(--series);font-weight:700}
details{margin-top:8px}
summary{cursor:pointer;color:var(--text2);font-size:13px}
details table th,details table td{padding:4px 8px;font-size:13px}
svg{width:100%;height:auto;display:block;overflow:visible}
svg text{font:12px "Malgun Gothic",system-ui,sans-serif}
svg .axis{fill:var(--text2)} svg .xl{fill:var(--text)}
svg .val{fill:var(--text);font-weight:700} svg .val.in{fill:#fff} svg .check .val.in{fill:#3a2a00}
svg .grid{stroke:var(--grid)} svg .base{stroke:var(--text2)}
svg .target{stroke:var(--text);stroke-width:2;stroke-dasharray:5 4;pointer-events:none}
svg .bar path{fill:var(--series);transition:opacity .15s} svg .bar.bad path{fill:var(--critical)}
svg .bar.check path{fill:var(--warning)} svg .bar path.cut{fill:var(--surface)}
svg .empty{fill:none;stroke:var(--warning);stroke-width:2;stroke-dasharray:4 3}
svg .lg.bad{fill:var(--critical)} svg .lg.check{fill:var(--warning)}
svg .hit{fill:transparent} svg .bar{cursor:default} svg .pick{cursor:pointer}
svg .bar:hover path:not(.cut){opacity:.8}
svg.picking .pick:not(.sel) path:not(.cut){opacity:.5}
svg .pick.sel .xl{font-weight:700}
#tip{position:fixed;z-index:9;pointer-events:none;background:var(--tip-bg);color:var(--tip-ink);font-size:12.5px;
line-height:1.45;padding:8px 10px;border-radius:8px;white-space:pre-line;max-width:320px;box-shadow:0 4px 14px rgba(0,0,0,.25);
opacity:0;transition:opacity .1s}
#tip.on{opacity:1}
footer{margin-top:40px;color:var(--text2);font-size:12px}
"""

JS = r"""
(function(){
  var d=document, tip=d.getElementById('tip');
  // 툴팁: data-tip 내용을 그대로 보여 준다 (계산 없음)
  d.querySelectorAll('[data-tip]').forEach(function(g){
    var t=g.querySelector('title'); if(t) t.remove();
    function show(x,y){tip.textContent=g.getAttribute('data-tip');tip.classList.add('on');
      var w=tip.offsetWidth,h=tip.offsetHeight;
      tip.style.left=Math.min(x+14,innerWidth-w-8)+'px';
      tip.style.top=(y+14+h>innerHeight?y-h-10:y+14)+'px';}
    g.addEventListener('pointermove',function(ev){show(ev.clientX,ev.clientY);});
    g.addEventListener('pointerleave',function(){tip.classList.remove('on');});
    g.addEventListener('focus',function(){var r=g.getBoundingClientRect();show(r.left+r.width/2,r.top);});
    g.addEventListener('blur',function(){tip.classList.remove('on');});
  });
  // 탭 전환
  d.querySelectorAll('.seg[data-group]').forEach(function(seg){
    var grp=seg.getAttribute('data-group');
    seg.querySelectorAll('button').forEach(function(b){
      b.addEventListener('click',function(){
        if(grp==='line'){pickLine(b.getAttribute('data-val'));return;}
        seg.querySelectorAll('button').forEach(function(x){x.setAttribute('aria-selected',x===b);});
        d.querySelectorAll('.pane[data-group="'+grp+'"]').forEach(function(p){
          p.classList.toggle('on',p.getAttribute('data-val')===b.getAttribute('data-val'));});
      });
    });
  });
  // 라인 선택 → 로트 상세
  function pickLine(ln,scroll){
    d.querySelectorAll('.seg[data-group="line"] button').forEach(function(x){
      x.setAttribute('aria-selected',x.getAttribute('data-val')===ln);});
    d.querySelectorAll('.pane[data-group="line"]').forEach(function(p){
      p.classList.toggle('on',p.getAttribute('data-val')===ln);});
    d.querySelectorAll('[data-line]').forEach(function(el){el.classList.toggle('sel',el.getAttribute('data-line')===ln);});
    d.querySelectorAll('svg').forEach(function(s){if(s.querySelector('.pick'))s.classList.add('picking');});
    if(scroll) d.getElementById('lots').scrollIntoView({behavior:'smooth',block:'start'});
  }
  d.querySelectorAll('svg [data-line]').forEach(function(g){
    g.addEventListener('click',function(){pickLine(g.getAttribute('data-line'));});
    g.addEventListener('keydown',function(ev){if(ev.key==='Enter'||ev.key===' '){ev.preventDefault();pickLine(g.getAttribute('data-line'));}});
  });
  d.querySelectorAll('tr[data-line]').forEach(function(tr){
    tr.addEventListener('click',function(){pickLine(tr.getAttribute('data-line'),true);});
  });
  // 주소 #line=열연2라인&metric=defect_rate 로 시작 상태를 정할 수 있다
  var h={}; decodeURIComponent(location.hash.slice(1)).split('&').forEach(function(kv){var a=kv.split('=');if(a[1])h[a[0]]=a[1];});
  var first=d.querySelector('.seg[data-group="line"] button');
  var lb=h.line&&d.querySelector('.seg[data-group="line"] button[data-val="'+h.line+'"]');
  if(lb||first) pickLine((lb||first).getAttribute('data-val'));
  var mb=h.metric&&d.querySelector('.seg[data-group="metric"] button[data-val="'+h.metric+'"]');
  if(mb) mb.click();
})();
"""


def seg(group, options, selected):
    b = "".join(f'<button type="button" role="tab" data-val="{e(v)}" aria-selected="{"true" if v == selected else "false"}">'
                f'{e(label)}</button>' for v, label in options)
    return f'<div class="seg" role="tablist" data-group="{e(group)}">{b}</div>'


def pane(group, val, title, body, on):
    return (f'<div class="pane{" on" if on else ""}" data-group="{e(group)}" data-val="{e(val)}">'
            f'<p class="nojs-title">{e(title)}</p>{body}</div>')


def render(R):
    T, L = R["total"], R["by_line"]
    lines, crit = R["lines"], R["crit"]
    excluded = [r for r in R["prod"] if not r["_include"]]
    p = []
    p.append(f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>생산·품질 하루 현황 {e(R['day'])}</title><style>{CSS}</style>
<script>document.documentElement.classList.add('js')</script></head><body><main>
<header><div><h1>생산·품질 하루 현황</h1><div class="sub">열연 1·2·3라인 · 가상 데이터</div></div>
<div class="day">기준일 <span data-k="day">{e(R['day'])}</span></div></header>""")

    if R["checks"]:
        p.append(f'<div class="alert">⚠ 데이터 확인 필요 {len(R["checks"])}건 — 이 중 합계 제외 행 '
                 f'{len(excluded)}개. 아래 「데이터 확인 필요」 목록을 확인하세요.</div>')

    cards = [
        ("전체 생산량", f1(T["qty"]), "톤", f"계획 {f1(T['plan'])}톤 · 합계 포함 {T['rows']}행", "total.qty"),
        ("달성률", f1(T["ach"]), "%", "생산량 ÷ 계획량", "total.ach"),
        ("합격률", f1(T["pass_rate"]), "%", f"합격 {T['pass']} / 검사 {T['insp']}로트", "total.pass_rate"),
        ("불량률", f1(T["defect_rate"]), "%", f"불량 {f1(T['defect_wt'])}톤 ({T['defect_n']}건) ÷ 생산량", "total.defect_rate"),
    ]
    p.append('<section class="cards">')
    for k, v, u, n, key in cards:
        p.append(f'<div class="card"><div class="k">{k}</div><div class="v"><span data-k="{key}">{v}</span>'
                 f'<small>{u}</small></div><div class="n">{e(n)}</div></div>')
    p.append("</section>")

    # 라인별 표
    p.append('<h2>라인별 현황</h2><div class="panel"><table><thead><tr><th>라인</th><th>계획량(톤)</th>'
             '<th>생산량(톤)</th><th>달성률</th><th>검사 로트</th><th>합격률</th><th>불량중량(톤)</th>'
             '<th>불량률</th><th>비가동(분)</th><th>합계 제외 행</th></tr></thead><tbody>')

    def row(name, a, c, key, cls=""):
        ex = sum(1 for r in excluded if name == "전체" or r["라인"] == name)
        bad_a = c and a["ach"] is not None and a["ach"] < c["목표달성률(%)"]
        bad_p = c and a["pass_rate"] is not None and a["pass_rate"] < c["목표합격률(%)"]
        bad_d = c and a["defect_rate"] is not None and a["defect_rate"] > c["불량률관리한계(%)"]
        b = lambda x: ' class="bad"' if x else ""
        w = lambda x: "⚠ " if x else ""
        dl = f' data-line="{e(name)}" title="클릭하면 로트 상세"' if c else ""
        return (f'<tr class="{cls}"{dl}><td>{e(name)}</td><td data-k="{key}.plan">{f1(a["plan"])}</td>'
                f'<td data-k="{key}.qty">{f1(a["qty"])}</td><td{b(bad_a)}>{w(bad_a)}<span data-k="{key}.ach">{f1(a["ach"])}</span>%</td>'
                f'<td>{a["pass"]}/{a["insp"]}</td><td{b(bad_p)}>{w(bad_p)}<span data-k="{key}.pass_rate">{f1(a["pass_rate"])}</span>%</td>'
                f'<td data-k="{key}.defect_wt">{f1(a["defect_wt"])}</td><td{b(bad_d)}>{w(bad_d)}<span data-k="{key}.defect_rate">{f1(a["defect_rate"])}</span>%</td>'
                f'<td>{a["downtime"]:,.0f}</td><td>{f"<span class=\"tag check\">⚠ {ex}</span>" if ex else "0"}</td></tr>')

    for ln in lines:
        p.append(row(ln, L[ln], crit[ln], f"line.{ln}"))
    p.append(row("전체", T, None, "total", "total"))
    p.append('</tbody></table></div><p class="sub">합계는 「데이터 확인 필요」 중 합계 제외 행을 뺀 값입니다. '
             '빨간 ⚠ 표시는 관리기준 이탈입니다. 라인 행을 누르면 로트 상세로 이동합니다.</p>')

    # 지표 탭 + 로트 상세
    p.append('<h2 id="lots">라인별 지표 · 로트 상세</h2><div class="charts">')
    p.append('<div class="chart"><h3>라인별 지표</h3><p class="hint">탭으로 지표를 바꾸고, 막대를 누르면 오른쪽에 그 라인의 로트가 나옵니다.</p>')
    p.append(seg("metric", [(m[0], m[1]) for m in METRICS], METRICS[0][0]))
    for i, (key, name, unit, ck, worse, ref_name) in enumerate(METRICS):
        p.append(pane("metric", key, f"{name} ({unit})",
                      metric_chart(key, name, unit, ck, worse, ref_name, lines, L, crit), i == 0))
    p.append("</div>")

    p.append('<div class="chart"><h3>로트별 생산량 (톤)</h3><p class="hint">점선은 로트 계획량입니다. 막대에 마우스를 올리면 판정·불량·비가동이 보입니다.</p>')
    p.append(seg("line", [(ln, ln) for ln in lines], lines[0]))
    for i, ln in enumerate(lines):
        rows = [r for r in R["prod"] if r["라인"] == ln]
        p.append(pane("line", ln, f"{ln} 로트별", lot_chart(ln, rows), i == 0))
    p.append("</div></div>")

    # 로트 표 (선택한 라인)
    for i, ln in enumerate(lines):
        rows = [r for r in R["prod"] if r["라인"] == ln]
        t = ['<div class="panel" style="margin-top:12px"><table><thead><tr><th>로트번호</th><th class="l">교대조·근무</th>'
             '<th class="l">강종</th><th>계획(톤)</th><th>생산(톤)</th><th>달성률</th><th class="l">검사 판정</th>'
             '<th>불량(톤)</th><th>비가동(분)</th><th class="l">상태</th></tr></thead><tbody>']
        for r in rows:
            dw = sum(num(d["불량중량(톤)"]) or 0 for d in r["_defects"])
            state = ("".join(f'<span class="tag check">⚠ {e(f)}</span> ' for f in r["_flags"])
                     or '<span class="tag muted">정상</span>')
            if r["비가동(분)"] and blank(r["비가동사유"]) and r["비가동(분)"] >= crit[ln]["비가동사유필수(분)"]:
                state += ' <span class="tag bad">⚠ 비가동사유 누락</span>'
            verdict = r["_verdict"] or "기록 없음"
            t.append(f'<tr class="{"check" if r["_flags"] else ""}"><td>{e(r["로트번호"])}</td>'
                     f'<td class="l">{e(r["교대조"])} {e(r["근무"])}</td><td class="l">{e(r["강종"])}</td>'
                     f'<td>{e(r["계획량(톤)"])}</td><td>{e(r["생산량(톤)"]) if r["생산량(톤)"] is not None else "(빈칸)"}</td>'
                     f'<td>{f1(r["_ach"])}%</td><td class="l">{e(verdict)}</td>'
                     f'<td>{f2(dw) if r["_defects"] else "—"}</td><td>{e(r["비가동(분)"])}</td><td class="l">{state}</td></tr>')
        t.append("</tbody></table></div>")
        p.append(pane("line", ln, f"{ln} 로트 표", "".join(t), i == 0))

    # 새 그래프: 교대조·근무별, 불량유형별
    p.append('<h2>교대조·불량유형</h2><div class="charts">')
    sh = R["shift"]
    items = [{"label": k, "value": s["qty"], "ref": s["plan"], "state": None,
              "tip": f"{k} · 합계 포함 {s['rows']}행\n계획 {f2(s['plan'])}톤 / 생산 {f2(s['qty'])}톤\n달성률 {f1(s['ach'])}%"}
             for k, s in sh.items()]
    tb = "".join(f'<tr><td>{e(k)}</td><td>{s["rows"]}</td><td data-k="shift.{e(k)}.plan">{f1(s["plan"])}</td>'
                 f'<td data-k="shift.{e(k)}.qty">{f1(s["qty"])}</td><td><span data-k="shift.{e(k)}.ach">{f1(s["ach"])}</span>%</td></tr>'
                 for k, s in sh.items())
    p.append('<div class="chart"><h3>교대조·근무별 생산량 (톤)</h3><p class="hint">점선은 계획량, 합계 제외 행은 빠져 있습니다.</p>'
             + (svg_bars(items, "", "교대조·근무별 생산량", "계획량") if items else '<p class="sub">데이터 없음</p>')
             + '<details><summary>표로 보기</summary><table><thead><tr><th>교대조·근무</th><th>행</th><th>계획(톤)</th>'
               f'<th>생산(톤)</th><th>달성률</th></tr></thead><tbody>{tb}</tbody></table></details></div>')
    dt = R["dtype"]
    items = [{"label": k, "value": t["wt"], "state": None,
              "tip": f"{k} · {t['n']}건 · {f2(t['wt'])}톤\n" + "\n".join(t["lots"])} for k, t in dt.items()]
    tb = "".join(f'<tr><td>{e(k)}</td><td>{t["n"]}</td><td data-k="dtype.{e(k)}.wt">{f2(t["wt"])}</td>'
                 f'<td class="l wrap">{e(", ".join(t["lots"]))}</td></tr>' for k, t in dt.items())
    p.append('<div class="chart"><h3>불량유형별 불량중량 (톤)</h3><p class="hint">불량률에 들어간 불량만 셉니다 (기준일 생산 로트).</p>'
             + (svg_bars(items, "", "불량유형별 불량중량") if items else '<p class="sub">불량 없음</p>')
             + '<details><summary>표로 보기</summary><table><thead><tr><th>불량유형</th><th>건수</th><th>중량(톤)</th>'
               f'<th class="l">로트</th></tr></thead><tbody>{tb}</tbody></table></details></div>')
    p.append("</div>")

    # 관리기준 이탈
    p.append(f'<h2>관리기준 이탈 <span class="tag bad">{len(R["breaches"])}건</span></h2>')
    if R["breaches"]:
        p.append('<div class="panel"><table><thead><tr><th>라인</th><th class="l">항목</th>'
                 '<th>실적</th><th class="l">기준</th></tr></thead><tbody>')
        for ln, item, val, std in R["breaches"]:
            p.append(f'<tr><td>{e(ln)}</td><td class="l"><span class="tag bad">⚠ 이탈</span> {e(item)}</td>'
                     f'<td class="bad">{e(val)}</td><td class="l">{e(std)}</td></tr>')
        p.append("</tbody></table></div>")
    else:
        p.append('<p class="sub">이탈 없음</p>')

    # 데이터 확인 필요
    p.append(f'<h2>데이터 확인 필요 <span class="tag check">⚠ {len(R["checks"])}건</span></h2>')
    if R["checks"]:
        p.append('<div class="panel"><table><thead><tr><th>파일</th><th>엑셀 행</th><th class="l">로트번호</th>'
                 '<th class="l">라인</th><th class="l">내용</th><th class="l">원본 값</th>'
                 '</tr></thead><tbody>')
        for c in R["checks"]:
            p.append(f'<tr class="check"><td class="l">{e(c["src"])}</td><td>{c["row"] or "—"}</td>'
                     f'<td class="l">{e(c["lot"])}</td><td class="l">{e(c["line"])}</td>'
                     f'<td class="l"><span class="tag check">⚠ 데이터 확인 필요</span> {e(c["kind"])}</td>'
                     f'<td class="l wrap">{e(c["detail"])}</td></tr>')
        p.append("</tbody></table></div><p class=\"sub\">값은 고치지 않고 원본 그대로 보여 줍니다.</p>")
    else:
        p.append('<p class="sub">없음</p>')

    gen = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    p.append(f'<footer>생성: {gen} · python 도구/make_dashboard.py {e(R["day"])} · 입력: 생산실적·품질검사(검사결과, 강종별규격)·'
             '불량이력·관리기준 · 지표 기준: 기준일에 생산된 로트</footer></main>'
             f'<div id="tip" role="tooltip"></div><script>{JS}</script></body></html>')
    return "".join(p)


def main():
    if len(sys.argv) != 2:
        sys.exit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    day = sys.argv[1]
    try:
        datetime.date.fromisoformat(day)
    except ValueError:
        sys.exit(f"[오류] 날짜 형식이 아닙니다: {day}")
    R = build(day)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(render(R), encoding="utf-8")

    T = R["total"]
    print(f"기준일 {day}: 생산 {T['qty']:.2f}톤 / 계획 {T['plan']:.2f}톤, 달성률 {f1(T['ach'])}%, "
          f"합격률 {f1(T['pass_rate'])}% ({T['pass']}/{T['insp']}), 불량률 {f1(T['defect_rate'])}% ({T['defect_wt']:.2f}톤)")
    for ln, a in R["by_line"].items():
        print(f"  {ln}: 생산 {a['qty']:.2f} / 계획 {a['plan']:.2f}, 달성 {f1(a['ach'])}%, "
              f"합격 {f1(a['pass_rate'])}% ({a['pass']}/{a['insp']}), 불량 {f1(a['defect_rate'])}% ({a['defect_wt']:.2f}톤)")
    print(f"관리기준 이탈 {len(R['breaches'])}건, 데이터 확인 필요 {len(R['checks'])}건")
    for c in R["checks"]:
        print(f"  [확인] {c['src']} {c['lot']} {c['kind']} — {c['detail']}")
    for b in R["breaches"]:
        print(f"  [이탈] {' / '.join(b)}")
    print(f"→ {OUT}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
