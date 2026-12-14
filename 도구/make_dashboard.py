"""생산·품질 하루 현황 대시보드 생성.

사용법: python 도구/make_dashboard.py 2026-11-24  →  docs/index.html

- 데이터/ 의 엑셀은 읽기 전용으로만 연다 (저장하지 않음).
- 이상값은 고치지 않고 '데이터 확인 필요'로 표시한다. 정의는 prd.md §5, §6.
"""
import sys
import html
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

    return {"day": day, "lines": lines, "crit": crit, "prod": prod, "by_line": by_line,
            "total": total, "breaches": breaches, "checks": checks}


# ---------------------------------------------------------------- 그리기
def f1(v, unit=""):
    return "—" if v is None else f"{v:,.1f}{unit}"


def e(s):
    return html.escape(str(s))


def bar_chart(title, key, lines, by_line, crit, crit_key, worse, unit="%"):
    """라인별 막대 하나씩 (단일 계열). 기준선 점선, 이탈 막대는 상태색 + ⚠ 문구."""
    W, H = 460, 250
    ml, mr, mt, mb = 44, 16, 20, 46
    pw, ph = W - ml - mr, H - mt - mb
    vals = [by_line[ln][key] for ln in lines]
    targets = [crit[ln][crit_key] for ln in lines]
    vmax = max([v for v in vals if v is not None] + targets)
    step = 20 if vmax > 40 else (2 if vmax <= 10 else 5)
    top = (int(vmax / step) + 1) * step
    y = lambda v: mt + ph - v / top * ph
    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{e(title)}">']
    t = 0
    while t <= top + 1e-9:
        out.append(f'<line class="grid" x1="{ml}" x2="{W - mr}" y1="{y(t):.1f}" y2="{y(t):.1f}"/>'
                   f'<text class="axis" x="{ml - 6}" y="{y(t) + 4:.1f}" text-anchor="end">{t:g}</text>')
        t += step
    slot = pw / len(lines)
    bw = min(64, slot * 0.5)
    for i, ln in enumerate(lines):
        v, tg = vals[i], targets[i]
        cx = ml + slot * (i + 0.5)
        bad = v is not None and worse(v, tg)
        if v is not None:
            h = max(v / top * ph, 0)
            x0, y0, r = cx - bw / 2, y(v), min(4, h)
            # 위쪽만 둥근 막대 (기준선에 붙은 아래쪽은 각지게)
            out.append(
                f'<g class="bar{" bad" if bad else ""}"><title>{e(ln)}: {v:.1f}{unit} (기준 {tg}{unit})</title>'
                f'<path d="M{x0:.1f},{mt + ph:.1f} V{y0 + r:.1f} Q{x0:.1f},{y0:.1f} {x0 + r:.1f},{y0:.1f} '
                f'H{x0 + bw - r:.1f} Q{x0 + bw:.1f},{y0:.1f} {x0 + bw:.1f},{y0 + r:.1f} V{mt + ph:.1f} Z"/>'
                f'<rect class="hit" x="{cx - slot / 2:.1f}" y="{mt}" width="{slot:.1f}" height="{ph}"/></g>')
            # 막대가 충분히 길면 라벨을 막대 안쪽 위에 넣어 기준선과 겹치지 않게 한다
            inside = h > 34
            out.append(f'<text class="val{" in" if inside else ""}" x="{cx:.1f}" '
                       f'y="{(y0 + 18) if inside else (y0 - 6):.1f}" text-anchor="middle">'
                       f'{"⚠ " if bad else ""}{v:.1f}{unit}</text>')
        else:
            out.append(f'<text class="val" x="{cx:.1f}" y="{mt + ph - 6:.1f}" text-anchor="middle">값 없음</text>')
        # 라인별 기준선
        out.append(f'<line class="target" x1="{cx - slot * 0.42:.1f}" x2="{cx + slot * 0.42:.1f}" '
                   f'y1="{y(tg):.1f}" y2="{y(tg):.1f}"><title>{e(ln)} 기준 {tg}{unit}</title></line>')
        out.append(f'<text class="axis" x="{cx:.1f}" y="{mt + ph + 18}" text-anchor="middle">{e(ln)}</text>')
    out.append(f'<line class="base" x1="{ml}" x2="{W - mr}" y1="{mt + ph}" y2="{mt + ph}"/>')
    out.append(f'<line class="target" x1="{ml}" x2="{ml + 22}" y1="{H - 10}" y2="{H - 10}"/>'
               f'<text class="axis" x="{ml + 28}" y="{H - 6}">관리기준</text>'
               f'<text class="axis" x="{ml + 100}" y="{H - 6}">⚠ = 기준 이탈</text>')
    out.append("</svg>")
    return "".join(out)


CSS = """
:root{color-scheme:light;--bg:#f6f6f4;--surface:#fff;--text:#191919;--text2:#666;--line:#e2e2de;
--grid:#ececea;--series:#257de0;--critical:#dc3c3d;--warn-bg:#fff4d6;--warn-ink:#7a4d00;--warn-bd:#f2a600;
--bad-bg:#fde8e8;--bad-ink:#a11d1e}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--bg:#111;--surface:#191919;--text:#efefef;
--text2:#9c9c9c;--line:#333;--grid:#2a2a2a;--series:#338ced;--warn-bg:#3a2c08;--warn-ink:#ffd27a;
--bad-bg:#3d1717;--bad-ink:#ff9b9b}}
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
th:first-child,td:first-child,td.l{text-align:left}
tr:last-child td{border-bottom:0}
td.wrap{white-space:normal;min-width:240px}
tr.total td{font-weight:700}
td.bad{color:var(--bad-ink);font-weight:700}
.tag{display:inline-block;padding:1px 8px;border-radius:99px;font-size:12px;font-weight:700}
.tag.check{background:var(--warn-bg);color:var(--warn-ink);border:1px solid var(--warn-bd)}
.tag.bad{background:var(--bad-bg);color:var(--bad-ink)}
tr.check td{background:var(--warn-bg)}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:12px}
.chart{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px}
.chart h3{font-size:14px;margin:0 0 4px}
svg{width:100%;height:auto;display:block}
svg text{font:12px "Malgun Gothic",system-ui,sans-serif}
svg .axis{fill:var(--text2)} svg .val{fill:var(--text);font-weight:700} svg .val.in{fill:#fff}
svg .grid{stroke:var(--grid)} svg .base{stroke:var(--text2)}
svg .target{stroke:var(--text);stroke-width:2;stroke-dasharray:5 4}
svg .bar path{fill:var(--series)} svg .bar.bad path{fill:var(--critical)}
svg .hit{fill:transparent} svg .bar:hover path{opacity:.8}
footer{margin-top:40px;color:var(--text2);font-size:12px}
"""


def render(R):
    T, L = R["total"], R["by_line"]
    lines, crit = R["lines"], R["crit"]
    excluded = [r for r in R["prod"] if not r["_include"]]
    p = []
    p.append(f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>생산·품질 하루 현황 {e(R['day'])}</title><style>{CSS}</style></head><body><main>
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
        return (f'<tr class="{cls}"><td>{e(name)}</td><td data-k="{key}.plan">{f1(a["plan"])}</td>'
                f'<td data-k="{key}.qty">{f1(a["qty"])}</td><td{b(bad_a)}>{w(bad_a)}<span data-k="{key}.ach">{f1(a["ach"])}</span>%</td>'
                f'<td>{a["pass"]}/{a["insp"]}</td><td{b(bad_p)}>{w(bad_p)}<span data-k="{key}.pass_rate">{f1(a["pass_rate"])}</span>%</td>'
                f'<td data-k="{key}.defect_wt">{f1(a["defect_wt"])}</td><td{b(bad_d)}>{w(bad_d)}<span data-k="{key}.defect_rate">{f1(a["defect_rate"])}</span>%</td>'
                f'<td>{a["downtime"]:,.0f}</td><td>{f"<span class=\"tag check\">⚠ {ex}</span>" if ex else "0"}</td></tr>')

    for ln in lines:
        p.append(row(ln, L[ln], crit[ln], f"line.{ln}"))
    p.append(row("전체", T, None, "total", "total"))
    p.append('</tbody></table></div><p class="sub">합계는 「데이터 확인 필요」 중 합계 제외 행을 뺀 값입니다. '
             '빨간 ⚠ 표시는 관리기준 이탈입니다.</p>')

    # 그래프
    p.append('<h2>라인별 달성률·불량률</h2><div class="charts">')
    p.append('<div class="chart"><h3>달성률 (%) — 높을수록 좋음</h3>'
             + bar_chart("라인별 달성률", "ach", lines, L, crit, "목표달성률(%)", lambda v, t: v < t) + "</div>")
    p.append('<div class="chart"><h3>불량률 (%) — 낮을수록 좋음</h3>'
             + bar_chart("라인별 불량률", "defect_rate", lines, L, crit, "불량률관리한계(%)", lambda v, t: v > t) + "</div>")
    p.append("</div>")

    # 관리기준 이탈
    p.append(f'<h2>관리기준 이탈 <span class="tag bad">{len(R["breaches"])}건</span></h2>')
    if R["breaches"]:
        p.append('<div class="panel"><table><thead><tr><th>라인</th><th style="text-align:left">항목</th>'
                 '<th>실적</th><th style="text-align:left">기준</th></tr></thead><tbody>')
        for ln, item, val, std in R["breaches"]:
            p.append(f'<tr><td>{e(ln)}</td><td class="l"><span class="tag bad">⚠ 이탈</span> {e(item)}</td>'
                     f'<td class="bad">{e(val)}</td><td class="l">{e(std)}</td></tr>')
        p.append("</tbody></table></div>")
    else:
        p.append('<p class="sub">이탈 없음</p>')

    # 데이터 확인 필요
    p.append(f'<h2>데이터 확인 필요 <span class="tag check">⚠ {len(R["checks"])}건</span></h2>')
    if R["checks"]:
        p.append('<div class="panel"><table><thead><tr><th>파일</th><th>엑셀 행</th><th style="text-align:left">로트번호</th>'
                 '<th style="text-align:left">라인</th><th style="text-align:left">내용</th><th style="text-align:left">원본 값</th>'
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
             '불량이력·관리기준 · 지표 기준: 기준일에 생산된 로트</footer></main></body></html>')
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
