"""메일용 그래프 그림(PNG)을 만들고 메일 본문의 자리표시(<!--MAIL_CHARTS-->)에 끼운다.

업무 대시보드와 주식 대시보드가 같은 파일을 쓴다(두 저장소에 같은 내용으로 둔다).
  python3 mail_charts.py work    # 업무 참고지표 메일: 핵심 지표 6개월 흐름, 내륙운송료
  python3 mail_charts.py stock   # 주식 메일: 매수 단계 지도, 공포·탐욕지수 1년, 3개월 수익률 순위, QQQ·SPY 신호 계기판

메일 프로그램은 화면의 그래프(SVG, 자바스크립트)를 보여 주지 않는다. 그래서 대시보드와 같은 자료(생성된
dashboard.html 안의 JSON)로 SVG 를 그리고 크롬으로 2배 해상도 PNG 를 찍는다. 메일 발송 도구
(dawidd6/action-send-mail)는 첨부 파일마다 파일 이름을 cid 로 붙이므로 본문에서 <img src="cid:파일이름"> 으로 부른다.
그림을 하나도 만들지 못하면 자리표시를 그대로 두어(보이지 않는 주석) 메일은 지금처럼 글로만 나간다.
그림에 "marker" 를 적으면 공통 자리(<!--MAIL_CHARTS-->)가 아니라 그 자리표시에 따로 들어간다(주식의 수익률 순위는
'기간별 등락' 상자 안, QQQ·SPY 신호 계기판은 'QQQ·SPY 매수 지표' 상자 안). 따로 들어가는 그림은 FALLBACK 부분을 지우지 않는다.
표준 라이브러리만 쓴다(실행 환경에 따로 설치할 것 없음, 한글 글꼴만 필요).
"""
import datetime as dt
import html
import json
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile

ROOT = pathlib.Path(__file__).resolve().parent
OUT = ROOT / "mail-charts"
MARKER = "<!--MAIL_CHARTS-->"
# 그림이 들어가면 지우는 부분: <!--FALLBACK_START--> … <!--FALLBACK_END-->

INK, INK2, MUTED, GRID = "#0b0b0b", "#52514e", "#6e6c66", "#e1e0d9"
# GitHub 실행 환경(우분투)에는 워크플로가 fonts-nanum 을 설치한다. 내 PC(윈도우)에서는 맑은 고딕.
FONT = "'Malgun Gothic','NanumGothic','Noto Sans KR',sans-serif"


def grab(src, name):
    # 값 뒤에 주석이 붙은 줄(const IDXSIG = {...};  // ...)도 읽도록 JSON 이 끝나는 곳까지만 읽는다(2026-12-05).
    m = re.search(r"^\s*const " + name + r" = ", src, re.M)
    if not m:
        return None
    try:
        return json.JSONDecoder().raw_decode(src, m.end())[0]
    except ValueError:
        return None


def esc(s):
    return html.escape(str(s), quote=True)


def day(s):
    s = str(s)
    return dt.date.fromisoformat(s[:10]) if len(s) >= 10 else dt.date(int(s[:4]), int(s[5:7]), 1)


def fmt(v, dec=0):
    return f"{v:,.{dec}f}"


def pct(v):
    if abs(v) < 0.05:
        return "0.0%"
    return ("+" if v > 0 else "−") + f"{abs(v):.1f}%"


def text(x, y, s, size=13, color=INK2, weight=400, anchor="start"):
    return (f'<text x="{x:.1f}" y="{y:.1f}" font-size="{size}" fill="{color}" font-weight="{weight}" '
            f'text-anchor="{anchor}">{esc(s)}</text>')


# ------------------------------------------------------------------ 업무: 핵심 지표 6개월 흐름
def work_trends(page):
    prices = {c.get("id"): c for c in (grab(page, "PRICES") or [])}
    BAD, GOOD, LINE = "#b3221f", "#006300", "#2a78d6"
    spec = [("kcci-sea", "부산→동남아 운임", lambda v: f"${fmt(v)}", "/FEU"),
            ("kcci", "부산발 운임 종합(KCCI)", lambda v: fmt(v), "pt"),
            ("pp", "PP 가격(중국 선물)", lambda v: f"¥{fmt(v)}", "/톤"),
            ("pe", "PE 가격(중국 선물)", lambda v: f"¥{fmt(v)}", "/톤"),
            ("usdkrw", "원/달러 환율", lambda v: f"{fmt(v)}원", ""),
            ("brent", "국제유가(브렌트)", lambda v: f"${v:,.2f}", "/배럴")]
    panels = []
    for cid, name, vf, unit in spec:
        c = prices.get(cid)
        pts = [(day(p["label"]), float(p["value"])) for p in (c or {}).get("points") or [] if p.get("value") is not None]
        if len(pts) < 10:
            continue
        panels.append((name, vf, unit, pts))
    if len(panels) < 2:
        return None
    W, PW, PH, GAP = 600, 290, 178, 20
    rows = (len(panels) + 1) // 2
    H = rows * PH + (rows - 1) * 12 + 26
    g = []
    for k, (name, vf, unit, pts) in enumerate(panels):
        end = pts[-1][0]
        six = [p for p in pts if p[0] >= end - dt.timedelta(days=183)]

        def back(days):
            t = end - dt.timedelta(days=days)
            c = [p for p in pts if p[0] <= t]
            return c[-1][1] if c else None
        last = pts[-1][1]
        b1, b3 = back(30), back(91)
        m1 = (last / b1 - 1) * 100 if b1 else None
        m3 = (last / b3 - 1) * 100 if b3 else None
        ox, oy = (k % 2) * (PW + GAP), (k // 2) * (PH + 12)
        g.append(f'<rect x="{ox}" y="{oy}" width="{PW}" height="{PH}" rx="8" fill="#ffffff" stroke="{GRID}"/>')
        g.append(text(ox + 14, oy + 24, name, 14, INK2, 600))
        g.append(f'<text x="{ox + 14}" y="{oy + 52}" font-size="22" font-weight="700" fill="{INK}">{esc(vf(last))}'
                 f'<tspan font-size="13" font-weight="400" fill="{MUTED}" dx="4">{esc(unit)}</tspan></text>')
        for i, (lab, v) in enumerate((("1개월", m1), ("3개월", m3))):
            if v is None:
                continue
            col = BAD if v > 0.05 else GOOD if v < -0.05 else INK2
            g.append(f'<text x="{ox + PW - 14}" y="{oy + 30 + 20 * i}" font-size="13" text-anchor="end" fill="{MUTED}">{lab} '
                     f'<tspan fill="{col}" font-weight="700">{esc(pct(v))}</tspan></text>')
        x0, x1, y0, y1 = ox + 14, ox + PW - 18, oy + 70, oy + PH - 30
        lo, hi = min(v for _, v in six), max(v for _, v in six)
        pad = (hi - lo) * 0.12 or 1
        lo, hi = lo - pad, hi + pad
        t0, t1 = six[0][0], six[-1][0]
        X = lambda d: x0 + (d - t0).days / max(1, (t1 - t0).days) * (x1 - x0)
        Y = lambda v: y1 - (v - lo) / (hi - lo) * (y1 - y0)
        path = " ".join(("M" if i == 0 else "L") + f"{X(d):.1f},{Y(v):.1f}" for i, (d, v) in enumerate(six))
        g.append(f'<line x1="{x0}" x2="{x1}" y1="{y1}" y2="{y1}" stroke="{GRID}"/>')
        t3 = end - dt.timedelta(days=91)
        if t3 > t0:   # 3개월 전 위치: 3개월 변화를 그림에서 확인하는 기준선
            g.append(f'<line x1="{X(t3):.1f}" x2="{X(t3):.1f}" y1="{y0}" y2="{y1}" stroke="{GRID}"/>')
            g.append(text(X(t3), y1 + 17, "3개월 전", 12, MUTED, anchor="middle"))
        g.append(f'<path d="{path} L{X(t1):.1f},{y1} L{X(t0):.1f},{y1} Z" fill="{LINE}" opacity="0.10"/>')
        g.append(f'<path d="{path}" fill="none" stroke="{LINE}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>')
        g.append(f'<circle cx="{X(t1):.1f}" cy="{Y(last):.1f}" r="4.5" fill="{LINE}" stroke="#ffffff" stroke-width="2"/>')
        g.append(text(x0, y1 + 17, f"{t0.month}월", 12, MUTED))
        g.append(text(x1, y1 + 17, f"{t1.month}/{t1.day}", 12, MUTED, anchor="end"))
    g.append(text(0, H - 4, "빨강은 비용이 오르는 쪽, 초록은 내리는 쪽입니다. 파란 선은 최근 6개월, 점은 최근 값입니다.", 12, MUTED))
    return {"file": "work-trends.png", "w": W, "h": H, "svg": "".join(g),
            "title": "핵심 지표 6개월 흐름", "sub": "1개월·3개월 변화",
            "alt": "부산→동남아 운임, KCCI 종합, PP, PE, 원/달러 환율, 브렌트유의 최근 6개월 흐름과 1개월·3개월 변화"}


# ------------------------------------------------------------------ 업무: 내륙운송료
def work_freight(page):
    sf = grab(page, "SAFE_FREIGHT")
    if not sf or not sf.get("evolution") or not sf.get("window"):
        return None
    BAD, GOOD, LINE = "#b3221f", "#006300", "#2a78d6"
    base = float(sf.get("baseFuel") or 0)
    thr = float(sf.get("threshold") or 50)
    if not base:
        return None
    evo = [(day(e["date"]), float(e["avg"])) for e in sf["evolution"] if e.get("avg") is not None]
    if len(evo) < 3:
        return None
    key = str(sf["window"].get("key") or "")
    m = re.match(r"(\d{4})-Q([1-4])", key)
    if not m:
        return None
    yr, q = int(m.group(1)), int(m.group(2))
    win_start = dt.date(yr, 3 * q - 2, 1)
    win_end = (dt.date(yr + 1, 1, 1) if q == 4 else dt.date(yr, 3 * q + 1, 1)) - dt.timedelta(days=1)
    scen = sf.get("scenario") or {}
    s_avg = (scen.get("current") or {}).get("avg")
    W, H = 600, 310
    L, R, T, B = 58, 160, 30, 48
    vals = [v for _, v in evo] + ([float(s_avg)] if s_avg else [])
    lo, hi = min(base - thr - 40, min(vals) - 20), max(base + thr + 30, max(vals) + 20)
    X = lambda d: L + (d - win_start).days / max(1, (win_end - win_start).days) * (W - L - R)
    Y = lambda v: T + (hi - v) / (hi - lo) * (H - T - B)
    g = [f'<rect x="{L}" y="{Y(base + thr):.1f}" width="{W - L - R}" height="{Y(base - thr) - Y(base + thr):.1f}" fill="#f0efec"/>']
    for v in range(int(lo // 50 * 50 + 50), int(hi), 50):
        g.append(text(L - 8, Y(v) + 4, fmt(v), 12, MUTED, anchor="end"))
    g.append(f'<line x1="{L}" x2="{W - R}" y1="{Y(base + thr):.1f}" y2="{Y(base + thr):.1f}" stroke="{BAD}" stroke-width="1.5" stroke-dasharray="5 4"/>')
    g.append(f'<line x1="{L}" x2="{W - R}" y1="{Y(base - thr):.1f}" y2="{Y(base - thr):.1f}" stroke="{GOOD}" stroke-width="1.5" stroke-dasharray="5 4"/>')
    g.append(f'<line x1="{L}" x2="{W - R}" y1="{Y(base):.1f}" y2="{Y(base):.1f}" stroke="{MUTED}" stroke-width="1" stroke-dasharray="2 3"/>')
    g.append(text(W - R + 8, Y(base + thr) + 4, f"인상 기준 {fmt(base + thr)}", 13, BAD, 700))
    g.append(text(W - R + 8, Y(base) + 4, f"기준 {fmt(base)}", 13, INK2))
    g.append(text(W - R + 8, Y(base - thr) + 4, f"인하 기준 {fmt(base - thr)}", 13, GOOD, 700))
    g.append(text(L + 8, Y(base) - 8, "이 안이면 운임 동결", 12, MUTED))
    path = " ".join(("M" if i == 0 else "L") + f"{X(d):.1f},{Y(v):.1f}" for i, (d, v) in enumerate(evo))
    g.append(f'<path d="{path}" fill="none" stroke="{LINE}" stroke-width="2.2" stroke-linejoin="round"/>')
    td, tv = evo[-1]
    g.append(f'<line x1="{X(td):.1f}" x2="{X(td):.1f}" y1="{T}" y2="{H - B}" stroke="{GRID}"/>')
    g.append(text(X(td), T - 6, "오늘", 12, INK2, 700, anchor="middle"))
    g.append(f'<circle cx="{X(td):.1f}" cy="{Y(tv):.1f}" r="5" fill="{LINE}" stroke="#fff" stroke-width="2"/>')
    g.append(text(X(td) - 10, Y(tv) + 24, f"지금 추정 {fmt(round(tv))}원", 13, INK, 700, anchor="end"))
    if s_avg and scen.get("until") and str(scen["until"]) >= td.isoformat():
        sx, sy = X(win_end) - 2, Y(float(s_avg))
        until = day(scen["until"])
        g.append(f'<circle cx="{sx:.1f}" cy="{sy:.1f}" r="5" fill="#ffffff" stroke="{BAD}" stroke-width="2"/>')
        g.append(text(sx - 12, sy + 5, f"유류세 인하가 {until.month}/{until.day}에 끝나면", 12, BAD, anchor="end"))
        gap = base + thr - float(s_avg)
        tail = f"(인상 기준까지 {fmt(round(gap))}원)" if gap > 0 else "(인상 기준 넘음)"
        g.append(text(sx - 12, sy + 22, f"{fmt(round(float(s_avg)))}원{tail}", 13, BAD, 700, anchor="end"))
    ticks = [win_start, dt.date(win_start.year, win_start.month + 1, 1), dt.date(win_start.year, win_start.month + 2, 1), win_end]
    for d in ticks:
        g.append(text(X(d), H - B + 18, f"{d.month}/{d.day}", 12, MUTED, anchor="middle"))
    g.append(text(L, H - 4, "경유 평균(원/L), 남은 날은 지금 가격이 이어진다고 보고 계산", 12, MUTED))
    verdict = str((sf.get("base") or {}).get("verdict") or "")
    apply_label = str(sf["window"].get("applyLabel") or "")
    title = f"{apply_label} 내륙운송료: {verdict} 예상" if verdict and apply_label else "컨테이너 내륙운송료"
    return {"file": "work-freight.png", "w": W, "h": H, "svg": "".join(g),
            "title": title, "sub": f"{sf['window'].get('label', '')} 경유 평균 추정",
            "alt": f"{sf['window'].get('label', '')} 경유 평균 추정 {fmt(round(tv))}원, 인상 기준 {fmt(base + thr)}원, 인하 기준 {fmt(base - thr)}원"}


# ------------------------------------------------------------------ 주식: 매수 단계 지도
def stock_stages(page):
    st = grab(page, "stocks") or []
    ACC = "#0f766e"
    rows = sorted([x for x in st if isinstance(x.get("ddNow"), (int, float))], key=lambda x: -x["ddNow"])
    if not rows:
        return None
    W, RH, TOP = 600, 28, 8
    H = TOP + RH * len(rows) + 64
    L, TR, R = 104, 372, 600
    axis_max = max(70, int((max(x["ddNow"] for x in rows) + 9) // 10 * 10))
    X = lambda v: L + min(v, axis_max) / axis_max * (TR - L)
    g = []
    for i, x in enumerate(rows):
        y = TOP + i * RH
        steps = [float(s) for s in ((x.get("dip") or {}).get("steps") or [10, 20, 30])][:3]
        lv = int((x.get("dip") or {}).get("level") or 0)
        g.append(text(0, y + 18, x.get("name", x.get("symbol", "")), 13, INK, 600))
        g.append(f'<rect x="{L}" y="{y + 5}" width="{TR - L}" height="16" rx="3" fill="#f3f2ee"/>')
        for k, s in enumerate(steps):
            nx = steps[k + 1] if k + 1 < len(steps) else axis_max
            g.append(f'<rect x="{X(s):.1f}" y="{y + 5}" width="{max(0, X(nx) - X(s)):.1f}" height="16" fill="{ACC}" opacity="{[0.07, 0.13, 0.2][k]}"/>')
        col = "#a8a69e" if lv == 0 else ACC
        op = [1, 0.5, 0.75, 1][min(lv, 3)]
        g.append(f'<rect x="{L}" y="{y + 9}" width="{max(2, X(x["ddNow"]) - L):.1f}" height="8" rx="4" fill="{col}" opacity="{op}"/>')
        g.append(text(TR + 12, y + 18, f"−{x['ddNow']:.1f}%", 13, INK, 700))
        g.append(text(TR + 72, y + 18, f"{lv}단계" if lv else "관망", 13, ACC if lv else MUTED, 700 if lv else 400))
        nxt = next((s for s in steps if s > x["ddNow"]), None)
        if lv >= len(steps):   # 마지막 단계: 화면 매수 단계 지도와 같은 말(2026-11-28, '가장 깊은 단계' 대신)
            g.append(text(R - 3, y + 18, "적극 매수 구간", 12, MUTED, anchor="end"))   # 끝 글자가 그림 가장자리에 걸리지 않게 3px 안쪽
        elif nxt is not None and nxt - x["ddNow"] <= 5:   # 곧 다음 단계인 종목만(모두 적으면 휴대폰에서 붐볐다)
            g.append(text(R - 3, y + 18, f"{steps.index(nxt) + 1}단계까지 −{nxt - x['ddNow']:.1f}%", 12, MUTED, anchor="end"))
    yb = TOP + RH * len(rows) + 4
    for v in range(0, axis_max + 1, 20):
        g.append(text(X(v), yb + 14, "0" if v == 0 else f"−{v}%", 12, MUTED, anchor="middle"))
    g.append(text(0, H - 24, "막대는 52주 고점 대비 하락률, 배경은 분할 1·2·3단계 구간입니다(코인은 20·40·60%).", 12, MUTED))
    g.append(text(0, H - 6, "1단계는 1차 매수, 2단계는 추가 매수, 3단계는 적극 매수 구간입니다.", 12, MUTED))
    return {"file": "stock-stages.png", "w": W, "h": H, "svg": "".join(g),
            "title": "매수 단계 지도", "sub": "52주 고점 대비 하락률이 큰 순",
            "alt": "관심 종목의 52주 고점 대비 하락률과 분할 매수 단계"}


# ------------------------------------------------------------------ 주식: 공포·탐욕지수 1년
def stock_fg(page):
    fg = grab(page, "fearGreed")
    if not fg or not fg.get("trend"):
        return None
    tr = [(day(p["d"]), float(p["s"])) for p in fg["trend"] if p and p.get("s") is not None]
    if len(tr) < 20:
        return None
    W, H = 600, 262
    L, R, T, B = 34, 112, 14, 50
    t0, t1 = tr[0][0], tr[-1][0]
    X = lambda d: L + (d - t0).days / max(1, (t1 - t0).days) * (W - L - R)
    Y = lambda v: T + (100 - v) / 100 * (H - T - B)
    zones = [(0, 25, "극단적 공포", "#c0392b", 0.13), (25, 45, "공포", "#e67e22", 0.10), (45, 56, "중립", None, 0),
             (56, 76, "탐욕", None, 0), (76, 101, "극단적 탐욕", None, 0)]
    now = tr[-1][1]
    g = []
    for a, b, name, col, op in zones:
        bb = min(b, 100)
        if col:
            g.append(f'<rect x="{L}" y="{Y(bb):.1f}" width="{W - L - R}" height="{Y(a) - Y(bb):.1f}" fill="{col}" opacity="{op}"/>')
        here = a <= now < b
        g.append(text(W - R + 12, (Y(a) + Y(bb)) / 2 + 4, name + (f" ← 지금 {now:.0f}" if here else ""),
                      13 if here else 12, INK if here else (INK2 if col else MUTED), 700 if here else (600 if col else 400)))
    for v in (0, 25, 50, 75, 100):
        g.append(f'<line x1="{L}" x2="{W - R}" y1="{Y(v):.1f}" y2="{Y(v):.1f}" stroke="{GRID}"/>')
        g.append(text(L - 6, Y(v) + 4, str(v), 12, MUTED, anchor="end"))
    path = " ".join(("M" if i == 0 else "L") + f"{X(d):.1f},{Y(v):.1f}" for i, (d, v) in enumerate(tr))
    g.append(f'<path d="{path}" fill="none" stroke="{INK}" stroke-width="1.6" stroke-linejoin="round"/>')
    g.append(f'<circle cx="{X(t1):.1f}" cy="{Y(now):.1f}" r="5" fill="{INK}" stroke="#fff" stroke-width="2"/>')
    seen = set()
    for d, _ in tr:
        if d.month in (1, 4, 7, 10) and (d.year, d.month) not in seen and d.day <= 7:
            seen.add((d.year, d.month))
            g.append(text(X(d), H - B + 18, f"{str(d.year)[2:]}.{d.month}", 12, MUTED, anchor="middle"))
    low = sum(1 for _, v in tr if v < 25)
    g.append(text(L, H - 4, f"최근 1년 중 24 이하(극단적 공포)였던 날 {low}일", 12, MUTED))
    return {"file": "stock-feargreed.png", "w": W, "h": H, "svg": "".join(g),
            "title": "시장 심리", "sub": "CNN 공포·탐욕지수 최근 1년",
            "alt": f"공포·탐욕지수 최근 1년 흐름, 지금 {now:.0f}"}


# ------------------------------------------------------------------ 주식: 3개월 수익률 순위
def pct_list(v):
    # 화면 순위 막대와 같은 표기: 100% 이상 정수, 그 밖은 소수 첫째 자리, 0.0%는 보합
    if abs(v) < 0.05:
        return "보합"
    return ("+" if v > 0 else "−") + (f"{abs(v):.0f}" if abs(v) >= 100 else f"{abs(v):.1f}") + "%"


def stock_returns(page):
    # 화면 '수익률 비교'의 기본 화면(3개월 순위 막대)과 같은 값이다. 생성 스크립트가 perf.m3(91일 전 그날 또는 그 전
    # 마지막 종가 기준)으로 넣는다. 오르면 빨강, 내리면 파랑, 시장 지수는 회색 막대(2026-11-28).
    st = grab(page, "stocks") or []
    rows = [x for x in st if isinstance((x.get("perf") or {}).get("m3"), (int, float))]
    if len(rows) < 3:
        return None
    rows.sort(key=lambda x: -x["perf"]["m3"])
    UP, DN, IDX = "#c62828", "#1f5fcc", "#a8a69e"
    # '기간별 등락' 상자 안(본문 600 − 여백)에 들어가므로 상자 폭 536px 로 그린다. 600px 로 그리면 줄어들어 12px 글자가
    # 11px 아래로 작아졌다(공통 규칙 6: 메일 그림도 12px 이상).
    W, RH, TOP = 536, 26, 4
    L, TR = 112, 452
    vs = [x["perf"]["m3"] for x in rows]
    lo, hi = min(0.0, min(vs)), max(0.0, max(vs))
    span = (hi - lo) or 1.0
    X = lambda v: L + (v - lo) / span * (TR - L)
    missing = [x.get("name", x.get("symbol", "")) for x in st
               if x.get("kind") != "index" and not isinstance((x.get("perf") or {}).get("m3"), (int, float))]
    H = TOP + RH * len(rows) + (48 if missing else 30)
    zx = X(0)
    g = []
    for i, x in enumerate(rows):
        y = TOP + i * RH
        v = x["perf"]["m3"]
        idx = x.get("kind") == "index"
        g.append(text(0, y + 17, x.get("name", x.get("symbol", "")), 13, INK2 if idx else INK, 400 if idx else 600))
        col = IDX if idx or abs(v) < 0.05 else (UP if v > 0 else DN)
        x0, x1 = sorted((zx, X(v)))
        g.append(f'<rect x="{x0:.1f}" y="{y + 6}" width="{max(1.5, x1 - x0):.1f}" height="12" rx="2" fill="{col}"/>')
        g.append(text(W, y + 17, pct_list(v), 13, MUTED if abs(v) < 0.05 else (UP if v > 0 else DN), 600, anchor="end"))
    g.append(f'<line x1="{zx:.1f}" x2="{zx:.1f}" y1="{TOP}" y2="{TOP + RH * len(rows)}" stroke="{MUTED}" stroke-width="1"/>')
    yf = TOP + RH * len(rows) + 22
    g.append(text(0, yf, "회색 막대는 시장 지수입니다. 91일 전 종가에서 잰 수익률입니다.", 12, MUTED))
    if missing:
        g.append(text(0, yf + 18, f"{', '.join(missing)} 종목은 자료가 3개월에 못 미쳐 뺐습니다.", 12, MUTED))
    return {"file": "stock-returns.png", "w": W, "h": H, "svg": "".join(g), "marker": "<!--MAIL_CHART_RETURNS-->", "width": W,
            "title": "3개월 수익률 순위", "sub": "관심 종목과 시장 지수, 높은 순",
            "alt": "3개월 수익률 순위: " + ", ".join(f"{x.get('name', '')} {pct_list(x['perf']['m3'])}" for x in rows)}


# ------------------------------------------------------------------ 주식: QQQ·SPY 신호 계기판(2026-12-05, 판정 중심 2026-12-06)
def stock_idxgauge(page):
    # 화면 'QQQ·SPY 매수 지표' 카드와 같은 값, 같은 말이다. 사용자: "가시성 개선할 수 있는 것도 최대한 해줘 내가 원하는건 이미지를
    # 보고 내가 매수할지 안할지 가이드를 얻는것임"(2026-12-06). 그림 한 장으로 판단이 서도록 종목마다 위에서부터
    # ① 판정 띠(내 규칙이 켜졌는지 + 과거 같은 자리 성적이 아무 날보다 3%p 넘게 높은지·낮은지) ② 과거 같은 자리 vs 아무 날 막대
    # ③ 체크리스트(분할 단계·10개월선·VIX 의 지금 상태와 다음에 볼 가격) ④ 분할 단계 가격 사다리를 위아래로 쌓는다.
    # 단계는 대시보드 stocks 의 dip(종목 카드와 같은 값), 10개월선·VIX·과거 성적은 IDXSIG.
    D = (grab(page, "IDXSIG") or {}).get("d") or {}
    items = [it for it in (D.get("items") or []) if it.get("trend")][:2]
    if not items:
        return None
    stk = {x.get("symbol"): x for x in (grab(page, "stocks") or [])}
    vix = (D.get("vix") or {}).get("v")
    CB = ((D.get("stats") or {}).get("combo")) or {}
    ACC, WARN, UP, DN = "#0f766e", "#8f5200", "#c62828", "#1f5fcc"
    TONE = {"good": (ACC, "#e6f1f0", "ok"), "mid": (ACC, "#e6f1f0", "ok"), "warn": (WARN, "#f6ecdc", "warn"), "off": ("#6e6c66", "#f3f2ee", "off")}
    VT = {"good": "매수 신호 켜짐 · 과거 성적 평소보다 높음", "mid": "매수 신호 켜짐 · 과거 성적 평소와 비슷",
          "warn": "매수 신호 켜짐 · 과거 성적 평소보다 낮음", "off": "추가 매수 신호 없음"}
    ZN = ["관망", "1차 매수", "추가 매수", "적극 매수"]
    WD = "월화수목금토일"
    W, BH, GAP = 532, 310, 28   # 'QQQ·SPY 매수 지표' 상자(왼쪽 굵은 선 4px) 안 폭, 종목 한 칸 높이, 칸 사이
    H = BH * len(items) + GAP * (len(items) - 1) + 50
    usd = lambda v: f"${v:,.2f}"
    md = lambda s: f"{day(s).month}/{day(s).day}({WD[day(s).weekday()]})"
    hit = lambda v: f"{round(v * 100):.0f}%"
    g, alts = [], []
    any_near = False

    def icon(x, y, k, r=8):   # ✓ 켜짐, ! 주의, – 없음(색만으로 구분하지 않게 모양도 다름)
        col = {"ok": ACC, "warn": WARN, "off": "#a8a69e"}[k]
        out = [f'<circle cx="{x:.1f}" cy="{y:.1f}" r="{r}" fill="{col}"/>']
        s = r / 9
        if k == "ok":
            out.append(f'<path d="M{x - 4 * s:.1f},{y + 0.3 * s:.1f}l{2.6 * s:.1f},{2.6 * s:.1f}l{5.4 * s:.1f},{-5.4 * s:.1f}" fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>')
        elif k == "warn":
            out.append(f'<path d="M{x:.1f},{y - 4.4 * s:.1f}v{5.6 * s:.1f}M{x:.1f},{y + 3.6 * s:.1f}v0.4" fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round"/>')
        else:
            out.append(f'<path d="M{x - 3.5 * s:.1f},{y:.1f}h{7 * s:.1f}" fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round"/>')
        return "".join(out)

    def tri(x, y):   # 지금 위치 삼각형(아래를 가리킴)
        return f'<path d="M{x - 6:.1f},{y:.1f}L{x + 6:.1f},{y:.1f}L{x:.1f},{y + 7:.1f}Z" fill="{INK}"/>'

    for n, it in enumerate(items):
        y0 = n * (BH + GAP)
        s = stk.get(it["sym"]) or {}
        dip = s.get("dip") or {}
        steps = [float(v) for v in (dip.get("steps") or [10, 20, 30])][:3]
        ser = s.get("series") or []
        px = float(ser[-1]) if ser else float(it["close"])
        close = float(it["close"])
        high = float(s.get("rangeHigh") or close / (1 - float(it["dd"])))
        dd = float(dip["dd"]) if isinstance(dip.get("dd"), (int, float)) else max(0.0, float(it["dd"]) * 100)
        dlv = sum(1 for v in steps if dd >= v)
        lv = min(3, int(dip.get("level") or 0)) if dip else dlv
        vr = dip.get("vixRule") or {}
        tr = it["trend"]
        hold = bool(tr.get("hold"))
        # 판정: 화면 verdictOf 와 같은 계산(그 종목이 따라가는 지수의 기록, 단계 전이면 1단계에 들어갈 때 놓일 자리)
        nm = it.get("index") if it.get("index") in CB else (next(iter(CB)) if CB else None)
        cb = CB.get(nm) or {}
        key = ("3" if lv >= 3 else "1-2") + "|" + ("위" if hold else "아래")
        cell, base = (cb.get("cells") or {}).get(key), cb.get("base")
        if not lv:
            vs = "off"
        elif cell and base and cell["hit"] > base["hit"] + 0.03:
            vs = "good"
        elif cell and base and cell["hit"] < base["hit"] - 0.03:
            vs = "warn"
        else:
            vs = "mid"
        col, wash, ik = TONE[vs]
        # 머리
        g.append(f'<text x="0" y="{y0 + 16}" fill="{INK}"><tspan font-size="16" font-weight="800">{esc(it.get("name", it["sym"]))}</tspan>'
                 f'<tspan dx="7" font-size="12" fill="{MUTED}">{esc(it.get("index", ""))} 따라감</tspan></text>')
        g.append(text(W - 4, y0 + 16, f'{md(it["date"])} 종가 {usd(close)}', 12, MUTED, anchor="end"))
        # ① 판정 띠
        g.append(f'<rect x="0" y="{y0 + 26}" width="{W}" height="48" rx="6" fill="{wash}"/>')
        g.append(f'<rect x="0" y="{y0 + 26}" width="4" height="48" fill="{col}"/>')
        g.append(icon(22, y0 + 50, ik, 10))
        g.append(text(42, y0 + 46, VT[vs], 16, col if vs != "off" else INK, 800))
        rule = (f"{ZN[lv]} 구간({lv}단계" + (f", VIX {vr.get('vix', 40):g} 이상" if dip.get("byVix") else "") + ")") if lv else "단계 전(관망) · 적립은 그대로"
        g.append(text(42, y0 + 65, f"내 규칙: {rule} · 10개월선 {'위' if hold else '아래'}", 12.5, INK2))
        # ② 과거 같은 자리 vs 아무 날
        yb = y0 + 96
        if cell and base:
            tag = f"{'3단계' if lv >= 3 else '1·2단계'} + 10개월선 {'위' if hold else '아래'}"
            head = f"과거 같은 자리({tag}) 1년 뒤 오른 비율" if lv else f"1단계가 켜지면({tag}) 1년 뒤 오른 비율"
            g.append(text(0, yb, head, 12.5, INK2))
            g.append(text(W - 4, yb, f"{nm} {cb.get('from', '')}년~, {cell['n']}번", 12, MUTED, anchor="end"))
            L0, L1 = 58, W - 64
            BX = lambda v: L0 + v * (L1 - L0)
            for k, (lab, v, c) in enumerate([("이 자리" if lv else "그 자리", cell["hit"], col), ("아무 날", base["hit"], "#b9b7b0")]):
                yy = yb + 10 + k * 22
                g.append(text(0, yy + 11, lab, 12.5, INK2))
                g.append(f'<rect x="{L0}" y="{yy}" width="{L1 - L0}" height="13" rx="3" fill="#f3f2ee"/>')
                g.append(f'<rect x="{L0}" y="{yy}" width="{BX(v) - L0:.1f}" height="13" rx="3" fill="{c}"/>')
                g.append(text(W - 4, yy + 12, hit(v), 15 if k == 0 else 13, INK if k == 0 else INK2, 800 if k == 0 else 600, "end"))
            g.append(f'<line x1="{BX(base["hit"]):.1f}" x2="{BX(base["hit"]):.1f}" y1="{yb + 6}" y2="{yb + 27}" stroke="{INK}" stroke-width="2" stroke-dasharray="3 2"/>')
        # ③ 체크리스트. 가까워진 가격(2026-12-06, 고도화 추천 5번)은 주황 굵게(맨 아래 설명 줄에 뜻을 적음): 다음 단계 가격까지 2% 안, 또는
        # 월말까지 7일 안이고 10개월선이 바뀌는 가격과 2% 안. 화면 nearOf, 메일 글(stock-mail.ps1)과 같은 기준.
        npx = high * (1 - steps[lv] / 100) if lv < 3 else None
        near_st = npx is not None and 0 <= 1 - npx / px <= 0.02
        d0 = day(it["date"])
        left = ((dt.date(d0.year + d0.month // 12, d0.month % 12 + 1, 1) - dt.timedelta(days=1)).day - d0.day) if d0 else 99
        near_fl = bool(tr.get("flipPx")) and left <= 7 and abs(close / float(tr["flipPx"]) - 1) <= 0.02
        rows = []
        nxt = "마지막 단계" if lv >= 3 else f"다음 {lv + 1}단계 {usd(high * (1 - steps[lv] / 100))}(−{max(0.0, (1 - high * (1 - steps[lv] / 100) / px) * 100):.1f}%)"
        rows.append(("ok" if lv else "off", "분할 단계", f"{lv}단계 · 고점 대비 −{dd:.1f}%" if lv else f"단계 전 · 고점 대비 −{dd:.1f}%", nxt, near_st))
        fp = tr.get("flipPx")
        mo = f"{int(str(tr.get('flipMonth', '0000-00'))[5:7])}월 말" if tr.get("flipMonth") else "이번 달 말"
        if fp:
            fp = float(fp)
            if hold:
                tn = f"{mo} {usd(fp)} 아래면 아래로({pct((fp / close - 1) * 100)})" if close >= fp else f"{mo} 지금 가격이면 아래로({usd(fp)} 넘어야 유지)"
            else:
                tn = f"{mo} {usd(fp)} 넘으면 위로(+{(fp / close - 1) * 100:.1f}%)" if close < fp else f"{mo} 지금 가격이면 위로({usd(fp)} 넘음)"
        else:
            tn = ""
        rows.append(("ok" if hold else "warn", "10개월선", f"{'위' if hold else '아래'} · {day(tr['monthEnd']).month}월 말 {pct(float(tr['gap']) * 100)}", tn, near_fl))
        if isinstance(vix, (int, float)):
            vl = float(vr.get("vix") or 40)
            rows.append(("ok" if vix >= vl else "off", "VIX", f"{vix:.1f} · {vl:g} {'이상' if vix >= vl else '미만'}",
                         f"{int(vr.get('level') or 3)}단계 조건 켜짐" if vix >= vl else f"{vl:g} 이상이면 {int(vr.get('level') or 3)}단계(+{vl - vix:.1f})", False))
        yc = y0 + 166
        for k, (st, name, val, nx, near) in enumerate(rows):
            yy = yc + k * 24
            g.append(f'<line x1="0" x2="{W}" y1="{yy - 16}" y2="{yy - 16}" stroke="{GRID}" stroke-dasharray="3 3"/>')
            g.append(icon(8, yy - 4, st, 8))
            g.append(text(22, yy, name, 13, INK, 700))
            g.append(text(92, yy, val, 13, INK))
            g.append(text(W - 4, yy, nx, 12.5, WARN if near else INK2, 700 if near else 400, "end"))
            any_near = any_near or near
        # ④ 분할 단계 가격 사다리
        end = steps[2] + (steps[2] - steps[1])
        X = lambda v, end=end: max(0.0, min(v, end)) / end * W
        yl = y0 + 244
        g.append(text(0, yl, f"분할 단계 가격 · 52주 고점 {usd(high)} 대비", 12, MUTED))
        mx = X(dd)
        a = "start" if mx < 40 else "end" if W - mx < 40 else "middle"
        g.append(text(max(0, mx - 4) if a == "start" else min(W - 4, mx + 4) if a == "end" else mx, yl + 17, f"지금 −{dd:.1f}%", 12, INK, 700, a))
        g.append(tri(mx, yl + 20))
        bounds = [0] + steps + [end]
        fills = [("#6e6c66", .10), (ACC, .08), (ACC, .15), (ACC, .24)]
        for k in range(4):
            x1, x2 = X(bounds[k]) + (1 if k else 0), X(bounds[k + 1]) - (1 if k < 3 else 0)
            g.append(f'<rect x="{x1:.1f}" y="{yl + 29}" width="{max(0, x2 - x1):.1f}" height="22" fill="{fills[k][0]}" fill-opacity="{fills[k][1]}"/>')
            if k == dlv:
                g.append(f'<rect x="{x1 + 1:.1f}" y="{yl + 30}" width="{max(0, x2 - x1 - 2):.1f}" height="20" fill="none" stroke="{ACC}" stroke-width="2"/>')
            g.append(text((x1 + x2) / 2, yl + 44, ZN[k], 12, INK if k == dlv else INK2, 800 if k == dlv else 400, "middle"))
        g.append(text(0, yl + 64, "0", 12, MUTED))
        for v in steps:
            g.append(text(X(v), yl + 64, f"−{v:g}%  {usd(high * (1 - v / 100))}", 12, MUTED, anchor="middle"))
        g.append(text(W - 4, yl + 64, f"−{end:g}%", 12, MUTED, anchor="end"))
        if n + 1 < len(items):
            g.append(f'<line x1="0" x2="{W}" y1="{y0 + BH + GAP / 2:.1f}" y2="{y0 + BH + GAP / 2:.1f}" stroke="{INK2}" stroke-width="1"/>')
        alts.append(f'{it.get("name", it["sym"])}: {VT[vs]}, 내 규칙 {rule}, 10개월선 {"위" if hold else "아래"}'
                    + (f", 과거 같은 자리 1년 뒤 오른 비율 {hit(cell['hit'])}(아무 날 {hit(base['hit'])})" if cell and base else ""))
    # 읽는 법과 매매 권유 아님(그림만 따로 보더라도 알 수 있게)
    yf = H - 26
    g.append(icon(7, yf - 4, "ok", 7) + text(18, yf, "켜짐", 12, MUTED) + icon(58, yf - 4, "warn", 7) + text(69, yf, "주의", 12, MUTED)
             + icon(109, yf - 4, "off", 7) + text(120, yf, "없음", 12, MUTED)
             + text(158, yf, "판정: 내 규칙 신호 + 과거 같은 자리 성적(아무 날과 3%p 넘게 차이)", 12, MUTED))
    g.append(text(0, H - 6, "주황 굵은 글씨는 2% 안으로 가까워진 가격입니다. 매매를 권하는 것이 아닙니다." if any_near
                  else "내 분할 매수 규칙과 과거 기록을 그대로 적용한 표시이며 매매를 권하는 것이 아닙니다.", 12, MUTED))
    return {"file": "stock-idxgauge.png", "w": W, "h": H, "svg": "".join(g), "marker": "<!--MAIL_CHART_IDX-->", "width": W,
            "title": "QQQ·SPY 신호 계기판", "sub": f"{md(items[0]['date'])} 종가 · 판정, 과거 같은 자리, 체크리스트",
            "alt": "; ".join(alts) + (f"; VIX {vix:.1f}" if isinstance(vix, (int, float)) else "")}


# ------------------------------------------------------------------ 그림 찍기, 메일에 끼우기
def find_chrome():
    for c in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "chrome"):
        p = shutil.which(c)
        if p:
            return p
    for p in (r"C:\Program Files\Google\Chrome\Application\chrome.exe", r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"):
        if os.path.exists(p):
            return p
    return None


def shoot(chrome, chart, tmp):
    page = (f'<!doctype html><html><head><meta charset="utf-8"><style>html,body{{margin:0;background:#fff;overflow:hidden}}'
            f'svg{{display:block;font-family:{FONT}}}</style></head><body>'
            f'<svg width="{chart["w"]}" height="{chart["h"]}" viewBox="0 0 {chart["w"]} {chart["h"]}" xmlns="http://www.w3.org/2000/svg">'
            f'{chart["svg"]}</svg></body></html>')
    src = pathlib.Path(tmp) / (chart["file"] + ".html")
    src.write_text(page, encoding="utf-8")
    out = OUT / chart["file"]
    if out.exists():
        out.unlink()
    subprocess.run([chrome, "--headless=new", "--disable-gpu", "--no-sandbox", "--hide-scrollbars",
                    "--force-device-scale-factor=2", f"--window-size={chart['w']},{chart['h']}",
                    f"--screenshot={out}", src.as_uri()], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=90)
    return out.exists() and out.stat().st_size > 2000


def block(chart, width):
    # Outlook 은 CSS 폭을 무시하고 width 속성을 따르므로 둘 다 적는다.
    return (f'<div style="margin:0 0 14px;">'
            f'<div style="font-size:13.5px;font-weight:700;color:#0b0b0b;margin:0 0 6px;">{esc(chart["title"])}'
            f' <span style="font-weight:400;font-size:12px;color:#6e6c66;">{esc(chart["sub"])}</span></div>'
            f'<img src="cid:{chart["file"]}" width="{width}" alt="{esc(chart["alt"])}" '
            f'style="display:block;width:100%;max-width:{width}px;height:auto;border:0;"></div>')


def main():
    kind = sys.argv[1] if len(sys.argv) > 1 else ""
    page_path = ROOT / (sys.argv[2] if len(sys.argv) > 2 else "dashboard.html")
    mail_path = ROOT / (sys.argv[3] if len(sys.argv) > 3 else "email-summary.html")
    makers = {"work": ([work_trends, work_freight], 536), "stock": ([stock_stages, stock_fg, stock_returns, stock_idxgauge], 568)}
    if kind not in makers:
        sys.exit("사용법: python3 mail_charts.py work|stock")
    funcs, width = makers[kind]
    page = page_path.read_text(encoding="utf-8")
    mail = mail_path.read_text(encoding="utf-8")
    if MARKER not in mail:
        print("메일 본문에 그림 자리표시가 없어 그림을 넣지 않습니다.")
        return
    chrome = find_chrome()
    if not chrome:
        print("크롬을 찾지 못해 그림 없이 보냅니다.")
        return
    OUT.mkdir(exist_ok=True)
    for f in OUT.glob("*.png"):
        f.unlink()
    done, extra = [], []   # extra: 자기 자리표시("marker")에 따로 들어가는 그림
    with tempfile.TemporaryDirectory() as tmp:
        for fn in funcs:
            try:
                chart = fn(page)
            except Exception as e:   # 그림 하나가 실패해도 나머지와 메일은 나간다
                print(f"그림 만들기 실패({fn.__name__}): {e}")
                continue
            if not chart:
                print(f"자료가 부족해 건너뜀: {fn.__name__}")
                continue
            if shoot(chrome, chart, tmp):
                (extra if chart.get("marker") else done).append(chart)
                print(f"그림 {chart['file']}: {(OUT / chart['file']).stat().st_size // 1024}KB")
            else:
                print(f"그림 찍기 실패: {chart['file']}")
    if done:
        mail = mail.replace(MARKER, "".join(block(c, width) for c in done), 1)
        # 그림이 대신하는 부분(업무: 타일 줄, 주식: 매수 단계 상자·공포탐욕 상자)은 그림이 들어갔을 때만 지운다.
        # 그림을 못 만든 날은 그대로 남아 메일이 글로 같은 내용을 전한다.
        mail = re.sub(r"<!--FALLBACK_START-->.*?<!--FALLBACK_END-->", "", mail, flags=re.S)
    placed = 0
    for c in extra:
        if c["marker"] in mail:
            mail = mail.replace(c["marker"], block(c, c.get("width", width)), 1)
            placed += 1
        else:
            print(f"메일 본문에 {c['marker']} 자리가 없어 넣지 않음: {c['file']}")
            (OUT / c["file"]).unlink()   # 넣지 않은 그림이 첨부 파일로만 붙지 않게
    if done or placed:
        mail_path.write_text(mail, encoding="utf-8")
    print(f"메일 그림 {len(done) + placed}장 넣음")


if __name__ == "__main__":
    main()
