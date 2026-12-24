"""세 대시보드 자동 실행 점검(2026-12-23).

아침 업무 메일 맨 위에, 이상이 있을 때만 '자동 실행 점검' 상자를 넣는다. 정상인 날에는 아무것도 넣지 않는다.

    python3 tools/health_check.py email-summary.html     # 메일의 <!--HEALTH--> 자리에 상자를 끼운다
    python3 tools/health_check.py --dry                  # 메일을 고치지 않고 판정만 출력

보는 것(세 저장소의 update-dashboard.yml):
  1. 마지막으로 끝난 실행이 실패했고 그 뒤 성공이 없음
  2. 26시간 넘게 성공한 실행이 없음(예약이 아예 안 돈 경우)
  3. 지난 발송일 메일이 나가지 않음(.last-digest 가 그날보다 이름). 주식은 화~토만 보낸다.
  4. 만료일이 정해진 토큰이 30일 안에 만료됨

점검 대상은 공개 저장소 셋뿐이다. 이 메일은 회사 메일 주소로 가므로 비공개 저장소(개인 일)는 넣지 않는다.
실행 기록과 이 스크립트의 출력은 공개되므로 비공개 저장소 이름을 여기에 적지 않는다.
GitHub API 는 GITHUB_TOKEN 이 있으면 쓰고(워크플로 permissions 에 actions: read), 없으면 인증 없이 읽는다.
"""
import base64
import datetime as dt
import html
import json
import os
import sys
import urllib.error
import urllib.request

OWNER = "JHKim0603"
WORKFLOW = "update-dashboard.yml"
ALL_DAYS = {1, 2, 3, 4, 5, 6, 7}
# (저장소, 메일에 쓰는 이름, 메일 보내는 KST 요일(월=1 … 일=7), 기본 브랜치)
# 기본 브랜치 실행만 센다(2026-12-24). 스크립트를 브랜치에서 메일 없이 시험하면 Pages 배포가 막혀 실행이 '실패'로 끝나는데,
# 그 시험 실행이 마지막 실행이면 '마지막 실행이 실패했다'고 잘못 알리게 된다.
REPOS = [
    ("stockdashboard", "주식 대시보드", {2, 3, 4, 5, 6}, "master"),
    ("realestate-dashboard", "부동산 대시보드", ALL_DAYS, "main"),
    ("work-dashboard", "업무 대시보드", ALL_DAYS, "main"),
]
# 만료일이 있는 토큰. 날짜는 발급일에서 센 대략값이라 '무렵'으로 적는다.
TOKENS = [
    ("주식 대시보드 AI 요약 토큰(CLAUDE_CODE_OAUTH_TOKEN)", dt.date(2027, 12, 12)),
]
STALE_HOURS = 26
TOKEN_WARN_DAYS = 30
BAD = {"failure", "timed_out", "startup_failure"}
KST = dt.timezone(dt.timedelta(hours=9))
WD = "월화수목금토일"
PLACEHOLDER = "<!--HEALTH-->"


def day_label(d):
    return f"{d.month}/{d.day}({WD[d.isoweekday() - 1]})"


def when_label(t):
    k = t.astimezone(KST)
    return f"{day_label(k.date())} {k:%H:%M}"


def api(path):
    req = urllib.request.Request("https://api.github.com" + path, headers={
        "Accept": "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28", "User-Agent": "dashboard-health-check"})
    tok = os.environ.get("GITHUB_TOKEN")
    if tok:
        req.add_header("Authorization", "Bearer " + tok)
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.load(r)


def parse_time(s):
    return dt.datetime.fromisoformat(s.replace("Z", "+00:00"))


def expected_mail_day(today, mail_days):
    """오늘 전 마지막 발송일(오늘 메일은 지금 만드는 중이라 보지 않는다)."""
    d = today - dt.timedelta(days=1)
    while d.isoweekday() not in mail_days:
        d -= dt.timedelta(days=1)
    return d


def evaluate(name, runs, last_digest, mail_days, now):
    """runs: 최근 실행 목록(API 그대로, 새것부터). last_digest: 'YYYY-MM-DD' 또는 None. 문제 문장 목록을 돌려준다."""
    issues = []
    done = [r for r in runs if r.get("status") == "completed" and r.get("conclusion") != "cancelled"]
    ok = [r for r in done if r.get("conclusion") == "success"]
    last_ok = max((parse_time(r["updated_at"]) for r in ok), default=None)
    if done and done[0].get("conclusion") in BAD:
        issues.append(f"{name}: {when_label(parse_time(done[0]['updated_at']))} 실행이 실패했고, 그 뒤 성공한 실행이 없습니다.")
    elif last_ok is None:
        issues.append(f"{name}: 최근 성공한 실행 기록이 없습니다.")
    elif now - last_ok > dt.timedelta(hours=STALE_HOURS):
        issues.append(f"{name}: {when_label(last_ok)} 뒤로 성공한 실행이 없습니다.")
    want = expected_mail_day(now.astimezone(KST).date(), mail_days)
    got = None
    try:
        got = dt.date.fromisoformat((last_digest or "").strip())
    except ValueError:
        pass
    if got is None:
        issues.append(f"{name}: 메일 발송 기록을 읽지 못했습니다.")
    elif got < want:
        issues.append(f"{name}: {day_label(want)} 메일이 나가지 않았습니다. 마지막 발송은 {day_label(got)}입니다.")
    return issues


def token_issues(today):
    out = []
    for label, exp in TOKENS:
        left = (exp - today).days
        if left < 0:
            out.append(f"{label}: {day_label(exp)} 무렵 만료됐습니다. 다시 발급해 넣어야 합니다.")
        elif left <= TOKEN_WARN_DAYS:
            out.append(f"{label}: {day_label(exp)} 무렵 만료돼 {left}일 남았습니다. 다시 발급해 넣어야 합니다.")
    return out


def check(now):
    issues, links = [], []
    for repo, name, days, branch in REPOS:
        try:
            since = (now - dt.timedelta(days=3)).strftime("%Y-%m-%d")
            runs = api(f"/repos/{OWNER}/{repo}/actions/workflows/{WORKFLOW}/runs?per_page=60&branch={branch}&created=%3E%3D{since}")["workflow_runs"]
            own = os.environ.get("GITHUB_RUN_ID")
            runs = [r for r in runs if str(r.get("id")) != own]
            runs.sort(key=lambda r: r.get("updated_at", ""), reverse=True)
            c = api(f"/repos/{OWNER}/{repo}/contents/.last-digest")
            digest = base64.b64decode(c.get("content", "")).decode("utf-8", "replace")
            found = evaluate(name, runs, digest, days, now)
            fails = sum(1 for r in runs if r.get("conclusion") in BAD)
            print(f"{repo}: 실행 {len(runs)}개(실패 {fails}), 마지막 발송 {digest.strip() or '없음'}, 문제 {len(found)}")
        except (urllib.error.URLError, OSError, ValueError, KeyError) as e:
            print(f"::warning::{repo}: GitHub 응답을 읽지 못했습니다 ({type(e).__name__})")
            found = [f"{name}: 실행 기록을 읽지 못했습니다."]
        if found:
            issues += found
            links.append((name, f"https://github.com/{OWNER}/{repo}/actions/workflows/{WORKFLOW}"))
    issues += token_issues(now.astimezone(KST).date())
    return issues, links


def box_html(issues, links):
    rows = "<br>".join(html.escape(s) for s in issues)
    link = ", ".join(f"<a href='{u}' style='color:#2a78d6;'>{html.escape(n)} 실행 기록</a>" for n, u in links)
    tail = f"<div style='margin-top:4px;font-size:12px;color:#6e6c66;'>{link}</div>" if link else ""
    return ("<div style='margin:0 0 14px;padding:10px 12px;background:#fdf5e8;border-left:4px solid #d9822b;border-radius:6px;'>"
            "<div style='font-size:13px;font-weight:700;color:#0b0b0b;'>자동 실행 점검</div>"
            f"<div style='font-size:12.5px;color:#0b0b0b;line-height:1.6;margin-top:3px;'>{rows}</div>{tail}</div>")


def main(argv):
    now = dt.datetime.now(dt.timezone.utc)
    issues, links = check(now)
    print(f"문제 {len(issues)}건")
    if "--dry" in argv:
        for s in issues:
            print(" -", s)
        return 0
    path = argv[1] if len(argv) > 1 else "email-summary.html"
    with open(path, encoding="utf-8") as f:
        s = f.read()
    if PLACEHOLDER not in s:
        print(f"::warning::{path} 에 {PLACEHOLDER} 자리가 없어 넣지 않았습니다")
        return 0
    s = s.replace(PLACEHOLDER, box_html(issues, links) if issues else "", 1)
    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(s)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
