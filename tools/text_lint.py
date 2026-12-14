"""대시보드 화면·메일 글 표현 검사(세 대시보드 공통, 2026-12-14).

DASHBOARD-RULES.md 의 '3. 화면과 메일의 글', '4. 숫자와 날짜' 가운데 기계로 잴 수 있는 것을 검사한다.
뜻이 맞는지, 앞뒤 숫자가 서로 어긋나 보이지 않는지는 사람이 읽어야 한다(이 도구는 그 전에 걸러 낼 것만 찾는다).

    python tools/text_lint.py email-summary.html            # 메일(HTML 그대로 읽음)
    python tools/text_lint.py dashboard.html --page         # 화면: 크롬 헤드리스로 스크립트를 돌린 뒤 글을 뽑음
    python tools/text_lint.py 글.txt                         # 이미 뽑은 글
    --github  : GitHub 실행에서 ::warning:: 줄과 실행 요약 표로 남긴다(실행은 멈추지 않음)

크롬 위치는 CHROME 환경 변수, 없으면 흔한 위치를 찾는다. 이 PC 처럼 TEMP 아래에서 크롬이 멈추는 곳은
LINT_PROFILE 환경 변수로 프로필 폴더를 D 드라이브 등에 둔다.
"""
import html
import os
import re
import shutil
import subprocess
import sys
import tempfile

# ---- 글 뽑기 ---------------------------------------------------------------------------------


def html_to_lines(s):
    """HTML → 줄 목록. 블록 태그는 줄을 나누고, 마우스를 올리면 나오는 설명(title)은 '[설명]' 줄로 덧붙인다."""
    s = re.sub(r"(?is)<(script|style|head)[^>]*>.*?</\1>", "\n", s)   # 스크립트 속 글(만들기 전 틀)은 화면 글이 아니다
    titles = [html.unescape(t) for t in re.findall(r'\stitle="([^"]{8,})"', s)] + \
             [html.unescape(t) for t in re.findall(r"\stitle='([^']{8,})'", s)]
    s = re.sub(r"(?is)<svg[^>]*>.*?</svg>", "\n", s)
    s = re.sub(r"(?i)<br\s*/?>", "\n", s)
    s = re.sub(r"(?i)</?(div|p|tr|li|h[1-6]|table|section|details|summary|ul|ol)\b[^>]*>", "\n", s)
    s = re.sub(r"(?i)</t[dh]>", " | ", s)
    s = re.sub(r"<[^>]+>", "", s)
    s = html.unescape(s)
    out = []
    for l in s.split("\n"):
        l = re.sub(r"[ \t\u00a0]+", " ", l).strip(" |")
        if l:
            out.append(l)
    seen = set()
    for t in titles:
        t = re.sub(r"\s+", " ", t).strip()
        if t not in seen:
            seen.add(t)
            out.append("[설명] " + t)
    return out


def find_chrome():
    for c in (os.environ.get("CHROME"), shutil.which("google-chrome"), shutil.which("chromium"), shutil.which("chrome"),
              r"C:\Program Files\Google\Chrome\Application\chrome.exe", r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"):
        if c and os.path.exists(c):
            return c
    return None


def page_dom(path):
    """크롬 헤드리스로 페이지 스크립트를 돌린 뒤 DOM 을 받는다(그림을 그리지 않은 구역의 글도 DOM 에는 있다)."""
    chrome = find_chrome()
    if not chrome:
        raise RuntimeError("크롬을 찾지 못했습니다(CHROME 환경 변수로 위치를 알려 주세요)")
    prof = os.environ.get("LINT_PROFILE") or tempfile.mkdtemp(prefix="lint-chrome-")
    url = "file:///" + os.path.abspath(path).replace("\\", "/").lstrip("/")
    cmd = [chrome, "--headless=new", "--disable-gpu", "--no-sandbox", f"--user-data-dir={prof}",
           "--window-size=1440,1000", "--virtual-time-budget=15000", "--dump-dom", url]
    p = subprocess.run(cmd, capture_output=True, timeout=180)
    return p.stdout.decode("utf-8", "replace")


# ---- 검사 ------------------------------------------------------------------------------------

URL = re.compile(r"https?://\S+")
# 받침: 숫자 읽는 소리의 끝(0 영, 1 일, 3 삼, 6 육, 7 칠, 8 팔 은 받침, 2 이, 4 사, 5 오, 9 구 는 받침 없음). ㄹ 받침은 '로'.
DIGIT_FINAL = {"0": "ㅇ", "1": "ㄹ", "2": "", "3": "ㅁ", "4": "", "5": "", "6": "ㄱ", "7": "ㄹ", "8": "ㄹ", "9": ""}
UNIT_FINAL = {"%": "", "%p": "", "원": "ㄴ", "bp": "", "배": "", "개": "", "주": "", "일": "ㄹ", "명": "ㅇ", "년": "ㄴ",
              "월": "ㄹ", "건": "ㄴ", "호": "", "곳": "ㅅ", "위": "", "번": "ㄴ", "억": "ㄱ", "조": "", "만": "ㄴ", "달러": "",
              "포인트": "", "p": "", "km": "", "m": "", "t": "", "단계": "", "선": "ㄴ", "거래일": "ㄹ"}
JOSA_PAIRS = {"으로": ("으로", "로"), "로": ("으로", "로"), "이": ("이", "가"), "가": ("이", "가"), "은": ("은", "는"), "는": ("은", "는"),
              "을": ("을", "를"), "를": ("을", "를"), "과": ("과", "와"), "와": ("과", "와")}
NUM_JOSA = re.compile(r"(?<![\w.])(\d[\d,]*(?:\.\d+)?)(%p|%|bp|원|배|개|주|일|명|년|월|건|호|곳|위|번|억|조|만|달러|포인트|km|단계|선|거래일)?"
                      r"(으로|로|이|가|은|는|을|를|과|와)(?=[\s,.)…·]|$)")


def number_final(num):
    n = num.replace(",", "")
    if "." in n:
        return DIGIT_FINAL[n[-1]]
    if n.strip("0") == "":
        return "ㅇ"
    if n[-1] != "0":
        return DIGIT_FINAL[n[-1]]
    tz = len(n) - len(n.rstrip("0"))
    return {1: "ㅂ", 2: "ㄱ", 3: "ㄴ", 0: "ㄴ"}[tz % 4]   # 십, 백, 천, 만


def josa_ok(final, josa):
    with_f, without_f = JOSA_PAIRS[josa]
    if josa in ("으로", "로"):
        want = "로" if final in ("", "ㄹ") else "으로"
    else:
        want = with_f if final else without_f
    return want == josa, want


RULES = []


def rule(code, desc):
    def deco(fn):
        RULES.append((code, desc, fn))
        return fn
    return deco


@rule("숫자-10%소수", "변화율 10% 이상은 정수로 씁니다(19.2% → 19%)")
def r_pct_decimal(line):
    # 예외(공통 규칙 4): 기준선과 견주는 값(52주 고점 대비 하락률, 이평선·200일선까지 거리, 분할 단계 목록)은 반올림하면
    # 기준을 넘은 것처럼 보여 소수 첫째 자리를 둔다. 소수 값(10% 미만)과 나란히 적은 값은 자릿수를 맞춘다.
    if re.search(r"고점|\d단계|단계 기준", line) or re.match(r"^지금 [+−-]\d", line.strip()):   # '지금 −16.0%'는 계기판의 고점 대비 하락률
        return
    small = [m for m in re.finditer(r"(?<![\d.,])[+−-]?\d\.\d%", line)]
    for m in re.finditer(r"(?<![\d.,])([+−-]?\d{2,3}\.\d+)(%p|%)", line):
        before = line[max(0, m.start() - 8):m.start()]
        if re.search(r"일선\S{0,3}\s?$|선보다\s?$", before):
            continue
        if small:
            continue
        # 변화율만 본다: 부호가 있거나 바로 뒤에 오르내림 말이 오는 값. 부호 없는 수준 값(전세가율 69.9%, 보유율 45.86%)은 그대로 둔다.
        after = line[m.end():m.end() + 6]
        if not re.match(r"[+−-]", m.group(1)) and not re.match(r"\s?(올|내|상승|하락|늘|줄|높|낮|오른|내린|급)", after):
            continue
        yield m.group(0)


@rule("숫자-소수과다", "필요 이상의 소수(1.00%p, 1,842.09원)")
def r_too_many_decimals(line):
    # 예외: 금리와 그 차이(4.98%, 1.00%p)는 자료가 소수 둘째 자리라 그대로, 안전운임 고시 계산(경유 평균·기준 유가)은 고시와 같은 자릿수.
    if re.search(r"금리|경유|고시|기준 유가|기준 \d|인상|인하|추정", line):
        return
    for m in re.finditer(r"(?<![\d.])\d[\d,]*\.\d{2,}(%p|원)", line):
        if not re.match(r"0\.\d\d%p", m.group(0)):
            yield m.group(0)


@rule("날짜-꼴", "날짜는 12/14(월) 꼴로 씁니다(2026-12-10, 12-14 (월), 2026.6 은 고침. 기준 시각 2026-12-14 08:00 은 그대로)")
def r_date(line):
    # 여러 해를 담은 표의 날짜 칸(줄 맨 앞 '2026.11.26', 한 줄에 날짜 셋 이상)과 날짜만 있는 줄(입력칸 값 등)은 그대로 둔다(공통 규칙 4 예외).
    s = line.strip()
    if re.match(r"^(\[설명\] )?20\d\d[.-]\d{1,2}([.-]\d{1,2})?$", s) or re.match(r"^20\d\d\.\d{1,2}\.\d{1,2}", s):
        return
    if len(re.findall(r"20\d\d\.\d{1,2}", s)) >= 2:
        return
    for m in re.finditer(r"(?<![\d.])(20\d\d-\d\d-\d\d)(?! \d\d:\d\d)|(?<![\d/.-])(\d{1,2}-\d{1,2}) ?\([월화수목금토일]\)|(?<![\d.])(20\d\d\.\d{1,2})(?![\d.])|(?<![\d.])(\d\d\.\d{1,2}\.\d{1,2})(?![\d.])", line):
        yield m.group(0)


@rule("괄호-겹침", "괄호 안에 괄호를 넣거나 괄호를 붙여 쓰지 않습니다")
def r_paren(line):
    for m in re.finditer(r"\([^()]*\([^()]*\)[^()]*\)|\)\(", line):
        yield m.group(0)


@rule("조사-숫자", "숫자·단위 뒤 조사가 받침과 맞지 않습니다")
def r_josa(line):
    for m in NUM_JOSA.finditer(line):
        num, unit, josa = m.group(1), m.group(2), m.group(3)
        final = UNIT_FINAL.get(unit, "") if unit else number_final(num)
        ok, want = josa_ok(final, josa)
        if not ok:
            yield f"{m.group(0)} → {num}{unit or ''}{want}"


@rule("띄어쓰기", "띄어쓰기(2년 2개월, 3주 만에, ETF입니다)")
def r_spacing(line):
    for m in re.finditer(r"\d+년\d+개월|\d+(일|주|개월|년)만에|[A-Za-z0-9%)] 입니다", line):
        yield m.group(0)


@rule("줄표", "줄표(—, –)를 쓰지 않습니다")
def r_dash(line):
    # 표의 빈칸 표시('–' 한 칸)와 보합 표시('– 금리 보합')는 줄표가 아니다. 문장 속에서 띄어 쓴 줄표와 긴 줄표(—)만 본다.
    for m in re.finditer(r"—|[가-힣A-Za-z0-9%)] – [가-힣A-Za-z(]", line):
        if m.group(0) == "—" or re.search(r"니다", line):
            yield line[max(0, m.start() - 8):m.end() + 8]


@rule("가운뎃점-나열", "문장 안에서 띄운 가운뎃점(' · ')으로 구절을 잇지 않습니다")
def r_middot(line):
    if re.match(r"^(자료|출처|지도):", line.strip()):   # 출처 표기는 그대로
        return
    if " · " in line and re.search(r"(니다|습니다)\.", line):
        yield line[:60]


@rule("상투어", "AI 티가 나는 말, 상투어, 속어")
def r_cliche(line):
    for m in re.finditer(r"주목됩니다|주목할 만|눈길을 끌|눈길을 끕|살펴볼 만|모습입니다|모습을 보였|귀추가|관심이 쏠|훈풍|먹구름|찬바람|불장|살얼음", line):
        yield m.group(0)


@rule("용어-통일", "세 대시보드에서 같은 것을 같은 말로 씁니다")
def r_terms(line):
    table = [(r"USD/KRW", "원/달러"), (r"필라델피아 반도체 지수", "필라델피아 반도체지수"), (r"크리스마스", "성탄절"),
             (r"확인하세요|확인하시기 바랍니다", "볼 수 있습니다"), (r"관련 지수는", "관련 수치는(지수가 아닌 값도 들어감)")]
    for pat, good in table:
        for m in re.finditer(pat, line):
            yield f"{m.group(0)} → {good}"


@rule("영개", "'0개', '0건'처럼 없는 것을 숫자로 세지 않습니다('상승 요인은 없습니다')")
def r_zero(line):
    # 표·그림 칸의 통계(도착지 0건)와 바뀐 수('보합 0곳 → 3곳')는 그대로 두고, '상승 요인 0개'처럼 문장이 0을 세는 것만 본다.
    # 셋으로 나눈 분포('상승 0곳, 보합 6곳, 하락 10곳')는 그대로 둔다.
    for m in re.finditer(r"(요인|종목|신호) 0(개|건)|(?<![\d.,])0(개|건|곳|번)(입니다|이고)", line):
        yield line[max(0, m.start() - 10):m.end() + 4]


@rule("같은틀-반복", "한 덩어리 안에서 같은 끝맺음이 세 번 넘게 이어지거나 같은 말이 세 번 넘게 나옵니다")
def r_repeat(line):
    sents = [s for s in re.split(r"(?<=다)\.\s+", line) if s.strip()]
    ends = [re.findall(r"(\S+?)(?:\.)?$", s.strip())[0] if s.strip() else "" for s in sents]
    run = 1
    for i in range(1, len(ends)):
        run = run + 1 if ends[i] == ends[i - 1] and ends[i].endswith("니다") else 1
        if run == 3:
            yield f"'{ends[i]}' 3번 이어짐"
    for ph in ("3개월 동안", "1개월 동안", "1년 동안", "전주 대비", "직전 4주 평균"):
        # 화면에서 여러 칸이 한 줄로 이어 뽑힌 긴 줄(400자 넘음)은 한 덩어리가 아니라 세지 않는다.
        if len(line) <= 400 and line.count(ph) >= 3:
            yield f"'{ph}' {line.count(ph)}번"


@rule("기준-섞임", "한 줄에 방향 판정과 반대 부호의 기간 변화가 함께 있어 어긋나 보입니다(기준을 밝힐 것)")
def r_mixed_basis(line):
    if DOC.get("basis_stated"):   # 머리에 '흐름은 1·3개월 기준, 괄호 안은 전주 대비'처럼 기준을 밝힌 글
        return
    m = re.search(r"(?:^|[-:] ?)\S*\s*(상승|하락)\s*:\s.*?\((?:전주|전일) ([+−])", line)
    if m and ((m.group(1) == "상승" and m.group(2) == "−") or (m.group(1) == "하락" and m.group(2) == "+")):
        yield m.group(0)[:70]


DOC = {}
# 기사 제목 줄(끝에 '언론사, 12/10(목)'·'언론사 · 12/14'·'(연합뉴스, 12/12 06:56)'이 붙음)은 남이 쓴 글이라 검사하지 않는다.
NEWS_LINE = re.compile(r"(?:,|·) ?\d{1,2}/\d{1,2}(?:\([월화수목금토일]\))?(?: \d\d:\d\d)?\)?$")


def lint_lines(lines):
    found = []
    DOC["basis_stated"] = any("흐름은 1·3개월 기준" in l for l in lines)
    for i, raw in enumerate(lines, 1):
        if NEWS_LINE.search(raw.strip()) and not re.search(r"니다\.", raw):
            continue
        line = URL.sub("", raw)
        for code, desc, fn in RULES:
            for hit in fn(line):
                found.append((code, i, hit, raw))
    return found


def main(argv):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except AttributeError:
        pass
    gh = "--github" in argv
    page = "--page" in argv
    files = [a for a in argv if not a.startswith("--")]
    if not files:
        print(__doc__)
        return 2
    total = 0
    summary = []
    for f in files:
        if f.endswith(".txt"):
            lines = [l.strip() for l in open(f, encoding="utf-8").read().split("\n") if l.strip()]
        else:
            src = page_dom(f) if page else open(f, encoding="utf-8").read()
            lines = html_to_lines(src)
        found = lint_lines(lines)
        total += len(found)
        print(f"== {f}: 글 {len(lines)}줄, 검사에 걸린 것 {len(found)}건")
        by = {}
        for code, i, hit, raw in found:
            by.setdefault(code, []).append((i, hit, raw))
        desc = {c: d for c, d, _ in RULES}
        warned = 0
        for code, items in by.items():
            print(f"  [{code}] {desc[code]}: {len(items)}건")
            shown = set()
            for i, hit, raw in items:
                if hit in shown:
                    continue
                shown.add(hit)
                print(f"    {i}줄: {hit}")
                if gh and warned < 10:   # 실행 화면 경고는 파일마다 10건까지(나머지는 위 기록과 실행 요약 표에)
                    warned += 1
                    print(f"::warning title=표현 검사 {code}::{os.path.basename(f)} {i}줄: {hit}")
            summary.append((os.path.basename(f), code, len(items), desc[code]))
    if gh and os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as s:
            s.write("### 표현 검사\n\n")
            if not summary:
                s.write("걸린 것이 없습니다.\n")
            else:
                s.write("| 파일 | 항목 | 건수 | 기준 |\n|---|---|---|---|\n")
                for fn, code, n, d in summary:
                    s.write(f"| {fn} | {code} | {n} | {d} |\n")
    return 1 if ("--strict" in argv and total) else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
