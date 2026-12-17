#!/usr/bin/env python3
"""
이벤트하우스(eventhouse.kr) 신규 이벤트 수집기 v2

설치:
    pip install playwright pandas openpyxl beautifulsoup4
    python -m playwright install chromium

실행:
    (구글 시트 업로드를 쓰려면 추가로)  pip install gspread

    python eventhouse_scraper.py --login       # 처음 한 번: 브라우저에서 직접 로그인 → 로그인 정보 저장
    python eventhouse_scraper.py               # 평소 실행 (신규만 엑셀로 저장)
    python eventhouse_scraper.py --pages 10    # 첫 실행 때 더 많이 긁고 싶으면 (1페이지 = 40개)
    python eventhouse_scraper.py --headful     # 브라우저 창 띄워서 실행
    python eventhouse_scraper.py --no-resolve  # 링크를 실제 주소로 풀지 않고 빠르게 (fgo.php 링크로 저장)

결과:
    output/eventhouse_YYYYMMDD.xlsx  ← 이번 실행에서 새로 발견된 이벤트만
    output/all_events.csv            ← 누적 기록
    eventhouse_seen.db               ← 중복체크용 DB (이벤트 번호 기준)
"""
import argparse
import os
import random
import re
import sqlite3
import sys
import time
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse

import pandas as pd
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright

BASE = "https://www.eventhouse.kr/sites/"
PAGE_URL = BASE + "index.php?p=1&page={n}"   # 전체플랫폼 목록, 최신 등록순, 페이지당 40개
DEFAULT_PAGES = 3                            # 첫 실행 때 가져올 페이지 수 (1페이지 = 40개)
SAFETY_MAX_PAGES = 30                        # 평소 실행: 이미 받은 이벤트를 만날 때까지 최대 30페이지(1,200개)까지 자동으로 넘김

DB_PATH = Path("eventhouse_seen.db")
DEBUG_DIR = Path("debug")
AUTH_PATH = Path("eventhouse_login.json")     # 로그인 쿠키 (남에게 공유 금지)
LOGIN_URL = "https://www.eventhouse.kr/login/index.php"
# 자동 로그인용 (GitHub에서는 Secrets로 자동 입력됨 / PC에서는 환경변수 EH_ID, EH_PW로 설정)
EH_ID = os.environ.get("EH_ID") or ""
EH_PW = os.environ.get("EH_PW") or ""

# ── 구글 시트 자동 업로드 (비워두면 업로드 안 함) ──
# 시트 주소 https://docs.google.com/spreadsheets/d/【여기 부분】/edit 을 붙여넣기
SHEET_ID = os.environ.get("SHEET_ID") or ""     # GitHub에서는 Secrets로 자동 입력됨
GOOGLE_KEY = Path("google_key.json")          # 서비스 계정 키 파일 (남에게 공유 금지)
OUT_DIR = Path("output")
# AI가 읽는 공개용 데이터 (GitHub 저장소에 커밋됨)
DATA_DIR = Path("data")
EVENTS_CSV = DATA_DIR / "events.csv"          # 누적 전체
OPEN_CSV = DATA_DIR / "open_events.csv"       # 마감 안 지난 이벤트만 (마감 임박순)
NEW_CSV = DATA_DIR / "new_events.csv"         # 이번 실행에서 새로 발견된 이벤트만 (없으면 제목줄만)
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

COLUMNS = ["기관", "이벤트명", "마감일", "참여방식", "경품", "당첨발표일",
           "참여 폼 URL", "Instagram URL", "YouTube URL",
           "응모방법", "응모 페이지 URL", "이벤트번호", "수집일"]


def sleep(a=1.0, b=2.5):
    time.sleep(random.uniform(a, b))


def txt(el, sep=" "):
    return el.get_text(sep, strip=True) if el else ""


def to_date(md):
    """'12.20' / '12/20' / '12.20 (D-9)' → '2026-12-20' (연도 자동 추정)"""
    m = re.search(r"(\d{1,2})[./](\d{1,2})", md or "")
    if not m:
        return md or ""
    mon, day = int(m.group(1)), int(m.group(2))
    today = date.today()
    year = today.year
    if mon < today.month - 6:        # 12월에 '01.03' → 내년
        year += 1
    elif mon > today.month + 6:      # 1월에 '12.28' → 작년
        year -= 1
    try:
        return date(year, mon, day).isoformat()
    except ValueError:
        return md


# ───────────────────────── 목록 파싱 ─────────────────────────
def parse_list(html):
    soup = BeautifulSoup(html, "html.parser")
    events = []
    for row in soup.select(".list_row[data-eh-inline-no]"):
        no = row["data-eh-inline-no"]
        detail = soup.select_one("#" + row.get("data-eh-inline-slot", "")) or BeautifulSoup("", "html.parser")

        # 이벤트명: 기관명 span, 아이콘, 당첨자수(sup)를 뺀 나머지 텍스트
        subj = row.select_one(".list_subject")
        winners = ""
        if subj:
            subj = BeautifulSoup(str(subj), "html.parser")
            for sup in subj.find_all("sup"):
                if sup.get("title") == "당첨자수":
                    winners = txt(sup)
                sup.decompose()
            for sp in subj.select(".eh-company-desktop, .eh-company-mobile, img"):
                sp.decompose()
        title = txt(subj)

        company = txt(detail.select_one(".eh-company-name-text")) or \
                  txt(row.select_one(".eh-company-mobile"))
        platform = txt(detail.select_one(".eh-company-platform"))
        etype = txt(row.select_one(".list_cates"))

        # 경품: 카테고리 + 경품명들 + 당첨자수
        gift_cat = txt(row.select_one(".list_gift"))
        gift_names = [txt(g) for g in detail.select(".eh-gift-name")]
        gift = f"[{gift_cat}] " if gift_cat else ""
        gift += ", ".join(gift_names)
        if winners:
            gift += f" ({winners}명)"

        # 날짜 타임라인
        dates = {}
        for node in detail.select(".eh-timeline-node"):
            dates[txt(node.find("span"))] = txt(node.find("strong"))
        deadline = dates.get("마감일") or txt(row.select_one(".eh-list-dday-normal"))

        steps = [re.sub(r"\s*\(\s*Link\s*\)", "", txt(li)) for li in detail.select(".eh-method-steps li")]
        method = " / ".join(f"{i}) {s}" for i, s in enumerate(steps, 1))

        # 링크: go=2 응모하기(이벤트 게시물), go=4 폼주소·Link·관련주소
        entry_link, form_links = "", []
        for a in detail.find_all("a", href=True):
            h = a["href"]
            if "fgo.php" not in h or "ban=" in h:
                continue
            full = urljoin(BASE, h)
            if "go=2" in h and not entry_link:
                entry_link = full
            elif "go=4" in h and full not in form_links:
                form_links.append(full)
        if not entry_link:
            a = row.select_one("a.eh-list-entry-link[href]")
            entry_link = urljoin(BASE, a["href"]) if a else ""

        events.append({
            "이벤트번호": no,
            "기관": company,
            "이벤트명": title,
            "마감일": to_date(deadline),
            "참여방식": " · ".join(x for x in [platform, etype] if x),
            "경품": gift.strip(),
            "당첨발표일": to_date(dates.get("발표일", "")),
            "응모방법": method,
            "_entry": entry_link,
            "_forms": form_links,
        })
    return events


# ───────────────────────── fgo.php → 실제 주소 ─────────────────────────
URL_IN_BODY = [
    r"location\.(?:href|replace)\s*\(?\s*=?\s*['\"](https?://[^'\"]+)",
    r"window\.open\(\s*['\"](https?://[^'\"]+)",
    r"http-equiv=['\"]?refresh['\"]?[^>]*url=([^'\">\s]+)",
]


class LoginRequired(Exception):
    pass


def resolve_event(ctx, e, cache):
    """응모 페이지 + 폼 링크를 실제 주소로 해석 (LoginRequired는 그대로 올려보냄)"""
    entry = resolve(ctx, e["_entry"], cache)
    forms = [resolve(ctx, f, cache) for f in e["_forms"]]
    return entry, forms


def resolve(ctx, url, cache):
    if not url or url in cache:
        return cache.get(url, url)
    real = url
    try:
        resp = ctx.request.get(url, headers={"Referer": BASE}, timeout=20000)
        real = resp.url
        if "eventhouse.kr" in urlparse(real).netloc:      # JS/메타 리다이렉트인 경우
            body = resp.text()
            for pat in URL_IN_BODY:
                m = re.search(pat, body, re.I)
                if m and "eventhouse.kr" not in m.group(1):
                    real = m.group(1)
                    break
    except Exception as e:
        print(f"    [링크 해석 실패] {url} → {e}")
    if "/login/" in real:
        raise LoginRequired()
    cache[url] = real
    sleep(0.4, 1.0)
    return real


def classify(urls):
    form, insta, yt = [], [], []
    for u in urls:
        host = urlparse(u).netloc.lower()
        if "instagram.com" in host:
            insta.append(u)
        elif "youtube.com" in host or "youtu.be" in host:
            yt.append(u)
        else:
            form.append(u)
    j = lambda xs: " | ".join(dict.fromkeys(xs))
    return j(form), j(insta), j(yt)


# ───────────────────────── 메인 ─────────────────────────
def init_db():
    con = sqlite3.connect(DB_PATH)
    con.execute("""CREATE TABLE IF NOT EXISTS seen_events (
        no TEXT PRIMARY KEY, title TEXT, first_seen TEXT)""")
    return con


def upload_to_gsheet(df):
    if not SHEET_ID:
        return
    if not GOOGLE_KEY.exists():
        print(f"[시트 업로드 건너뜀] {GOOGLE_KEY} 파일이 없습니다.")
        return
    try:
        import gspread
        gc = gspread.service_account(filename=str(GOOGLE_KEY))
        ws = gc.open_by_key(SHEET_ID).sheet1
        if not ws.row_values(1):
            ws.append_row(COLUMNS)
        ws.append_rows(df.fillna("").astype(str).values.tolist(),
                       value_input_option="USER_ENTERED")
        print(f"구글 시트에 {len(df)}행 추가 완료")
    except Exception as e:
        print(f"[시트 업로드 실패] {e}  (엑셀/CSV는 정상 저장됨)")


def load_seen_from_gsheet():
    """시트에 이미 올라간 이벤트번호 = 받은 것으로 간주 (클라우드에서는 DB가 매번 초기화되므로)"""
    if not SHEET_ID or not GOOGLE_KEY.exists():
        return set()
    try:
        import gspread
        ws = gspread.service_account(filename=str(GOOGLE_KEY)).open_by_key(SHEET_ID).sheet1
        col = ws.col_values(COLUMNS.index("이벤트번호") + 1)[1:]
        print(f"시트에서 기존 이벤트 {len(col)}개 확인")
        return {str(v).strip() for v in col if str(v).strip()}
    except Exception as e:
        print(f"[시트 읽기 실패] {e}")
        return set()


def has_auth():
    return AUTH_PATH.exists() and AUTH_PATH.stat().st_size > 10


def already_logged_in(page) -> bool:
    """로그인 화면이 아니라 다른 페이지(/sites/ 등)로 넘어갔거나 '회원로그아웃' 링크가 보이면 로그인된 상태"""
    try:
        if page.locator("a:has-text('회원로그아웃')").count() > 0:
            return True
        if "/login/" not in page.url and page.locator("input[type=password]:visible").count() == 0:
            return True
    except Exception:
        pass
    return False


def auto_login(ctx):
    """아이디/비밀번호로 로그인 → 성공하면 로그인 정보를 파일로도 저장

    세션 쿠키가 이미 살아 있으면 LOGIN_URL 이 /login/ 대신 /sites/ 등으로 리다이렉트되면서
    비밀번호 입력칸이 없어 30초 타임아웃으로 실패하던 문제 → 이미 로그인 상태면 그대로 성공 처리.
    """
    page = ctx.new_page()
    try:
        page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(1500)
        if already_logged_in(page):
            ctx.storage_state(path=str(AUTH_PATH))
            print("이미 로그인된 상태 확인 → 로그인 정보만 갱신")
            return
        pw = page.locator("input[type=password]:visible").first
        uid = page.locator(
            "input[type=text]:visible, input[type=email]:visible, input:not([type]):visible").first
        # 비밀번호 칸이 안 보이면 30초를 기다리지 말고 짧게 확인 후 판단
        try:
            pw.wait_for(state="visible", timeout=15000)
        except Exception:
            if already_logged_in(page):
                ctx.storage_state(path=str(AUTH_PATH))
                print("이미 로그인된 상태 확인 → 로그인 정보만 갱신")
                return
            raise RuntimeError("로그인 화면에서 비밀번호 입력칸을 찾지 못했습니다")
        # 사이트가 자동완성 방지용으로 입력칸을 readonly로 두고 클릭(포커스)해야 풀어줌 → 직접 풀고 입력
        page.evaluate("document.querySelectorAll('input[readonly]').forEach(i => i.removeAttribute('readonly'))")
        uid.click()
        uid.fill(EH_ID)
        pw.click()
        pw.fill(EH_PW)
        pw.press("Enter")
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass
        page.wait_for_timeout(2000)
        if "/login/" in page.url or page.locator("input[type=password]:visible").count() > 0:
            if not already_logged_in(page):
                raise RuntimeError("로그인 후에도 로그인 화면이 남아 있음 (아이디/비밀번호 확인)")
        ctx.storage_state(path=str(AUTH_PATH))
        print("자동 로그인 성공")
    except Exception:
        DEBUG_DIR.mkdir(exist_ok=True)
        # 아이디 등이 화면·HTML에 남지 않도록 입력칸 값을 모두 지운 뒤 저장
        try:
            page.evaluate("document.querySelectorAll('input').forEach(i => { i.value = ''; i.removeAttribute('value'); })")
        except Exception:
            pass
        page.screenshot(path=str(DEBUG_DIR / "login_fail.png"), full_page=True)
        (DEBUG_DIR / "login_fail.html").write_text(page.content(), encoding="utf-8")
        raise
    finally:
        page.close()


def load_seen_from_csv():
    if not EVENTS_CSV.exists():
        return set()
    try:
        df = pd.read_csv(EVENTS_CSV, dtype=str)
        return set(df["이벤트번호"].dropna().str.strip())
    except Exception as e:
        print(f"[events.csv 읽기 실패] {e}")
        return set()


def load_today_saved_from_csv(today):
    """오늘 이미 저장된(부분 저장 포함) 이벤트번호 — 페이지를 계속 넘길지 판단하는 데씀"""
    if not EVENTS_CSV.exists():
        return set()
    try:
        df = pd.read_csv(EVENTS_CSV, dtype=str).fillna("")
        return set(df.loc[df["수집일"] == today, "이벤트번호"].str.strip())
    except Exception as e:
        print(f"[events.csv 읽기 실패] {e}")
        return set()


def save_data_files(df=None):
    """누적(events.csv) + 진행중(open_events.csv) 갱신. 새 이벤트가 없어도 마감 지난 건 매일 빼준다."""
    DATA_DIR.mkdir(exist_ok=True)
    if df is not None:
        df.to_csv(EVENTS_CSV, mode="a", index=False, header=not EVENTS_CSV.exists(), encoding="utf-8")
    if not EVENTS_CSV.exists():
        pd.DataFrame(columns=COLUMNS).to_csv(NEW_CSV, index=False, encoding="utf-8")
        return
    alldf = pd.read_csv(EVENTS_CSV, dtype=str).fillna("")
    today = date.today().isoformat()
    # 오늘 수집한 이벤트 전부를 new_events.csv에 쓴다 (같은 날 여러 번 실행해도 합쳐지도록, 이벤트번호 기준 중복 제거)
    new_df = alldf[alldf["수집일"] == today].drop_duplicates("이벤트번호", keep="last")
    new_df.to_csv(NEW_CSV, index=False, encoding="utf-8")
    # 마감일이 날짜 형식이 아니거나(상시 등) 아직 안 지난 것만
    is_date = alldf["마감일"].str.match(r"^\d{4}-\d{2}-\d{2}$")
    open_df = alldf[(~is_date) | (alldf["마감일"] >= today)].copy()
    open_df = open_df.sort_values(["마감일", "이벤트번호"])
    open_df.to_csv(OPEN_CSV, index=False, encoding="utf-8")
    print(f"data/ 갱신: 누적 {len(alldf)}개 / 진행중 {len(open_df)}개 / 오늘 수집 {len(new_df)}개")


def save_results(new_events, con, today):
    """수집된 이벤트 저장: 엑셀·누적CSV·DB·data/CSV·구글 시트. 일부만 모았어도 있는 그대로 저장한다."""
    OUT_DIR.mkdir(exist_ok=True)
    df = pd.DataFrame(new_events)[COLUMNS]
    xlsx = OUT_DIR / f"eventhouse_{datetime.now():%Y%m%d_%H%M}.xlsx"
    df.to_excel(xlsx, index=False)
    all_csv = OUT_DIR / "all_events.csv"
    df.to_csv(all_csv, mode="a", index=False, header=not all_csv.exists(), encoding="utf-8-sig")

    con.executemany("INSERT OR IGNORE INTO seen_events VALUES (?,?,?)",
                    [(e["이벤트번호"], e["이벤트명"], today) for e in new_events])
    con.commit()
    print(f"신규 {len(new_events)}개 저장 → {xlsx}")
    save_data_files(df)
    upload_to_gsheet(df)


def do_login():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        ctx = browser.new_context(user_agent=UA, locale="ko-KR")
        page = ctx.new_page()
        page.goto(LOGIN_URL)
        print("열린 브라우저 창에서 이벤트하우스에 로그인하세요.")
        input("로그인이 끝나면 여기(명령 프롬프트)로 돌아와 엔터를 누르세요...")
        ctx.storage_state(path=str(AUTH_PATH))
        browser.close()
    print(f"로그인 정보 저장 완료 → {AUTH_PATH}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages", type=int, default=DEFAULT_PAGES)
    ap.add_argument("--headful", action="store_true")
    ap.add_argument("--no-resolve", action="store_true")
    ap.add_argument("--login", action="store_true")
    args = ap.parse_args()

    if args.login:
        do_login()
        return
    if not args.no_resolve and not has_auth() and not (EH_ID and EH_PW):
        print("로그인 정보가 없습니다. 먼저  python eventhouse_scraper.py --login  을 실행하세요.")
        sys.exit(1)

    today = datetime.now().strftime("%Y-%m-%d")
    con = init_db()
    seen = {r[0] for r in con.execute("SELECT no FROM seen_events")}
    seen |= load_seen_from_gsheet()
    seen |= load_seen_from_csv()
    today_saved = load_today_saved_from_csv(today)
    old_seen = seen - today_saved      # 오늘 이전에 이미 받은 이벤트
    first_run = not seen

    new_events = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not args.headful)
        ctx = browser.new_context(user_agent=UA, locale="ko-KR",
                                  viewport={"width": 1366, "height": 900},
                                  storage_state=str(AUTH_PATH) if has_auth() else None)
        page = ctx.new_page()

        # 첫 실행은 --pages 만큼만, 그 뒤로는 '이미 받은 이벤트'가 나올 때까지 자동으로 넘김
        max_pages = args.pages if first_run else max(args.pages, SAFETY_MAX_PAGES)
        for n in range(1, max_pages + 1):
            url = PAGE_URL.format(n=n)
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_selector(".list_row", timeout=20000)
            events = parse_list(page.content())
            fresh = [e for e in events if e["이벤트번호"] not in seen]
            print(f"{n}페이지: {len(events)}개 중 신규 {len(fresh)}개")
            new_events.extend(fresh)
            # 최신순 정렬. 오늘 이미 저장한 이벤트(부분 저장분)는 건너뛰며 계속 넘기고,
            # 오늘 이전에 이미 받은 이벤트가 나오면 그 뒤는 다 본 것으로 보고 멈춘다.
            if not first_run and any(e["이벤트번호"] in old_seen for e in events):
                break
            sleep()

        # 중복 제거(같은 번호가 두 페이지에 걸친 경우)
        new_events = list({e["이벤트번호"]: e for e in new_events}.values())

        cache = {}
        collected = []          # 링크 확인까지 끝나 저장해도 되는 이벤트
        blocked = []            # 로그인 뒤에도 링크가 로그인 화면으로 넘어간 이벤트 (일시 보류)
        stopped_at = None       # 로그인 문제로 링크 확인을 중단한 순번 (부분 저장용)
        resolved_since_login = 0  # 마지막 자동 로그인 이후 링크 확인에 성공한 이벤트 수

        def add_collected(ev, entry, forms):
            form, insta, yt = classify(forms + [entry])
            # 응모 페이지 자체가 일반 웹사이트면 폼 칸에도 들어가므로, 폼 링크가 따로 있으면 그것만
            if forms:
                form = classify(forms)[0]
            ev.update({"참여 폼 URL": form, "Instagram URL": insta, "YouTube URL": yt,
                       "응모 페이지 URL": entry, "수집일": today})
            collected.append(ev)

        for i, e in enumerate(new_events, 1):
            if args.no_resolve:
                entry, forms = e["_entry"], e["_forms"]
            else:
                print(f"  링크 확인 {i}/{len(new_events)}: {e['이벤트명'][:30]}")
                resolved = False
                try:
                    entry, forms = resolve_event(ctx, e, cache)
                    resolved = True
                except LoginRequired:
                    entry, forms = e["_entry"], e["_forms"]
                except Exception as ex:
                    # 링크 하나 풀다 난 오류로 이벤트 자체를 버리지는 않는다 (원래 링크로 저장)
                    print(f"  [링크 확인 오류] {ex} → 원래 링크로 저장")
                    entry, forms = e["_entry"], e["_forms"]
                    resolved = True
                if not resolved:
                    # 로그인이 필요하다고 나오면 자동 로그인 후 잠시 쉬었다가 한 번만 더 시도
                    if EH_ID and EH_PW:
                        print("  로그인이 필요해 자동 로그인 시도...")
                        resolved_since_login = 0
                        try:
                            auto_login(ctx)
                            time.sleep(3)
                            entry, forms = resolve_event(ctx, e, cache)
                            resolved = True
                        except LoginRequired:
                            print("  자동 로그인 뒤에도 링크가 로그인 화면으로 넘어갑니다.")
                        except Exception as ex:
                            print(f"  [자동 로그인 실패] {ex}")
                    else:
                        print("  로그인이 필요하지만 EH_ID/EH_PW 가 없습니다.")
                if not resolved:
                    if blocked:
                        # 직전에도 막혔는데 또 막히면 세션 전체가 막힌 것으로 보고 중단
                        stopped_at = blocked[0][0]
                        print(f"  {i}번째에서 링크 확인 중단 → 지금까지 모은 {len(collected)}건만 저장합니다.")
                        print("  자동 로그인 정보(EH_ID/EH_PW)를 확인하거나, python eventhouse_scraper.py --login 으로 다시 로그인하세요.")
                        break
                    # 이 이벤트 하나만 링크가 로그인 화면으로 넘어가는 경우일 수 있으므로
                    # 보류해두고 다음 이벤트로 넘어가서 세션이 살아있는지 확인한다
                    print(f"  {i}번째 이벤트만 링크가 막힘 → 원래 링크로 보류하고 다음 이벤트를 확인합니다.")
                    blocked.append((i, e))
                    continue
            # 여기부터는 링크 확인 성공
            if not args.no_resolve:
                resolved_since_login += 1
            if blocked:
                # 보류해둔 이벤트가 있으면 그 이벤트들만의 문제였으므로 원래 링크로 저장
                for bi, be in blocked:
                    print(f"  {bi}번째 이벤트(보류)는 원래 링크로 저장")
                    add_collected(be, be["_entry"], be["_forms"])
                blocked = []
            add_collected(e, entry, forms)

        if blocked:
            if resolved_since_login > 0:
                for bi, be in blocked:
                    print(f"  {bi}번째 이벤트(보류)는 원래 링크로 저장")
                    add_collected(be, be["_entry"], be["_forms"])
                blocked = []
            else:
                stopped_at = blocked[0][0]

        browser.close()

    if stopped_at and not collected:
        print(f"[부분 저장] 신규 {len(new_events)}개를 찾았지만 첫 건부터 링크 확인이 막혀 저장할 건이 없습니다.")
        sys.exit(1)
    if not collected:
        print("새 이벤트 없음")
        save_data_files()
        return

    save_results(collected, con, today)
    if stopped_at:
        print(f"[부분 저장] 신규 {len(new_events)}개 중 {len(collected)}건만 저장했습니다. "
              f"{stopped_at}번째 이후는 다음 실행에서 다시 시도합니다.")
        # 1건 이상 저장에 성공했으므로 정상 종료 (0건일 때만 위에서 exit 1)
        sys.exit(0)


if __name__ == "__main__":
    main()
