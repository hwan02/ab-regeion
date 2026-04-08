"""
에어비앤비 숙소 크롤러 (Playwright 기반)
=========================================
사용법:
  1. pip install playwright openpyxl pandas
  2. playwright install chromium
  3. python airbnb_crawler.py

실행 → 지역명 입력 → 크롤링 → 엑셀 저장 (3개 시트)
  - 시트1: 지역 요약
  - 시트2: 지역 (핵심)
  - 시트3: 수익
"""

import asyncio
import sys
import re
import calendar
from datetime import datetime, date, timedelta
from playwright.async_api import async_playwright
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

# stdout 버퍼링 해제 (실시간 출력)
sys.stdout.reconfigure(line_buffering=True) if hasattr(sys.stdout, 'reconfigure') else None


# ── 설정 ──────────────────────────────────────────────
MAX_PER_REGION = 20       # 지역당 최대 수집 숙소 수
MIN_GUESTS = 6            # 최소 최대인원 필터
HEADLESS = True           # True = 헤드리스 모드 (CLI 환경), False = 브라우저 보이며 실행
DELAY_BETWEEN = 2.5       # 숙소 간 대기 초 (차단 방지)
# ──────────────────────────────────────────────────────


# ── 스타일 상수 ──
AIRBNB_RED = "FF5A5F"
HEADER_FONT = Font(bold=True, color="FFFFFF", size=10, name="Arial")
DATA_FONT = Font(name="Arial", size=9)
LINK_FONT = Font(color="0563C1", underline="single", name="Arial", size=9)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="DDDDDD"),
    right=Side(style="thin", color="DDDDDD"),
    top=Side(style="thin", color="DDDDDD"),
    bottom=Side(style="thin", color="DDDDDD"),
)


def get_month_info(year, month):
    """지정 월의 첫날, 총일수, 평일수, 주말수 반환"""
    first = date(year, month, 1)
    total_days = calendar.monthrange(year, month)[1]
    weekdays = sum(
        1 for d in range(1, total_days + 1)
        if date(year, month, d).weekday() < 5
    )
    weekends = total_days - weekdays
    return first, total_days, weekdays, weekends


def get_this_month_info():
    today = date.today()
    return get_month_info(today.year, today.month)


async def search_listings(page, region: str):
    """에어비앤비에서 지역 검색 → 숙소 URL 최대 MAX_PER_REGION개 수집"""
    print(f"\n  '{region}' 검색 중...")

    search_url = (
        f"https://www.airbnb.co.kr/s/{region}/homes"
        f"?adults={MIN_GUESTS}"
        f"&room_types[]=Entire+home%2Fapt"
    )
    await page.goto(search_url, wait_until="domcontentloaded", timeout=90000)
    await page.wait_for_timeout(5000)
    print(f"    페이지 로드 완료, 숙소 링크 수집 중...")

    links = []
    seen = set()

    for _ in range(5):  # 최대 5페이지
        cards = await page.query_selector_all('a[href*="/rooms/"]')
        for card in cards:
            href = await card.get_attribute("href") or ""
            m = re.search(r"/rooms/(\d+)", href)
            if not m:
                continue
            room_id = m.group(1)
            if room_id in seen:
                continue
            seen.add(room_id)
            links.append(f"https://www.airbnb.co.kr/rooms/{room_id}")
            if len(links) >= MAX_PER_REGION:
                break

        if len(links) >= MAX_PER_REGION:
            break

        # 다음 페이지 버튼
        next_btn = await page.query_selector('a[aria-label="다음"], a[aria-label="Next"]')
        if not next_btn:
            break
        await next_btn.click()
        await page.wait_for_timeout(3000)

    print(f"    -> {len(links)}개 링크 수집 완료")
    return links[:MAX_PER_REGION]


async def parse_price(page):
    """현재 페이지에서 1박 가격 파싱"""
    selectors = [
        'span[data-testid="price-summary"] span[aria-hidden="true"]',
        'div[data-testid="price-summary"] span',
        'span._tyxjp1',
        'div._1jo4hgw span',
    ]
    for sel in selectors:
        el = await page.query_selector(sel)
        if el:
            txt = re.sub(r'[^\d]', '', await el.inner_text())
            if txt:
                return int(txt)
    return None


async def get_listing_detail(page, url: str, region: str):
    """숙소 상세 페이지 → 모든 데이터 파싱"""
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=60000)
        await page.wait_for_timeout(2500)

        data = {
            "지역": region,
            "숙소명": "",
            "숙소 링크": url,
            "최대인원": None,
            "방수": None,
            "화장실수": None,
            "침대종류": "",
            "평점": None,
            "리뷰수": None,
            "평일가격": None,
            "주말가격": None,
            "이번달 예약일수": None,
            "이번달 총일수": None,
            "이번달 평일일수": None,
            "이번달 주말일수": None,
            "이번달 예약률": None,
            "검색일자": datetime.today().strftime("%Y-%m-%d"),
        }

        # ── 숙소명 ──
        h1 = await page.query_selector('h1')
        if h1:
            data["숙소명"] = (await h1.inner_text()).strip()

        # ── 평점 / 리뷰수 ──
        page_text = await page.inner_text("body")

        rating_m = re.search(r'(\d\.\d+)\s*(?:점|·|\()', page_text)
        if rating_m:
            data["평점"] = float(rating_m.group(1))

        review_m = re.search(r'후기\s*(\d+)개|(\d+)개\s*후기|(\d+)\s*reviews?', page_text)
        if review_m:
            num = review_m.group(1) or review_m.group(2) or review_m.group(3)
            data["리뷰수"] = int(num)

        # ── 인원 / 방 / 화장실 ──
        overview_els = await page.query_selector_all(
            'ol li, ul li, [data-testid*="overview"] span, '
            '[data-section-id="OVERVIEW_DEFAULT"] li'
        )
        overview_text = " ".join(
            [(await el.inner_text()).strip() for el in overview_els]
        )

        g = re.search(r'(\d+)\s*(?:명|인)', overview_text)
        r = re.search(r'(\d+)\s*(?:침실|룸|베드룸|bedroom)', overview_text, re.IGNORECASE)
        b = re.search(r'(\d+(?:\.\d+)?)\s*(?:욕실|화장실|bathroom)', overview_text, re.IGNORECASE)

        if g:
            data["최대인원"] = int(g.group(1))
        if r:
            data["방수"] = int(r.group(1))
        if b:
            data["화장실수"] = float(b.group(1))

        # 최대인원 필터
        if data["최대인원"] is not None and data["최대인원"] < MIN_GUESTS:
            print(f"      최대인원 {data['최대인원']}명 -> 스킵")
            return None

        # ── 침대 종류 ──
        bed_el = await page.query_selector(
            '[data-testid="OVERVIEW_DEFAULT_sleeping_arrangement"]'
        )
        if bed_el:
            data["침대종류"] = (await bed_el.inner_text()).strip().replace("\n", ", ")[:80]

        # ── 평일 가격 (다음 주 월요일 1박) ──
        today = date.today()
        mon_offset = (7 - today.weekday()) % 7 or 7
        weekday_in = today + timedelta(days=mon_offset)
        weekday_out = weekday_in + timedelta(days=1)

        await page.goto(
            f"{url}?check_in={weekday_in}&check_out={weekday_out}&adults={MIN_GUESTS}",
            wait_until="domcontentloaded", timeout=60000,
        )
        await page.wait_for_timeout(2000)
        data["평일가격"] = await parse_price(page)

        # ── 주말 가격 (다음 주 금요일 1박) ──
        fri_offset = (4 - today.weekday()) % 7 or 7
        weekend_in = today + timedelta(days=fri_offset)
        weekend_out = weekend_in + timedelta(days=1)

        await page.goto(
            f"{url}?check_in={weekend_in}&check_out={weekend_out}&adults={MIN_GUESTS}",
            wait_until="domcontentloaded", timeout=60000,
        )
        await page.wait_for_timeout(2000)
        data["주말가격"] = await parse_price(page)

        # ── 달력 파싱 → 예약률 ──
        first_day, total_days, weekday_count, weekend_count = get_this_month_info()
        data["이번달 총일수"] = total_days
        data["이번달 평일일수"] = weekday_count
        data["이번달 주말일수"] = weekend_count

        await page.goto(url, wait_until="domcontentloaded", timeout=60000)
        await page.wait_for_timeout(2500)

        # 달력 섹션으로 스크롤
        cal_el = await page.query_selector(
            '[data-section-id="AVAILABILITY_CALENDAR_INLINE"], '
            '[data-testid="availability-calendar"], '
            '[data-testid="datepicker-controller"]'
        )
        if cal_el:
            await cal_el.scroll_into_view_if_needed()
            await page.wait_for_timeout(1000)

        # 이번 달 날짜 셀에서 blocked 여부 확인
        month_label = f"{first_day.month}월"
        all_tds = await page.query_selector_all("td[aria-label]")
        booked = 0
        found = 0
        for td in all_tds:
            label = (await td.get_attribute("aria-label")) or ""
            if month_label not in label:
                continue
            found += 1
            blocked = await td.get_attribute("data-is-day-blocked")
            aria_dis = await td.get_attribute("aria-disabled")
            cls = (await td.get_attribute("class")) or ""
            if blocked == "true" or aria_dis == "true" or "disabled" in cls:
                booked += 1

        if found > 0:
            data["이번달 예약일수"] = booked
            data["이번달 예약률"] = round(booked / total_days, 4)

        return data

    except Exception as e:
        print(f"      파싱 오류: {e}")
        return None


def _style_header(ws, headers, fill_color=AIRBNB_RED):
    """시트 헤더 행 스타일링"""
    fill = PatternFill("solid", fgColor=fill_color)
    ws.row_dimensions[1].height = 36
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.fill = fill
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = THIN_BORDER


def _style_data_row(ws, row_idx, col_count):
    """데이터 행 기본 스타일"""
    fill_color = "FFF5F5" if row_idx % 2 == 0 else "FFFFFF"
    fill = PatternFill("solid", fgColor=fill_color)
    ws.row_dimensions[row_idx].height = 18
    for ci in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=ci)
        cell.fill = fill
        cell.alignment = CENTER
        cell.border = THIN_BORDER
        cell.font = DATA_FONT


def _set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def save_to_excel(all_data: list, output_path: str):
    """3개 시트 엑셀 저장"""
    wb = Workbook()
    df = pd.DataFrame(all_data)

    # ═══════════════════════════════════════════════════
    # 시트 1: 지역 요약
    # ═══════════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "지역 요약"

    headers1 = [
        "지역", "수집 숙소수", "평균 최대인원", "평균 방수",
        "평균 평점", "평균 리뷰수",
        "평균 평일가격", "평균 주말가격",
        "평균 예약률", "최고 예약률", "최저 예약률",
        "추정 평균 월매출",
    ]
    _style_header(ws1, headers1)

    regions = df["지역"].unique()
    for ri, region in enumerate(regions, 2):
        rdf = df[df["지역"] == region]

        avg_weekday = rdf["평일가격"].mean() if rdf["평일가격"].notna().any() else None
        avg_weekend = rdf["주말가격"].mean() if rdf["주말가격"].notna().any() else None
        avg_rate = rdf["이번달 예약률"].mean() if rdf["이번달 예약률"].notna().any() else None

        # 추정 월매출 = (평일가격 x 평일일수 + 주말가격 x 주말일수) x 예약률
        _, total_days, wd_count, we_count = get_this_month_info()
        est_revenue = None
        if avg_weekday and avg_weekend and avg_rate:
            est_revenue = round(
                (avg_weekday * wd_count + avg_weekend * we_count) * avg_rate
            )

        row_vals = [
            region,
            len(rdf),
            round(rdf["최대인원"].mean(), 1) if rdf["최대인원"].notna().any() else None,
            round(rdf["방수"].mean(), 1) if rdf["방수"].notna().any() else None,
            round(rdf["평점"].mean(), 2) if rdf["평점"].notna().any() else None,
            round(rdf["리뷰수"].mean(), 0) if rdf["리뷰수"].notna().any() else None,
            round(avg_weekday) if avg_weekday else None,
            round(avg_weekend) if avg_weekend else None,
            avg_rate,
            rdf["이번달 예약률"].max() if rdf["이번달 예약률"].notna().any() else None,
            rdf["이번달 예약률"].min() if rdf["이번달 예약률"].notna().any() else None,
            est_revenue,
        ]
        for ci, val in enumerate(row_vals, 1):
            ws1.cell(row=ri, column=ci, value=val)

        _style_data_row(ws1, ri, len(headers1))

        # 가격 서식
        for ci in (7, 8, 12):
            ws1.cell(row=ri, column=ci).number_format = "#,##0"
        # 예약률 서식
        for ci in (9, 10, 11):
            ws1.cell(row=ri, column=ci).number_format = "0.0%"

    _set_col_widths(ws1, [10, 12, 12, 10, 10, 10, 14, 14, 12, 12, 12, 16])
    ws1.freeze_panes = "A2"

    # ═══════════════════════════════════════════════════
    # 시트 2: 지역 (핵심) — 숙소별 상세
    # ═══════════════════════════════════════════════════
    ws2 = wb.create_sheet("지역 (핵심)")

    headers2 = [
        "지역", "숙소명", "숙소 링크", "최대인원", "방수", "화장실수",
        "침대종류", "평점", "리뷰수", "평일가격", "주말가격",
        "이번달 예약일수", "이번달 총일수", "이번달 평일일수", "이번달 주말일수",
        "이번달 예약률", "검색일자",
    ]
    _style_header(ws2, headers2)

    for ri, d in enumerate(all_data, 2):
        for ci, h in enumerate(headers2, 1):
            val = d.get(h, "")
            ws2.cell(row=ri, column=ci, value=val)

        _style_data_row(ws2, ri, len(headers2))

        # 예약률 서식
        cell_rate = ws2.cell(row=ri, column=16)
        if isinstance(cell_rate.value, float):
            cell_rate.number_format = "0.0%"

        # 가격 서식
        for ci in (10, 11):
            cell = ws2.cell(row=ri, column=ci)
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0"

        # 링크 하이퍼링크
        cell_link = ws2.cell(row=ri, column=3)
        if cell_link.value and str(cell_link.value).startswith("http"):
            cell_link.hyperlink = cell_link.value
            cell_link.value = "바로가기"
            cell_link.font = LINK_FONT

    _set_col_widths(ws2, [10, 28, 10, 8, 6, 8, 22, 6, 8, 12, 12, 12, 10, 12, 12, 10, 12])
    ws2.freeze_panes = "A2"

    # ═══════════════════════════════════════════════════
    # 시트 3: 수익 — 추정 매출 분석
    # ═══════════════════════════════════════════════════
    ws3 = wb.create_sheet("수익")

    headers3 = [
        "지역", "숙소명", "숙소 링크",
        "평일가격", "주말가격",
        "이번달 예약률",
        "이번달 평일일수", "이번달 주말일수",
        "추정 평일매출", "추정 주말매출", "추정 월매출",
        "평점", "리뷰수",
    ]
    _style_header(ws3, headers3, fill_color="2E86AB")

    _, total_days, wd_count, we_count = get_this_month_info()

    for ri, d in enumerate(all_data, 2):
        weekday_p = d.get("평일가격")
        weekend_p = d.get("주말가격")
        rate = d.get("이번달 예약률")

        est_weekday_rev = None
        est_weekend_rev = None
        est_total_rev = None

        if weekday_p and rate:
            est_weekday_rev = round(weekday_p * wd_count * rate)
        if weekend_p and rate:
            est_weekend_rev = round(weekend_p * we_count * rate)
        if est_weekday_rev is not None and est_weekend_rev is not None:
            est_total_rev = est_weekday_rev + est_weekend_rev

        row_vals = [
            d.get("지역", ""),
            d.get("숙소명", ""),
            d.get("숙소 링크", ""),
            weekday_p,
            weekend_p,
            rate,
            wd_count,
            we_count,
            est_weekday_rev,
            est_weekend_rev,
            est_total_rev,
            d.get("평점"),
            d.get("리뷰수"),
        ]
        for ci, val in enumerate(row_vals, 1):
            ws3.cell(row=ri, column=ci, value=val)

        _style_data_row(ws3, ri, len(headers3))

        # 서식
        for ci in (4, 5, 9, 10, 11):
            cell = ws3.cell(row=ri, column=ci)
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0"

        cell_rate = ws3.cell(row=ri, column=6)
        if isinstance(cell_rate.value, float):
            cell_rate.number_format = "0.0%"

        # 링크 하이퍼링크
        cell_link = ws3.cell(row=ri, column=3)
        if cell_link.value and str(cell_link.value).startswith("http"):
            cell_link.hyperlink = cell_link.value
            cell_link.value = "바로가기"
            cell_link.font = LINK_FONT

        # 월매출 강조 (500만원 이상)
        cell_rev = ws3.cell(row=ri, column=11)
        if isinstance(cell_rev.value, (int, float)) and cell_rev.value >= 5_000_000:
            cell_rev.font = Font(bold=True, color="FF0000", name="Arial", size=9)

    _set_col_widths(ws3, [10, 28, 10, 12, 12, 10, 12, 12, 14, 14, 16, 6, 8])
    ws3.freeze_panes = "A2"

    wb.save(output_path)
    print(f"\n  엑셀 저장 완료 -> {output_path}")


async def main():
    print("=" * 52)
    print("  에어비앤비 숙소 크롤러  (최대인원 6명 이상 필터)")
    print("=" * 52)

    regions_input = input(
        "\n검색할 지역 입력 (쉼표로 구분)\n예: 건대입구, 성수, 홍대, 종로\n> "
    ).strip()
    regions = [r.strip() for r in regions_input.split(",") if r.strip()]

    if not regions:
        print("지역을 입력하지 않았습니다.")
        return

    output_file = input(
        "\n저장 파일명 (엔터 = airbnb_result.xlsx)\n> "
    ).strip() or "airbnb_result.xlsx"
    if not output_file.endswith(".xlsx"):
        output_file += ".xlsx"

    all_data = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=HEADLESS,
            args=[
                "--no-sandbox",
                "--disable-blink-features=AutomationControlled",
                "--disable-dev-shm-usage",
            ],
        )
        context = await browser.new_context(
            viewport={"width": 1280, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/125.0.0.0 Safari/537.36"
            ),
            locale="ko-KR",
            java_script_enabled=True,
        )
        # webdriver 감지 우회
        await context.add_init_script("""
            Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
        """)
        page = await context.new_page()

        for region in regions:
            print(f"\n{'─' * 40}")
            print(f"  지역: {region}")
            print(f"{'─' * 40}")

            links = await search_listings(page, region)
            region_collected = 0

            for i, link in enumerate(links):
                print(f"  [{i + 1}/{len(links)}] 수집 중...")
                detail = await get_listing_detail(page, link, region)
                if detail:
                    all_data.append(detail)
                    region_collected += 1
                    name = detail["숙소명"][:20] or "(이름 없음)"
                    price_str = (
                        f"{detail['평일가격']:,}원" if detail["평일가격"] else "-"
                    )
                    rate_str = (
                        f"{detail['이번달 예약률'] * 100:.1f}%"
                        if detail["이번달 예약률"]
                        else "-"
                    )
                    print(f"    > {name} | 평일:{price_str} | 예약률:{rate_str}")
                await asyncio.sleep(DELAY_BETWEEN)

            print(f"\n  -> '{region}' 완료: {region_collected}개 수집")

        await browser.close()

    if all_data:
        save_to_excel(all_data, output_file)

        df = pd.DataFrame(all_data)
        print("\n[지역별 수집 현황]")
        summary = df.groupby("지역").agg(
            숙소수=("숙소명", "count"),
            평균평일가=("평일가격", "mean"),
            평균예약률=("이번달 예약률", "mean"),
        )
        summary["평균평일가"] = summary["평균평일가"].map(
            lambda x: f"{x:,.0f}원" if pd.notna(x) else "-"
        )
        summary["평균예약률"] = summary["평균예약률"].map(
            lambda x: f"{x * 100:.1f}%" if pd.notna(x) else "-"
        )
        print(summary.to_string())
        print(f"\n  총 {len(all_data)}개 숙소 수집 완료 -> {output_file}")
    else:
        print("\n  수집된 데이터가 없습니다. 지역명이나 필터 조건을 확인해주세요.")


if __name__ == "__main__":
    asyncio.run(main())