"""
에어비앤비 숙소 크롤러 (Playwright 기반)
=========================================
사용법:
  1. pip install playwright openpyxl pandas
  2. playwright install chromium
  3. python airbnb_crawler.py

실행 → 지역명 입력 → 크롤링 → 엑셀 저장 (2개 시트)
  - 시트1: 지역 요약
  - 시트2: 지역 (핵심)
"""

import asyncio
import sys
import re
import json
import calendar
from datetime import datetime, date, timedelta
from playwright.async_api import async_playwright
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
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


async def search_with_prices(page, region: str, checkin=None, checkout=None,
                             max_results=None):
    """검색 페이지 → 카드에서 room_id + 가격 추출
    max_results: 수집 상한 (기본 MAX_PER_REGION)
    """
    limit = max_results or MAX_PER_REGION
    url = (
        f"https://www.airbnb.co.kr/s/{region}/homes"
        f"?adults={MIN_GUESTS}"
        f"&room_types[]=Entire+home%2Fapt"
    )
    if checkin and checkout:
        url += f"&checkin={checkin}&checkout={checkout}"

    print(f"    검색 중...")
    await page.goto(url, wait_until="domcontentloaded", timeout=90000)
    await page.wait_for_timeout(5000)

    results = []
    seen = set()

    for _ in range(8):  # 최대 8페이지
        cards = await page.query_selector_all('[itemprop="itemListElement"]')
        for card in cards:
            link_el = await card.query_selector('a[href*="/rooms/"]')
            if not link_el:
                continue
            href = await link_el.get_attribute("href") or ""
            m = re.search(r'/rooms/(\d+)', href)
            if not m or m.group(1) in seen:
                continue

            room_id = m.group(1)
            seen.add(room_id)

            # 카드 텍스트에서 가격 추출
            card_text = await card.inner_text()
            price_m = re.search(r'₩([\d,]+)', card_text)
            price = None
            if price_m:
                val = int(price_m.group(1).replace(',', ''))
                if 10000 <= val <= 5000000:
                    price = val

            results.append({
                "room_id": room_id,
                "url": f"https://www.airbnb.co.kr/rooms/{room_id}",
                "price": price,
            })

            if len(results) >= limit:
                break

        if len(results) >= limit:
            break

        # 다음 페이지 버튼
        next_btn = await page.query_selector('a[aria-label="다음"], a[aria-label="Next"]')
        if not next_btn:
            break
        await next_btn.click()
        await page.wait_for_timeout(3000)

    print(f"    -> {len(results)}개 링크 수집 완료")
    return results


async def get_listing_detail(page, url: str, region: str):
    """상세 페이지 → JSON metadata + body text + Calendar API"""
    calendar_data = {}

    async def on_response(response):
        if "PdpAvailabilityCalendar" in response.url:
            try:
                body = await response.json()
                calendar_data["response"] = body
            except:
                pass

    page.on("response", on_response)

    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=60000)
        await page.wait_for_timeout(3000)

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

        # ── JSON metadata: rating, reviews, capacity ──
        el = await page.query_selector('#data-deferred-state-0')
        if el:
            try:
                jdata = json.loads(await el.inner_text())
                logging_data = (
                    jdata["niobeClientData"][0][1]["data"]
                    ["presentation"]["stayProductDetailPage"]
                    ["sections"]["metadata"]["loggingContext"]
                    ["eventDataLogging"]
                )
                data["최대인원"] = logging_data.get("personCapacity")
                data["평점"] = logging_data.get("guestSatisfactionOverall")
                data["리뷰수"] = logging_data.get("visibleReviewCount")
            except:
                pass

        # ── body text: 방/욕실/침대 ──
        page_text = await page.inner_text("body")

        r_m = re.search(r'침실\s*(\d+)\s*개', page_text)
        b_m = re.search(r'욕실\s*(\d+(?:\.\d+)?)\s*개', page_text)
        bed_m = re.search(r'침대\s*(\d+)\s*개', page_text)

        if r_m:
            data["방수"] = int(r_m.group(1))
        if b_m:
            data["화장실수"] = float(b_m.group(1))
        if bed_m:
            data["침대종류"] = f"침대 {bed_m.group(1)}개"

        # 최대인원 fallback (JSON 실패시 body text에서 추출)
        if data["최대인원"] is None:
            g_m = re.search(r'(?:최대\s*)?(?:인원\s*)?(\d+)\s*명', page_text)
            if g_m:
                data["최대인원"] = int(g_m.group(1))

        # 최대인원 필터
        if data["최대인원"] is not None and data["최대인원"] < MIN_GUESTS:
            print(f"      최대인원 {data['최대인원']}명 -> 스킵")
            page.remove_listener("response", on_response)
            return None

        # ── 달력 스크롤 → Calendar API 트리거 ──
        for cs in [
            '[data-section-id="AVAILABILITY_CALENDAR_INLINE"]',
            '[data-plugin-in-point-id="AVAILABILITY_CALENDAR_INLINE"]',
        ]:
            cal_el = await page.query_selector(cs)
            if cal_el:
                await cal_el.scroll_into_view_if_needed()
                await page.wait_for_timeout(2500)
                break

        # ── Calendar API → 예약률 ──
        first_day, total_days, weekday_count, weekend_count = get_this_month_info()
        data["이번달 총일수"] = total_days
        data["이번달 평일일수"] = weekday_count
        data["이번달 주말일수"] = weekend_count

        if calendar_data.get("response"):
            try:
                months = (
                    calendar_data["response"]["data"]["merlin"]
                    ["pdpAvailabilityCalendar"]["calendarMonths"]
                )
                for month_data in months:
                    if (month_data["month"] == first_day.month
                            and month_data["year"] == first_day.year):
                        days = month_data["days"]
                        booked = sum(1 for d in days if not d["available"])
                        data["이번달 예약일수"] = booked
                        data["이번달 예약률"] = round(booked / total_days, 4)
                        break
            except:
                pass

        page.remove_listener("response", on_response)
        return data

    except Exception as e:
        print(f"      파싱 오류: {e}")
        try:
            page.remove_listener("response", on_response)
        except:
            pass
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
    """2개 시트 엑셀 저장"""
    wb = Workbook()
    df = pd.DataFrame(all_data)

    # 숫자 컬럼 타입 보정
    for col in ["최대인원", "방수", "화장실수", "평점", "리뷰수",
                "평일가격", "주말가격", "이번달 예약일수", "이번달 예약률"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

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
        eff_weekend = avg_weekend or avg_weekday  # 주말가격 없으면 평일가격 대체
        if avg_weekday and eff_weekend and avg_rate:
            est_revenue = round(
                (avg_weekday * wd_count + eff_weekend * we_count) * avg_rate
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
        "이번달 예약률", "추정 월수익", "검색일자",
    ]
    _style_header(ws2, headers2)

    _, total_days, wd_count, we_count = get_this_month_info()

    for ri, d in enumerate(all_data, 2):
        # 추정 월수익 계산 (주말가격 없으면 평일가격으로 대체)
        weekday_p = d.get("평일가격")
        weekend_p = d.get("주말가격") or weekday_p
        rate = d.get("이번달 예약률")
        est_revenue = None
        if weekday_p and weekend_p and rate:
            est_revenue = round(
                (weekday_p * wd_count + weekend_p * we_count) * rate
            )
        d["추정 월수익"] = est_revenue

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

        # 추정 월수익 서식
        cell_rev = ws2.cell(row=ri, column=17)
        if isinstance(cell_rev.value, (int, float)):
            cell_rev.number_format = "#,##0"
            if cell_rev.value >= 5_000_000:
                cell_rev.font = Font(bold=True, color="FF0000", name="Arial", size=9)

        # 링크 하이퍼링크
        cell_link = ws2.cell(row=ri, column=3)
        if cell_link.value and str(cell_link.value).startswith("http"):
            cell_link.hyperlink = cell_link.value
            cell_link.value = "바로가기"
            cell_link.font = LINK_FONT

    _set_col_widths(ws2, [10, 28, 10, 8, 6, 8, 22, 6, 8, 12, 12, 12, 10, 12, 12, 10, 14, 12])
    ws2.freeze_panes = "A2"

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

    # 평일/주말 날짜 계산
    today = date.today()
    mon_offset = (7 - today.weekday()) % 7 or 7
    weekday_in = today + timedelta(days=mon_offset)
    weekday_out = weekday_in + timedelta(days=1)
    fri_offset = (4 - today.weekday()) % 7 or 7
    weekend_in = today + timedelta(days=fri_offset)
    weekend_out = weekend_in + timedelta(days=1)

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

            # 1단계: 평일 검색 → room_id + 평일가격
            print(f"\n  [1/3] 평일 가격 수집 (체크인: {weekday_in})")
            weekday_results = await search_with_prices(
                page, region, weekday_in, weekday_out
            )

            # 2단계: 주말 검색 → room_id + 주말가격 (많이 수집해서 매칭률 UP)
            print(f"\n  [2/3] 주말 가격 수집 (체크인: {weekend_in})")
            weekend_results = await search_with_prices(
                page, region, weekend_in, weekend_out, max_results=100
            )
            weekend_prices = {r["room_id"]: r["price"] for r in weekend_results}

            # 3단계: 상세 페이지 (평일 결과 기준)
            print(f"\n  [3/3] 상세 정보 수집 ({len(weekday_results)}개)")
            region_collected = 0

            for i, item in enumerate(weekday_results):
                print(f"  [{i + 1}/{len(weekday_results)}] 수집 중...")
                detail = await get_listing_detail(page, item["url"], region)
                if detail:
                    detail["평일가격"] = item["price"]
                    detail["주말가격"] = weekend_prices.get(item["room_id"])
                    all_data.append(detail)
                    region_collected += 1
                    name = detail["숙소명"][:20] or "(이름 없음)"
                    price_str = (
                        f"{item['price']:,}원" if item["price"] else "-"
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
