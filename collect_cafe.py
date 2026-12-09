"""네이버 카페 판매합니다 검색 결과를 data/listings.csv 열에 맞춰 모은다.

먼작귀 거래소의 판매 목록은 카페 가입 없이 읽을 수 있다.
제목 검색과 판매중 필터로 상품명, 호가, 등록일, 링크를 받고
번개장터 수집기와 같은 규칙으로 캐릭터, 품목, 한정, 콜라보, 구성을 채운다.
정가는 data/retail_prices.csv의 상품군에 맞을 때만 넣는다.

사용 예:
    python collect_cafe.py
    python collect_cafe.py --keywords "ANA 우사기 마스코트" --limit 1 --dry-run
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date
from pathlib import Path

import collect_bunjang as rules

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
RETAIL_PATH = DATA_DIR / "retail_prices.csv"

CAFE_ID = 31070458
MENU_ID = 14
SEARCH_URL = f"https://apis.cafe.naver.com/search/v2/cafes/{CAFE_ID}/search/articles"
PAGE_SIZE = 15
MAX_PAGES = 20
SOURCE = "네이버카페"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json",
    "Referer": f"https://cafe.naver.com/f-e/cafes/{CAFE_ID}/menus/{MENU_ID}",
    "x-cafe-product": "pc",
}


def ssl_context() -> ssl.SSLContext:
    candidates = [os.environ.get("SSL_CERT_FILE"), "/etc/ssl/cert.pem"]
    try:
        import certifi

        candidates.insert(0, certifi.where())
    except ImportError:
        pass
    for path in candidates:
        if path and os.path.exists(path):
            return ssl.create_default_context(cafile=path)
    return ssl.create_default_context()


def fetch_page(keyword: str, page: int) -> dict:
    params = {
        "query": keyword,
        "perPage": PAGE_SIZE,
        "page": page,
        "filterBy": "ON_SALE",
        "menuId": MENU_ID,
        "searchBy": 1,
        "views": "MEMBER_LEVEL,COUNT,SALE_INFO,CAFE_MENU",
    }
    url = SEARCH_URL + "?" + urllib.parse.urlencode(params)
    request = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(request, timeout=20, context=ssl_context()) as response:
        payload = json.loads(response.read().decode("utf-8"))
    return payload["result"]


def clean_title(subject: str) -> str:
    text = re.sub(r"<[^>]+>", "", subject or "")
    return re.sub(r"\s+", " ", text).strip()


def asking_price(item: dict) -> int | None:
    sale = item.get("productSale") or {}
    raw = sale.get("cost")
    if raw is None:
        raw = item.get("cost")
    if raw is None:
        return None
    text = str(raw).replace(",", "").strip()
    try:
        return int(float(text))
    except ValueError:
        return None


def registered_date(add_date: str) -> str:
    text = (add_date or "").strip()
    if len(text) >= 10 and text[4] == "-" and text[7] == "-":
        return text[:10]
    return ""


def load_retail_prices() -> dict[str, str]:
    with RETAIL_PATH.open(encoding="utf-8-sig", newline="") as file:
        return {
            row["상품군"].strip(): row["정가"].strip()
            for row in csv.DictReader(file)
            if (row.get("상품군") or "").strip() and (row.get("정가") or "").strip()
        }


def set_count(title: str) -> int | None:
    for kind in ("종", "점", "개"):
        match = re.search(rf"(\d+)\s*{kind}", title)
        if match and int(match.group(1)) >= 2:
            return int(match.group(1))
    return None


def retail_for(title: str, category: str, composition: str, prices: dict[str, str]) -> tuple[str, str]:
    folded = title.casefold()
    if category == "팝콘통" or (
        "랏코" in title and ("딸기" in title or "다이후쿠" in title or "한정선" in title)
    ):
        return rules.code_retail(title, category, composition)

    if "풀백카" in title and category == "특전":
        if composition == "단품":
            price = prices["풀백카 특전 단품"]
            return price, f"특전 획득비용=관람료 {price}"
        count = set_count(title)
        if count == 2:
            return prices["풀백카 같은 품목 2개"], "같은 품목 2개"
        if count == 3:
            return prices["풀백카 같은 품목 3개"], "같은 품목 3개"
        return "", "풀백카 세트 개수를 제목에서 정하지 못해 정가 비움"

    if "한복" in title and category == "인형" and composition == "단품":
        price = prices["한복 마스코트"]
        return price, f"정가는 retail_prices 한복 마스코트 {price}"

    if "9090" in title and category == "키링" and composition == "단품":
        price = prices["9090 콜라보 키링"]
        return price, f"정가는 retail_prices 9090 콜라보 키링 {price}"

    if "ana" in folded and "우사기" in title and "마스코트" in title:
        if composition != "단품" or any(word in title for word in ("누이", "ぬい", "일괄")):
            return "", "ANA 우사기 마스코트 단품이 아니어서 정가 비움"
        price = prices["ANA 우사기 마스코트"]
        return price, f"정가는 retail_prices ANA 우사기 마스코트 {price}"

    return "", ""


def skip_reason(title: str, price: int | None, on_sale: bool) -> str:
    if not on_sale:
        return "판매 중 아님"
    if any(word in title for word in rules.BUY_WORDS):
        return "구매 글"
    if "나눔" in title:
        return "나눔"
    if re.search(r"인형\s*[xX×]", title):
        return "품목 아님"
    if price is None:
        return "가격 없음"
    if price < 1000:
        return "가격 1000원 미만"
    if not any(word in title for word in rules.RELEVANT_WORDS):
        return "관련 단어 없음"
    found = rules.categories_in_title(title)
    if not found and any(word in title for word in rules.OTHER_MERCH_WORDS):
        return "품목 아님"
    return ""


def build_row(
    item: dict,
    keyword: str,
    keyword_category: str,
    today: date,
    prices: dict[str, str],
) -> dict:
    title = clean_title(str(item.get("subject") or ""))
    character = rules.code_character(title)
    category, category_note = rules.code_category(title, keyword_category)
    limited = rules.code_limited(title)
    collab, collab_name = rules.code_collab(title)
    sealed = rules.code_sealed(title)
    composition = rules.code_composition(title)
    retail, retail_note = retail_for(title, category, composition, prices)
    notes = [note for note in (retail_note, category_note) if note]
    if "배송비 별도" in title or "배송별도" in title:
        notes.append("배송비 별도")
    if "수수료" in title:
        notes.append("수수료 포함 가격")
    if not character:
        notes.append("캐릭터 불명")
    article_id = item["articleId"]
    return {
        "수집일": today.isoformat(),
        "출처": SOURCE,
        "검색키워드": keyword,
        "상품명": title,
        "가격": str(asking_price(item)),
        "가격유형": "호가",
        "정가": retail,
        "캐릭터": character,
        "품목": category,
        "한정여부": limited,
        "콜라보여부": collab,
        "콜라보명": collab_name,
        "미개봉여부": sealed,
        "구성": composition,
        "등록일": registered_date(str(item.get("addDate") or "")),
        "링크": (
            f"https://cafe.naver.com/f-e/cafes/{CAFE_ID}/articles/{article_id}"
            f"?menuid={MENU_ID}"
        ),
        "비고": "; ".join(notes),
    }


def collect_keyword(
    keyword: str,
    keyword_category: str,
    target: int,
    already: int,
    seen: set[tuple[str, str]],
    today: date,
    prices: dict[str, str],
    limit: int | None,
) -> list[dict]:
    need = target - already
    if limit is not None:
        need = min(need, limit)
    if need <= 0:
        print(f"{keyword}: 목표 {target}건을 이미 채웠습니다.", file=sys.stderr)
        return []

    kept: list[dict] = []
    skipped: dict[str, int] = {}
    for page in range(1, MAX_PAGES + 1):
        if len(kept) >= need:
            break
        try:
            result = fetch_page(keyword, page)
        except urllib.error.HTTPError as error:
            detail = error.read().decode("utf-8", "replace")
            print(f"{keyword}: 검색 요청 실패 ({error.code}) {detail[:200]}", file=sys.stderr)
            break
        except urllib.error.URLError as error:
            print(f"{keyword}: 검색 요청 실패 ({error.reason})", file=sys.stderr)
            break

        articles = [
            entry.get("item") or {}
            for entry in result.get("articleList") or []
            if (entry.get("item") or {}).get("articleId")
        ]
        if not articles:
            print(f"{keyword}: {page}페이지에 매물이 없어 멈춥니다.", file=sys.stderr)
            break

        kept_on_page = 0
        excluded_on_page = 0
        for item in articles:
            if len(kept) >= need:
                break
            title = clean_title(str(item.get("subject") or ""))
            sale = item.get("productSale") or {}
            on_sale = sale.get("saleStatus") == "SALE" or bool(item.get("onSale"))
            price = asking_price(item)
            reason = skip_reason(title, price, on_sale)
            if reason:
                skipped[reason] = skipped.get(reason, 0) + 1
                excluded_on_page += 1
                continue
            row = build_row(item, keyword, keyword_category, today, prices)
            link_key = ("link", row["링크"].rstrip("/"))
            item_key = ("item", f"{keyword}|{row['상품명']}|{row['가격']}")
            if link_key in seen or item_key in seen:
                skipped["중복"] = skipped.get("중복", 0) + 1
                continue
            seen.add(link_key)
            seen.add(item_key)
            kept.append(row)
            kept_on_page += 1

        print(
            f"{keyword}: {page}페이지에서 {kept_on_page}건 채택, 누적 {already + len(kept)}/{target}",
            file=sys.stderr,
        )
        if kept_on_page == 0 and excluded_on_page == len(articles):
            print(f"{keyword}: 한 페이지가 전부 제외 조건이라 멈춥니다.", file=sys.stderr)
            break
        page_info = result.get("pageInfo") or {}
        if not page_info.get("visibleNextButton"):
            break
        time.sleep(0.4)

    skip_text = ", ".join(f"{name} {count}" for name, count in sorted(skipped.items()))
    print(
        f"{keyword}: 추가 {len(kept)}건" + (f" / 제외 {skip_text}" if skip_text else ""),
        file=sys.stderr,
    )
    return kept


def main() -> None:
    parser = argparse.ArgumentParser(description="네이버 카페 판매글을 listings.csv에 수집합니다.")
    parser.add_argument(
        "--keywords",
        nargs="*",
        help="수집할 검색어. 생략하면 keywords.csv 전체를 사용합니다.",
    )
    parser.add_argument("--limit", type=int, help="키워드마다 이번에 추가할 최대 건수")
    parser.add_argument("--dry-run", action="store_true", help="파일을 쓰지 않고 결과만 출력합니다.")
    args = parser.parse_args()

    keywords = rules.load_keywords(args.keywords)
    listings = rules.load_listings()
    seen = rules.seen_keys(listings)
    prices = load_retail_prices()
    today = date.today()
    added: list[dict] = []

    for row in keywords:
        keyword = row["검색키워드"].strip()
        category = row["품목"].strip()
        target = int(row["목표건수"])
        already = sum(
            1
            for item in listings
            if (item.get("검색키워드") or "").strip() == keyword
            and (item.get("링크") or "").startswith("http")
            and (item.get("상품명") or "").strip()
        )
        collected = collect_keyword(
            keyword,
            category,
            target,
            already,
            seen,
            today,
            prices,
            args.limit,
        )
        if args.dry_run:
            added.extend(collected)
            continue
        if collected:
            rules.append_rows(collected)
            listings.extend(collected)
            rules.update_keyword_counts(listings)
            added.extend(collected)

    if args.dry_run:
        writer = csv.DictWriter(sys.stdout, fieldnames=rules.COLUMNS)
        writer.writeheader()
        writer.writerows(added)
        print(f"\n미리보기 {len(added)}건. 파일은 수정하지 않았습니다.", file=sys.stderr)
        return

    print(f"저장 {len(added)}건 -> {rules.LISTINGS_PATH}", file=sys.stderr)


if __name__ == "__main__":
    main()
