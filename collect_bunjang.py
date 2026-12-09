"""번개장터 검색 결과를 data/listings.csv 열에 맞춰 모은다.

검색 API에서 제목, 가격, 등록 시각, 링크를 받고
진행 가이드 4.4의 규칙으로 캐릭터, 품목, 한정, 콜라보, 구성을 채운다.
가격유형은 호가다. 정가는 가이드에 근거가 있는 팝콘통과 딸기 다이후쿠 랏코만 넣는다.

사용 예:
    python collect_bunjang.py
    python collect_bunjang.py --keywords "치이카와 팝콘통" "한정선 랏코" "치이카와 키링"
    python collect_bunjang.py --keywords "치이카와 팝콘통" --dry-run --limit 5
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
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
LISTINGS_PATH = DATA_DIR / "listings.csv"
KEYWORDS_PATH = DATA_DIR / "keywords.csv"

COLUMNS = [
    "수집일",
    "출처",
    "검색키워드",
    "상품명",
    "가격",
    "가격유형",
    "정가",
    "캐릭터",
    "품목",
    "한정여부",
    "콜라보여부",
    "콜라보명",
    "미개봉여부",
    "구성",
    "등록일",
    "링크",
    "비고",
]

SEARCH_URL = "https://api.bunjang.co.kr/api/search/v8/web/search"
POLICY_KEY = "pw.product.keyword"
PAGE_SIZE = 60
MAX_PAGES = 15
KST = timezone(timedelta(hours=9))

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


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Referer": "https://m.bunjang.co.kr/",
    "Origin": "https://m.bunjang.co.kr",
    "Accept": "application/json",
}

# 치이카와·먼작귀는 작품명으로 거의 모든 제목에 붙는다.
# 둘 이상의 판정은 랏코, 하치와레, 우사기, 모몽가 사이에서만 한다.
SPECIFIC_CHARACTERS = (
    ("랏코", ("랏코",)),
    ("하치와레", ("하치와레", "가르마")),
    ("우사기", ("우사기",)),
    ("모몽가", ("모몽가",)),
)

# 앞에 있는 품목을 우선한다. '특전' 한 단어는 한정 표시로도 쓰이므로 품목 단어에서 뺀다.
CATEGORY_WORDS = (
    ("팝콘통", ("팝콘통", "팝콘 통", "버킷", "버켓")),
    ("키링", ("키링", "키홀더", "백참")),
    ("인형", ("마스코트", "인형", "봉제", "누이")),
    ("특전", ("풀백카", "비밀책", "아트카드", "피규어", "티켓", "포스터")),
)

RELEVANT_WORDS = (
    "치이카와",
    "하치와레",
    "우사기",
    "랏코",
    "모몽가",
    "먼작귀",
    "팝콘통",
    "특전",
)
BUY_WORDS = ("구해요", "구합니다", "삽니다", "매입", "구매합니다", "구매해요", "구함", "교환")
OTHER_MERCH_WORDS = (
    "티셔츠",
    "맨투맨",
    "후드",
    "의류",
    "과자",
    "쿠키",
    "만화책",
    "포토카드",
    "포카",
    "스티커",
    "아크릴",
    "파우치",
    "핸드메이드",
    "뜨개",
    "모자",
)
LIMITED_WORDS = ("한정", "선착순", "한국한정", "특전", "주차", "오리지널 티켓")
# 이 검색어는 제목에 검색어 단어가 모두 있을 때만 남긴다.
# 콩쿠리 검색이 쿠리만쥬처럼 다른 상품까지 같이 내기 때문이다.
STRICT_TITLE_KEYWORDS = {
    "호박 우사기",
    "움직이는 트리 우사기",
    "트리 우사기 마스코트",
    "콩쿠리 마스코트",
    "라이터 우사기 마스코트",
    "우사기 데카츠요",
}


COLLAB_BRANDS = (
    "CGV",
    "9090",
    "미니소",
    "유니클로",
    "스파오",
    "올리브영",
    "LG트윈스",
    "엘지트윈스",
    "에버랜드",
    "ANA",
)


def fetch_page(keyword: str, cursor: str | None) -> dict:
    params = {
        "q": keyword,
        "policyKey": POLICY_KEY,
        "size": PAGE_SIZE,
        "sort": "score",
    }
    if cursor:
        params["cursor"] = cursor
    url = SEARCH_URL + "?" + urllib.parse.urlencode(params)
    request = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(request, timeout=20, context=ssl_context()) as response:
        payload = json.loads(response.read().decode("utf-8"))
    return payload["data"]["responses"]["mainGrid"]["searchResponse"]


def registered_date(updated_before: str, updated_at: str, today: date) -> str:
    text = updated_before or ""
    if "방금" in text or "조금 전" in text:
        return today.isoformat()
    if re.search(r"(\d+)\s*(초|분|시간)\s*전", text):
        return today.isoformat()
    day_match = re.search(r"(\d+)\s*일\s*전", text)
    if day_match:
        return (today - timedelta(days=int(day_match.group(1)))).isoformat()
    if "어제" in text:
        return (today - timedelta(days=1)).isoformat()
    week_match = re.search(r"(\d+)\s*주\s*전", text)
    if week_match:
        return (today - timedelta(days=7 * int(week_match.group(1)))).isoformat()
    month_match = re.search(r"(\d+)\s*개?월\s*전", text)
    if month_match:
        return (today - timedelta(days=30 * int(month_match.group(1)))).isoformat()
    if not updated_at:
        return ""
    parsed = datetime.fromisoformat(updated_at.replace("Z", "+00:00")).astimezone(KST)
    return parsed.date().isoformat()


def code_character(title: str) -> str:
    found = [
        name
        for name, words in SPECIFIC_CHARACTERS
        if any(word in title for word in words)
    ]
    if len(found) >= 2:
        return "세트"
    if len(found) == 1:
        return found[0]
    if "치이카와" in title or "먼작귀" in title:
        return "치이카와"
    return ""


def categories_in_title(title: str) -> list[str]:
    found = []
    for category, words in CATEGORY_WORDS:
        if any(word in title for word in words):
            found.append(category)
    return found


def code_category(title: str, keyword_category: str) -> tuple[str, str]:
    found = categories_in_title(title)
    if keyword_category in found or not found:
        category = keyword_category
    else:
        category = found[0]
    note = ""
    if category != keyword_category:
        note = "키워드와 품목 불일치"
    elif not found:
        note = "제목에 품목 단어 없음"
    return category, note


def code_limited(title: str) -> str:
    return "1" if any(word in title for word in LIMITED_WORDS) else "0"


def code_collab(title: str) -> tuple[str, str]:
    folded = title.casefold()
    names = []
    for brand in COLLAB_BRANDS:
        if brand.casefold() not in folded:
            continue
        label = "LG트윈스" if brand in ("LG트윈스", "엘지트윈스") else brand
        if label not in names:
            names.append(label)
    if not names:
        return "0", ""
    return "1", ",".join(names)


def code_sealed(title: str) -> str:
    if any(word in title for word in ("미개봉", "미 개봉", "새상품", "새제품", "미사용")):
        return "1"
    if any(word in title for word in ("개봉", "사용감", "중고")):
        return "0"
    if "사용" in title:
        return "0"
    return ""


def code_composition(title: str) -> str:
    if "세트" in title or "일괄" in title:
        return "세트"
    for kind in ("종", "점"):
        match = re.search(rf"(\d+)\s*{kind}", title)
        if match and int(match.group(1)) >= 2:
            return "세트"
    return "단품"


# 이 단어가 있으면 딸기 다이후쿠 단품이 아니므로 27000을 넣지 않는다.
OTHER_RAKKO_WORDS = (
    "할로윈",
    "갸루",
    "파우치",
    "가마구치",
    "모자",
    "핸드메이드",
    "뜨개",
    "대천사",
    "호피",
    "돈키",
    "키링",
    "백참",
)


# CGV 팝콘통이 아닌 다른 팝콘통에는 29000을 넣지 않는다.
OTHER_POPCORN_WORDS = ("일본", "재팬", "japan", "파크", "상하이")


def code_retail(title: str, category: str, composition: str) -> tuple[str, str]:
    if category == "팝콘통" and composition != "단품":
        return "", "팝콘통 세트는 정가 비움"
    if category == "팝콘통":
        folded = title.casefold()
        if any(word in title or word in folded for word in OTHER_POPCORN_WORDS):
            return "", "CGV 팝콘통이 아니어서 정가 비움"
        return "29000", "정가는 CGV 팝콘통 공식가 29000"
    is_daifuku = "랏코" in title and ("딸기" in title or "다이후쿠" in title or "한정선" in title)
    other_line = any(word in title for word in OTHER_RAKKO_WORDS)
    if category == "인형" and composition == "단품" and is_daifuku and not other_line:
        return "27000", "정가는 딸기 다이후쿠 랏코 매장가 27000"
    if "트리" in title and "우사기" in title and "움직이는" in title:
        if composition != "단품":
            return "", "움직이는 트리 우사기 세트는 정가 비움"
        return "36500", "정가는 retail_prices 움직이는 트리 우사기 36500"
    if "트리" in title and "우사기" in title and "마스코트" in title and "움직이는" not in title:
        if composition != "단품":
            return "", "트리 우사기 마스코트 세트는 정가 비움"
        return "13500", "정가는 retail_prices 트리 우사기 마스코트 13500"
    folded = title.casefold()
    if "ana" in folded and "우사기" in title and "마스코트" in title:
        if composition != "단품" or any(word in title for word in ("누이", "ぬい", "일괄")):
            return "", "ANA 우사기 마스코트 단품이 아니어서 정가 비움"
        return "", "ANA 우사기 마스코트 공식가 2310엔. 원화 정가 미입력"
    return "", ""


def keyword_missing(title: str, keyword: str) -> bool:
    if keyword not in STRICT_TITLE_KEYWORDS:
        return False
    folded = title.casefold()
    if any(token.casefold() not in folded for token in keyword.split()):
        return True
    # 움직이는 트리와 마스코트는 다른 상품이다. 마스코트 검색에는 움직이는 글을 넣지 않는다.
    if keyword == "트리 우사기 마스코트" and "움직이는" in title:
        return True
    return False


def skip_reason(item: dict, title: str, keyword: str = "") -> str:
    if item.get("type") != "PRODUCT" or not item.get("pid"):
        return "상품 아님"
    if item.get("status") != "SELLING":
        return "판매 중 아님"
    if keyword and keyword_missing(title, keyword):
        return "검색어 불일치"
    if any(word in title for word in BUY_WORDS):
        return "구매 글"
    if "나눔" in title:
        return "나눔"
    if re.search(r"인형\s*[xX×]", title):
        return "품목 아님"
    price = item.get("price")
    try:
        price_value = int(price)
    except (TypeError, ValueError):
        return "가격 없음"
    if price_value < 1000:
        return "가격 1000원 미만"
    if not any(word in title for word in RELEVANT_WORDS):
        return "관련 단어 없음"
    found = categories_in_title(title)
    if not found and any(word in title for word in OTHER_MERCH_WORDS):
        return "품목 아님"
    return ""


def build_row(item: dict, keyword: str, keyword_category: str, today: date) -> dict:
    title = str(item.get("name") or "").strip()
    character = code_character(title)
    category, category_note = code_category(title, keyword_category)
    limited = code_limited(title)
    collab, collab_name = code_collab(title)
    sealed = code_sealed(title)
    composition = code_composition(title)
    retail, retail_note = code_retail(title, category, composition)
    notes = [note for note in (retail_note, category_note) if note]
    if "배송비 별도" in title or "배송별도" in title:
        notes.append("배송비 별도")
    if "수수료" in title:
        notes.append("수수료 포함 가격")
    if not character:
        notes.append("캐릭터 불명")
    return {
        "수집일": today.isoformat(),
        "출처": "번개장터",
        "검색키워드": keyword,
        "상품명": title,
        "가격": str(int(item["price"])),
        "가격유형": "호가",
        "정가": retail,
        "캐릭터": character,
        "품목": category,
        "한정여부": limited,
        "콜라보여부": collab,
        "콜라보명": collab_name,
        "미개봉여부": sealed,
        "구성": composition,
        "등록일": registered_date(
            str(item.get("updatedBefore") or ""),
            str(item.get("updatedAt") or ""),
            today,
        ),
        "링크": f"https://m.bunjang.co.kr/products/{item['pid']}",
        "비고": "; ".join(notes),
    }


def load_keywords(selected: list[str] | None) -> list[dict]:
    with KEYWORDS_PATH.open(encoding="utf-8-sig", newline="") as file:
        rows = list(csv.DictReader(file))
    if not selected:
        return rows
    by_name = {row["검색키워드"]: row for row in rows}
    found = [by_name[name] for name in selected if name in by_name]
    missing = [name for name in selected if name not in by_name]
    if missing:
        names = ", ".join(sorted(missing))
        raise SystemExit(f"keywords.csv에 없는 검색어: {names}")
    return found


def load_listings() -> list[dict]:
    if not LISTINGS_PATH.exists():
        return []
    with LISTINGS_PATH.open(encoding="utf-8-sig", newline="") as file:
        return [row for row in csv.DictReader(file) if any((value or "").strip() for value in row.values())]


def seen_keys(rows: list[dict]) -> set[tuple[str, str]]:
    keys = set()
    for row in rows:
        link = (row.get("링크") or "").strip()
        if link.startswith("http"):
            keys.add(("link", link.rstrip("/")))
        title = (row.get("상품명") or "").strip()
        price = (row.get("가격") or "").strip()
        keyword = (row.get("검색키워드") or "").strip()
        if title and price and keyword:
            keys.add(("item", f"{keyword}|{title}|{price}"))
    return keys


def append_rows(rows: list[dict]) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    new_file = not LISTINGS_PATH.exists() or LISTINGS_PATH.stat().st_size == 0
    if not new_file:
        text = LISTINGS_PATH.read_text(encoding="utf-8-sig")
        if text and not text.endswith("\n"):
            with LISTINGS_PATH.open("a", encoding="utf-8", newline="") as file:
                file.write("\n")
    mode = "w" if new_file else "a"
    encoding = "utf-8-sig" if new_file else "utf-8"
    with LISTINGS_PATH.open(mode, encoding=encoding, newline="") as file:
        writer = csv.DictWriter(file, fieldnames=COLUMNS)
        if new_file:
            writer.writeheader()
        writer.writerows(rows)
        file.flush()


def update_keyword_counts(listings: list[dict]) -> None:
    counts: dict[str, int] = {}
    for row in listings:
        link = (row.get("링크") or "").strip()
        title = (row.get("상품명") or "").strip()
        if not title or not link.startswith("http"):
            continue
        keyword = (row.get("검색키워드") or "").strip()
        counts[keyword] = counts.get(keyword, 0) + 1
    with KEYWORDS_PATH.open(encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)
        fieldnames = reader.fieldnames
        keyword_rows = list(reader)
    if not fieldnames:
        return
    for row in keyword_rows:
        row["수집건수"] = str(counts.get(row["검색키워드"], 0))
    with KEYWORDS_PATH.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(keyword_rows)


def collect_keyword(
    keyword: str,
    keyword_category: str,
    target: int,
    already: int,
    seen: set[tuple[str, str]],
    today: date,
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
    cursor = None
    for page in range(1, MAX_PAGES + 1):
        if len(kept) >= need:
            break
        try:
            search = fetch_page(keyword, cursor)
        except urllib.error.HTTPError as error:
            detail = error.read().decode("utf-8", "replace")
            print(f"{keyword}: 검색 요청 실패 ({error.code}) {detail[:200]}", file=sys.stderr)
            break
        except urllib.error.URLError as error:
            print(f"{keyword}: 검색 요청 실패 ({error.reason})", file=sys.stderr)
            break

        products = [
            item
            for item in search.get("data") or []
            if item.get("type") == "PRODUCT" and item.get("pid")
        ]
        if not products:
            print(f"{keyword}: {page}페이지에 매물이 없어 멈춥니다.", file=sys.stderr)
            break

        kept_on_page = 0
        excluded_on_page = 0
        for item in products:
            if len(kept) >= need:
                break
            title = str(item.get("name") or "").strip()
            reason = skip_reason(item, title, keyword)
            if reason:
                skipped[reason] = skipped.get(reason, 0) + 1
                excluded_on_page += 1
                continue
            row = build_row(item, keyword, keyword_category, today)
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
        if kept_on_page == 0 and excluded_on_page == len(products):
            print(f"{keyword}: 한 페이지가 전부 제외 조건이라 멈춥니다.", file=sys.stderr)
            break

        cursor = search.get("cursor") or search.get("nextCursor")
        if not cursor:
            break
        time.sleep(0.4)

    skip_text = ", ".join(f"{name} {count}" for name, count in sorted(skipped.items()))
    print(
        f"{keyword}: 추가 {len(kept)}건" + (f" / 제외 {skip_text}" if skip_text else ""),
        file=sys.stderr,
    )
    return kept


def main() -> None:
    parser = argparse.ArgumentParser(description="번개장터 매물을 listings.csv에 수집합니다.")
    parser.add_argument(
        "--keywords",
        nargs="*",
        help="수집할 검색어. 생략하면 keywords.csv 전체를 사용합니다.",
    )
    parser.add_argument("--limit", type=int, help="키워드마다 이번에 추가할 최대 건수")
    parser.add_argument("--dry-run", action="store_true", help="파일을 쓰지 않고 결과만 출력합니다.")
    args = parser.parse_args()

    keywords = load_keywords(args.keywords)
    listings = load_listings()
    seen = seen_keys(listings)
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
            args.limit,
        )
        if args.dry_run:
            added.extend(collected)
            continue
        if collected:
            append_rows(collected)
            listings.extend(collected)
            update_keyword_counts(listings)
            added.extend(collected)

    if args.dry_run:
        writer = csv.DictWriter(sys.stdout, fieldnames=COLUMNS)
        writer.writeheader()
        writer.writerows(added)
        print(f"\n미리보기 {len(added)}건. 파일은 수정하지 않았습니다.", file=sys.stderr)
        return

    print(f"저장 {len(added)}건 -> {LISTINGS_PATH}", file=sys.stderr)


if __name__ == "__main__":
    main()
