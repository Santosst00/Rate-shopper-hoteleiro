from __future__ import annotations

import re
import unicodedata
from dataclasses import asdict, dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import parse_qs, urlencode, urlparse, urlunparse

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import Page, TimeoutError as PlaywrightTimeoutError, sync_playwright
from rapidfuzz import fuzz


TEXT_NOT_FOUND = "NAO ENCONTRADO"
TEXT_NO_MATCH = "SEM MATCH"
TEXT_NO_RATE = "SEM TARIFA"
TEXT_NO_RATING = "SEM AVALIACAO"
TEXT_NO_DATA = "-"
TEXT_NO_URL = "-"
TEXT_MATCHED = "SIM"
TEXT_NOT_MATCHED = "NAO"
PRICE_SOURCE_SEARCH_CARD = "Preco do card na busca com ocupacao aplicada"
PRICE_SOURCE_HOTEL_PAGE = "Preco da pagina do hotel"

MIN_ACCEPTED_SCORE = 72
HIGH_CONFIDENCE_SCORE = 88
MAX_CARDS = 80
SEARCH_WAIT_MS = 2500
BETWEEN_REQUESTS_MS = 1000
DETAIL_WAIT_MS = 2500
PRICE_CURRENCY_MARKERS = ("R$", "BRL", "US$", "EUR", "€")
MIN_DETAIL_PRICE_RATIO = 0.75
MAX_DETAIL_PRICE_RATIO = 1.5

GENERIC_WORDS = {
    "hotel",
    "apart",
    "apartamento",
    "apartments",
    "beach",
    "by",
    "collection",
    "da",
    "de",
    "del",
    "do",
    "elite",
    "executive",
    "express",
    "flat",
    "hostel",
    "hotelaria",
    "hotels",
    "inn",
    "ltda",
    "ponta",
    "praia",
    "premium",
    "residence",
    "residencial",
    "resort",
    "sa",
    "spa",
    "suite",
    "suites",
    "the",
    "worldhotels",
}

RAW_EXPORT_COLUMNS = [
    "date",
    "date_label",
    "destination",
    "adults",
    "children",
    "children_ages",
    "rooms",
    "tariff_rule",
    "include_taxes",
    "price_source",
    "hotel_role",
    "searched_hotel",
    "search_term",
    "search_attempts",
    "found_hotel_name",
    "price_text",
    "price_value",
    "rating_text",
    "hotel_url",
    "status_code",
    "matched",
    "match_score",
]


@dataclass
class ScrapedHotel:
    date: str
    date_label: str
    destination: str
    adults: int
    children: int
    children_ages: str
    rooms: int
    tariff_rule: str
    include_taxes: str
    price_source: str
    hotel_role: str
    searched_hotel: str
    search_term: str
    search_attempts: int
    found_hotel_name: str
    price_text: str
    price_value: float | None
    rating_text: str
    hotel_url: str
    status_code: str
    matched: bool
    match_score: int


def strip_accents(text: str) -> str:
    return "".join(
        char
        for char in unicodedata.normalize("NFD", text)
        if unicodedata.category(char) != "Mn"
    )


def normalize_text(value: str | None) -> str:
    if not value:
        return ""

    cleaned = strip_accents(value.lower().strip())
    cleaned = re.sub(r"[^a-z0-9\s]", " ", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def tokenize(value: str | None, *, remove_generic: bool) -> list[str]:
    tokens = normalize_text(value).split()
    if not remove_generic:
        return [token for token in tokens if len(token) > 1]

    filtered = [token for token in tokens if len(token) > 1 and token not in GENERIC_WORDS]
    return filtered or [token for token in tokens if len(token) > 1]


def simplify_hotel_name(value: str | None) -> str:
    return " ".join(tokenize(value, remove_generic=True))


def unique_preserve_order(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    ordered: list[str] = []

    for value in values:
        normalized = normalize_text(value)
        if not normalized or normalized in seen:
            continue
        seen.add(normalized)
        ordered.append(value.strip())

    return ordered


def format_date_label(date_str: str) -> str:
    return datetime.strptime(date_str, "%Y-%m-%d").strftime("%d/%m/%Y")


def daterange(start_date: str, num_days: int) -> list[str]:
    start = datetime.strptime(start_date, "%Y-%m-%d")
    return [(start + timedelta(days=offset)).strftime("%Y-%m-%d") for offset in range(num_days)]


def next_day(date_str: str) -> str:
    date_value = datetime.strptime(date_str, "%Y-%m-%d")
    return (date_value + timedelta(days=1)).strftime("%Y-%m-%d")


def build_search_terms(hotel_name: str, destination: str) -> list[str]:
    simplified_name = simplify_hotel_name(hotel_name)
    variants = [
        f"{hotel_name} {destination}".strip(),
        hotel_name.strip(),
    ]

    if simplified_name and normalize_text(simplified_name) != normalize_text(hotel_name):
        variants.append(f"{simplified_name} {destination}".strip())
        variants.append(simplified_name)

    return unique_preserve_order(variants)


def normalize_children_ages(children: int, children_ages: Iterable[int] | None) -> list[int]:
    if children <= 0:
        return []

    normalized = [int(age) for age in (children_ages or [])][:children]
    if len(normalized) != children:
        raise ValueError("A quantidade de idades das criancas deve ser igual ao numero de criancas.")

    return normalized


def format_children_ages(children_ages: Iterable[int] | None) -> str:
    ages = [str(int(age)) for age in (children_ages or [])]
    return ", ".join(ages) if ages else TEXT_NO_DATA


def build_include_taxes_label(include_taxes: bool) -> str:
    return "SIM" if include_taxes else "NAO"


def build_search_url(
    search_text: str,
    checkin: str,
    checkout: str,
    adults: int = 2,
    children: int = 0,
    children_ages: Iterable[int] | None = None,
    rooms: int = 1,
) -> str:
    normalized_children_ages = normalize_children_ages(children, children_ages)
    params = {
        "ss": search_text,
        "checkin": checkin,
        "checkout": checkout,
        "group_adults": adults,
        "no_rooms": rooms,
        "group_children": children,
    }
    if normalized_children_ages:
        params["age"] = normalized_children_ages

    return f"https://www.booking.com/searchresults.pt-br.html?{urlencode(params, doseq=True)}"


def build_hotel_detail_url(
    hotel_url: str,
    checkin: str,
    checkout: str,
    adults: int,
    children: int,
    children_ages: Iterable[int] | None,
    rooms: int,
) -> str:
    if not hotel_url or hotel_url == TEXT_NO_URL:
        return TEXT_NO_URL

    if hotel_url.startswith("/"):
        hotel_url = f"https://www.booking.com{hotel_url}"

    normalized_children_ages = normalize_children_ages(children, children_ages)
    parsed = urlparse(hotel_url)
    query = parse_qs(parsed.query, keep_blank_values=True)

    query["checkin"] = [checkin]
    query["checkout"] = [checkout]
    query["group_adults"] = [str(adults)]
    query["group_children"] = [str(children)]
    query["no_rooms"] = [str(rooms)]

    if normalized_children_ages:
        query["age"] = [str(age) for age in normalized_children_ages]
    else:
        query.pop("age", None)

    return urlunparse(parsed._replace(query=urlencode(query, doseq=True)))


def safe_text(locator, default: str, timeout: int = 1200) -> str:
    try:
        text = locator.first.inner_text(timeout=timeout).strip()
        return text or default
    except Exception:
        return default


def safe_attr(locator, attr: str, default: str, timeout: int = 1200) -> str:
    try:
        value = locator.first.get_attribute(attr, timeout=timeout)
        value = (value or "").strip()
        return value or default
    except Exception:
        return default


def has_currency_marker(text: str | None) -> bool:
    if not text:
        return False

    upper_text = str(text).upper()
    return any(marker in upper_text for marker in PRICE_CURRENCY_MARKERS)


def extract_monetary_text(text: str | None) -> str | None:
    if not text or not has_currency_marker(text):
        return None

    normalized_text = str(text).replace("\xa0", " ").strip()
    patterns = (
        r"((?:R\$|US\$|BRL|EUR|€)\s*\d{1,3}(?:\.\d{3})*(?:,\d{2})?)",
        r"((?:R\$|US\$|BRL|EUR|€)\s*\d+(?:,\d{2})?)",
    )

    for pattern in patterns:
        match = re.search(pattern, normalized_text, re.IGNORECASE)
        if match:
            return match.group(1).strip()

    return None


def parse_price_to_float(price_text: str | None) -> float | None:
    monetary_text = extract_monetary_text(price_text)
    if not monetary_text:
        return None

    match = re.search(r"(\d{1,3}(?:\.\d{3})*(?:,\d{2})?|\d+(?:,\d{2})?)", monetary_text)
    if not match:
        return None

    normalized = match.group(1).replace(".", "").replace(",", ".")
    try:
        return float(normalized)
    except ValueError:
        return None


def extract_status_code(texts: Iterable[str]) -> str:
    joined = normalize_text(" ".join(texts))

    if "estadia minima" in joined or "tempo de estadia minimo" in joined:
        return "M"
    if "indisponivel" in joined or "nao disponivel" in joined or "esgotado" in joined:
        return "S"
    if "impostos" in joined and "r$" not in joined and "brl" not in joined:
        return "I"

    return TEXT_NO_DATA


def extract_all_monetary_texts(text: str | None) -> list[str]:
    if not text or not has_currency_marker(text):
        return []

    normalized_text = str(text).replace("\xa0", " ").strip()
    patterns = (
        r"((?:R\$|US\$|BRL|EUR|€)\s*\d{1,3}(?:\.\d{3})*(?:,\d{2})?)",
        r"((?:R\$|US\$|BRL|EUR|€)\s*\d+(?:,\d{2})?)",
    )

    matches: list[str] = []
    for pattern in patterns:
        for match in re.finditer(pattern, normalized_text, re.IGNORECASE):
            matches.append(match.group(1).strip())
        if matches:
            break

    deduped: list[str] = []
    seen: set[str] = set()
    for value in matches:
        if value not in seen:
            seen.add(value)
            deduped.append(value)

    return deduped


def choose_primary_price_text(text: str) -> str | None:
    monetary_texts = extract_all_monetary_texts(text)
    if not monetary_texts:
        return None

    parsed_values = [
        (monetary_text, parse_price_to_float(monetary_text))
        for monetary_text in monetary_texts
    ]
    parsed_values = [
        (monetary_text, price_value)
        for monetary_text, price_value in parsed_values
        if price_value is not None
    ]
    if not parsed_values:
        return None

    return min(parsed_values, key=lambda item: float(item[1]))[0]


def is_offer_text_eligible(offer_text: str, tariff_rule: str) -> bool:
    normalized_text = normalize_text(offer_text)
    normalized_rule = normalize_text(tariff_rule)

    if "cancelamento gratis" in normalized_rule:
        return "cancelamento gratis" in normalized_text or "gratuito para cancelar" in normalized_text

    if "cafe da manha" in normalized_rule:
        return "cafe da manha" in normalized_text or "breakfast" in normalized_text

    return True


def extract_offer_candidates_from_texts(texts: Iterable[str], tariff_rule: str) -> list[dict[str, Any]]:
    candidates: list[dict[str, Any]] = []

    for text in texts:
        if not text or not has_currency_marker(text):
            continue

        primary_price_text = choose_primary_price_text(text)
        primary_price_value = parse_price_to_float(primary_price_text)
        if primary_price_value is None:
            continue

        candidates.append(
            {
                "price_text": primary_price_text,
                "price_value": primary_price_value,
                "matched_rule": is_offer_text_eligible(text, tariff_rule),
                "text_length": len(text),
            }
        )

    return candidates


def is_price_plausible_against_reference(candidate_price: float, reference_price: float | None) -> bool:
    if reference_price is None or reference_price <= 0:
        return True

    return (reference_price * MIN_DETAIL_PRICE_RATIO) <= candidate_price <= (reference_price * MAX_DETAIL_PRICE_RATIO)


def choose_best_offer_candidate(
    candidates: list[dict[str, Any]],
    tariff_rule: str,
    reference_price: float | None = None,
) -> dict[str, Any] | None:
    if not candidates:
        return None

    eligible_candidates = [candidate for candidate in candidates if candidate["matched_rule"]]
    working_candidates = eligible_candidates or candidates
    plausible_candidates = [
        candidate
        for candidate in working_candidates
        if is_price_plausible_against_reference(float(candidate["price_value"]), reference_price)
    ]
    if reference_price is not None and not plausible_candidates:
        return None
    working_candidates = plausible_candidates or working_candidates

    return min(
        working_candidates,
        key=lambda candidate: (
            float(candidate["price_value"]),
            candidate["text_length"],
        ),
    )


def close_possible_popups(page: Page) -> None:
    selectors = [
        "button:has-text('Aceitar')",
        "button:has-text('Concordo')",
        "button:has-text('Fechar')",
        "button[aria-label='Dismiss sign-in info.']",
        "button[aria-label='Ignorar informacoes de login.']",
    ]

    for selector in selectors:
        try:
            button = page.locator(selector)
            if button.count() > 0:
                button.first.click(timeout=1200)
                page.wait_for_timeout(500)
        except Exception:
            continue


def collect_hotel_page_offer(
    page: Page,
    hotel_url: str,
    checkin: str,
    checkout: str,
    adults: int,
    children: int,
    children_ages: Iterable[int],
    rooms: int,
    tariff_rule: str,
    reference_price: float | None,
) -> dict[str, Any] | None:
    detail_url = build_hotel_detail_url(
        hotel_url=hotel_url,
        checkin=checkin,
        checkout=checkout,
        adults=adults,
        children=children,
        children_ages=children_ages,
        rooms=rooms,
    )
    if detail_url == TEXT_NO_URL:
        return None

    page.goto(detail_url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(DETAIL_WAIT_MS)
    close_possible_popups(page)

    offer_texts: list[str] = []
    selectors = (
        "table tr:has-text('R$')",
        "tr:has-text('R$')",
        "[data-room-id]:has-text('R$')",
        "[data-testid='availability-rate-information']:has-text('R$')",
        "[id^='hprt-table'] tr:has-text('R$')",
    )

    for selector in selectors:
        try:
            locator = page.locator(selector)
            count = min(locator.count(), 60)
            for index in range(count):
                try:
                    text = locator.nth(index).inner_text(timeout=800).strip()
                except Exception:
                    continue

                if text and has_currency_marker(text):
                    offer_texts.append(text)
            if offer_texts:
                break
        except Exception:
            continue

    best_offer = choose_best_offer_candidate(
        extract_offer_candidates_from_texts(offer_texts, tariff_rule),
        tariff_rule,
        reference_price=reference_price,
    )
    if not best_offer:
        return None

    return {
        "price_text": best_offer["price_text"],
        "price_value": best_offer["price_value"],
        "price_source": PRICE_SOURCE_HOTEL_PAGE,
    }


def wait_for_results(page: Page) -> bool:
    selectors = [
        "div[data-testid='property-card']",
        "[data-testid='property-card']",
    ]

    for selector in selectors:
        try:
            page.locator(selector).first.wait_for(timeout=15000)
            return True
        except PlaywrightTimeoutError:
            continue
        except Exception:
            continue

    return False


def collect_cards(page: Page) -> list[dict[str, Any]]:
    if not wait_for_results(page):
        return []

    hotel_cards = page.locator("div[data-testid='property-card']")
    total_cards = min(hotel_cards.count(), MAX_CARDS)
    cards: list[dict[str, Any]] = []

    for index in range(total_cards):
        card = hotel_cards.nth(index)

        hotel_name = TEXT_NOT_FOUND
        for selector in (
            "[data-testid='title']",
            "div[data-testid='title']",
            "a[data-testid='title-link']",
        ):
            hotel_name = safe_text(card.locator(selector), hotel_name)
            if hotel_name != TEXT_NOT_FOUND:
                break

        price_text = TEXT_NO_RATE
        price_value = None
        for selector in (
            "[data-testid='price-and-discounted-price']",
            "[data-testid='price-and-discounted-price'] span",
            "[data-testid='price-and-discounted-price'] div",
            "span[aria-label*='Preco']",
            "span:has-text('R$')",
            "div:has-text('R$')",
            "span:has-text('$')",
        ):
            candidate = safe_text(card.locator(selector), TEXT_NO_RATE, timeout=800)
            monetary_text = extract_monetary_text(candidate)
            if monetary_text:
                price_text = monetary_text
                price_value = parse_price_to_float(monetary_text)
                break

        rating_text = TEXT_NO_RATING
        for selector in (
            "[data-testid='review-score']",
            "[data-testid='review-score'] div",
        ):
            rating_text = safe_text(card.locator(selector), rating_text)
            if rating_text != TEXT_NO_RATING:
                break

        hotel_url = safe_attr(card.locator("a[data-testid='title-link']"), "href", TEXT_NO_URL)
        if hotel_url == TEXT_NO_URL:
            hotel_url = safe_attr(card.locator("a[href*='/hotel/']"), "href", TEXT_NO_URL)

        try:
            full_card_text = card.inner_text(timeout=1000)
        except Exception:
            full_card_text = ""

        status_code = extract_status_code([full_card_text, price_text])
        fallback_price_text = extract_monetary_text(full_card_text)

        if price_value is None and fallback_price_text:
            price_text = fallback_price_text
            price_value = parse_price_to_float(fallback_price_text)

        if price_value is not None:
            status_code = TEXT_NO_DATA
        elif status_code != TEXT_NO_DATA:
            price_text = TEXT_NO_RATE

        cards.append(
            {
                "found_hotel_name": hotel_name,
                "price_text": price_text,
                "price_value": price_value,
                "rating_text": rating_text,
                "hotel_url": hotel_url,
                "status_code": status_code,
                "price_source": PRICE_SOURCE_SEARCH_CARD,
            }
        )

    return cards


def compute_match_details(target: str, candidate: str) -> dict[str, Any]:
    target_normalized = normalize_text(target)
    candidate_normalized = normalize_text(candidate)
    target_simple = simplify_hotel_name(target)
    candidate_simple = simplify_hotel_name(candidate)

    target_tokens = set(tokenize(target, remove_generic=True))
    candidate_tokens = set(tokenize(candidate, remove_generic=True))
    shared_tokens = target_tokens & candidate_tokens
    coverage = (len(shared_tokens) / len(target_tokens)) if target_tokens else 0.0

    scores = {
        "ratio": fuzz.ratio(target_normalized, candidate_normalized),
        "partial": fuzz.partial_ratio(target_normalized, candidate_normalized),
        "token_sort": fuzz.token_sort_ratio(target_normalized, candidate_normalized),
        "token_set": fuzz.token_set_ratio(target_normalized, candidate_normalized),
        "simple_ratio": fuzz.ratio(target_simple, candidate_simple) if target_simple and candidate_simple else 0,
        "simple_partial": fuzz.partial_ratio(target_simple, candidate_simple) if target_simple and candidate_simple else 0,
        "simple_token_set": fuzz.token_set_ratio(target_simple, candidate_simple) if target_simple and candidate_simple else 0,
    }

    weighted_score = round(
        (scores["token_set"] * 0.28)
        + (scores["simple_token_set"] * 0.24)
        + (scores["partial"] * 0.16)
        + (scores["simple_partial"] * 0.12)
        + (scores["ratio"] * 0.10)
        + (scores["token_sort"] * 0.10)
    )

    bonus = 0
    if target_simple and target_simple == candidate_simple:
        bonus += 12
    elif target_simple and target_simple in candidate_simple:
        bonus += 8

    if target_normalized and target_normalized in candidate_normalized:
        bonus += 5

    if coverage >= 1:
        bonus += 12
    elif coverage >= 0.75:
        bonus += 8
    elif coverage >= 0.5:
        bonus += 4
    elif target_tokens and not shared_tokens:
        bonus -= 18

    final_score = max(max(scores.values()), weighted_score) + bonus
    final_score = max(0, min(100, int(round(final_score))))

    is_confident = final_score >= MIN_ACCEPTED_SCORE and (
        coverage >= 0.34
        or scores["token_set"] >= 90
        or scores["simple_token_set"] >= 90
        or scores["partial"] >= 96
        or target_simple == candidate_simple
    )

    return {
        "match_score": final_score,
        "coverage": coverage,
        "is_confident": is_confident,
    }


def is_better_match(current: dict[str, Any] | None, candidate: dict[str, Any]) -> bool:
    if current is None:
        return True

    current_rank = (
        current.get("matched", False),
        int(current.get("match_score", 0)),
        current.get("price_value") is not None,
        current.get("rating_text") not in {None, "", TEXT_NO_RATING},
    )
    candidate_rank = (
        candidate.get("matched", False),
        int(candidate.get("match_score", 0)),
        candidate.get("price_value") is not None,
        candidate.get("rating_text") not in {None, "", TEXT_NO_RATING},
    )

    return candidate_rank > current_rank


def build_unmatched_result(match_score: int = 0) -> dict[str, Any]:
    return {
        "found_hotel_name": TEXT_NO_MATCH,
        "price_text": TEXT_NO_RATE,
        "price_value": None,
        "rating_text": TEXT_NO_RATING,
        "hotel_url": TEXT_NO_URL,
        "status_code": TEXT_NO_DATA,
        "price_source": PRICE_SOURCE_SEARCH_CARD,
        "matched": False,
        "match_score": match_score,
    }


def find_best_match(searched_hotel: str, cards: list[dict[str, Any]]) -> dict[str, Any]:
    best_candidate: dict[str, Any] | None = None
    best_score = 0

    for card in cards:
        found_hotel_name = card.get("found_hotel_name", TEXT_NOT_FOUND)
        match_details = compute_match_details(searched_hotel, found_hotel_name)
        best_score = max(best_score, match_details["match_score"])

        candidate = {
            **card,
            "matched": match_details["is_confident"],
            "match_score": int(match_details["match_score"]),
        }

        if is_better_match(best_candidate, candidate):
            best_candidate = candidate

    if not best_candidate or not best_candidate["matched"]:
        return build_unmatched_result(best_score)

    return best_candidate


def collect_cards_for_search(
    page: Page,
    search_term: str,
    checkin: str,
    checkout: str,
    adults: int,
    children: int,
    children_ages: Iterable[int],
    rooms: int,
) -> list[dict[str, Any]]:
    page.goto(
        build_search_url(
            search_term,
            checkin,
            checkout,
            adults=adults,
            children=children,
            children_ages=children_ages,
            rooms=rooms,
        ),
        wait_until="domcontentloaded",
        timeout=60000,
    )
    page.wait_for_timeout(SEARCH_WAIT_MS)
    close_possible_popups(page)
    return collect_cards(page)


def collect_hotel_for_date(
    page: Page,
    destination: str,
    checkin: str,
    checkout: str,
    hotel_name: str,
    hotel_role: str,
    adults: int,
    children: int,
    children_ages: Iterable[int],
    rooms: int,
    tariff_rule: str,
    include_taxes: bool,
) -> ScrapedHotel:
    search_terms = build_search_terms(hotel_name, destination)
    best_result = build_unmatched_result()
    best_search_term = search_terms[0] if search_terms else hotel_name
    attempts_done = 0

    for attempts_done, search_term in enumerate(search_terms, start=1):
        try:
            cards = collect_cards_for_search(
                page,
                search_term,
                checkin,
                checkout,
                adults=adults,
                children=children,
                children_ages=children_ages,
                rooms=rooms,
            )
        except PlaywrightTimeoutError:
            cards = []
        except Exception:
            cards = []

        current_result = find_best_match(hotel_name, cards)
        if is_better_match(best_result, current_result):
            best_result = current_result
            best_search_term = search_term

        if best_result["matched"] and best_result["match_score"] >= HIGH_CONFIDENCE_SCORE:
            break

    if best_result.get("matched") and best_result.get("hotel_url") not in {None, "", TEXT_NO_URL}:
        try:
            refined_offer = collect_hotel_page_offer(
                page=page,
                hotel_url=str(best_result["hotel_url"]),
                checkin=checkin,
                checkout=checkout,
                adults=adults,
                children=children,
                children_ages=children_ages,
                rooms=rooms,
                tariff_rule=tariff_rule,
                reference_price=best_result.get("price_value"),
            )
        except Exception:
            refined_offer = None

        if refined_offer:
            best_result["price_text"] = refined_offer["price_text"]
            best_result["price_value"] = refined_offer["price_value"]
            best_result["price_source"] = refined_offer["price_source"]
            best_result["status_code"] = TEXT_NO_DATA

    return ScrapedHotel(
        date=checkin,
        date_label=format_date_label(checkin),
        destination=destination,
        adults=adults,
        children=children,
        children_ages=format_children_ages(children_ages),
        rooms=rooms,
        tariff_rule=tariff_rule,
        include_taxes=build_include_taxes_label(include_taxes),
        price_source=str(best_result.get("price_source", PRICE_SOURCE_SEARCH_CARD)),
        hotel_role=hotel_role,
        searched_hotel=hotel_name,
        search_term=best_search_term,
        search_attempts=attempts_done,
        found_hotel_name=best_result["found_hotel_name"],
        price_text=best_result["price_text"],
        price_value=best_result["price_value"],
        rating_text=best_result["rating_text"],
        hotel_url=best_result["hotel_url"],
        status_code=best_result["status_code"],
        matched=bool(best_result["matched"]),
        match_score=int(best_result["match_score"]),
    )


def build_failed_result(
    destination: str,
    checkin: str,
    hotel_name: str,
    hotel_role: str,
    search_term: str,
    adults: int,
    children: int,
    children_ages: Iterable[int],
    rooms: int,
    tariff_rule: str,
    include_taxes: bool,
) -> ScrapedHotel:
    return ScrapedHotel(
        date=checkin,
        date_label=format_date_label(checkin),
        destination=destination,
        adults=adults,
        children=children,
        children_ages=format_children_ages(children_ages),
        rooms=rooms,
        tariff_rule=tariff_rule,
        include_taxes=build_include_taxes_label(include_taxes),
        price_source=PRICE_SOURCE_SEARCH_CARD,
        hotel_role=hotel_role,
        searched_hotel=hotel_name,
        search_term=search_term,
        search_attempts=1,
        found_hotel_name=TEXT_NO_MATCH,
        price_text=TEXT_NO_RATE,
        price_value=None,
        rating_text=TEXT_NO_RATING,
        hotel_url=TEXT_NO_URL,
        status_code=TEXT_NO_DATA,
        matched=False,
        match_score=0,
    )


def run_collection(
    destination: str,
    start_date: str,
    num_days: int,
    hotel_principal: str,
    competitors: list[str],
    adults: int,
    children: int,
    children_ages: Iterable[int],
    rooms: int,
    tariff_rule: str,
    include_taxes: bool,
    headless: bool = True,
) -> pd.DataFrame:
    normalized_children_ages = normalize_children_ages(children, children_ages)
    hotels_to_collect = [(hotel_principal, "Hotel principal")] + [
        (competitor, "Concorrente") for competitor in competitors
    ]
    all_results: list[ScrapedHotel] = []

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=headless)
        context = browser.new_context(
            locale="pt-BR",
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1440, "height": 900},
        )
        page = context.new_page()

        try:
            for current_date in daterange(start_date, num_days):
                checkout = next_day(current_date)

                for hotel_name, hotel_role in hotels_to_collect:
                    first_search_term = build_search_terms(hotel_name, destination)[0]
                    try:
                        scraped = collect_hotel_for_date(
                            page=page,
                            destination=destination,
                            checkin=current_date,
                            checkout=checkout,
                            hotel_name=hotel_name,
                            hotel_role=hotel_role,
                            adults=adults,
                            children=children,
                            children_ages=normalized_children_ages,
                            rooms=rooms,
                            tariff_rule=tariff_rule,
                            include_taxes=include_taxes,
                        )
                    except Exception:
                        scraped = build_failed_result(
                            destination=destination,
                            checkin=current_date,
                            hotel_name=hotel_name,
                            hotel_role=hotel_role,
                            search_term=first_search_term,
                            adults=adults,
                            children=children,
                            children_ages=normalized_children_ages,
                            rooms=rooms,
                            tariff_rule=tariff_rule,
                            include_taxes=include_taxes,
                        )

                    all_results.append(scraped)
                    page.wait_for_timeout(BETWEEN_REQUESTS_MS)
        finally:
            context.close()
            browser.close()

    raw_df = pd.DataFrame([asdict(result) for result in all_results], columns=RAW_EXPORT_COLUMNS)
    return sanitize_raw_dataframe(raw_df)


def sanitize_text_value(value: Any, placeholder: str) -> str:
    if value is None:
        return placeholder
    text = str(value).strip()
    return text or placeholder


def sanitize_raw_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    if raw_df.empty:
        return pd.DataFrame(columns=RAW_EXPORT_COLUMNS)

    cleaned = raw_df.copy()
    cleaned["date"] = cleaned["date"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["date_label"] = cleaned["date_label"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["destination"] = cleaned["destination"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["adults"] = pd.to_numeric(cleaned["adults"], errors="coerce").fillna(0).astype(int)
    cleaned["children"] = pd.to_numeric(cleaned["children"], errors="coerce").fillna(0).astype(int)
    cleaned["children_ages"] = cleaned["children_ages"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["rooms"] = pd.to_numeric(cleaned["rooms"], errors="coerce").fillna(0).astype(int)
    cleaned["tariff_rule"] = cleaned["tariff_rule"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["include_taxes"] = cleaned["include_taxes"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["price_source"] = cleaned["price_source"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["hotel_role"] = cleaned["hotel_role"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["searched_hotel"] = cleaned["searched_hotel"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["search_term"] = cleaned["search_term"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["search_attempts"] = pd.to_numeric(cleaned["search_attempts"], errors="coerce").fillna(0).astype(int)
    cleaned["found_hotel_name"] = cleaned["found_hotel_name"].apply(lambda value: sanitize_text_value(value, TEXT_NO_MATCH))
    cleaned["price_text"] = cleaned["price_text"].apply(lambda value: sanitize_text_value(value, TEXT_NO_RATE))
    cleaned["price_value"] = cleaned["price_value"].apply(
        lambda value: round(float(value), 2) if pd.notna(value) else TEXT_NO_DATA
    )
    cleaned["rating_text"] = cleaned["rating_text"].apply(lambda value: sanitize_text_value(value, TEXT_NO_RATING))
    cleaned["hotel_url"] = cleaned["hotel_url"].apply(lambda value: sanitize_text_value(value, TEXT_NO_URL))
    cleaned["status_code"] = cleaned["status_code"].apply(lambda value: sanitize_text_value(value, TEXT_NO_DATA))
    cleaned["matched"] = cleaned["matched"].apply(lambda value: TEXT_MATCHED if bool(value) else TEXT_NOT_MATCHED)
    cleaned["match_score"] = pd.to_numeric(cleaned["match_score"], errors="coerce").fillna(0).astype(int)

    cleaned = cleaned.sort_values(by=["date", "hotel_role", "searched_hotel"], kind="stable").reset_index(drop=True)
    return cleaned[RAW_EXPORT_COLUMNS]


def build_status_or_price(row: pd.Series) -> str | int:
    numeric_price = pd.to_numeric(pd.Series([row.get("price_value")]), errors="coerce").iloc[0]
    if pd.notna(numeric_price):
        return int(round(float(numeric_price)))

    status_code = sanitize_text_value(row.get("status_code"), TEXT_NO_DATA)
    if status_code != TEXT_NO_DATA:
        return status_code

    price_text = sanitize_text_value(row.get("price_text"), TEXT_NO_RATE)
    if price_text != TEXT_NO_RATE:
        return price_text

    return TEXT_NO_RATE


def create_price_grid(
    raw_df: pd.DataFrame,
    hotel_principal: str,
    competitors: list[str],
    start_date: str,
    num_days: int,
) -> pd.DataFrame:
    expected_dates = daterange(start_date, num_days)
    date_labels = [format_date_label(date) for date in expected_dates]

    work_df = raw_df.copy()
    work_df["date_label"] = work_df["date"].apply(format_date_label)
    work_df["grid_value"] = work_df.apply(build_status_or_price, axis=1)
    work_df["numeric_price"] = pd.to_numeric(work_df["price_value"], errors="coerce")

    ordered_hotels = [hotel_principal] + competitors
    price_grid = work_df.pivot_table(
        index="searched_hotel",
        columns="date_label",
        values="grid_value",
        aggfunc="first",
    ).reindex(index=ordered_hotels, columns=date_labels)

    numeric_competitors = work_df[work_df["searched_hotel"].isin(competitors)].pivot_table(
        index="searched_hotel",
        columns="date_label",
        values="numeric_price",
        aggfunc="first",
    ).reindex(index=competitors, columns=date_labels)

    principal_numeric = work_df[work_df["searched_hotel"] == hotel_principal].pivot_table(
        index="searched_hotel",
        columns="date_label",
        values="numeric_price",
        aggfunc="first",
    ).reindex(index=[hotel_principal], columns=date_labels)

    average_values: dict[str, str | int] = {}
    difference_values: dict[str, str] = {}

    for date_label in date_labels:
        competitor_prices = numeric_competitors[date_label].dropna() if date_label in numeric_competitors else pd.Series(dtype=float)
        if competitor_prices.empty:
            average_values[date_label] = TEXT_NO_RATE
        else:
            average_values[date_label] = int(round(float(competitor_prices.mean())))

        principal_price = principal_numeric.at[hotel_principal, date_label] if date_label in principal_numeric.columns else None
        competitor_average = competitor_prices.mean() if not competitor_prices.empty else None

        if pd.isna(principal_price) or competitor_average in (None, 0) or pd.isna(competitor_average):
            difference_values[date_label] = TEXT_NO_DATA
        else:
            percent = ((float(principal_price) - float(competitor_average)) / float(competitor_average)) * 100
            difference_values[date_label] = f"{percent:+.1f}%"

    rows: list[dict[str, Any]] = []
    principal_row = {"Hotel": hotel_principal}
    principal_row.update(
        {
            date_label: price_grid.at[hotel_principal, date_label]
            if hotel_principal in price_grid.index and pd.notna(price_grid.at[hotel_principal, date_label])
            else TEXT_NO_RATE
            for date_label in date_labels
        }
    )
    rows.append(principal_row)

    average_row = {"Hotel": "Media cesta competitiva"}
    average_row.update(average_values)
    rows.append(average_row)

    difference_row = {"Hotel": "Diferenca % vs media"}
    difference_row.update(difference_values)
    rows.append(difference_row)

    for competitor in competitors:
        competitor_row = {"Hotel": competitor}
        competitor_row.update(
            {
                date_label: price_grid.at[competitor, date_label]
                if competitor in price_grid.index and pd.notna(price_grid.at[competitor, date_label])
                else TEXT_NO_RATE
                for date_label in date_labels
            }
        )
        rows.append(competitor_row)

    grid_df = pd.DataFrame(rows, columns=["Hotel", *date_labels])
    return grid_df.fillna(TEXT_NO_DATA)


def autosize_columns(worksheet) -> None:
    for column_cells in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            cell_value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(cell_value))
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 40)


def style_header(worksheet) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    alignment = Alignment(horizontal="center", vertical="center")

    for cell in worksheet[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = alignment


def style_raw_sheet(worksheet) -> None:
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for row in worksheet.iter_rows(min_row=2):
        for cell in row:
            if cell.column in {4, 5, 8, 12}:
                cell.alignment = Alignment(horizontal="left", vertical="top")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="top")


def style_grid_sheet(worksheet) -> None:
    worksheet.freeze_panes = "B2"
    worksheet.auto_filter.ref = worksheet.dimensions

    section_fills = {
        2: PatternFill("solid", fgColor="E2F0D9"),
        3: PatternFill("solid", fgColor="DDEBF7"),
        4: PatternFill("solid", fgColor="FCE4D6"),
    }

    for row in worksheet.iter_rows(min_row=2):
        row_fill = section_fills.get(row[0].row)
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if row_fill:
                cell.fill = row_fill
                cell.font = Font(bold=True)

        row[0].alignment = Alignment(horizontal="left", vertical="center")


def export_to_excel(raw_df: pd.DataFrame, grid_df: pd.DataFrame, output_file: str) -> None:
    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        raw_df.fillna(TEXT_NO_DATA).to_excel(writer, sheet_name="Dados Coletados", index=False)
        grid_df.fillna(TEXT_NO_DATA).to_excel(writer, sheet_name="Grade Tarifaria", index=False)

        raw_sheet = writer.sheets["Dados Coletados"]
        grid_sheet = writer.sheets["Grade Tarifaria"]

        style_header(raw_sheet)
        style_header(grid_sheet)
        style_raw_sheet(raw_sheet)
        style_grid_sheet(grid_sheet)
        autosize_columns(raw_sheet)
        autosize_columns(grid_sheet)


def build_metadata(raw_df: pd.DataFrame, grid_df: pd.DataFrame, output_file: str) -> dict[str, Any]:
    matched_count = int((raw_df["matched"] == TEXT_MATCHED).sum()) if not raw_df.empty else 0
    no_match_count = int((raw_df["matched"] == TEXT_NOT_MATCHED).sum()) if not raw_df.empty else 0
    with_rate_count = int(pd.to_numeric(raw_df["price_value"], errors="coerce").notna().sum()) if not raw_df.empty else 0
    low_confidence_count = int((raw_df["match_score"] < HIGH_CONFIDENCE_SCORE).sum()) if not raw_df.empty else 0

    return {
        "success": True,
        "output_file": output_file,
        "rows_raw": int(len(raw_df)),
        "rows_grid": int(len(grid_df)),
        "matched_count": matched_count,
        "no_match_count": no_match_count,
        "with_rate_count": with_rate_count,
        "low_confidence_count": low_confidence_count,
    }


def execute_collection(config: dict[str, Any]) -> dict[str, Any]:
    destination = str(config["destination"]).strip()
    hotel_principal = str(config["hotel_principal"]).strip()
    competitors = [str(item).strip() for item in config["competitors"] if str(item).strip()]
    start_date = str(config["start_date"]).strip()
    num_days = int(config["num_days"])
    adults = int(config.get("adults", 2))
    children = int(config.get("children", 0))
    children_ages = [int(age) for age in config.get("children_ages", [])]
    rooms = int(config.get("rooms", 1))
    tariff_rule = str(config.get("tariff_rule", "Menor tarifa disponivel")).strip()
    include_taxes = bool(config.get("include_taxes", True))
    headless = bool(config.get("headless", True))
    output_file = str(config["output_file"]).strip()

    raw_df = run_collection(
        destination=destination,
        start_date=start_date,
        num_days=num_days,
        hotel_principal=hotel_principal,
        competitors=competitors,
        adults=adults,
        children=children,
        children_ages=children_ages,
        rooms=rooms,
        tariff_rule=tariff_rule,
        include_taxes=include_taxes,
        headless=headless,
    )
    grid_df = create_price_grid(
        raw_df=raw_df,
        hotel_principal=hotel_principal,
        competitors=competitors,
        start_date=start_date,
        num_days=num_days,
    )
    export_to_excel(raw_df, grid_df, output_file)
    metadata = build_metadata(raw_df, grid_df, output_file)
    metadata.update(
        {
            "adults": adults,
            "children": children,
            "children_ages": format_children_ages(children_ages),
            "rooms": rooms,
            "tariff_rule": tariff_rule,
            "include_taxes": build_include_taxes_label(include_taxes),
            "price_source": f"{PRICE_SOURCE_HOTEL_PAGE} com fallback para {PRICE_SOURCE_SEARCH_CARD.lower()}",
        }
    )
    return metadata
