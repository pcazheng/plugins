# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import logging
import math
import re
import shutil
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from PIL import ImageDraw, ImageFont
from playwright.sync_api import Browser, Error as PlaywrightError, Page, TimeoutError as PlaywrightTimeoutError, sync_playwright


ROOT = Path(r"D:\Codex")
DESKTOP_DIRS = [Path(r"C:\Users\111\Desktop"), Path(r"D:\桌面")]
PROJECT_INPUT = "1_输入需求信息"
PROJECT_OUTPUT = "2_输出信息"
PROJECT_CACHE = "3_系统运行缓存"
INPUT_SUFFIX = "-ASIN检查基础信息.xlsx"
ZIPCODES = ["90012", "10001", "91748"]
TASK_NAME = "Amazon ASIN Frontend Monitor 0800"

DAILY_HEADERS = [
    "日期/检查内容",
    "父ASIN",
    "子SKU",
    "子ASIN",
    "是否异常",
    "购物车",
    "文案",
    "A+是否显示",
    "评分星级",
    "评论数",
    "评论新增数",
    "星级占比截图",
    "是否来新的差评",
    "跟卖情况",
    "类目节点",
    "大类排名",
    "小类排名",
    "List Price",
    "Typical Price",
    "是否有划线",
    "当前/Buy Box价格",
    "划线百分比",
    "Prime专享折扣",
    "Coupon",
    "买赠/多买折扣",
    "价格截图",
    "备注",
    "本周异常是否处理完毕",
]

SUMMARY_HEADERS = [
    "日期",
    "父ASIN",
    "子ASIN",
    "健康状态",
    "最高优先级",
    "问题模块",
    "是否需处理",
    "问题摘要",
    "关键变化",
    "证据/截图",
    "建议动作",
    "责任跟进项",
    "处理状态",
    "备注",
]

ENABLED_VALUES = {"是", "y", "yes", "1", "true", "t", "启用", "enable", "enabled"}
DISABLED_VALUES = {"否", "n", "no", "0", "false", "f", "停用", "disable", "disabled"}
CAPTCHA_MARKERS = [
    "enter the characters you see below",
    "sorry, we just need to make sure you're not a robot",
    "type the characters you see in this image",
    "/errors/validatecaptcha",
]
UNAVAILABLE_MARKERS = [
    "currently unavailable",
    "no featured offers available",
    "we don't know when or if this item will be back in stock",
]
BREADCRUMB_SELECTORS = [
    "#wayfinding-breadcrumbs_feature_div ul.a-unordered-list a",
    "#wayfinding-breadcrumbs_container ul.a-unordered-list a",
    "#wayfinding-breadcrumbs_feature_div a",
    "#wayfinding-breadcrumbs_container a",
    ".a-breadcrumb a",
    "#wayfinding-breadcrumbs_feature_div",
    "#wayfinding-breadcrumbs_container",
    ".a-breadcrumb",
]
RANK_SELECTORS = [
    "#productDetails_detailBullets_sections1",
    "#detailBulletsWrapper_feature_div",
    "#productDetails_db_sections",
    "#prodDetails",
]
PRICE_MODULE_SELECTORS = [
    "#corePriceDisplay_desktop_feature_div",
    "#corePrice_feature_div",
    "#apex_desktop",
]


@dataclass
class InputRow:
    project_name: str
    source_workbook: Path
    parent_asin: str
    child_asin: str
    child_sku: str
    parent_url: str
    child_url: str
    remark: str


def now_stamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def ensure_root() -> None:
    ROOT.mkdir(parents=True, exist_ok=True)


def safe_filename(value: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", value).strip()
    return cleaned or "unknown"


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    counter = 1
    while True:
        candidate = path.with_name(f"{stem}_{counter}{suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def create_project_dirs(project_name: str) -> Dict[str, Path]:
    project_dir = ROOT / project_name
    paths = {
        "project": project_dir,
        "input": project_dir / PROJECT_INPUT,
        "output": project_dir / PROJECT_OUTPUT,
        "cache": project_dir / PROJECT_CACHE,
    }
    for item in paths.values():
        item.mkdir(parents=True, exist_ok=True)
    return paths


def discover_desktop_inputs() -> List[Tuple[str, Path]]:
    found: List[Tuple[str, Path]] = []
    for desktop in DESKTOP_DIRS:
        if not desktop.exists():
            continue
        for file_path in desktop.glob(f"*{INPUT_SUFFIX}"):
            if not file_path.is_file():
                continue
            project_name = file_path.name[: -len(INPUT_SUFFIX)].strip()
            if project_name:
                found.append((project_name, file_path))
    return found


def move_new_inputs() -> List[str]:
    moved_projects: List[str] = []
    for project_name, file_path in discover_desktop_inputs():
        paths = create_project_dirs(project_name)
        dest = unique_path(paths["input"] / file_path.name)
        logging.info("Move input workbook: %s -> %s", file_path, dest)
        shutil.move(str(file_path), str(dest))
        moved_projects.append(project_name)
    return moved_projects


def discover_existing_projects() -> List[str]:
    if not ROOT.exists():
        return []
    projects: List[str] = []
    for item in ROOT.iterdir():
        if not item.is_dir():
            continue
        if (item / PROJECT_INPUT).is_dir() and (item / PROJECT_OUTPUT).is_dir() and (item / PROJECT_CACHE).is_dir():
            projects.append(item.name)
    return sorted(set(projects))


def normalize_header(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def cell_to_str(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


def is_enabled(value: Any) -> bool:
    text = cell_to_str(value)
    if text == "":
        return True
    lowered = text.lower()
    if lowered in DISABLED_VALUES:
        return False
    if lowered in ENABLED_VALUES:
        return True
    return False


def find_header_row(ws: Any) -> Tuple[int, Dict[str, int]]:
    best_row = 1
    best_map: Dict[str, int] = {}
    best_score = -1
    known = {"父ASIN", "子ASIN", "子SKU", "父ASIN网址", "子ASIN网址", "是否启用检查", "备注"}
    for row_idx in range(1, min(ws.max_row, 10) + 1):
        headers = {normalize_header(ws.cell(row_idx, col).value): col for col in range(1, ws.max_column + 1)}
        score = len(known.intersection(headers.keys()))
        if score > best_score:
            best_row = row_idx
            best_map = headers
            best_score = score
    if not best_map:
        best_map = {normalize_header(ws.cell(1, col).value): col for col in range(1, ws.max_column + 1)}
    return best_row, best_map


def latest_input_workbook(project_name: str) -> Optional[Path]:
    paths = create_project_dirs(project_name)
    files = sorted(paths["input"].glob(f"*{INPUT_SUFFIX}"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not files:
        files = sorted(paths["input"].glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    return files[0] if files else None


def read_input_rows(project_name: str) -> List[InputRow]:
    workbook_path = latest_input_workbook(project_name)
    if not workbook_path:
        logging.warning("No input workbook for project %s", project_name)
        return []
    wb = load_workbook(workbook_path, data_only=True)
    ws = wb["ASIN清单"] if "ASIN清单" in wb.sheetnames else wb[wb.sheetnames[0]]
    header_row, header_map = find_header_row(ws)

    def get_cell(row_idx: int, name: str) -> str:
        col = header_map.get(name)
        return cell_to_str(ws.cell(row_idx, col).value) if col else ""

    rows: List[InputRow] = []
    for row_idx in range(header_row + 1, ws.max_row + 1):
        if not is_enabled(get_cell(row_idx, "是否启用检查")):
            continue
        child_asin = get_cell(row_idx, "子ASIN")
        parent_asin = get_cell(row_idx, "父ASIN") or child_asin
        child_sku = get_cell(row_idx, "子SKU")
        parent_url = get_cell(row_idx, "父ASIN网址")
        child_url = get_cell(row_idx, "子ASIN网址")
        remark = get_cell(row_idx, "备注")
        if not child_asin and not child_url:
            continue
        if not child_asin:
            child_asin = extract_asin_from_url(child_url)
        if not child_url and child_asin:
            child_url = f"https://www.amazon.com/dp/{child_asin}"
        rows.append(
            InputRow(
                project_name=project_name,
                source_workbook=workbook_path,
                parent_asin=parent_asin,
                child_asin=child_asin,
                child_sku=child_sku,
                parent_url=parent_url,
                child_url=child_url,
                remark=remark,
            )
        )
    logging.info("Loaded %s enabled rows from %s", len(rows), workbook_path)
    return rows


def extract_asin_from_url(url: str) -> str:
    match = re.search(r"/(?:dp|gp/product)/([A-Z0-9]{10})", url, re.I)
    return match.group(1).upper() if match else ""


def clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def parse_int(text: str) -> Optional[int]:
    if not text:
        return None
    match = re.search(r"([\d,]+)", text)
    if not match:
        return None
    try:
        return int(match.group(1).replace(",", ""))
    except ValueError:
        return None


def parse_rank_number(text: str) -> Optional[int]:
    return parse_int(text)


def parse_percent(text: str) -> Optional[float]:
    if not text:
        return None
    match = re.search(r"(\d+(?:\.\d+)?)\s*%", text)
    if not match:
        return None
    return float(match.group(1))


def extract_money(text: str) -> str:
    if not text:
        return ""
    match = re.search(r"\$\s*\d+(?:,\d{3})*(?:\.\d{2})?", text)
    return match.group(0).replace(" ", "") if match else ""


def selector_text(page: Page, selector: str, timeout: int = 800) -> str:
    try:
        loc = page.locator(selector).first
        if loc.count() == 0:
            return ""
        return clean_text(loc.inner_text(timeout=timeout))
    except Exception:
        return ""


def locator_visible(page: Page, selector: str, timeout: int = 700) -> bool:
    try:
        loc = page.locator(selector).first
        return loc.count() > 0 and loc.is_visible(timeout=timeout)
    except Exception:
        return False


def text_visible(page: Page, text: str, timeout: int = 700) -> bool:
    try:
        loc = page.get_by_text(text, exact=False).first
        return loc.count() > 0 and loc.is_visible(timeout=timeout)
    except Exception:
        return False


def goto_with_retry(page: Page, url: str, attempts: int = 3) -> Tuple[bool, str]:
    last_error = ""
    for idx in range(1, attempts + 1):
        try:
            logging.info("Open page attempt %s/%s: %s", idx, attempts, url)
            page.goto(url, wait_until="domcontentloaded", timeout=45000)
            page.wait_for_load_state("domcontentloaded", timeout=15000)
            try:
                page.wait_for_load_state("networkidle", timeout=8000)
            except PlaywrightTimeoutError:
                pass
            return True, ""
        except Exception as exc:
            last_error = repr(exc)
            logging.warning("Page open failed attempt %s/%s: %s", idx, attempts, last_error)
            time.sleep(2 * idx)
    return False, last_error


def is_captcha(page: Page) -> bool:
    try:
        url = page.url.lower()
        if "validatecaptcha" in url:
            return True
        text = page.locator("body").inner_text(timeout=1500).lower()
        return any(marker in text for marker in CAPTCHA_MARKERS)
    except Exception:
        return False


def set_zipcode(page: Page, zipcode: str) -> bool:
    try:
        if not page.url or "amazon.com" not in page.url:
            page.goto("https://www.amazon.com/", wait_until="domcontentloaded", timeout=45000)
        for selector in ["#nav-global-location-popover-link", "#glow-ingress-block", "#contextualIngressPtLabel_deliveryShortLine"]:
            if locator_visible(page, selector, timeout=1200):
                page.locator(selector).first.click(timeout=3000)
                break
        page.wait_for_timeout(1200)
        zip_input_selectors = ["#GLUXZipUpdateInput", "input[name='zipCode']", "input[aria-label*='zip']"]
        filled = False
        for selector in zip_input_selectors:
            if locator_visible(page, selector, timeout=1200):
                page.locator(selector).first.fill(zipcode, timeout=3000)
                filled = True
                break
        if not filled:
            logging.warning("Zipcode input not found for %s", zipcode)
            return False
        for selector in ["#GLUXZipUpdate", "span#GLUXZipUpdate input", "input[aria-labelledby='GLUXZipUpdate-announce']"]:
            if locator_visible(page, selector, timeout=1200):
                page.locator(selector).first.click(timeout=3000)
                break
        page.wait_for_timeout(1800)
        if locator_visible(page, ".a-popover-footer #GLUXConfirmClose", timeout=1200):
            page.locator(".a-popover-footer #GLUXConfirmClose").first.click(timeout=2500)
        elif locator_visible(page, "button[name='glowDoneButton']", timeout=1200):
            page.locator("button[name='glowDoneButton']").first.click(timeout=2500)
        page.wait_for_timeout(1200)
        logging.info("Zipcode set attempted: %s", zipcode)
        return True
    except Exception as exc:
        logging.warning("Set zipcode failed for %s: %s", zipcode, repr(exc))
        return False


def get_title(page: Page) -> str:
    for selector in ["#productTitle", "span#productTitle"]:
        text = selector_text(page, selector, timeout=1200)
        if text:
            return text
    try:
        return clean_text(page.title())
    except Exception:
        return ""


def detect_cart_status(page: Page) -> Tuple[str, Dict[str, Any]]:
    signals = {
        "add_to_cart_button": locator_visible(page, "#add-to-cart-button"),
        "buy_now_button": locator_visible(page, "#buy-now-button"),
        "desktop_buybox": locator_visible(page, "#desktop_buybox"),
        "buybox": locator_visible(page, "#buybox"),
        "text_add_to_cart": text_visible(page, "Add to Cart"),
        "text_buy_now": text_visible(page, "Buy Now"),
        "see_all_buying_options": text_visible(page, "See All Buying Options"),
    }
    body = selector_text(page, "body", timeout=1800).lower()
    unavailable = [marker for marker in UNAVAILABLE_MARKERS if marker in body]
    positive_button = any(
        signals[key]
        for key in ["add_to_cart_button", "buy_now_button", "text_add_to_cart", "text_buy_now"]
    )
    if positive_button:
        return "有购物车", {"signals": signals, "unavailable": unavailable}
    if signals["see_all_buying_options"]:
        return "有购买选项", {"signals": signals, "unavailable": unavailable}
    if unavailable:
        return "不可售/无购物车", {"signals": signals, "unavailable": unavailable}
    if signals["desktop_buybox"] or signals["buybox"]:
        return "购物车区域存在但按钮未识别", {"signals": signals, "unavailable": unavailable}
    return "未识别/无购物车", {"signals": signals, "unavailable": unavailable}


def extract_breadcrumb(page: Page) -> Tuple[str, str]:
    for selector in BREADCRUMB_SELECTORS:
        try:
            loc = page.locator(selector)
            count = min(loc.count(), 12)
            texts: List[str] = []
            if count > 1 or selector.endswith(" a"):
                for idx in range(count):
                    text = clean_text(loc.nth(idx).inner_text(timeout=800))
                    if text and text not in texts:
                        texts.append(text)
            else:
                raw = clean_text(loc.first.inner_text(timeout=1000))
                if raw:
                    parts = [clean_text(part) for part in re.split(r"[›>\n]+", raw) if clean_text(part)]
                    texts.extend(parts)
            if texts:
                return " › ".join(texts), selector
        except Exception:
            continue
    return "", ""


def extract_rank_text(page: Page) -> Tuple[str, str]:
    texts: List[str] = []
    for selector in RANK_SELECTORS:
        text = selector_text(page, selector, timeout=1200)
        if text and "Best Sellers Rank" in text:
            texts.append(text)
    try:
        html = page.content()
        idx = html.lower().find("best sellers rank")
        if idx >= 0:
            snippet = re.sub(r"<[^>]+>", " ", html[max(0, idx - 800) : idx + 3000])
            texts.append(clean_text(snippet))
    except Exception:
        pass
    joined = "\n".join(texts)
    return joined, "Best Sellers Rank/Product details"


def parse_ranks_from_text(text: str) -> Tuple[str, str]:
    if not text:
        return "", ""
    matches = re.findall(r"#\s*[\d,]+\s+in\s+[^#\n\r|]+", text, flags=re.I)
    ranks: List[str] = []
    for match in matches:
        rank_match = re.search(r"#\s*[\d,]+", match)
        if rank_match:
            rank = rank_match.group(0).replace(" ", "")
            if rank not in ranks:
                ranks.append(rank)
    big = ranks[0] if ranks else ""
    small = ranks[1] if len(ranks) > 1 else ""
    return big, small


def rank_with_baseline(current: str, previous: str) -> Tuple[str, bool]:
    if not current:
        return "", False
    current_num = parse_rank_number(current)
    previous_num = parse_rank_number(previous)
    if not current_num or not previous_num:
        return current, False
    diff = current_num - previous_num
    ratio = abs(diff) / previous_num if previous_num else 0
    if diff == 0:
        trend = "不变0名"
    elif diff > 0:
        trend = f"下降{diff:,}名"
    else:
        trend = f"上升{abs(diff):,}名"
    return f"{current}\n较上次：{previous} {trend}（{ratio * 100:.1f}%）", ratio > 0.10


def extract_price_module_text(page: Page) -> Tuple[str, str]:
    for selector in PRICE_MODULE_SELECTORS:
        text = selector_text(page, selector, timeout=1200)
        if text:
            return text, selector
    return "", ""


def extract_prices(page: Page) -> Dict[str, str]:
    module_text, module_selector = extract_price_module_text(page)
    page_text = selector_text(page, "body", timeout=1500)
    result = {
        "price_module_selector": module_selector,
        "list_price": "",
        "typical_price": "",
        "has_strike": "否",
        "current_price": "",
        "strike_percent": "",
        "prime_discount": "",
        "coupon": "",
        "multi_buy_discount": "",
    }
    if module_text:
        list_match = re.search(r"(?:List Price|Was)\s*:?\s*(\$\s*\d+(?:,\d{3})*(?:\.\d{2})?)", module_text, flags=re.I)
        if not list_match:
            list_match = re.search(r"(?:List Price|Was).*?(\$\s*\d+(?:,\d{3})*(?:\.\d{2})?)", module_text, flags=re.I)
        if list_match:
            result["list_price"] = list_match.group(1).replace(" ", "")
            result["has_strike"] = "是"
        typical_match = re.search(r"Typical Price\s*:?\s*(\$\s*\d+(?:,\d{3})*(?:\.\d{2})?)", module_text, flags=re.I)
        if typical_match:
            result["typical_price"] = typical_match.group(1).replace(" ", "")
        off_match = re.search(r"(\d+(?:\.\d+)?)\s*%\s*off", module_text, flags=re.I)
        if off_match and result["has_strike"] == "是":
            result["strike_percent"] = f"{off_match.group(1)}% off"
    for selector in [
        "#corePriceDisplay_desktop_feature_div .a-price .a-offscreen",
        "#corePrice_feature_div .a-price .a-offscreen",
        "#apex_desktop .a-price .a-offscreen",
        "#priceblock_ourprice",
        "#priceblock_dealprice",
        ".apexPriceToPay .a-offscreen",
    ]:
        text = selector_text(page, selector, timeout=700)
        money = extract_money(text)
        if money:
            result["current_price"] = money
            break
    coupon = extract_coupon(page_text)
    result["coupon"] = coupon
    prime_match = re.search(
        r"(Prime\s+(?:Member|exclusive)[^.\n\r]{0,80}?\$\s*\d+(?:,\d{3})*(?:\.\d{2})?|Prime\s+exclusive\s+price[^.\n\r]{0,80})",
        page_text,
        flags=re.I,
    )
    if prime_match:
        result["prime_discount"] = clean_text(prime_match.group(1))
    multi_match = re.search(
        r"((?:Buy\s+\d+[^.\n\r]{0,80}(?:get|save)[^.\n\r]{0,80})|(?:Save\s+[^.\n\r]{0,80}when you buy[^.\n\r]{0,80}))",
        page_text,
        flags=re.I,
    )
    if multi_match:
        result["multi_buy_discount"] = clean_text(multi_match.group(1))
    return result


def extract_coupon(text: str) -> str:
    if not text:
        return ""
    patterns = [
        r"Apply\s+(\d+(?:\.\d+)?%)\s+coupon",
        r"Apply\s+(\$\s*\d+(?:,\d{3})*(?:\.\d{2})?)\s+coupon",
        r"(\d+(?:\.\d+)?%)\s+coupon",
        r"(\$\s*\d+(?:,\d{3})*(?:\.\d{2})?)\s+coupon",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.I)
        if match:
            value = match.group(1).replace(" ", "")
            return f"Apply {value} coupon"
    return ""


def extract_rating(page: Page) -> str:
    selectors = [
        "#acrPopover span.a-icon-alt",
        "#averageCustomerReviews span.a-icon-alt",
        "[data-hook='rating-out-of-text']",
        "i.a-icon-star span.a-icon-alt",
    ]
    for selector in selectors:
        text = selector_text(page, selector, timeout=900)
        match = re.search(r"(\d+(?:\.\d+)?)\s*out of\s*5", text, flags=re.I)
        if match:
            return match.group(1)
    body = selector_text(page, "body", timeout=1200)
    match = re.search(r"(\d+(?:\.\d+)?)\s+out of\s+5\s+stars", body, flags=re.I)
    return match.group(1) if match else ""


def extract_review_count(page: Page) -> Optional[int]:
    selectors = [
        "#acrCustomerReviewText",
        "#acrCustomerReviewLink span",
        "[data-hook='total-review-count']",
        "#averageCustomerReviews",
    ]
    for selector in selectors:
        text = selector_text(page, selector, timeout=900)
        if text:
            value = parse_int(text)
            if value is not None:
                return value
    body = selector_text(page, "body", timeout=1200)
    match = re.search(r"([\d,]+)\s+(?:global\s+ratings|ratings|customer reviews)", body, flags=re.I)
    return int(match.group(1).replace(",", "")) if match else None


def extract_star_distribution(page: Page) -> Dict[str, float]:
    distribution: Dict[str, float] = {}
    try:
        rows = page.locator("#histogramTable tr, .a-histogram-row")
        for idx in range(min(rows.count(), 8)):
            text = clean_text(rows.nth(idx).inner_text(timeout=700))
            star_match = re.search(r"([1-5])\s*star", text, flags=re.I)
            percent_match = re.search(r"(\d+(?:\.\d+)?)\s*%", text)
            if star_match and percent_match:
                distribution[star_match.group(1)] = float(percent_match.group(1))
    except Exception:
        pass
    if len(distribution) < 5:
        body = selector_text(page, "body", timeout=1200)
        for star, pct in re.findall(r"([1-5])\s*star\s+(\d+(?:\.\d+)?)\s*%", body, flags=re.I):
            distribution.setdefault(star, float(pct))
    return {str(star): distribution.get(str(star), 0.0) for star in range(5, 0, -1)}


def extract_seller_status(page: Page) -> str:
    body = selector_text(page, "body", timeout=1500)
    match = re.search(r"New\s*\((\d+)\)\s*from", body, flags=re.I)
    if match and int(match.group(1)) > 1:
        return f"疑似跟卖：New ({match.group(1)}) from"
    return ""


def detect_aplus(page: Page) -> str:
    for selector in ["#aplus", "#aplus_feature_div", "[id^='aplus']", ".aplus-v2"]:
        if locator_visible(page, selector, timeout=800):
            return "是"
    body = selector_text(page, "body", timeout=1000).lower()
    return "是" if "from the manufacturer" in body else "否"


def make_star_image(
    image_path: Path,
    rating: str,
    review_count: Optional[int],
    distribution: Dict[str, float],
) -> None:
    image_path.parent.mkdir(parents=True, exist_ok=True)
    width, height = 520, 380
    img = PILImage.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    try:
        font_title = ImageFont.truetype("arial.ttf", 24)
        font_main = ImageFont.truetype("arial.ttf", 22)
        font_small = ImageFont.truetype("arial.ttf", 18)
    except Exception:
        font_title = ImageFont.load_default()
        font_main = ImageFont.load_default()
        font_small = ImageFont.load_default()
    draw.rectangle([0, 0, width - 1, height - 1], outline=(210, 210, 210), width=2)
    draw.text((24, 22), "Customer reviews", fill=(20, 20, 20), font=font_title)
    rating_text = f"{rating or 'N/A'} out of 5"
    draw.text((24, 62), f"★ {rating_text}", fill=(178, 102, 0), font=font_main)
    count_text = f"{review_count:,} global ratings" if review_count is not None else "N/A global ratings"
    draw.text((24, 98), count_text, fill=(70, 70, 70), font=font_small)
    y = 140
    for star in ["5", "4", "3", "2", "1"]:
        pct = float(distribution.get(star, 0.0) or 0.0)
        draw.text((28, y - 2), f"{star} star", fill=(40, 40, 40), font=font_small)
        bar_x, bar_y, bar_w, bar_h = 122, y, 270, 18
        draw.rectangle([bar_x, bar_y, bar_x + bar_w, bar_y + bar_h], outline=(220, 220, 220), fill=(245, 245, 245))
        fill_w = int(bar_w * max(0, min(pct, 100)) / 100)
        draw.rectangle([bar_x, bar_y, bar_x + fill_w, bar_y + bar_h], fill=(255, 193, 77))
        draw.text((410, y - 2), f"{pct:.0f}%", fill=(40, 40, 40), font=font_small)
        y += 35
    draw.text((24, 333), "How customer reviews and ratings work", fill=(30, 90, 160), font=font_small)
    img.save(image_path)


def take_price_screenshot(page: Page, image_path: Path) -> bool:
    try:
        image_path.parent.mkdir(parents=True, exist_ok=True)
        page.set_viewport_size({"width": 1400, "height": 900})
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(500)
        page.screenshot(path=str(image_path), full_page=False)
        return True
    except Exception as exc:
        logging.warning("Price screenshot failed: %s", repr(exc))
        return False


def estimate_bad_reviews(review_count: Optional[int], distribution: Dict[str, float]) -> Optional[float]:
    if review_count is None:
        return None
    bad_pct = sum(float(distribution.get(str(star), 0.0) or 0.0) for star in [1, 2, 3]) / 100
    return review_count * bad_pct


def load_latest_snapshot(cache_dir: Path) -> Dict[str, Any]:
    path = cache_dir / "latest_snapshot.json"
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        logging.warning("Failed to read latest snapshot: %s", path)
        return {}


def write_json(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def collect_page_data(
    page: Page,
    row: InputRow,
    zipcode: str,
    cache_dir: Path,
    previous_snapshot: Dict[str, Any],
) -> Dict[str, Any]:
    title = get_title(page)
    cart_status, cart_debug = detect_cart_status(page)
    breadcrumb, breadcrumb_source = extract_breadcrumb(page)
    rank_text, rank_source = extract_rank_text(page)
    big_rank, small_rank = parse_ranks_from_text(rank_text)
    price_info = extract_prices(page)
    rating = extract_rating(page)
    review_count = extract_review_count(page)
    distribution = extract_star_distribution(page)
    seller_status = extract_seller_status(page)
    aplus = detect_aplus(page)
    captcha = is_captcha(page)
    previous = previous_snapshot.get(row.child_asin, {})
    review_added = ""
    if review_count is not None and isinstance(previous.get("review_count"), int):
        review_added = str(review_count - previous["review_count"])
    elif review_count is not None:
        review_added = "0"
    bad_estimate = estimate_bad_reviews(review_count, distribution)
    previous_bad = previous.get("bad_review_estimate")
    new_bad_review = "否"
    if bad_estimate is not None and isinstance(previous_bad, (int, float)) and bad_estimate > float(previous_bad) + 0.01:
        new_bad_review = "是"
    big_rank_display, big_rank_red = rank_with_baseline(big_rank, previous.get("big_rank", ""))
    small_rank_display, small_rank_red = rank_with_baseline(small_rank, previous.get("small_rank", ""))
    evidence_dir = cache_dir / "evidence" / today_str()
    image_key = safe_filename(row.child_asin or row.child_sku or "asin")
    price_image = evidence_dir / f"{image_key}_price_{zipcode}_{now_stamp()}.png"
    price_image_ok = take_price_screenshot(page, price_image)
    star_image = evidence_dir / f"{image_key}_stars_{now_stamp()}.png"
    make_star_image(star_image, rating, review_count, distribution)
    modules: List[Tuple[str, str, str]] = []
    if captcha:
        modules.append(("P0", "页面风控/CAPTCHA", "页面出现 CAPTCHA 或机器人校验，无法可信抓取。"))
    if not title:
        modules.append(("P1", "文案", "未抓取到标题文案。"))
    if cart_status in {"不可售/无购物车", "未识别/无购物车"}:
        modules.append(("P1", "购物车", f"邮编 {zipcode} 下未识别到可购买按钮。"))
    if new_bad_review == "是":
        modules.append(("P1", "新增差评", "按 1-3 星占比估算的差评数较上次增加。"))
    if seller_status:
        modules.append(("P1", "跟卖情况", seller_status))
    if not breadcrumb:
        modules.append(("P2", "类目节点", "顶部面包屑路径缺失。"))
    if not big_rank:
        modules.append(("P2", "大类排名", "Best Sellers Rank 未抓取到大类排名。"))
    if not price_info.get("current_price"):
        modules.append(("P2", "价格", "主价格未抓取到。"))
    priority_order = {"P0": 0, "P1": 1, "P2": 2}
    highest = sorted((item[0] for item in modules), key=lambda p: priority_order.get(p, 99))[0] if modules else ""
    return {
        "date": today_str(),
        "project_name": row.project_name,
        "parent_asin": row.parent_asin,
        "child_sku": row.child_sku,
        "child_asin": row.child_asin,
        "url": row.child_url,
        "zipcode": zipcode,
        "zipcode_path": [zipcode],
        "cart_status": cart_status,
        "cart_debug": cart_debug,
        "title": title,
        "aplus": aplus,
        "rating": rating,
        "review_count": review_count,
        "review_added": review_added,
        "star_distribution": distribution,
        "star_image": str(star_image) if star_image.exists() else "",
        "new_bad_review": new_bad_review,
        "bad_review_estimate": bad_estimate,
        "seller_status": seller_status,
        "breadcrumb": breadcrumb,
        "breadcrumb_source": breadcrumb_source,
        "rank_source": rank_source,
        "big_rank": big_rank,
        "small_rank": small_rank,
        "big_rank_display": big_rank_display,
        "small_rank_display": small_rank_display,
        "big_rank_red": big_rank_red,
        "small_rank_red": small_rank_red,
        "price_info": price_info,
        "price_image": str(price_image) if price_image_ok else "",
        "remark": row.remark,
        "modules": modules,
        "highest_priority": highest,
        "captcha": captcha,
        "valid_result": (not captcha) and bool(title or price_info.get("current_price") or review_count is not None),
    }


def inspect_row_with_zipcodes(
    browser: Browser,
    row: InputRow,
    cache_dir: Path,
    previous_snapshot: Dict[str, Any],
) -> Dict[str, Any]:
    context = browser.new_context(
        locale="en-US",
        timezone_id="America/Los_Angeles",
        viewport={"width": 1400, "height": 900},
        user_agent=(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        ),
    )
    page = context.new_page()
    zipcode_path: List[str] = []
    last_result: Optional[Dict[str, Any]] = None
    try:
        for zipcode in ZIPCODES:
            zipcode_path.append(zipcode)
            set_zipcode(page, zipcode)
            ok, error = goto_with_retry(page, row.child_url)
            if not ok:
                last_result = page_error_result(row, zipcode, zipcode_path, error)
                continue
            result = collect_page_data(page, row, zipcode, cache_dir, previous_snapshot)
            result["zipcode_path"] = list(zipcode_path)
            last_result = result
            if result["cart_status"] in {"有购物车", "有购买选项", "购物车区域存在但按钮未识别"}:
                break
        if last_result is None:
            last_result = page_error_result(row, ZIPCODES[-1], zipcode_path, "No attempt result")
        return last_result
    finally:
        context.close()


def page_error_result(row: InputRow, zipcode: str, zipcode_path: List[str], error: str) -> Dict[str, Any]:
    return {
        "date": today_str(),
        "project_name": row.project_name,
        "parent_asin": row.parent_asin,
        "child_sku": row.child_sku,
        "child_asin": row.child_asin,
        "url": row.child_url,
        "zipcode": zipcode,
        "zipcode_path": list(zipcode_path),
        "cart_status": "页面打开失败",
        "cart_debug": {"error": error},
        "title": "",
        "aplus": "否",
        "rating": "",
        "review_count": None,
        "review_added": "",
        "star_distribution": {str(star): 0.0 for star in range(5, 0, -1)},
        "star_image": "",
        "new_bad_review": "否",
        "bad_review_estimate": None,
        "seller_status": "",
        "breadcrumb": "",
        "breadcrumb_source": "",
        "rank_source": "Best Sellers Rank/Product details",
        "big_rank": "",
        "small_rank": "",
        "big_rank_display": "",
        "small_rank_display": "",
        "big_rank_red": False,
        "small_rank_red": False,
        "price_info": {
            "list_price": "",
            "typical_price": "",
            "has_strike": "否",
            "current_price": "",
            "strike_percent": "",
            "prime_discount": "",
            "coupon": "",
            "multi_buy_discount": "",
            "price_module_selector": "",
        },
        "price_image": "",
        "remark": row.remark,
        "modules": [("P0", "页面打开失败", error[:300])],
        "highest_priority": "P0",
        "captcha": False,
        "valid_result": False,
    }


def build_daily_row(result: Dict[str, Any]) -> List[Any]:
    price = result.get("price_info", {})
    remark_parts = [f"邮编检查：{' / '.join(result.get('zipcode_path') or [])}"]
    if result.get("remark"):
        remark_parts.append(str(result["remark"]))
    if result.get("breadcrumb_source"):
        remark_parts.append(f"类目来源：顶部面包屑 {result['breadcrumb_source']}")
    if result.get("rank_source"):
        remark_parts.append("排名来源：Best Sellers Rank")
    return [
        result.get("date", ""),
        result.get("parent_asin", ""),
        result.get("child_sku", ""),
        result.get("child_asin", ""),
        "是" if result.get("modules") else "否",
        result.get("cart_status", ""),
        "标题存在" if result.get("title") else "标题缺失",
        result.get("aplus", ""),
        result.get("rating", ""),
        result.get("review_count") if result.get("review_count") is not None else "",
        result.get("review_added", ""),
        "",
        result.get("new_bad_review", "否"),
        result.get("seller_status", ""),
        result.get("breadcrumb", ""),
        result.get("big_rank_display", "") or result.get("big_rank", ""),
        result.get("small_rank_display", "") or result.get("small_rank", ""),
        price.get("list_price", ""),
        price.get("typical_price", ""),
        price.get("has_strike", "否"),
        price.get("current_price", ""),
        price.get("strike_percent", ""),
        price.get("prime_discount", ""),
        price.get("coupon", ""),
        price.get("multi_buy_discount", ""),
        "",
        "；".join(remark_parts),
        "",
    ]


def build_summary_rows(results: List[Dict[str, Any]]) -> List[List[Any]]:
    rows: List[List[Any]] = []
    for result in results:
        modules = result.get("modules") or []
        if not modules:
            continue
        module_names = "；".join(dict.fromkeys(item[1] for item in modules))
        summary = "；".join(item[2] for item in modules)
        key_changes: List[str] = []
        if result.get("review_added") not in ("", None):
            key_changes.append(f"评论新增数：{result.get('review_added')}")
        if result.get("big_rank_display"):
            key_changes.append(f"大类排名：{result.get('big_rank_display')}")
        if result.get("small_rank_display"):
            key_changes.append(f"小类排名：{result.get('small_rank_display')}")
        if result.get("zipcode_path"):
            key_changes.append(f"邮编检查：{' / '.join(result.get('zipcode_path'))}")
        highest = result.get("highest_priority") or "P2"
        rows.append(
            [
                result.get("date", ""),
                result.get("parent_asin", ""),
                result.get("child_asin", ""),
                "异常",
                highest,
                module_names,
                "是",
                summary,
                "；".join(key_changes),
                "见明细Sheet截图列",
                suggest_action(highest, module_names),
                "运营/客服/广告负责人确认并记录处理动作",
                "待处理",
                result.get("remark", ""),
            ]
        )
    return rows


def suggest_action(priority: str, modules: str) -> str:
    if "页面风控" in modules or "页面打开失败" in modules:
        return "人工复核页面可访问性，确认是否为 CAPTCHA/网络/页面临时失败。"
    if "购物车" in modules:
        return "核查库存、配送模板、Buy Box、邮编覆盖和报价状态。"
    if "新增差评" in modules:
        return "查看新增低星评论内容，安排客服与产品侧复盘。"
    if "跟卖" in modules:
        return "核对 Offer 列表，必要时发起品牌投诉或跟卖处理。"
    return "人工复核异常模块并补充处理结论。"


def unique_sheet_name(existing: Iterable[str], base: str) -> str:
    existing_set = set(existing)
    if base not in existing_set:
        return base[:31]
    counter = 1
    while True:
        suffix = f"-{counter}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        if candidate not in existing_set:
            return candidate
        counter += 1


def unique_exception_sheet_name(existing: Iterable[str], date_value: str) -> str:
    base = f"{date_value}异常汇总"
    if base not in set(existing):
        return base
    counter = 1
    while True:
        candidate = f"{date_value}-{counter}异常汇总"
        if candidate not in set(existing):
            return candidate[:31]
        counter += 1


def style_header(ws: Any) -> None:
    fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def set_common_sheet_style(ws: Any, headers: List[str]) -> None:
    widths = {
        "A": 16,
        "B": 14,
        "C": 16,
        "D": 14,
        "E": 12,
        "F": 18,
        "G": 18,
        "H": 14,
        "I": 12,
        "J": 12,
        "K": 12,
        "L": 48,
        "M": 16,
        "N": 24,
        "O": 42,
        "P": 22,
        "Q": 22,
        "R": 14,
        "S": 14,
        "T": 12,
        "U": 18,
        "V": 14,
        "W": 18,
        "X": 18,
        "Y": 22,
        "Z": 74,
        "AA": 46,
        "AB": 18,
    }
    for idx in range(1, len(headers) + 1):
        letter = get_column_letter(idx)
        ws.column_dimensions[letter].width = widths.get(letter, 18)
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def set_summary_style(ws: Any) -> None:
    for idx in range(1, len(SUMMARY_HEADERS) + 1):
        letter = get_column_letter(idx)
        ws.column_dimensions[letter].width = 18 if idx not in {8, 9, 10, 11, 12, 14} else 34
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def add_scaled_image(ws: Any, image_path: str, cell_ref: str, display_width: int) -> bool:
    if not image_path:
        return False
    path = Path(image_path)
    if not path.exists():
        return False
    try:
        with PILImage.open(path) as img:
            width, height = img.size
        xl_img = XLImage(str(path))
        xl_img.width = display_width
        xl_img.height = max(1, int(display_width * height / width))
        ws.add_image(xl_img, cell_ref)
        return True
    except Exception as exc:
        logging.warning("Embed image failed %s: %s", image_path, repr(exc))
        return False


def save_workbook_with_fallback(wb: Workbook, target: Path) -> Tuple[Path, bool]:
    try:
        wb.save(target)
        return target, False
    except PermissionError:
        fallback = target.with_name(f"{target.stem}_updated_{now_stamp()}{target.suffix}")
        wb.save(fallback)
        logging.warning("Workbook occupied, saved fallback: %s", fallback)
        return fallback, True


def write_total_workbook(project_paths: Dict[str, Path], results: List[Dict[str, Any]], summary_rows: List[List[Any]]) -> Tuple[Path, bool, str]:
    out_path = project_paths["output"] / "ASIN检查总表.xlsx"
    if out_path.exists():
        wb = load_workbook(out_path)
    else:
        wb = Workbook()
        if wb.active and wb.active.title == "Sheet":
            wb.remove(wb.active)
    for sheet_name in list(wb.sheetnames):
        if "异常汇总" in sheet_name:
            del wb[sheet_name]
    summary_name = f"{today_str()}异常汇总"
    summary_ws = wb.create_sheet(summary_name, 0)
    summary_ws._images = []
    summary_ws.append(SUMMARY_HEADERS)
    for row in summary_rows:
        summary_ws.append(row)
    style_header(summary_ws)
    set_summary_style(summary_ws)

    daily_name = unique_sheet_name(wb.sheetnames, today_str())
    daily_ws = wb.create_sheet(daily_name)
    daily_ws._images = []
    daily_ws.append(DAILY_HEADERS)
    parent_review_cache: Dict[str, Optional[int]] = {}
    for result in results:
        daily_ws.append(build_daily_row(result))
        excel_row = daily_ws.max_row
        daily_ws.row_dimensions[excel_row].height = 170
        parent = result.get("parent_asin") or result.get("child_asin")
        review_count = result.get("review_count")
        should_embed_star = True
        if parent in parent_review_cache and parent_review_cache[parent] == review_count:
            should_embed_star = False
        else:
            parent_review_cache[parent] = review_count
        if should_embed_star:
            add_scaled_image(daily_ws, result.get("star_image", ""), f"L{excel_row}", 360)
        add_scaled_image(daily_ws, result.get("price_image", ""), f"Z{excel_row}", 560)
        if result.get("big_rank_red"):
            daily_ws.cell(excel_row, DAILY_HEADERS.index("大类排名") + 1).font = Font(color="FF0000")
        if result.get("small_rank_red"):
            daily_ws.cell(excel_row, DAILY_HEADERS.index("小类排名") + 1).font = Font(color="FF0000")
    style_header(daily_ws)
    set_common_sheet_style(daily_ws, DAILY_HEADERS)
    saved_path, updated = save_workbook_with_fallback(wb, out_path)
    return saved_path, updated, daily_name


def write_exception_workbook(project_paths: Dict[str, Path], summary_rows: List[List[Any]]) -> Tuple[Path, bool, str]:
    out_path = project_paths["output"] / "ASIN异常汇总表.xlsx"
    if out_path.exists():
        wb = load_workbook(out_path)
    else:
        wb = Workbook()
        if wb.active and wb.active.title == "Sheet":
            wb.remove(wb.active)
    sheet_name = unique_exception_sheet_name(wb.sheetnames, today_str())
    ws = wb.create_sheet(sheet_name)
    ws._images = []
    ws.append(SUMMARY_HEADERS)
    for row in summary_rows:
        ws.append(row)
    style_header(ws)
    set_summary_style(ws)
    saved_path, updated = save_workbook_with_fallback(wb, out_path)
    return saved_path, updated, sheet_name


def snapshot_from_results(results: List[Dict[str, Any]]) -> Dict[str, Any]:
    snapshot: Dict[str, Any] = {}
    for result in results:
        asin = result.get("child_asin")
        if not asin:
            continue
        snapshot[asin] = {
            "date": result.get("date"),
            "parent_asin": result.get("parent_asin"),
            "child_sku": result.get("child_sku"),
            "cart_status": result.get("cart_status"),
            "rating": result.get("rating"),
            "review_count": result.get("review_count"),
            "bad_review_estimate": result.get("bad_review_estimate"),
            "star_distribution": result.get("star_distribution"),
            "breadcrumb": result.get("breadcrumb"),
            "big_rank": result.get("big_rank"),
            "small_rank": result.get("small_rank"),
            "current_price": (result.get("price_info") or {}).get("current_price"),
            "has_strike": (result.get("price_info") or {}).get("has_strike"),
        }
    return snapshot


def baseline_quality_ok(results: List[Dict[str, Any]], total: int) -> Tuple[bool, str]:
    if total == 0:
        return False, "无检查行"
    valid_count = sum(1 for result in results if result.get("valid_result"))
    captcha_count = sum(1 for result in results if result.get("captcha"))
    captcha_ratio = captcha_count / total if total else 1
    min_valid = max(1, total // 2)
    ok = valid_count >= min_valid and captcha_ratio < 0.40
    reason = f"valid={valid_count}/{total}, captcha_ratio={captcha_ratio:.1%}, min_valid={min_valid}"
    return ok, reason


def run_project(project_name: str, browser: Optional[Browser]) -> Dict[str, Any]:
    project_paths = create_project_dirs(project_name)
    log_path = project_paths["cache"] / f"run_{today_str()}_{now_stamp()}.log"
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logging.getLogger().addHandler(file_handler)
    try:
        rows = read_input_rows(project_name)
        previous_snapshot = load_latest_snapshot(project_paths["cache"])
        results: List[Dict[str, Any]] = []
        if rows and browser is None:
            raise RuntimeError("Playwright browser is not available")
        for idx, row in enumerate(rows, start=1):
            logging.info("Inspect row %s/%s: %s", idx, len(rows), row.child_asin)
            assert browser is not None
            result = inspect_row_with_zipcodes(browser, row, project_paths["cache"], previous_snapshot)
            results.append(result)
        raw_path = project_paths["cache"] / f"raw_results_{today_str()}_{now_stamp()}.json"
        snapshot_path = project_paths["cache"] / f"snapshot_{today_str()}_{now_stamp()}.json"
        snapshot = snapshot_from_results(results)
        write_json(raw_path, results)
        write_json(snapshot_path, snapshot)
        quality_ok, quality_reason = baseline_quality_ok(results, len(rows))
        latest_updated = False
        if quality_ok:
            write_json(project_paths["cache"] / "latest_snapshot.json", snapshot)
            latest_updated = True
        else:
            logging.warning("Skip latest snapshot update: %s", quality_reason)
        summary_rows = build_summary_rows(results)
        total_path = None
        exception_path = None
        total_updated = False
        exception_updated = False
        daily_sheet = ""
        exception_sheet = ""
        if rows:
            total_path, total_updated, daily_sheet = write_total_workbook(project_paths, results, summary_rows)
            exception_path, exception_updated, exception_sheet = write_exception_workbook(project_paths, summary_rows)
        return {
            "project": project_name,
            "rows": len(rows),
            "exception_count": len(summary_rows),
            "total_workbook": str(total_path) if total_path else "",
            "exception_workbook": str(exception_path) if exception_path else "",
            "daily_sheet": daily_sheet,
            "exception_sheet": exception_sheet,
            "updated_files": [str(path) for path, flag in [(total_path, total_updated), (exception_path, exception_updated)] if flag and path],
            "latest_snapshot_updated": latest_updated,
            "baseline_quality": quality_reason,
            "raw_results": str(raw_path),
            "snapshot": str(snapshot_path),
            "log": str(log_path),
            "zipcode_findings": zipcode_findings(results),
            "breadcrumb_confirmed": all((not result.get("breadcrumb")) or result.get("breadcrumb_source") in BREADCRUMB_SELECTORS for result in results),
        }
    finally:
        logging.getLogger().removeHandler(file_handler)
        file_handler.close()


def zipcode_findings(results: List[Dict[str, Any]]) -> List[str]:
    findings: List[str] = []
    for result in results:
        path = result.get("zipcode_path") or []
        status = result.get("cart_status")
        if status in {"有购物车", "有购买选项", "购物车区域存在但按钮未识别"} and len(path) > 1:
            findings.append(f"{result.get('child_asin')} 使用邮编 {result.get('zipcode')} 识别到{status}（路径：{' / '.join(path)}）")
    return findings


def configure_logging() -> None:
    ROOT.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.StreamHandler(sys.stdout),
            logging.FileHandler(ROOT / f"amazon_frontend_check_{today_str()}_{now_stamp()}.log", encoding="utf-8"),
        ],
    )


def launch_browser(playwright: Any) -> Browser:
    try:
        return playwright.chromium.launch(headless=True)
    except PlaywrightError as exc:
        logging.warning("Bundled Chromium launch failed, try msedge channel: %s", repr(exc))
        return playwright.chromium.launch(channel="msedge", headless=True)


def main() -> int:
    ensure_root()
    configure_logging()
    logging.info("Amazon ASIN frontend monitor start. Root=%s", ROOT)
    moved = move_new_inputs()
    if moved:
        logging.info("Moved desktop inputs for projects: %s", ", ".join(sorted(set(moved))))
    projects = discover_existing_projects()
    if not projects:
        summary = {
            "script": str(ROOT / "amazon_frontend_check.py"),
            "projects": [],
            "message": "未发现桌面基础表或既有项目目录，本次未生成工作簿。",
        }
        write_json(ROOT / f"last_run_summary_{today_str()}_{now_stamp()}.json", summary)
        write_json(ROOT / "last_run_summary.json", summary)
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return 0
    run_summaries: List[Dict[str, Any]] = []
    with sync_playwright() as playwright:
        browser = launch_browser(playwright)
        try:
            for project_name in projects:
                run_summaries.append(run_project(project_name, browser))
        finally:
            browser.close()
    summary = {
        "script": str(ROOT / "amazon_frontend_check.py"),
        "projects": run_summaries,
        "updated_files": [path for item in run_summaries for path in item.get("updated_files", [])],
        "total_exceptions": sum(item.get("exception_count", 0) for item in run_summaries),
    }
    summary_path = ROOT / f"last_run_summary_{today_str()}_{now_stamp()}.json"
    write_json(summary_path, summary)
    write_json(ROOT / "last_run_summary.json", summary)
    logging.info("Run summary saved: %s", summary_path)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
