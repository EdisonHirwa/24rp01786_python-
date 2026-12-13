"""Rainforest API client, image downloader, and Excel exporter for The Click Ltd."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
import os
from pathlib import Path
import re
from typing import Any
from urllib.parse import urlparse

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import requests

RAINFOREST_ENDPOINT = "https://api.rainforestapi.com/request"
COMMISSION_RATE = 0.10
EXCEL_HEADERS = [
    "Product_Name",
    "Product_Price",
    "Commission_fee",
    "Total_price",
    "global_rating",
    "retailer_name",
    "Retailer_email",
    "Product_picture_name",
]


class RainforestAPIError(RuntimeError):
    """Raised when Rainforest API fails or returns an error response."""


def sanitize_filename_part(value: str, fallback: str) -> str:
    """Sanitize user-supplied strings for safe file naming."""
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", (value or "").strip()).strip("_")
    return cleaned or fallback


def build_excel_filename(first_name: str, last_name: str, reg_number: str) -> str:
    """Build the required YourfirstName_LastName_registrationNumber.xlsx filename."""
    fn = sanitize_filename_part(first_name, "FirstName")
    ln = sanitize_filename_part(last_name, "LastName")
    reg = sanitize_filename_part(reg_number, "RegistrationNumber")
    return f"{fn}_{ln}_{reg}.xlsx"


def _parse_price(price_obj: Any) -> float | None:
    """Extract a numeric USD price from a Rainforest price object."""
    if isinstance(price_obj, (int, float)):
        return round(float(price_obj), 2)
    if not isinstance(price_obj, dict):
        return None

    value = price_obj.get("value")
    if isinstance(value, (int, float)):
        return round(float(value), 2)

    raw = price_obj.get("raw")
    if isinstance(raw, str):
        match = re.search(r"([\d,]+(?:\.\d{1,2})?)", raw)
        if match:
            try:
                return round(float(match.group(1).replace(",", "")), 2)
            except ValueError:
                return None
    return None


def _derive_retailer_name(item: dict[str, Any]) -> str:
    """Determine retailer name from Rainforest search item fields."""
    for key in ("seller_info", "seller", "merchant"):
        nested = item.get(key)
        if isinstance(nested, dict) and nested.get("name"):
            return str(nested["name"]).strip()
        if isinstance(nested, str) and nested.strip():
            return nested.strip()

    brand = item.get("brand")
    if isinstance(brand, str) and brand.strip():
        return brand.strip()

    if item.get("is_prime"):
        return "Amazon.com"
    return "Amazon Marketplace"


def _derive_retailer_email(item: dict[str, Any], retailer_name: str) -> str:
    """Determine or derive a retailer contact email."""
    for key in ("seller_info", "seller", "merchant"):
        nested = item.get(key)
        if isinstance(nested, dict) and nested.get("email"):
            return str(nested["email"]).strip()

    lowered = retailer_name.strip().lower()
    if lowered.startswith("amazon"):
        return "support@amazon.com"

    slug = re.sub(r"[^a-z0-9]+", "", lowered)
    if not slug:
        return "support@amazon.com"
    return f"contact@{slug}.com"


def _fetch_single_product_seller(
    asin: str,
    api_key: str,
    amazon_domain: str = "amazon.com",
    timeout: int = 25,
) -> tuple[str | None, str | None]:
    """Fetch buybox seller and brand for an ASIN via Rainforest type=product."""
    try:
        resp = requests.get(
            RAINFOREST_ENDPOINT,
            params={
                "api_key": api_key,
                "type": "product",
                "amazon_domain": amazon_domain,
                "asin": asin,
            },
            timeout=timeout,
        )
        resp.raise_for_status()
        payload = resp.json()
    except (requests.RequestException, ValueError):
        return None, None

    product = payload.get("product") or {}
    buybox = product.get("buybox_winner") or {}
    fulfillment = buybox.get("fulfillment") or {}

    if fulfillment.get("is_sold_by_amazon"):
        return "Amazon.com", "support@amazon.com"

    third_party = fulfillment.get("third_party_seller") or {}
    seller_name = third_party.get("name") or product.get("brand")
    if isinstance(seller_name, str) and seller_name.strip():
        clean_name = seller_name.strip()
        return clean_name, _derive_retailer_email({}, clean_name)

    return None, None


def fetch_amazon_products(
    product_name: str,
    api_key: str,
    amazon_domain: str = "amazon.com",
    enrich_sellers: bool = False,
    max_enrich: int = 8,
    timeout: int = 30,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Query Rainforest API for Amazon products matching `product_name`."""
    query = (product_name or "").strip()
    if not query:
        raise ValueError("Please enter a product name to search.")
    if not (api_key or "").strip():
        raise RainforestAPIError(
            "RAINFOREST_API_KEY is missing. Set it in your .env file or provide it in the form."
        )

    params = {
        "api_key": api_key.strip(),
        "type": "search",
        "amazon_domain": amazon_domain,
        "search_term": query,
    }

    try:
        response = requests.get(RAINFOREST_ENDPOINT, params=params, timeout=timeout)
    except requests.RequestException as exc:
        raise RainforestAPIError(f"Failed to connect to Rainforest API: {exc}") from exc

    try:
        payload = response.json()
    except ValueError as exc:
        raise RainforestAPIError(
            f"Rainforest API returned invalid JSON (HTTP {response.status_code})."
        ) from exc

    req_info = payload.get("request_info") or {}
    if response.status_code >= 400 or req_info.get("success") is False:
        message = (
            req_info.get("message")
            or payload.get("message")
            or f"Rainforest API request failed with HTTP {response.status_code}."
        )
        raise RainforestAPIError(message)

    raw_results = payload.get("search_results") or []
    products: list[dict[str, Any]] = []

    for idx, item in enumerate(raw_results, start=1):
        title = (item.get("title") or "").strip()
        if not title:
            continue

        price = _parse_price(item.get("price"))
        if price is None:
            continue

        commission = round(price * COMMISSION_RATE, 2)
        total_price = round(price + commission, 2)
        retailer_name = _derive_retailer_name(item)
        retailer_email = _derive_retailer_email(item, retailer_name)
        rating = item.get("rating")

        products.append(
            {
                "index": idx,
                "asin": item.get("asin") or f"ITEM{idx}",
                "Product_Name": title,
                "Product_Price": price,
                "Commission_fee": commission,
                "Total_price": total_price,
                "global_rating": rating if rating is not None else "N/A",
                "ratings_total": item.get("ratings_total"),
                "retailer_name": retailer_name,
                "Retailer_email": retailer_email,
                "Product_picture_name": "",
                "image_url": item.get("image") or "",
                "product_link": item.get("link") or "",
                "is_prime": bool(item.get("is_prime")),
            }
        )

    if enrich_sellers and products:
        targets = [p for p in products[:max_enrich] if p.get("asin")]
        with ThreadPoolExecutor(max_workers=4) as executor:
            future_map = {
                executor.submit(
                    _fetch_single_product_seller, p["asin"], api_key.strip(), amazon_domain
                ): p
                for p in targets
            }
            for future in as_completed(future_map):
                product = future_map[future]
                seller_name, seller_email = future.result()
                if seller_name:
                    product["retailer_name"] = seller_name
                    product["Retailer_email"] = seller_email

    metadata = {
        "amazon_url": (payload.get("request_metadata") or {}).get("amazon_url")
        or f"https://www.{amazon_domain}/s?k={query.replace(' ', '+')}",
        "credits_remaining": req_info.get("credits_remaining"),
        "total_raw_results": len(raw_results),
    }
    return products, metadata


def _guess_image_extension(url: str, content_type: str | None) -> str:
    """Resolve safe image file extension from response Content-Type or URL path."""
    if content_type:
        ct = content_type.split(";")[0].strip().lower()
        mapping = {
            "image/jpeg": ".jpg",
            "image/jpg": ".jpg",
            "image/png": ".png",
            "image/webp": ".webp",
            "image/gif": ".gif",
        }
        if ct in mapping:
            return mapping[ct]

    ext = Path(urlparse(url).path).suffix.lower()
    if ext in {".jpg", ".jpeg", ".png", ".webp", ".gif"}:
        return ".jpg" if ext == ".jpeg" else ext
    return ".jpg"


def _download_one_image(
    product: dict[str, Any], output_dir: Path, timeout: int = 15
) -> str:
    """Download a single product image into `output_dir` and return its filename."""
    image_url = product.get("image_url") or ""
    if not image_url:
        return "unavailable"

    try:
        resp = requests.get(image_url, timeout=timeout)
        resp.raise_for_status()
    except requests.RequestException:
        return "unavailable"

    ext = _guess_image_extension(image_url, resp.headers.get("Content-Type"))
    asin_part = sanitize_filename_part(str(product.get("asin") or ""), f"item{product['index']}")
    title_slug = sanitize_filename_part(product["Product_Name"][:30], "product").lower()
    filename = f"{asin_part}_{product['index']}_{title_slug}{ext}"
    target = output_dir / filename
    target.write_bytes(resp.content)
    return filename


def download_product_images(
    products: list[dict[str, Any]], output_dir: Path
) -> list[dict[str, Any]]:
    """Download all product images concurrently into `Online_Pictures`."""
    output_dir.mkdir(parents=True, exist_ok=True)
    if not products:
        return products

    with ThreadPoolExecutor(max_workers=8) as executor:
        future_map = {
            executor.submit(_download_one_image, product, output_dir): product
            for product in products
        }
        for future in as_completed(future_map):
            product = future_map[future]
            product["Product_picture_name"] = future.result()

    return products


def save_products_to_excel(
    products: list[dict[str, Any]],
    desktop_dir: Path,
    exports_dir: Path,
    first_name: str,
    last_name: str,
    reg_number: str,
    search_term: str,
) -> dict[str, str]:
    """Create the formatted Excel workbook and save it to Desktop and exports."""
    filename = build_excel_filename(first_name, last_name, reg_number)
    wb = Workbook()
    ws = wb.active
    ws.title = "Amazon Products"

    # Title banner rows
    ws["A1"] = "The Click Ltd — Amazon.com Product Search Report"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws["A2"] = (
        "Location: Kigali City Tower (KCT), 8th Floor, Nyarugenge, Kigali | "
        f"Search Term: {search_term} | "
        f"Generated: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}"
    )
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="475569")
    ws.merge_cells("A1:H1")
    ws.merge_cells("A2:H2")

    header_row = 4
    header_fill = PatternFill(start_color="0F4C81", end_color="0F4C81", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    for col_idx, header in enumerate(EXCEL_HEADERS, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[header_row].height = 24

    for offset, product in enumerate(products, start=1):
        row_idx = header_row + offset
        row_values = [
            product["Product_Name"],
            product["Product_Price"],
            product["Commission_fee"],
            product["Total_price"],
            product["global_rating"],
            product["retailer_name"],
            product["Retailer_email"],
            product["Product_picture_name"],
        ]
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx == 1))
            if col_idx in (2, 3, 4):
                cell.number_format = "$#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 5:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    if products:
        total_row = header_row + len(products) + 1
        ws.cell(row=total_row, column=1, value="Summary Totals").font = Font(bold=True)
        for col_idx in (2, 3, 4):
            col_letter = get_column_letter(col_idx)
            cell = ws.cell(
                row=total_row,
                column=col_idx,
                value=f"=SUM({col_letter}{header_row + 1}:{col_letter}{total_row - 1})",
            )
            cell.font = Font(bold=True)
            cell.number_format = "$#,##0.00"
            cell.alignment = Alignment(horizontal="right", vertical="center")

    column_widths = {
        1: 48,
        2: 16,
        3: 18,
        4: 16,
        5: 15,
        6: 24,
        7: 30,
        8: 34,
    }
    for col_idx, width in column_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A5"

    exports_dir.mkdir(parents=True, exist_ok=True)
    export_path = exports_dir / filename
    wb.save(export_path)

    desktop_saved_path = ""
    try:
        desktop_dir.mkdir(parents=True, exist_ok=True)
        desktop_target = desktop_dir / filename
        wb.save(desktop_target)
        desktop_saved_path = str(desktop_target)
    except OSError:
        desktop_saved_path = ""

    return {
        "filename": filename,
        "export_path": str(export_path),
        "desktop_path": desktop_saved_path,
    }
