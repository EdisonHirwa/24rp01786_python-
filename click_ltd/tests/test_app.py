"""Tests for The Click Ltd Rainforest API Amazon product finder."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import MagicMock, patch

from openpyxl import load_workbook
import pytest

import app as click_app
from rainforest_service import EXCEL_HEADERS, build_excel_filename


@pytest.fixture()
def isolated_dirs(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    desktop = tmp_path / "Desktop"
    pictures = tmp_path / "Online_Pictures"
    exports = tmp_path / "exports"
    monkeypatch.setenv("CLICK_DESKTOP_DIR", str(desktop))
    monkeypatch.setenv("CLICK_PICTURES_DIR", str(pictures))
    monkeypatch.setenv("CLICK_EXPORTS_DIR", str(exports))
    monkeypatch.setenv("RAINFOREST_API_KEY", "test_rainforest_key")
    monkeypatch.setenv("USER_FIRST_NAME", "HIRWA")
    monkeypatch.setenv("USER_LAST_NAME", "Edison")
    monkeypatch.setenv("USER_REG_NUMBER", "24RP01786")
    return {"desktop": desktop, "pictures": pictures, "exports": exports}


def _mock_rainforest_search_payload():
    return {
        "request_info": {"success": True, "credits_remaining": 999},
        "request_metadata": {"amazon_url": "https://www.amazon.com/s?k=laptop"},
        "search_results": [
            {
                "position": 1,
                "asin": "B09V3KXJPB",
                "title": "Dell Inspiron 15 Laptop",
                "link": "https://www.amazon.com/dp/B09V3KXJPB",
                "price": {"symbol": "$", "value": 500.00, "currency": "USD", "raw": "$500.00"},
                "rating": 4.6,
                "ratings_total": 310,
                "brand": "Dell",
                "image": "https://m.media-amazon.com/images/I/dell.jpg",
                "is_prime": True,
            },
            {
                "position": 2,
                "asin": "B08N5WRWNW",
                "title": "HP Pavilion 14 Notebook",
                "link": "https://www.amazon.com/dp/B08N5WRWNW",
                "price": {"raw": "$649.50"},
                "rating": 4.4,
                "seller_info": {"name": "TechHub Direct", "email": "sales@techhub.com"},
                "image": "https://m.media-amazon.com/images/I/hp.png",
                "is_prime": False,
            },
            {
                "position": 3,
                "asin": "B000NOPRICE",
                "title": "Unavailable Accessory Without Price",
                "image": "https://m.media-amazon.com/images/I/none.jpg",
            },
        ],
    }


def _fake_requests_get(url, params=None, timeout=None):
    resp = MagicMock()
    if "rainforestapi.com" in url:
        resp.status_code = 200
        if params and params.get("type") == "product":
            resp.json.return_value = {
                "product": {
                    "buybox_winner": {
                        "fulfillment": {
                            "is_sold_by_amazon": False,
                            "third_party_seller": {"name": "Kigali Tech Imports"},
                        }
                    }
                }
            }
        else:
            resp.json.return_value = _mock_rainforest_search_payload()
        return resp

    if url.endswith("dell.jpg"):
        resp.status_code = 200
        resp.headers = {"Content-Type": "image/jpeg"}
        resp.content = b"\xff\xd8\xff\xe0fake-jpeg"
        return resp

    if url.endswith("hp.png"):
        resp.status_code = 200
        resp.headers = {"Content-Type": "image/png"}
        resp.content = b"\x89PNG\r\n\x1a\nfake-png"
        return resp

    resp.status_code = 404
    resp.raise_for_status.side_effect = Exception("Not found")
    return resp


def test_build_excel_filename_sanitizes_parts():
    assert (
        build_excel_filename("HIRWA", "Edison", "24RP01786")
        == "HIRWA_Edison_24RP01786.xlsx"
    )
    assert (
        build_excel_filename(" Jean Paul ", "N/A", "24RP 01786")
        == "Jean_Paul_N_A_24RP_01786.xlsx"
    )


def test_index_renders(isolated_dirs):
    client = click_app.app.test_client()
    resp = client.get("/")
    assert resp.status_code == 200
    assert b"The Click Ltd" in resp.data
    assert b"Kigali City Tower (KCT)" in resp.data
    assert b'name="first_name"' not in resp.data
    assert b'name="api_key"' not in resp.data


def test_search_validation_rejects_empty_product(isolated_dirs):
    client = click_app.app.test_client()
    resp = client.post("/search", data={"product_name": "   "})
    assert resp.status_code == 400
    assert b"Please enter a product name" in resp.data


def test_search_fetches_rainforest_calculates_commission_saves_excel_and_images(isolated_dirs):
    client = click_app.app.test_client()

    with patch("rainforest_service.requests.get", side_effect=_fake_requests_get):
        resp = client.post("/search", data={"product_name": "laptop"})

    assert resp.status_code == 200
    html = resp.data.decode("utf-8")
    assert "Dell Inspiron 15 Laptop" in html
    assert "$500.00" in html
    assert "$50.00" in html
    assert "$550.00" in html
    assert "HP Pavilion 14 Notebook" in html
    assert "sales@techhub.com" in html
    assert "HIRWA_Edison_24RP01786.xlsx" in html

    desktop_excel = isolated_dirs["desktop"] / "HIRWA_Edison_24RP01786.xlsx"
    exports_excel = isolated_dirs["exports"] / "HIRWA_Edison_24RP01786.xlsx"
    assert desktop_excel.is_file()
    assert exports_excel.is_file()

    wb = load_workbook(desktop_excel, data_only=False)
    ws = wb["Amazon Products"]
    headers = [ws.cell(row=4, column=c).value for c in range(1, 9)]
    assert headers == EXCEL_HEADERS

    assert ws.cell(row=5, column=1).value == "Dell Inspiron 15 Laptop"
    assert ws.cell(row=5, column=2).value == 500.00
    assert ws.cell(row=5, column=3).value == 50.00
    assert ws.cell(row=5, column=4).value == 550.00
    assert ws.cell(row=5, column=5).value == 4.6
    assert ws.cell(row=5, column=6).value == "Dell"
    assert ws.cell(row=5, column=7).value == "contact@dell.com"
    pic1 = ws.cell(row=5, column=8).value
    assert pic1.endswith(".jpg")
    assert (isolated_dirs["pictures"] / pic1).is_file()

    assert ws.cell(row=6, column=2).value == 649.50
    assert ws.cell(row=6, column=3).value == 64.95
    assert ws.cell(row=6, column=4).value == 714.45
    assert ws.cell(row=6, column=6).value == "TechHub Direct"
    assert ws.cell(row=6, column=7).value == "sales@techhub.com"
    pic2 = ws.cell(row=6, column=8).value
    assert pic2.endswith(".png")
    assert (isolated_dirs["pictures"] / pic2).is_file()

    # Verify picture and download endpoints
    pic_resp = client.get(f"/pictures/{pic1}")
    assert pic_resp.status_code == 200
    dl_resp = client.get("/download/HIRWA_Edison_24RP01786.xlsx")
    assert dl_resp.status_code == 200
    assert "attachment" in dl_resp.headers.get("Content-Disposition", "")


def test_api_search_with_seller_enrichment(isolated_dirs):
    client = click_app.app.test_client()

    with patch("rainforest_service.requests.get", side_effect=_fake_requests_get):
        resp = client.post(
            "/api/search",
            json={
                "product_name": "laptop",
                "first_name": "Aline",
                "last_name": "Uwase",
                "reg_number": "24RP01786",
                "enrich_sellers": True,
            },
        )

    assert resp.status_code == 200
    payload = resp.get_json()
    assert payload["status"] == "ok"
    assert payload["count"] == 2
    assert payload["products"][0]["retailer_name"] == "Kigali Tech Imports"
    assert payload["products"][0]["Retailer_email"] == "contact@kigalitechimports.com"
    assert (isolated_dirs["desktop"] / "Aline_Uwase_24RP01786.xlsx").is_file()
