"""Flask web application for The Click Ltd Amazon.com product search."""

from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_from_directory

from rainforest_service import (
    RainforestAPIError,
    download_product_images,
    fetch_amazon_products,
    save_products_to_excel,
)

BASE_DIR = Path(__file__).resolve().parent
ENV_FILE = BASE_DIR / ".env"
ONLINE_PICTURES_DIR = BASE_DIR / "Online_Pictures"
EXPORTS_DIR = BASE_DIR / "exports"

_last_env_mtime: float | None = None


def _sync_env_if_changed() -> None:
    """Reload .env only when the file on disk has changed."""
    global _last_env_mtime
    if not ENV_FILE.is_file():
        return
    mtime = ENV_FILE.stat().st_mtime
    if _last_env_mtime is None or mtime != _last_env_mtime:
        load_dotenv(ENV_FILE, override=True)
        _last_env_mtime = mtime


_sync_env_if_changed()

app = Flask(__name__)


def _get_desktop_dir() -> Path:
    """Resolve user Desktop directory (overrideable via CLICK_DESKTOP_DIR)."""
    override = os.environ.get("CLICK_DESKTOP_DIR")
    if override:
        return Path(override)
    return Path.home() / "Desktop"


def _get_pictures_dir() -> Path:
    """Resolve Online_Pictures directory (overrideable via CLICK_PICTURES_DIR)."""
    override = os.environ.get("CLICK_PICTURES_DIR")
    if override:
        return Path(override)
    return ONLINE_PICTURES_DIR


def _get_exports_dir() -> Path:
    """Resolve exports directory (overrideable via CLICK_EXPORTS_DIR)."""
    override = os.environ.get("CLICK_EXPORTS_DIR")
    if override:
        return Path(override)
    return EXPORTS_DIR


def _resolve_api_key() -> str:
    """Load RAINFOREST_API_KEY from the environment or .env file."""
    _sync_env_if_changed()
    return (os.environ.get("RAINFOREST_API_KEY") or "").strip()


def _resolve_report_identity() -> tuple[str, str, str]:
    """Load Excel naming identity from environment variables or .env file."""
    _sync_env_if_changed()
    first_name = (os.environ.get("USER_FIRST_NAME") or "HIRWA").strip()
    last_name = (os.environ.get("USER_LAST_NAME") or "Edison").strip()
    reg_number = (os.environ.get("USER_REG_NUMBER") or "24RP01786").strip()
    return first_name, last_name, reg_number


@app.get("/")
def index():
    """Render the product search portal."""
    return render_template(
        "index.html",
        products=None,
        search_term="",
        enrich_sellers=False,
        error=None,
        export_info=None,
        metadata=None,
        summary=None,
    )


@app.post("/search")
def search_products():
    """Search Amazon.com via Rainforest API, save pictures, and export Excel."""
    product_name = (request.form.get("product_name") or "").strip()
    enrich_sellers = request.form.get("enrich_sellers") == "on"
    first_name, last_name, reg_number = _resolve_report_identity()
    api_key = _resolve_api_key()

    template_ctx = {
        "products": None,
        "search_term": product_name,
        "enrich_sellers": enrich_sellers,
        "error": None,
        "export_info": None,
        "metadata": None,
        "summary": None,
    }

    if not product_name:
        template_ctx["error"] = "Please enter a product name to search on Amazon.com."
        return render_template("index.html", **template_ctx), 400

    try:
        products, metadata = fetch_amazon_products(
            product_name=product_name,
            api_key=api_key,
            enrich_sellers=enrich_sellers,
        )
        pictures_dir = _get_pictures_dir()
        download_product_images(products, pictures_dir)

        export_info = save_products_to_excel(
            products=products,
            desktop_dir=_get_desktop_dir(),
            exports_dir=_get_exports_dir(),
            first_name=first_name,
            last_name=last_name,
            reg_number=reg_number,
            search_term=product_name,
        )
        export_info["pictures_dir"] = str(pictures_dir)

        total_base = round(sum(p["Product_Price"] for p in products), 2)
        total_commission = round(sum(p["Commission_fee"] for p in products), 2)
        total_combined = round(sum(p["Total_price"] for p in products), 2)

        template_ctx.update(
            {
                "products": products,
                "export_info": export_info,
                "metadata": metadata,
                "summary": {
                    "count": len(products),
                    "total_base": total_base,
                    "total_commission": total_commission,
                    "total_combined": total_combined,
                },
            }
        )
        return render_template("index.html", **template_ctx)
    except (ValueError, RainforestAPIError) as exc:
        template_ctx["error"] = str(exc)
        return render_template("index.html", **template_ctx), 400


@app.post("/api/search")
def api_search():
    """JSON endpoint for automated clients."""
    data = request.get_json(silent=True) or {}
    product_name = (data.get("product_name") or "").strip()
    env_first, env_last, env_reg = _resolve_report_identity()
    first_name = (data.get("first_name") or env_first).strip()
    last_name = (data.get("last_name") or env_last).strip()
    reg_number = (data.get("reg_number") or env_reg).strip()
    enrich_sellers = bool(data.get("enrich_sellers", False))
    api_key = _resolve_api_key()

    try:
        products, metadata = fetch_amazon_products(
            product_name=product_name,
            api_key=api_key,
            enrich_sellers=enrich_sellers,
        )
        pictures_dir = _get_pictures_dir()
        download_product_images(products, pictures_dir)
        export_info = save_products_to_excel(
            products=products,
            desktop_dir=_get_desktop_dir(),
            exports_dir=_get_exports_dir(),
            first_name=first_name,
            last_name=last_name,
            reg_number=reg_number,
            search_term=product_name,
        )
        return jsonify(
            {
                "status": "ok",
                "count": len(products),
                "products": products,
                "export": export_info,
                "pictures_dir": str(pictures_dir),
                "metadata": metadata,
            }
        )
    except (ValueError, RainforestAPIError) as exc:
        return jsonify({"status": "error", "message": str(exc)}), 400


@app.get("/pictures/<path:filename>")
def serve_picture(filename: str):
    """Serve saved product pictures from Online_Pictures."""
    return send_from_directory(_get_pictures_dir(), filename)


@app.get("/download/<path:filename>")
def download_excel(filename: str):
    """Download the generated Excel workbook."""
    return send_from_directory(_get_exports_dir(), filename, as_attachment=True)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")), debug=True)
