# The Click Ltd — Amazon.com Product Finder (Rainforest API)

Web application developed for **The Click Ltd** (8th Floor, Kigali City Tower, Nyarugenge, Kigali, Rwanda) using Python, Flask, and the **Rainforest API** (`https://api.rainforestapi.com/request`).

## Features

- Searches **www.amazon.com** live by product name via Rainforest API (`type=search`, with optional `type=product` Buy Box seller enrichment).
- Computes the **10% Commission Fee** (`Commission_fee = Product_Price * 0.10`) and **Total Price** (`Total_price = Product_Price + Commission_fee`) for every product.
- Displays `Product_Name`, `Product_Price`, `Commission_fee`, `Total_price`, `global_rating`, `retailer_name`, `Retailer_email`, and `Product_picture_name` in a responsive web table.
- Automatically downloads product images into `Online_Pictures/`.
- Automatically saves a formatted Excel workbook (`YourfirstName_LastName_registrationNumber.xlsx`) to your Desktop (`~/Desktop/`) and `exports/`.

## Setup & Run

1. Configure your Rainforest API key and Excel report naming variables in `.env`:
   ```env
   RAINFOREST_API_KEY=your_rainforest_api_key_here
   USER_FIRST_NAME=HIRWA
   USER_LAST_NAME=Edison
   USER_REG_NUMBER=24RP01786
   ```

2. Activate the virtual environment and start the Flask server:
   ```bash
   ./venv/bin/python app.py
   ```
   Open `http://127.0.0.1:5000` in your browser.

3. Run tests:
   ```bash
   ./venv/bin/pytest -v
   ```
