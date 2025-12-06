import requests
import json
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
import google.generativeai as genai
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# API Credentials
API_ACCESS_TOKEN = "2b6c241f-d6db-49ac-a57c-51578a297893"
CONTENT_ACCESS_TOKEN = "55fc4830-99ac-43b0-bef0-866829300c5f"
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "AIzaSyAO2OOzWK5hEGCnI_p_L3jx-phySZ44Xns")

# Configure Gemini
genai.configure(api_key=GEMINI_API_KEY)

def fetch_icecat_product(brand: str, part_number: str) -> dict:
    """Fetch product data from Icecat API"""
    url = "https://live.icecat.biz/api/"
    params = {
        "Language": "en",
        "Brand": brand,
        "ProductCode": part_number
    }
    headers = {
        "Content-Token": CONTENT_ACCESS_TOKEN,
        "api-token": API_ACCESS_TOKEN
    }

    try:
        response = requests.get(url, params=params, headers=headers, timeout=30)
        if response.status_code == 200:
            return response.json()
        else:
            print(f"API Error for {brand} - {part_number}: {response.status_code}")
            return None
    except Exception as e:
        print(f"Request error for {brand} - {part_number}: {e}")
        return None

def parse_icecat_response(api_response: dict) -> dict:
    """Parse Icecat API response and extract relevant fields"""
    if not api_response or "data" not in api_response:
        return None

    data = api_response["data"]
    general_info = data.get("GeneralInfo", {})

    # Extract basic info
    result = {
        "manufacturer": general_info.get("Brand", ""),
        "manufacturer_part_number": general_info.get("BrandPartCode", ""),
        "vendor_part_number": general_info.get("BrandPartCode", ""),
        "item_name": general_info.get("ProductName", ""),
        "item_description": "",
        "recycled_content_percent": "",
        "uom": "EA",  # Default unit of measure
        "quantity_per_pack": 1
    }

    # Get description
    description = general_info.get("Description", {})
    if description:
        result["item_description"] = description.get("ShortDescription", "") or description.get("LongDesc", "")[:200]

    # Try to extract quantity from product specs
    if "FeaturesGroups" in data:
        for group in data.get("FeaturesGroups", []):
            for feature in group.get("Features", []):
                feature_name = feature.get("Feature", {}).get("Name", {}).get("Value", "").lower()
                if "quantity" in feature_name or "pack" in feature_name:
                    try:
                        result["quantity_per_pack"] = int(feature.get("Value", 1))
                    except:
                        pass
                if "recycled" in feature_name:
                    result["recycled_content_percent"] = feature.get("Value", "")

    return result

def use_gemini_to_format(part_number: str, brand: str, raw_data: dict = None) -> dict:
    """Use Gemini LLM to format/enhance product data"""
    model = genai.GenerativeModel('gemini-2.0-flash')

    prompt = f"""Based on the manufacturer part number "{part_number}" from brand "{brand}",
    generate product information in JSON format with these exact fields:
    - item_name: Short product name (max 50 chars)
    - item_description: Product description (max 200 chars)
    - uom: Unit of measure (EA, PK, BX, CT, PL, etc.)
    - quantity_per_pack: Number of items per pack (integer)
    - recycled_content_percent: If known, percentage of recycled content (or empty string)

    Additional context if available: {json.dumps(raw_data) if raw_data else 'None'}

    Return ONLY valid JSON, no markdown formatting."""

    try:
        response = model.generate_content(prompt)
        text = response.text.strip()
        # Clean up response
        if text.startswith("```"):
            text = text.split("```")[1]
            if text.startswith("json"):
                text = text[4:]
        text = text.strip()
        return json.loads(text)
    except Exception as e:
        print(f"Gemini error for {part_number}: {e}")
        return None

def create_output_excel(products: list, output_path: str):
    """Create Excel file matching the output.xlsx format"""
    wb = Workbook()
    ws = wb.active
    ws.title = "PRODUCTS"

    # Headers matching the image
    headers = [
        "item_type", "manufacturer", "manufacturer_part_number",
        "vendor_part_number", "sin", "item_name", "item_description",
        "recycled_content_percent", "uom", "quantity_per_pack"
    ]

    # Style for headers
    header_font = Font(bold=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # Write headers
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=header)
        cell.font = header_font
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center')

    # Write data
    for row_idx, product in enumerate(products, 3):
        ws.cell(row=row_idx, column=1, value="B")  # item_type
        ws.cell(row=row_idx, column=2, value=product.get("manufacturer", ""))
        ws.cell(row=row_idx, column=3, value=product.get("manufacturer_part_number", ""))
        ws.cell(row=row_idx, column=4, value=product.get("vendor_part_number", ""))
        ws.cell(row=row_idx, column=5, value=339940)  # sin - from the image
        ws.cell(row=row_idx, column=6, value=product.get("item_name", ""))
        ws.cell(row=row_idx, column=7, value=product.get("item_description", ""))
        ws.cell(row=row_idx, column=8, value=product.get("recycled_content_percent", ""))
        ws.cell(row=row_idx, column=9, value=product.get("uom", "EA"))
        ws.cell(row=row_idx, column=10, value=product.get("quantity_per_pack", 1))

    # Adjust column widths
    column_widths = [10, 20, 25, 25, 10, 30, 50, 20, 8, 15]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[chr(64 + col)].width = width

    wb.save(output_path)
    print(f"Output saved to: {output_path}")

def process_products(products_list: list) -> list:
    """Process a list of products and fetch/format their data"""
    results = []

    for brand, part_number in products_list:
        print(f"\nProcessing: {brand} - {part_number}")

        # Try to fetch from Icecat
        api_data = fetch_icecat_product(brand, part_number)

        if api_data and api_data.get("msg") == "OK":
            print(f"  Found in Icecat!")
            parsed = parse_icecat_response(api_data)
            if parsed:
                results.append(parsed)
                continue

        # If not found in Icecat, use Gemini to generate info
        print(f"  Not in Icecat, using Gemini...")
        gemini_data = use_gemini_to_format(part_number, brand)

        if gemini_data:
            product = {
                "manufacturer": brand,
                "manufacturer_part_number": part_number,
                "vendor_part_number": part_number,
                "item_name": gemini_data.get("item_name", part_number),
                "item_description": gemini_data.get("item_description", ""),
                "recycled_content_percent": gemini_data.get("recycled_content_percent", ""),
                "uom": gemini_data.get("uom", "EA"),
                "quantity_per_pack": gemini_data.get("quantity_per_pack", 1)
            }
            results.append(product)
        else:
            # Fallback - basic entry
            results.append({
                "manufacturer": brand,
                "manufacturer_part_number": part_number,
                "vendor_part_number": part_number,
                "item_name": part_number,
                "item_description": "",
                "recycled_content_percent": "",
                "uom": "EA",
                "quantity_per_pack": 1
            })

    return results

# Test with sample products from the image
if __name__ == "__main__":
    # Sample products from the spreadsheet image
    test_products = [
        ("HP", "CE285A"),  # HP Toner - known to be in Icecat
        ("Canon", "PGI-7200XXL"),  # Canon ink
        ("GENUINE JOE", "GJO01535PL"),  # Liners
        ("HAMMERMILL", "HAM105015PL"),  # Colored paper
    ]

    print("=" * 60)
    print("ICECAT PRODUCT FETCHER")
    print("=" * 60)

    results = process_products(test_products)

    print("\n" + "=" * 60)
    print(f"Processed {len(results)} products")
    print("=" * 60)

    # Create output file
    output_file = "/Users/usmarhaider/Desktop/tme/icecat_output.xlsx"
    create_output_excel(results, output_file)

    # Print results summary
    for product in results:
        print(f"\n{product['manufacturer']} - {product['manufacturer_part_number']}")
        print(f"  Name: {product['item_name']}")
        print(f"  UOM: {product['uom']}, Qty: {product['quantity_per_pack']}")
