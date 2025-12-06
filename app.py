import streamlit as st
import pandas as pd
import requests
import json
import io
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import google.generativeai as genai
import time
from duckduckgo_search import DDGS

# Page configuration
st.set_page_config(
    page_title="Icecat Product Fetcher",
    page_icon="🧊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
<style>
    /* Main container */
    .main > div {
        padding-top: 2rem;
    }

    /* Header styling */
    .main-header {
        background: linear-gradient(90deg, #1e3a5f 0%, #2d5a87 100%);
        padding: 2rem;
        border-radius: 15px;
        margin-bottom: 2rem;
        text-align: center;
        box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    }

    .main-header h1 {
        color: white;
        font-size: 2.5rem;
        margin-bottom: 0.5rem;
    }

    .main-header p {
        color: #b8d4e8;
        font-size: 1.1rem;
    }

    /* Card styling */
    .stat-card {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 1.5rem;
        border-radius: 12px;
        text-align: center;
        color: white;
        box-shadow: 0 4px 15px rgba(0,0,0,0.1);
    }

    .stat-card.icecat {
        background: linear-gradient(135deg, #11998e 0%, #38ef7d 100%);
    }

    .stat-card.gemini {
        background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%);
    }

    .stat-card.websearch {
        background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%);
    }

    .stat-number {
        font-size: 2.5rem;
        font-weight: bold;
    }

    .stat-label {
        font-size: 0.9rem;
        opacity: 0.9;
    }

    /* Upload area */
    .upload-area {
        border: 2px dashed #4a90a4;
        border-radius: 15px;
        padding: 3rem;
        text-align: center;
        background: linear-gradient(135deg, #f5f7fa 0%, #e4e8ec 100%);
        margin: 1rem 0;
    }

    /* Success/Info boxes */
    .success-box {
        background: linear-gradient(135deg, #d4edda 0%, #c3e6cb 100%);
        border-left: 5px solid #28a745;
        padding: 1rem 1.5rem;
        border-radius: 0 10px 10px 0;
        margin: 1rem 0;
    }

    .info-box {
        background: linear-gradient(135deg, #d1ecf1 0%, #bee5eb 100%);
        border-left: 5px solid #17a2b8;
        padding: 1rem 1.5rem;
        border-radius: 0 10px 10px 0;
        margin: 1rem 0;
    }

    /* Button styling */
    .stButton > button {
        background: linear-gradient(90deg, #1e3a5f 0%, #2d5a87 100%);
        color: white;
        border: none;
        padding: 0.75rem 2rem;
        font-size: 1.1rem;
        font-weight: 600;
        border-radius: 10px;
        transition: all 0.3s ease;
        box-shadow: 0 4px 15px rgba(0,0,0,0.2);
    }

    .stButton > button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 20px rgba(0,0,0,0.3);
    }

    /* Download button */
    .stDownloadButton > button {
        background: linear-gradient(90deg, #28a745 0%, #20c997 100%);
        color: white;
        border: none;
        padding: 0.75rem 2rem;
        font-size: 1.1rem;
        font-weight: 600;
        border-radius: 10px;
        width: 100%;
    }

    /* Dataframe styling */
    .stDataFrame {
        border-radius: 10px;
        overflow: hidden;
        box-shadow: 0 2px 10px rgba(0,0,0,0.1);
    }

    /* Progress bar */
    .stProgress > div > div {
        background: linear-gradient(90deg, #11998e 0%, #38ef7d 100%);
    }

    /* Sidebar */
    .css-1d391kg {
        background: linear-gradient(180deg, #1e3a5f 0%, #2d5a87 100%);
    }

    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #f8f9fa 0%, #e9ecef 100%);
    }

    section[data-testid="stSidebar"] .stMarkdown {
        color: #333;
    }

    /* Metric styling */
    [data-testid="stMetricValue"] {
        font-size: 2rem;
        font-weight: bold;
    }

    /* Divider */
    hr {
        border: none;
        height: 2px;
        background: linear-gradient(90deg, transparent, #4a90a4, transparent);
        margin: 2rem 0;
    }

    /* File uploader */
    .stFileUploader {
        border-radius: 15px;
    }

    .stFileUploader > div {
        border-radius: 15px;
        border: 2px dashed #4a90a4;
        padding: 2rem;
    }

    /* Hide streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
</style>
""", unsafe_allow_html=True)

# API Credentials
API_ACCESS_TOKEN = "2b6c241f-d6db-49ac-a57c-51578a297893"
CONTENT_ACCESS_TOKEN = "55fc4830-99ac-43b0-bef0-866829300c5f"
GEMINI_API_KEY = "AIzaSyAO2OOzWK5hEGCnI_p_L3jx-phySZ44Xns"

# Configure Gemini
genai.configure(api_key=GEMINI_API_KEY)


def find_required_columns(df):
    """Find required columns in the dataframe (flexible matching)"""
    column_mapping = {}
    df_columns_lower = {col.lower().strip().replace(" ", "_"): col for col in df.columns}

    required_patterns = {
        "manufacturer": ["manufacturer", "brand", "vendor", "mfr"],
        "manufacturer_part_number": ["manufacturer_part_number", "part_number", "mpn", "mfr_part", "part_no", "partnumber", "manufacturer_part_n"]
    }

    for field, patterns in required_patterns.items():
        for pattern in patterns:
            for col_lower, col_original in df_columns_lower.items():
                if pattern in col_lower:
                    column_mapping[field] = col_original
                    break
            if field in column_mapping:
                break

    return column_mapping


def fetch_icecat_product(brand: str, part_number: str) -> tuple:
    """Fetch product data from Icecat API. Returns (data, url)"""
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
            data = response.json()
            if data.get("msg") == "OK":
                # Get Icecat product URL
                icecat_id = data.get("data", {}).get("GeneralInfo", {}).get("IcecatId", "")
                source_url = f"https://icecat.biz/p/{brand.lower().replace(' ', '-')}/{part_number}-{icecat_id}.html" if icecat_id else f"https://icecat.biz/search/?q={part_number}"
                return data, source_url
        return None, None
    except Exception as e:
        return None, None


def parse_icecat_response(api_response: dict, brand: str, part_number: str) -> dict:
    """Parse Icecat API response and extract relevant fields"""
    if not api_response or "data" not in api_response:
        return None

    data = api_response["data"]
    general_info = data.get("GeneralInfo", {})

    result = {
        "item_type": "B",
        "manufacturer": general_info.get("Brand", brand),
        "manufacturer_part_number": general_info.get("BrandPartCode", part_number),
        "vendor_part_number": general_info.get("BrandPartCode", part_number),
        "sin": 339940,
        "item_name": general_info.get("ProductName", ""),
        "item_description": "",
        "recycled_content_percent": "",
        "uom": "EA",
        "quantity_per_pack": 1
    }

    description = general_info.get("Description", {})
    if description:
        desc_text = description.get("ShortDescription", "") or description.get("LongDesc", "")
        # Clean HTML tags
        import re
        desc_text = re.sub('<[^<]+?>', ' ', desc_text) if desc_text else ""
        result["item_description"] = desc_text[:200].strip() if desc_text else ""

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


def use_gemini_to_format(part_number: str, brand: str, retry_count: int = 2) -> tuple:
    """Use Gemini LLM to format/enhance product data. Returns (data, source_url)"""
    model = genai.GenerativeModel('gemini-2.0-flash')

    prompt = f"""Based on the manufacturer part number "{part_number}" from brand "{brand}",
    generate product information in JSON format with these exact fields:
    - item_name: Short product name (max 50 chars)
    - item_description: Product description (max 200 chars)
    - uom: Unit of measure (EA, PK, BX, CT, PL, etc.)
    - quantity_per_pack: Number of items per pack (integer)
    - recycled_content_percent: If known, percentage of recycled content (or empty string)

    Return ONLY valid JSON, no markdown formatting or code blocks."""

    for attempt in range(retry_count):
        try:
            response = model.generate_content(prompt)
            text = response.text.strip()
            if text.startswith("```"):
                text = text.split("```")[1]
                if text.startswith("json"):
                    text = text[4:]
            text = text.strip()
            data = json.loads(text)
            # Gemini AI - use Google search as reference
            source_url = f"https://www.google.com/search?q={brand.replace(' ', '+')}+{part_number}"
            return data, source_url
        except Exception as e:
            if attempt < retry_count - 1:
                time.sleep(0.5)  # Brief pause before retry
                continue
            return None, None
    return None, None


def web_search_agent(part_number: str, brand: str) -> tuple:
    """
    Web Search Agent: Uses Gemini with grounding/search capability to find product info.
    Falls back to DuckDuckGo search if needed.
    Returns (data, source_url)
    """
    try:
        # First, try using Gemini with web search context
        model = genai.GenerativeModel('gemini-2.0-flash')

        # Ask Gemini to search and provide product info
        search_prompt = f"""Search the web and find product information for:
Brand: {brand}
Part Number: {part_number}

Based on your knowledge and web search, provide product details in JSON format:
- item_name: Short product name (max 50 chars)
- item_description: Detailed product description (max 200 chars)
- uom: Unit of measure (EA=Each, PK=Pack, BX=Box, CT=Carton, PL=Pallet)
- quantity_per_pack: Items per pack (integer, default 1)
- recycled_content_percent: If known (or empty string)
- source_url: A likely product page URL (amazon, staples, office depot, etc.)

Return ONLY valid JSON, no markdown."""

        response = model.generate_content(search_prompt)
        text = response.text.strip()

        # Clean up response
        if text.startswith("```"):
            text = text.split("```")[1]
            if text.startswith("json"):
                text = text[4:]
        text = text.strip()

        data = json.loads(text)
        source_url = data.pop("source_url", f"https://www.google.com/search?q={brand.replace(' ', '+')}+{part_number}")

        return data, source_url

    except Exception as e:
        pass

    # Fallback: Try DuckDuckGo search
    try:
        search_results = []
        source_urls = []

        bad_domains = ['.cn', '.ru', 'zhihu', 'baidu', 'mail.google', 'web.de',
                       'facebook.com', 'twitter.com', 'youtube.com', 'instagram.com',
                       'linkedin.com', 'pinterest.com', 'reddit.com', 'play.google.com']

        with DDGS() as ddgs:
            try:
                results = list(ddgs.text(f'{brand} {part_number} buy', max_results=10, region='us-en'))
                for r in results:
                    href = r.get("href", "")
                    if href and not any(bad in href.lower() for bad in bad_domains):
                        search_results.append(r)
                        source_urls.append(href)
                        if len(search_results) >= 5:
                            break
            except:
                pass

        if search_results:
            search_context = "\n".join([
                f"{i+1}. {r.get('title', '')} - {r.get('body', '')}"
                for i, r in enumerate(search_results[:5])
            ])

            model = genai.GenerativeModel('gemini-2.0-flash')
            prompt = f"""Extract product info for "{brand} {part_number}" from these search results:
{search_context}

Return ONLY JSON:
- item_name: Product name (max 50 chars)
- item_description: Description (max 200 chars)
- uom: Unit (EA, PK, BX, CT, PL)
- quantity_per_pack: Integer"""

            response = model.generate_content(prompt)
            text = response.text.strip()
            if "```" in text:
                text = text.split("```")[1].replace("json", "").strip()
            data = json.loads(text)
            return data, source_urls[0] if source_urls else None

    except Exception as e:
        pass

    return None, None


def process_single_product(brand: str, part_number: str) -> dict:
    """Process a single product through the 3-tier system"""

    # TIER 1: Try Icecat API first
    api_data, icecat_url = fetch_icecat_product(brand, part_number)
    if api_data and api_data.get("msg") == "OK":
        parsed = parse_icecat_response(api_data, brand, part_number)
        if parsed:
            parsed["source"] = "Icecat"
            parsed["source_url"] = icecat_url
            return parsed

    # TIER 2: Try Gemini AI
    gemini_data, gemini_url = use_gemini_to_format(part_number, brand)
    if gemini_data:
        return {
            "item_type": "B",
            "manufacturer": brand,
            "manufacturer_part_number": part_number,
            "vendor_part_number": part_number,
            "sin": 339940,
            "item_name": gemini_data.get("item_name", part_number)[:50],
            "item_description": gemini_data.get("item_description", "")[:200],
            "recycled_content_percent": gemini_data.get("recycled_content_percent", ""),
            "uom": gemini_data.get("uom", "EA"),
            "quantity_per_pack": gemini_data.get("quantity_per_pack", 1),
            "source": "Gemini",
            "source_url": gemini_url
        }

    # TIER 3: Web Search Agent (replaces Fallback)
    web_data, web_url = web_search_agent(part_number, brand)
    if web_data:
        return {
            "item_type": "B",
            "manufacturer": brand,
            "manufacturer_part_number": part_number,
            "vendor_part_number": part_number,
            "sin": 339940,
            "item_name": web_data.get("item_name", part_number)[:50],
            "item_description": web_data.get("item_description", "")[:200],
            "recycled_content_percent": web_data.get("recycled_content_percent", ""),
            "uom": web_data.get("uom", "EA"),
            "quantity_per_pack": web_data.get("quantity_per_pack", 1),
            "source": "WebSearch",
            "source_url": web_url
        }

    # Ultimate fallback (only if all 3 tiers fail)
    return {
        "item_type": "B",
        "manufacturer": brand,
        "manufacturer_part_number": part_number,
        "vendor_part_number": part_number,
        "sin": 339940,
        "item_name": part_number,
        "item_description": "",
        "recycled_content_percent": "",
        "uom": "EA",
        "quantity_per_pack": 1,
        "source": "Manual",
        "source_url": ""
    }


def create_output_excel(products: list) -> bytes:
    """Create Excel file and return as bytes"""
    wb = Workbook()
    ws = wb.active
    ws.title = "PRODUCTS"

    headers = [
        "item_type", "manufacturer", "manufacturer_part_number",
        "vendor_part_number", "sin", "item_name", "item_description",
        "recycled_content_percent", "uom", "quantity_per_pack", "source", "source_url"
    ]

    # Styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1e3a5f", end_color="1e3a5f", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    link_font = Font(color="0563C1", underline="single")

    # Write headers
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # Source colors
    source_fills = {
        "Icecat": PatternFill(start_color="d4edda", end_color="d4edda", fill_type="solid"),
        "Gemini": PatternFill(start_color="cce5ff", end_color="cce5ff", fill_type="solid"),
        "WebSearch": PatternFill(start_color="e2d5f1", end_color="e2d5f1", fill_type="solid"),
        "Manual": PatternFill(start_color="fff3cd", end_color="fff3cd", fill_type="solid")
    }

    # Write data
    for row_idx, product in enumerate(products, 2):
        ws.cell(row=row_idx, column=1, value=product.get("item_type", "B"))
        ws.cell(row=row_idx, column=2, value=product.get("manufacturer", ""))
        ws.cell(row=row_idx, column=3, value=product.get("manufacturer_part_number", ""))
        ws.cell(row=row_idx, column=4, value=product.get("vendor_part_number", ""))
        ws.cell(row=row_idx, column=5, value=product.get("sin", 339940))
        ws.cell(row=row_idx, column=6, value=product.get("item_name", ""))
        ws.cell(row=row_idx, column=7, value=product.get("item_description", ""))
        ws.cell(row=row_idx, column=8, value=product.get("recycled_content_percent", ""))
        ws.cell(row=row_idx, column=9, value=product.get("uom", "EA"))
        ws.cell(row=row_idx, column=10, value=product.get("quantity_per_pack", 1))

        source = product.get("source", "")
        source_cell = ws.cell(row=row_idx, column=11, value=source)
        if source in source_fills:
            source_cell.fill = source_fills[source]

        # Add source URL as hyperlink
        source_url = product.get("source_url", "")
        url_cell = ws.cell(row=row_idx, column=12, value=source_url)
        if source_url:
            url_cell.hyperlink = source_url
            url_cell.font = link_font

        # Apply borders to all cells
        for col in range(1, 13):
            ws.cell(row=row_idx, column=col).border = thin_border

    # Adjust column widths
    column_widths = [10, 20, 25, 25, 10, 35, 55, 20, 8, 15, 12, 50]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[chr(64 + col) if col <= 26 else 'A' + chr(64 + col - 26)].width = width

    # Freeze header row
    ws.freeze_panes = 'A2'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# ============== MAIN APP ==============

# Header
st.markdown("""
<div class="main-header">
    <h1>🧊 Icecat Product Data Fetcher</h1>
    <p>Upload your Excel file to automatically fetch product information from Icecat API, Gemini AI & Web Search Agent</p>
</div>
""", unsafe_allow_html=True)

# Main content
col_main, col_side = st.columns([3, 1])

with col_main:
    # File Upload Section
    st.markdown("### 📁 Upload Your Excel File")

    uploaded_file = st.file_uploader(
        "Drag and drop or click to upload",
        type=["xlsx", "xls"],
        help="Upload an Excel file containing manufacturer and part number columns",
        label_visibility="collapsed"
    )

    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file)

            # File info
            st.markdown(f"""
            <div class="info-box">
                <strong>📊 File Loaded Successfully!</strong><br>
                <span style="color: #666;">Rows: <strong>{len(df)}</strong> | Columns: <strong>{len(df.columns)}</strong></span>
            </div>
            """, unsafe_allow_html=True)

            # Preview with expander
            with st.expander("👀 Preview Uploaded Data", expanded=True):
                st.dataframe(
                    df.head(10),
                    width="stretch",
                    hide_index=True
                )

            # Find columns
            column_mapping = find_required_columns(df)

            if "manufacturer" not in column_mapping or "manufacturer_part_number" not in column_mapping:
                st.warning("⚠️ Could not auto-detect required columns. Please select manually:")

                col1, col2 = st.columns(2)
                with col1:
                    manufacturer_col = st.selectbox(
                        "🏭 Manufacturer Column",
                        df.columns.tolist(),
                        help="Select the column containing manufacturer/brand names"
                    )
                with col2:
                    part_number_col = st.selectbox(
                        "🔢 Part Number Column",
                        df.columns.tolist(),
                        help="Select the column containing part numbers"
                    )

                if st.button("✅ Confirm Column Selection", width="stretch"):
                    column_mapping = {
                        "manufacturer": manufacturer_col,
                        "manufacturer_part_number": part_number_col
                    }
                    st.session_state.column_mapping = column_mapping
                    st.rerun()
            else:
                st.markdown(f"""
                <div class="success-box">
                    <strong>✅ Columns Detected!</strong><br>
                    <span>Manufacturer: <code>{column_mapping['manufacturer']}</code></span> |
                    <span>Part Number: <code>{column_mapping['manufacturer_part_number']}</code></span>
                </div>
                """, unsafe_allow_html=True)

            # Check for stored column mapping
            if "column_mapping" in st.session_state:
                column_mapping = st.session_state.column_mapping

            if "manufacturer" in column_mapping and "manufacturer_part_number" in column_mapping:
                st.markdown("---")

                # Process button
                if st.button("🚀 Start Processing", type="primary", width="stretch"):

                    results = []

                    # Progress section
                    st.markdown("### ⏳ Processing Products...")
                    progress_bar = st.progress(0)
                    status_container = st.empty()

                    # Stats cards
                    st.markdown("<br>", unsafe_allow_html=True)
                    col1, col2, col3, col4 = st.columns(4)

                    with col1:
                        total_metric = st.empty()
                    with col2:
                        icecat_metric = st.empty()
                    with col3:
                        gemini_metric = st.empty()
                    with col4:
                        websearch_metric = st.empty()

                    stats = {"Icecat": 0, "Gemini": 0, "WebSearch": 0, "Manual": 0, "Total": 0}
                    total = len(df)

                    for idx, row in df.iterrows():
                        brand = str(row[column_mapping["manufacturer"]]).strip()
                        part_number = str(row[column_mapping["manufacturer_part_number"]]).strip()

                        if not brand or not part_number or brand == "nan" or part_number == "nan":
                            continue

                        status_container.info(f"🔄 Processing: **{brand}** - `{part_number}`")

                        result = process_single_product(brand, part_number)
                        results.append(result)

                        stats[result.get("source", "Manual")] += 1
                        stats["Total"] += 1

                        progress = (idx + 1) / total
                        progress_bar.progress(progress)

                        # Update metrics
                        total_metric.metric("📦 Total", stats["Total"])
                        icecat_metric.metric("🧊 Icecat", stats["Icecat"])
                        gemini_metric.metric("🤖 Gemini", stats["Gemini"])
                        websearch_metric.metric("🌐 WebSearch", stats["WebSearch"])

                        time.sleep(0.2)

                    progress_bar.progress(1.0)
                    status_container.success(f"✅ **Processing Complete!** Processed {len(results)} products.")

                    st.session_state.results = results

                    # Results section
                    st.markdown("---")
                    st.markdown("### 📊 Results")

                    # Results dataframe with styling
                    results_df = pd.DataFrame(results)

                    # Color code the source column
                    def highlight_source(val):
                        if val == "Icecat":
                            return 'background-color: #d4edda; color: #155724'
                        elif val == "Gemini":
                            return 'background-color: #cce5ff; color: #004085'
                        elif val == "WebSearch":
                            return 'background-color: #e2d5f1; color: #6f42c1'
                        elif val == "Manual":
                            return 'background-color: #fff3cd; color: #856404'
                        return ''

                    styled_df = results_df.style.map(
                        highlight_source,
                        subset=['source']
                    )

                    st.dataframe(
                        styled_df,
                        width="stretch",
                        hide_index=True,
                        height=400,
                        column_config={
                            "source_url": st.column_config.LinkColumn("source_url", display_text="🔗 Link")
                        }
                    )

                    # Download section
                    st.markdown("---")
                    st.markdown("### 📥 Download Results")

                    excel_data = create_output_excel(results)

                    col_dl1, col_dl2, col_dl3 = st.columns([1, 2, 1])
                    with col_dl2:
                        st.download_button(
                            label="⬇️ Download Excel File",
                            data=excel_data,
                            file_name="icecat_output.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            width="stretch"
                        )

                # Show previous results
                elif "results" in st.session_state and st.session_state.results:
                    st.markdown("### 📊 Previous Results")

                    results_df = pd.DataFrame(st.session_state.results)

                    def highlight_source(val):
                        if val == "Icecat":
                            return 'background-color: #d4edda; color: #155724'
                        elif val == "Gemini":
                            return 'background-color: #cce5ff; color: #004085'
                        elif val == "WebSearch":
                            return 'background-color: #e2d5f1; color: #6f42c1'
                        elif val == "Manual":
                            return 'background-color: #fff3cd; color: #856404'
                        return ''

                    styled_df = results_df.style.map(
                        highlight_source,
                        subset=['source']
                    )

                    st.dataframe(
                        styled_df,
                        width="stretch",
                        hide_index=True,
                        height=400,
                        column_config={
                            "source_url": st.column_config.LinkColumn("source_url", display_text="🔗 Link")
                        }
                    )

                    excel_data = create_output_excel(st.session_state.results)

                    col_dl1, col_dl2, col_dl3 = st.columns([1, 2, 1])
                    with col_dl2:
                        st.download_button(
                            label="⬇️ Download Excel File",
                            data=excel_data,
                            file_name="icecat_output.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            width="stretch"
                        )

        except Exception as e:
            st.error(f"❌ Error reading file: {str(e)}")

    else:
        # Empty state
        st.markdown("""
        <div style="text-align: center; padding: 3rem; background: #f8f9fa; border-radius: 15px; border: 2px dashed #dee2e6;">
            <h3 style="color: #6c757d;">📤 No file uploaded yet</h3>
            <p style="color: #adb5bd;">Upload an Excel file to get started</p>
        </div>
        """, unsafe_allow_html=True)

with col_side:
    # Quick stats if results exist
    if "results" in st.session_state and st.session_state.results:
        results = st.session_state.results

        st.markdown("### 📈 Quick Stats")

        icecat_count = sum(1 for r in results if r.get("source") == "Icecat")
        gemini_count = sum(1 for r in results if r.get("source") == "Gemini")
        websearch_count = sum(1 for r in results if r.get("source") == "WebSearch")
        manual_count = sum(1 for r in results if r.get("source") == "Manual")

        st.metric("Total Products", len(results))
        st.metric("From Icecat", icecat_count, delta=f"{icecat_count/len(results)*100:.0f}%")
        st.metric("From Gemini", gemini_count, delta=f"{gemini_count/len(results)*100:.0f}%")
        st.metric("From WebSearch", websearch_count, delta=f"{websearch_count/len(results)*100:.0f}%")
        if manual_count > 0:
            st.metric("Manual Entry", manual_count)

# Sidebar
with st.sidebar:
    st.image("https://icecat.biz/img/icecat-logo.svg", width=150)
    st.markdown("---")

    st.markdown("### 🔧 How It Works")
    st.markdown("""
    **3-Tier Data Fetching:**
    1. 🧊 **Icecat API** - Official product database
    2. 🤖 **Gemini AI** - AI-powered generation
    3. 🌐 **Web Search Agent** - DuckDuckGo search + AI extraction
    """)

    st.markdown("---")

    st.markdown("### 📋 Required Columns")
    st.code("manufacturer\nmanufacturer_part_number")

    st.markdown("### 📤 Output Columns")
    st.code("""item_type
manufacturer
manufacturer_part_number
vendor_part_number
sin
item_name
item_description
recycled_content_percent
uom
quantity_per_pack
source
source_url""")

    st.markdown("---")

    st.markdown("### 🎨 Source Legend")
    st.markdown("""
    <div style="padding: 0.5rem; background: #d4edda; border-radius: 5px; margin: 0.3rem 0;">
        <strong>🧊 Icecat</strong> - Official database
    </div>
    <div style="padding: 0.5rem; background: #cce5ff; border-radius: 5px; margin: 0.3rem 0;">
        <strong>🤖 Gemini</strong> - AI generated
    </div>
    <div style="padding: 0.5rem; background: #e2d5f1; border-radius: 5px; margin: 0.3rem 0;">
        <strong>🌐 WebSearch</strong> - Web search agent
    </div>
    <div style="padding: 0.5rem; background: #fff3cd; border-radius: 5px; margin: 0.3rem 0;">
        <strong>📝 Manual</strong> - Basic info only
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")

    st.markdown("### ℹ️ Note")
    st.info("Icecat API mainly contains IT/electronics products. Office supplies may use Gemini or WebSearch sources.")

    st.markdown("---")
    st.caption("Powered by Icecat API, Google Gemini & DuckDuckGo")
