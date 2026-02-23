import streamlit as st
import pandas as pd

st.set_page_config(page_title="Latest Prices Dashboard", layout="wide", page_icon="💰")

# ─── White-Green-Yellow CSS Design + Usability Tweaks ───────────────────────────
st.markdown("""
    <style>
        /* Page background & padding */
        .main .block-container {
            background-color: #ffffff;
            padding: 2rem 1.5rem;
            max-width: 1400px;
            margin: 0 auto;
        }

        /* Gradient title card */
        .header-card {
            background: linear-gradient(90deg, #2ecc71 0%, #27ae60 100%);
            color: white;
            padding: 2rem;
            border-radius: 16px;
            text-align: center;
            margin-bottom: 2rem;
            box-shadow: 0 6px 20px rgba(0,0,0,0.1);
        }

        .header-card h1 {
            margin: 0;
            font-size: 2.8rem;
            font-weight: 700;
        }

        .header-card p {
            margin: 0.8rem 0 0;
            font-size: 1.2rem;
            opacity: 0.95;
        }

        /* Sticky filter container */
        .filter-container {
            position: sticky;
            top: 0;
            background: white;
            z-index: 999;
            padding: 1.5rem 0 1rem;
            border-bottom: 1px solid #e0e0e0;
            margin-bottom: 1.5rem;
            box-shadow: 0 2px 10px rgba(0,0,0,0.05);
        }

   

        /* Buttons */
        .stButton > button {
            background-color: #2ecc71;
            color: white;
            font-weight: 600;
            border: none;
            border-radius: 12px;
            padding: 0.8rem 2rem;
            font-size: 1.1rem;
            transition: all 0.25s;
        }

        .stButton > button:hover {
            background-color: #27ae60;
            transform: translateY(-2px);
            box-shadow: 0 4px 12px rgba(46,204,113,0.3);
        }

        /* Table styling */
        .dataframe {
            font-size: 1rem;
            border-radius: 12px;
            overflow: hidden;
        }

        .dataframe th {
            background-color: #2ecc71 !important;
            color: white !important;
            font-weight: 600;
            padding: 1rem !important;
        }

        .dataframe td {
            background-color: #ffffff !important;
            padding: 0.9rem !important;
        }

        /* Yellow prices */
        .dataframe td:nth-child(3) {  /* Latest Unit Price column */
            color: #f39c12 !important;
            font-weight: bold;
        }

        /* Success message */
        .stSuccess {
            background-color: #fff3cd !important;
            color: #2c3e50 !important;
            border: 1px solid #f1c40f !important;
            border-left: 5px solid #2ecc71 !important;
            border-radius: 10px;
            padding: 1.2rem;
            margin: 1rem 0;
        }

        /* Captions & labels */
        .stCaption, label {
            color: #555555 !important;
            font-size: 1.05rem !important;
        }
    </style>
""", unsafe_allow_html=True)

# Nice header card
st.markdown("""
    <div class="header-card">
        <h1>Latest Purchase Prices – Wonderzyme</h1>
        <p>Upload your Excel file → instantly see the most recent prices from the last 3 years</p>
    </div>
""", unsafe_allow_html=True)

# File uploader
uploaded_file = st.file_uploader("Upload your Purchase Order Excel file", type=["xlsx", "xls"])

if uploaded_file is not None:
    with st.spinner("Detecting years and reading the most recent 3 sheets..."):
        try:
            # ─── Dynamically detect and select the last 3 years ───────────────────────
            sheet_dict = pd.read_excel(uploaded_file, sheet_name=None, dtype=str)
            all_sheets = list(sheet_dict.keys())

            # Find sheets that look like 4-digit years (2000–2099 range)
            year_sheets = []
            for sheet in all_sheets:
                sheet_clean = str(sheet).strip()
                if sheet_clean.isdigit() and len(sheet_clean) == 4:
                    year = int(sheet_clean)
                    if 2000 <= year <= 2099:
                        year_sheets.append((year, sheet)) 

            if not year_sheets:
                st.error("No 4-digit year sheets (e.g. 2024, 2025, 2026) found in the file.")
                st.stop()

            # Sort by year descending → take top 3 (most recent)
            year_sheets.sort(reverse=True)
            recent_years = year_sheets[:3]
            desired_sheets = [sheet_name for _, sheet_name in recent_years]
            recent_year_numbers = [yr for yr, _ in recent_years]

            st.caption(f"Detected year sheets: {sorted([y for y, _ in year_sheets], reverse=True)}")
            st.caption(f"Using the most recent 3 years: **{desired_sheets}**")

            if len(year_sheets) > 3:
                st.info(f"File has more than 3 years — showing only the latest 3 for performance.")

            # ─── Read only the selected recent sheets ────────────────────────────────
            all_dfs = []

            for sheet_name in desired_sheets:
                if sheet_name not in sheet_dict:
                    continue

                sheet_df = sheet_dict[sheet_name]
                if len(sheet_df) < 5:
                    st.warning(f"Sheet '{sheet_name}' has too few rows — skipping.")
                    continue

                # Auto-detect skiprows (your original logic)
                found = False
                for skip in [0, 3, 4, 5, 6]:
                    temp = pd.read_excel(
                        uploaded_file,
                        sheet_name=sheet_name,
                        dtype=str,
                        skiprows=skip
                    )
                    cols_lower = [str(c).lower().strip() for c in temp.columns]
                    if any(word in ' '.join(cols_lower) for word in ['description', 'price', 'date', 'qty', 'unit', 'po#']):
                        temp['Sheet'] = sheet_name
                        temp['Year_from_sheet'] = str(sheet_name)
                        all_dfs.append(temp)
                        found = True
                        break

                if not found:
                    st.warning(f"Could not auto-detect header in sheet '{sheet_name}' — skipped.")

            if not all_dfs:
                st.error(f"No usable data found in sheets: {desired_sheets}")
                st.stop()

            df = pd.concat(all_dfs, ignore_index=True)

            st.caption("Columns found in combined data:")
            st.write(list(df.columns))

            # ─── Column mapping ──────────────────────────────────────────────────────
            possible_product_cols  = ['DESCRIPTION', 'description', 'Product', 'DESC']
            possible_price_cols    = ['UNIT PRICE', 'Unit Price', 'PRICE', 'U/P']
            possible_date_cols     = ['DATE', 'Date', 'PO DATE', 'Order Date', 'DELIVERY DATE']
            possible_supplier_cols = ['NAME', 'Supplier', 'Vendor']
            possible_qty_cols      = ['QTY', 'Quantity', 'Qty']
            possible_unit_cols     = ['UNIT', 'Unit']

            def find_col(possibles, df_cols):
                for p in possibles:
                    for col in df_cols:
                        if p.lower() in str(col).lower():
                            return col
                return None

            col_product   = find_col(possible_product_cols, df.columns) or df.columns[6]
            col_price     = find_col(possible_price_cols, df.columns) or df.columns[7]
            col_date      = find_col(possible_date_cols, df.columns) or df.columns[2]
            col_supplier  = find_col(possible_supplier_cols, df.columns) or df.columns[3]
            col_qty       = find_col(possible_qty_cols, df.columns) or df.columns[4]
            col_unit      = find_col(possible_unit_cols, df.columns) or df.columns[5]

            st.caption(f"Detected columns → Product: {col_product} | Price: {col_price} | Date: {col_date} | Supplier: {col_supplier}")

            # ─── Supplier cleaning (your full version) ───────────────────────────────
            df[col_supplier] = df[col_supplier].astype(str).str.strip().str.upper()

            suffixes = [',', 'INC.', 'INC', 'CORP.', 'CORP', 'CO.', 'CO', 'CORPORATION', 'LTD', 'OPC', 'ENTERPRISE', 'MARKETING', 'TRADING', 'PRESS', 'SOLUTIONS', 'PACKAGING']
            for suffix in suffixes:
                df[col_supplier] = df[col_supplier].str.replace(suffix, '', regex=False)

            df[col_supplier] = df[col_supplier].str.replace(r'\s+', ' ', regex=True).str.strip()
            df[col_supplier] = df[col_supplier].str.replace(r'\s*/\s*', ' ', regex=True)

            df[col_supplier] = df[col_supplier].replace({
                r'^C\s+H\s+C$': 'CHC',
                r'^C\s*HC$': 'CHC',
                r'^CHC\s*EQUITIES.*$': 'CHC',
                r'^88HM\s+HOFALOVE\s+MARKETING$': '88HM HOFALOVE MARKETING',
                r'^A\.?K\.?\s*TINSON\s+IMPORT.*$': 'AK TINSON IMPORT',
                r'^AGAP\s+LABORATORIES$': 'AGAP LABORATORIES',
                r'^ANV\s+TRADING$': 'ANV TRADING',
                r'^ALEXI\S*\s+MARKETING.*MICHAEL\s+LAO$': 'ALEXI MICHAEL LAO',
                r'^ALEXIS\S*\s+MARKETING.*MICHAEL\s+LAO$': 'ALEXI MICHAEL LAO',
                r'^BEST\s+CHOICE\s+CHENMITCH$': 'CHENMITCH',
                r'^BESTAPAK$': 'BESTPAK',
                r'^BESTPACK\s+SOLUTION$': 'BESTPAK',
                r'^BESTPAK\s+SOLUTION$': 'BESTPAK',
                r'^CARE\s+ASIA\s+HEALTH\s+PRODUCT\S*$': 'CARE ASIA HEALTH PRODUCTS',
                r'^CARE\s+ASIA\s+HEATH\s+PRODUCTS$': 'CARE ASIA HEALTH PRODUCTS',
                r'^CHA\s+FAIR\s+N\s+SQUARE\s+APPLIANCES$': 'CHA FAIR N SQUARE APPLIANCES',
                r'^EMSON\s+ARWIN\s+PLASTIC\s+ORATION$': 'EMSON ARWIN PLASTIC',
                r'^ESENSYA\s+ORGANIKA\s+HEALTH\s+AND\s+BODY\s+PRODUCT\S*$': 'ESENSYA ORGANIKA HEALTH AND BODY PRODUCTS',
                r'^FW\s+SPAVENUE.*$': 'FW SPAVENUE',
                r'^FW\s+SPAVEUE.*$': 'FW SPAVENUE',
                r'^GOD\s+GIVEN\s+ENTERPRISES?.*TRISHA\s+YU$': 'GOD GIVEN TRISHA YU',
                r'^GOD\s+GVEN\s+.*TRISHA\s+YU$': 'GOD GIVEN TRISHA YU',
                r'^GOD\s+GIVEN\s+S\s+TRISHA\s+YU$': 'GOD GIVEN TRISHA YU',
                r'^GON\s+GIVEN\s+S\s+TRISHA\s+YU$': 'GOD GIVEN TRISHA YU',
                r'^JT\s+PLASTIC\s+MANUFACTURING$': 'JT PLASTIC MANUFACTURING',
                r'^LUCKY\s+STAR\s+.*HENRY\s+ANG\s+SHI$': 'LUCKY STAR PACKAGING & PRINTING SERVICES HENRY ANG SHI',
                r'^LARDY\s+MERCHANDISING.*FELISA\s+P\.?\s*GARCIA$': 'LARDY MERCHANDISING',
                r'^NATIVE\s+GENERAL\s+MERCHANDISING.*$': 'NATIVE GENERAL MERCHANDISING',
                r'^PLACTIC\s+.*TAINER\s+.*ORATION$': 'PLASTIC CONTAINER PACKAGING',
                r'^PLASTIC\s+.*TAINER\s+.*ORATION$': 'PLASTIC CONTAINER PACKAGING',
                r'^PLASTMASTER\S*\s+MANUFACTURING.*$': 'PLASTMASTERS MANUFACTURING',
                r'^PROESSENCE\S*$': 'PROESSENCE',
                r'^QUIN\'?S?\s+JILL\s+CLEAING\s+SUPPLIES.*$': 'QUINS JILL CLEANING SUPPLIES TRADING',
                r'^QUIN\'?S?\s+JILL\s+CLEANING\s+SUPPLIES.*$': 'QUINS JILL CLEANING SUPPLIES TRADING',
                r'^QUINS\s+JILL\s+CLEANING\s+SUPPLIES$': 'QUINS JILL CLEANING SUPPLIES TRADING',
                r'^SAMBRIEL\s+ENTERPRISE$': 'SAMBRIEL ENTERPRISE',
                r'^SCHIPPERS\s+PHILIPPINES.*$': 'SCHIPPERS PHILIPPINES',
                r'^SCHIPPERSPHILIPPINES$': 'SCHIPPERS PHILIPPINES',
                r'^SUPREME\s+PRINTING\s+PRESS$': 'SUPREME PRINTING PRESS',
                r'^SZOLARE\s+CO.*$': 'SZOLARE CO',
                r'^WHK\s+MANUFACTURING\s+AND\s+TRADING\s+CORPORATION$': 'WHK MANUFACTURING AND TRADING',
                r'^WYNBERT\s+SOAPMASTER.*$': 'WYNBERT SOAPMASTERS',
            }, regex=True)

            df[col_supplier] = df[col_supplier].str.strip()

            # Optional: show sample cleaned suppliers (comment out later)
            # st.caption("Sample cleaned supplier names:")
            # st.write(sorted(df[col_supplier].unique())[:20])

            # ─── Data cleaning & parsing ─────────────────────────────────────────────
            df[col_price] = pd.to_numeric(df[col_price], errors='coerce')
            df[col_qty]   = pd.to_numeric(df[col_qty], errors='coerce')

            df['parsed_date'] = pd.to_datetime(df[col_date], errors='coerce', format='mixed')

            df['Year'] = df['parsed_date'].dt.year.astype('Int64').astype(str).replace('<NA>', 'Unknown')

            df = df[df['Year'] != 'Unknown']
            df = df.dropna(how='all')
            df = df[df[col_product].notna() & df[col_product].astype(str).str.strip().ne('')]

            if df.empty:
                st.error("No valid data rows after cleaning.")
                st.stop()

            # ─── Dashboard ───────────────────────────────────────────────────────────
            st.success(f"Loaded {len(df)} purchase rows from years {sorted(df['Year'].unique().tolist())}")

            # Year filter
            available_years = ["All years"] + sorted(df['Year'].unique(), reverse=True)
            selected_year = st.selectbox(
                "Show latest purchases from this year",
                options=available_years,
                index=0,
                help="'All years' shows the absolute latest price across the last 3 years."
            )

            # Supplier filter
            all_suppliers = ["All Suppliers"] + sorted(df[col_supplier].dropna().unique().tolist())
            selected_supplier = st.selectbox(
                "Show all products from this supplier",
                options=all_suppliers,
                index=0
            )

            # Product search
            search_term = st.text_input("Search product name", "")

            # Filter by year
            if selected_year != "All years":
                filtered_df = df[df['Year'] == selected_year].copy()
            else:
                filtered_df = df.copy()

            # Latest per product + supplier
            latest_df = (
                filtered_df.sort_values('parsed_date', ascending=False)
                  .groupby([col_product, col_supplier], as_index=False)
                  .first()
            )

            display_cols = [col_product, col_supplier, col_price, 'parsed_date', col_qty, col_unit, 'Year']
            display_df = latest_df[display_cols].copy()

            display_df = display_df.rename(columns={
                col_product: 'Product',
                col_supplier: 'Supplier',
                col_price: 'Latest Unit Price',
                'parsed_date': 'Latest Date',
                col_qty: 'Qty',
                col_unit: 'Unit',
                'Year': 'Year'
            })

            display_df['Latest Unit Price'] = display_df['Latest Unit Price'].round(2)
            display_df['Latest Date'] = display_df['Latest Date'].dt.strftime('%Y-%m-%d').where(
                display_df['Latest Date'].notna(), 'Invalid Date')

            # Apply filters
            if selected_supplier != "All Suppliers":
                display_df = display_df[display_df['Supplier'] == selected_supplier]

            if search_term:
                display_df = display_df[
                    display_df['Product'].astype(str).str.contains(search_term, case=False, na=False)
                ]

            # Display table
            st.dataframe(
                display_df.sort_values("Latest Date", ascending=False),
                use_container_width=True,
                column_config={
                    "Latest Unit Price": st.column_config.NumberColumn("Latest Unit Price", format="₱ %,.2f"),
                    "Latest Date": st.column_config.TextColumn("Latest Date"),
                    "Year": st.column_config.TextColumn("Year")
                },
                hide_index=True
            )

            st.caption(f"Showing {len(display_df)} matching rows from {selected_year}")

            # History view
            st.subheader("View full history of a product")
            selected_product = st.selectbox(
                "Select product",
                options=sorted(df[col_product].dropna().unique()),
                index=None,
                placeholder="Choose one..."
            )

            if selected_product:
                history = df[df[col_product] == selected_product].copy()
                history = history.sort_values('parsed_date', ascending=False)
                history['parsed_date'] = history['parsed_date'].dt.strftime('%Y-%m-%d').where(
                    history['parsed_date'].notna(), 'Invalid Date')
                st.dataframe(
                    history[[col_date, col_supplier, col_qty, col_unit, col_price, 'Year', 'Sheet']],
                    column_config={col_price: st.column_config.NumberColumn(format="₱ %,.2f")},
                    hide_index=True,
                    use_container_width=True
                )

        except Exception as e:
            st.error(f"Error processing file: {str(e)}")
            st.info("Make sure the file contains year-named sheets (e.g. 2024, 2025, 2026, 2027).")

else:
    st.info("Upload your Excel file containing year sheets (e.g. 2024, 2025, 2026, 2027, …)")
    st.markdown("""
    **Features**:
    - Automatically uses only the **most recent 3 years** (even when 2027+ added)
    - Upload excel files to sort and find the latest purchase and price
    - View product's purchase/price history
    - Easily find latest purchases from specific suppliers)
    """)