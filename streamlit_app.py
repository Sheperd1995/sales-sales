import streamlit as st
import pandas as pd
from datetime import date
import os
import zipfile
import xml.etree.ElementTree as ET
import re

st.set_page_config(page_title="31 Stores Tracker", layout="wide")
st.title("🔥 31 Stores - Daily Sales Tracker")
st.markdown("Upload Excel OR CSV OR Fill Form → Graphs update automatically")

# --- READ XLSX WITHOUT openpyxl ---
# This is the fix - it reads Excel without needing openpyxl
def read_xlsx_no_openpyxl(uploaded_file):
    """Read first sheet of .xlsx without openpyxl, using zip + xml"""
    # Need bytes
    data = uploaded_file.getvalue()
    with zipfile.ZipFile(__import__('io').BytesIO(data)) as z:
        # Shared strings
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            for si in root.findall('m:si', ns):
                # Join all t nodes
                txt = ''.join(t.text or '' for t in si.findall('.//m:t', ns))
                shared.append(txt)
        # Sheet 1
        sheet_name = 'xl/worksheets/sheet1.xml'
        # Find first worksheet if sheet1 not found
        if sheet_name not in z.namelist():
            sheets = [n for n in z.namelist() if n.startswith('xl/worksheets/sheet')]
            sheet_name = sheets[0] if sheets else None
        if not sheet_name:
            return None
        root = ET.fromstring(z.read(sheet_name))
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        rows = []
        for row in root.findall('m:sheetData/m:row', ns):
            cells = []
            for c in row.findall('m:c', ns):
                t = c.get('t')
                v_elem = c.find('m:v', ns)
                is_elem = c.find('m:is', ns)
                if t == 's' and v_elem is not None:
                    try:
                        idx = int(v_elem.text)
                        cells.append(shared[idx] if idx < len(shared) else '')
                    except:
                        cells.append('')
                elif is_elem is not None:
                    txt = ''.join(t.text or '' for t in is_elem.findall('.//m:t', ns))
                    cells.append(txt)
                elif v_elem is not None:
                    cells.append(v_elem.text)
                else:
                    cells.append('')
            rows.append(cells)
        if not rows:
            return None
        # First row = header
        header = rows[0]
        body = rows[1:]
        # Pad rows to header length
        max_len = len(header)
        body = [r + [''] * (max_len - len(r)) for r in body]
        df = pd.DataFrame(body, columns=header)
        return df

def read_uploaded_file(uploaded_file):
    """Read CSV or XLSX safely, no openpyxl needed"""
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    elif name.endswith((".xlsx", ".xls")):
        try:
            # Try pandas first (if openpyxl exists)
            uploaded_file.seek(0)
            return pd.read_excel(uploaded_file)
        except ImportError:
            # Fallback - our no-openpyxl reader
            uploaded_file.seek(0)
            df = read_xlsx_no_openpyxl(uploaded_file)
            if df is None:
                st.error("Could not read Excel. Please save as CSV and upload CSV.")
                st.stop()
            return df
        except Exception:
            uploaded_file.seek(0)
            df = read_xlsx_no_openpyxl(uploaded_file)
            if df is not None:
                return df
            raise
    else:
        return pd.read_csv(uploaded_file)

# --- 31 STORES ---
DEFAULT_DATA = [
    ("MALL AT EMBA", "A", 310000), ("RIVERWALK", "A", 350000), ("KLERKSDORP", "B", 320000),
    ("THAVANI", "A", 250000), ("PARKVIEW", "C", 350000), ("MFULA", "C", 250000),
    ("NCHELELE", "C", 300000), ("MOUTSE MALL", "C", 300000), ("KWAMHLANGA", "C", 250000),
    ("TEMBISA", "C", 350000), ("HEIDELBERG", "C", 250000), ("LESEDI", "C", 250000),
    ("ITONKA SQUARE", "C", 250000), ("TSAKANE", "C", 400000), ("ALEX", "A", 700000),
    ("KATLEHONG", "A", 700000), ("CARNIVAL", "B", 600000), ("RONDEBULT", "C", 400000),
    ("MAYFIELD", "C", 300000), ("ELDORADO", "C", 200000), ("SEBOKENG", "C", 300000),
    ("VEREENIGING", "A", 350000), ("CARLTONVILLE", "C", 300000), ("PROTEA", "C", 400000),
    ("CENTRAL", "C", 300000), ("SOSHANGUVE", "C", 250000), ("MAMELODI", "C", 200000),
    ("JABULANI", "C", 300000), ("PRETORIA NORTH", "C", 250000), ("BOKSBURG", "C", 200000),
    ("GA RANKUWA", "B", 200000),
]
SAVE_FILE = "sales_31_stores.csv"

def clean_df(df_up):
    df_up.columns = [str(c).strip().upper() for c in df_up.columns]
    rename_map = {}
    for c in df_up.columns:
        if "STORE" in c or "BRANCH" in c or "SHOP" in c:
            rename_map[c] = "Store"
        elif c == "GRADE":
            rename_map[c] = "Grade"
        elif "TARGET" in c or "BUDGET" in c:
            rename_map[c] = "Target"
        elif "ACTUAL" in c or "SALES" in c:
            rename_map[c] = "Actual Sales"
        elif "% TT" in c or "%" in c or "ACHIEVEMENT" in c:
            rename_map[c] = "% TT"
        elif "DIFF" in c or "VARIANCE" in c:
            rename_map[c] = "DIFF"
    df_up = df_up.rename(columns=rename_map)
    if "Store" not in df_up.columns:
        return None
    for col in ["Target", "Actual Sales"]:
        if col in df_up.columns:
            df_up[col] = pd.to_numeric(df_up[col], errors="coerce").fillna(0)
        else:
            df_up[col] = 0
    if "Grade" not in df_up.columns:
        df_up["Grade"] = "C"
    if "% TT" not in df_up.columns:
        df_up["% TT"] = (df_up["Actual Sales"] / df_up["Target"].replace(0, 1) * 100).round(1)
    df_up["% TT"] = pd.to_numeric(df_up["% TT"], errors="coerce").fillna(0)
    df_up["DIFF"] = df_up["Actual Sales"] - df_up["Target"]
    return df_up

tab_upload, tab_form, tab_dashboard = st.tabs(["📂 1. ADD EXCEL SHEET", "📝 2. DAILY FORM", "📊 3. DASHBOARD"])

with tab_upload:
    st.header("Add Your Excel Sheet Here")
    st.markdown("Columns: **Store | Grade | Target | ACTUAL | DIFF | % TT** - Excel OR CSV both work now, no openpyxl needed.")
    uploaded = st.file_uploader("Upload Excel / CSV", type=["xlsx", "xls", "csv"], key="main_upload")
    if uploaded is not None:
        try:
            df_up = read_uploaded_file(uploaded)
            df_clean = clean_df(df_up)
            if df_clean is None:
                st.error("Could not find 'Store' column. Check your Excel headers.")
            else:
                df_clean["Date"] = str(date.today())
                df_clean["Day"] = date.today().day
                st.success(f"✅ Loaded {len(df_clean)} stores from {uploaded.name}")
                st.dataframe(df_clean, use_container_width=True)
                if st.button("💾 Save Uploaded File as Today's Data"):
                    df_clean.to_csv(SAVE_FILE, index=False)
                    st.success("Saved! Go to Dashboard tab.")
                    st.balloons()
        except Exception as e:
            st.error(f"Could not read file: {e}")
            st.info("Quick fix: Save your Excel as CSV and upload the CSV.")
    else:
        st.info("👆 Upload your TEST.xlsx here - it will work now.")

with tab_form:
    st.header("Daily Sales Form - 31 Stores")
    report_date = st.date_input("Report Date", value=date.today())
    day_of_month = st.number_input("Day of Month", min_value=1, max_value=31, value=report_date.day)
    default_actual = {}
    if os.path.exists(SAVE_FILE):
        try:
            saved = pd.read_csv(SAVE_FILE)
            latest = saved.sort_values("Date").groupby("Store").tail(1)
            default_actual = {row.Store: row["Actual Sales"] for _, row in latest.iterrows()}
        except:
            pass
    with st.form("form_31"):
        cols = st.columns(3)
        entries = []
        for i, (store, grade, target) in enumerate(DEFAULT_DATA):
            with cols[i % 3]:
                st.markdown(f"**{i+1}. {store}** - Grade {grade} - Target R{target:,}")
                actual = st.number_input(f"Actual - {store}", min_value=0, value=int(default_actual.get(store, 0)), step=100, key=f"a_{store}")
                entries.append({"Store": store, "Grade": grade, "Target": target, "Actual Sales": actual})
        submitted = st.form_submit_button("💾 SAVE ALL 31 STORES", use_container_width=True)
        if submitted:
            df_new = pd.DataFrame(entries)
            df_new["Date"] = str(report_date)
            df_new["Day"] = day_of_month
            df_new["DIFF"] = df_new["Actual Sales"] - df_new["Target"]
            df_new["% TT"] = (df_new["Actual Sales"] / df_new["Target"] * 100).round(1)
            if os.path.exists(SAVE_FILE):
                old = pd.read_csv(SAVE_FILE)
                old = old[~((old["Date"] == str(report_date)) & (old["Store"].isin(df_new["Store"])))]
                combined = pd.concat([old, df_new], ignore_index=True)
            else:
                combined = df_new
            combined.to_csv(SAVE_FILE, index=False)
            st.success(f"✅ Saved {len(df_new)} stores for {report_date}.")
            st.dataframe(df_new, use_container_width=True)

with tab_dashboard:
    st.header("Dashboard - 31 Stores")
    if os.path.exists(SAVE_FILE):
        try:
            df = pd.read_csv(SAVE_FILE)
            latest_date = df["Date"].max()
            st.info(f"Showing data for: **{latest_date}**")
            df = df[df["Date"] == latest_date].copy()
            day_of_month = int(df["Day"].iloc[0]) if "Day" in df.columns else date.today().day
        except:
            df = pd.DataFrame(DEFAULT_DATA, columns=["Store", "Grade", "Target"])
            df["Actual Sales"] = 0
            day_of_month = date.today().day
    else:
        st.warning("No data yet. Upload Excel in Tab 1 or fill Form in Tab 2.")
        df = pd.DataFrame(DEFAULT_DATA, columns=["Store", "Grade", "Target"])
        df["Actual Sales"] = 0
        day_of_month = date.today().day
    df["Target"] = pd.to_numeric(df["Target"], errors="coerce").fillna(0)
    df["Actual Sales"] = pd.to_numeric(df["Actual Sales"], errors="coerce").fillna(0)
    if "% TT" not in df.columns:
        df["% TT"] = (df["Actual Sales"] / df["Target"].replace(0, 1) * 100).round(1)
    df["% TT"] = pd.to_numeric(df["% TT"], errors="coerce").fillna(0)
    df["DIFF"] = df["Actual Sales"] - df["Target"]
    f1, f2 = st.columns(2)
    grade_opts = sorted(df["Grade"].astype(str).unique().tolist())
    grade_filter = f1.multiselect("Filter by Grade", options=grade_opts, default=grade_opts)
    group_filter = f2.radio("Group", ["All 31 Stores", "My 7 Stores (LP/NW/MP)", "Ekurhuleni Only"], horizontal=True)
    seven = ["MALL AT EMBA", "RIVERWALK", "KLERKSDORP", "THAVANI", "PARKVIEW", "MFULA", "NCHELELE"]
    ekurhuleni = ["TEMBISA", "ITONKA SQUARE", "TSAKANE", "KATLEHONG", "CARNIVAL", "RONDEBULT"]
    df = df[df["Grade"].astype(str).isin(grade_filter)]
    if group_filter == "My 7 Stores (LP/NW/MP)":
        df = df[df["Store"].isin(seven)]
    if group_filter == "Ekurhuleni Only":
        df = df[df["Store"].isin(ekurhuleni)]
    c1, c2, c3, c4 = st.columns(4)
    total_target = df["Target"].sum()
    total_actual = df["Actual Sales"].sum()
    overall = (total_actual / total_target * 100) if total_target > 0 else 0
    c1.metric("Total Target", f"R {total_target:,.0f}")
    c2.metric("Total Actual", f"R {total_actual:,.0f}")
    c3.metric("Overall % TT", f"{overall:.1f}%")
    top_store = df.sort_values("% TT", ascending=False).iloc[0]["Store"] if len(df) > 0 else "-"
    c4.metric("Top Store by %", top_store)
    st.divider()
    st.subheader("Stores by Sales  |  Top 5 Products by Sales")
    left, right = st.columns(2)
    with left:
        st.markdown("**Stores by Sales**")
        df_top5_sales = df.sort_values("Actual Sales", ascending=False).head(5)
        st.bar_chart(df_top5_sales.set_index("Store")["Actual Sales"], height=350)
    with right:
        st.markdown("**Top 5 Products By Sales**")
        df_prod = pd.DataFrame({"Product": ["Meat Pie", "Outback Lager", "Cloudberry Liqueur", "Creamed Cheese", "Sugar Pie"], "Sales": [1800, 3100, 4200, 4700, 13400]}).set_index("Product")
        st.bar_chart(df_prod, horizontal=True, height=350)
    st.divider()
    st.header("1. Top Performing Stores by % TT")
    df_pct = df.sort_values("% TT", ascending=False)
    t1, t2 = st.tabs(["📊 Bar Graph", "📈 Line Graph"])
    with t1:
        st.bar_chart(df_pct.set_index("Store")["% TT"], height=400)
    with t2:
        st.line_chart(df_pct.set_index("Store")["% TT"], height=400)
    st.dataframe(df_pct[["Store", "Grade", "Target", "Actual Sales", "% TT", "DIFF"]], use_container_width=True)
    st.divider()
    st.header("2. Top Performing Stores by Actual Sales")
    df_sales = df.sort_values("Actual Sales", ascending=False)
    t3, t4 = st.tabs(["📊 Bar Graph", "📈 Line Graph"])
    with t3:
        st.bar_chart(df_sales.set_index("Store")["Actual Sales"], height=400)
    with t4:
        st.line_chart(df_sales.set_index("Store")["Actual Sales"], height=400)
    st.dataframe(df_sales[["Store", "Grade", "Target", "Actual Sales", "% TT"]], use_container_width=True)
    st.divider()
    st.header("3. Stores In Line With Target Tracker")
    expected = day_of_month / 31 * 100
    st.info(f"Day {day_of_month} → Expected Pace = {expected:.1f}%")
    df["Gap_to_Pace"] = df["% TT"] - expected
    in_line = df[(df["Gap_to_Pace"] >= -1) & (df["Gap_to_Pace"] <= 1.5)].sort_values("% TT", ascending=False)
    if len(in_line) > 0:
        st.success(f"✅ {len(in_line)} store(s) in line: {', '.join(in_line['Store'].tolist())}")
        st.dataframe(in_line[["Store", "Grade", "Target", "Actual Sales", "% TT", "Gap_to_Pace"]], use_container_width=True)
    else:
        st.warning("No stores exactly in line with pace today.")
    st.subheader("Full Tracker - Target vs Actual")
    st.bar_chart(df.sort_values("% TT", ascending=False).set_index("Store")[["Target", "Actual Sales"]], height=400)
    st.divider()
    st.header("4. Stores That Require Attention ⚠️")
    attention = df[df["Gap_to_Pace"] < -1].sort_values("% TT")
    if len(attention) > 0:
        st.error(f"🚨 {len(attention)} store(s) below pace - call them TODAY:")
        st.dataframe(attention[["Store", "Grade", "Target", "Actual Sales", "% TT", "Gap_to_Pace", "DIFF"]], use_container_width=True)
        st.bar_chart(attention.set_index("Store")["% TT"], height=350)
    else:
        st.success("🎉 All stores on pace!")
    st.divider()
    st.download_button("⬇️ Download Today's Data as CSV", df.to_csv(index=False), file_name=f"31_stores_{date.today()}.csv", mime="text/csv")
