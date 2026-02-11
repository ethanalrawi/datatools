"""
Streams Percentage Tool - Web Version (Streamlit)
==================================================
Web-based tool to add 'Streams %' column to Activity by Location Excel files.
Also generates a bar chart of top 10 countries and aggregates European countries.

Run: streamlit run pctstr_web.py

Requirements:
    - streamlit (pip install streamlit)
    - openpyxl (pip install openpyxl)
    - matplotlib (pip install matplotlib)
"""

import streamlit as st
import pandas as pd
import io
from pathlib import Path
import re
import matplotlib.pyplot as plt

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import PatternFill, Font
except ImportError:
    st.error("openpyxl is required. Run: pip install openpyxl")
    st.stop()


EUROPEAN_COUNTRIES = {
    "Albania", "Andorra", "Austria", "Belarus", "Belgium", "Bosnia and Herzegovina",
    "Bulgaria", "Croatia", "Cyprus", "Czech Republic", "Denmark", "Estonia",
    "Finland", "France", "Germany", "Greece", "Hungary", "Iceland", "Ireland",
    "Italy", "Latvia", "Liechtenstein", "Lithuania", "Luxembourg", "Malta",
    "Moldova", "Monaco", "Montenegro", "Netherlands", "North Macedonia", "Norway",
    "Poland", "Portugal", "Romania", "Russia", "San Marino", "Serbia", "Slovakia",
    "Slovenia", "Spain", "Sweden", "Switzerland", "Turkey", "Ukraine",
    "United Kingdom", "Vatican City"
}


def _numeric(val):
    """Coerce value to number; return 0 if not numeric."""
    if val is None or val == "":
        return 0
    try:
        return int(val)
    except (ValueError, TypeError):
        try:
            return float(val)
        except (ValueError, TypeError):
            return 0


def _find_header_row(ws, max_look=10):
    """Find first row that contains both 'Country' and 'Streams' (1-based)."""
    for row in range(1, min(max_look + 1, ws.max_row + 1)):
        cells = [ws.cell(row=row, column=c).value for c in range(1, ws.max_column + 1)]
        if "Country" in cells and "Streams" in cells:
            return row
    return None


def extract_song_artist(wb):
    """Extract song name and artist name from Excel workbook."""
    song_name = None
    artist_name = None
    
    for ws in wb.worksheets:
        if ws.max_row < 2:
            continue
        
        header_row = _find_header_row(ws)
        if header_row is None:
            continue
        
        headers = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
        
        try:
            song_col = headers.index("song_name") + 1
            song_name = ws.cell(row=header_row + 2, column=song_col).value
            if song_name:
                song_name = str(song_name).strip()
        except ValueError:
            pass
        
        try:
            artist_col = headers.index("artist_name") + 1
            artist_name = ws.cell(row=header_row + 2, column=artist_col).value
            if artist_name:
                artist_name = str(artist_name).strip()
        except ValueError:
            pass
        
        if song_name or artist_name:
            break
    
    def sanitize(s):
        if not s:
            return ""
        invalid_chars = r'[<>:"/\\|?*]'
        s = re.sub(invalid_chars, '', s)
        s = re.sub(r'\s+', ' ', s)
        return s.strip()
    
    song_name = sanitize(song_name) if song_name else "Unknown Song"
    artist_name = sanitize(artist_name) if artist_name else "Unknown Artist"
    
    return song_name, artist_name


def process_excel(file_bytes):
    """Process Excel file and return workbook with Streams % column added."""
    wb = load_workbook(io.BytesIO(file_bytes), data_only=False)
    chart_data = []
    
    for ws in wb.worksheets:
        if ws.max_row < 2:
            continue

        header_row = _find_header_row(ws)
        if header_row is None:
            continue

        headers = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
        try:
            country_col = headers.index("Country") + 1
            streams_col = headers.index("Streams") + 1
        except ValueError:
            continue

        ws.insert_cols(streams_col)
        streams_col_after = streams_col + 1

        ws.cell(row=header_row, column=streams_col, value="Streams %")
        if header_row < ws.max_row:
            ws.cell(row=header_row + 1, column=streams_col, value="")

        first_data_row = header_row + 2
        total = 0
        europe_streams = 0
        last_data_row = first_data_row - 1
        
        # First pass: calculate total and track European countries
        for r in range(first_data_row, ws.max_row + 1):
            country_val = ws.cell(row=r, column=country_col).value
            if country_val is None or str(country_val).strip() == "":
                continue
            val = ws.cell(row=r, column=streams_col_after).value
            stream_val = _numeric(val)
            total += stream_val
            
            country_name = str(country_val).strip()
            if country_name in EUROPEAN_COUNTRIES:
                europe_streams += stream_val
            
            last_data_row = r
        
        if total == 0:
            total = 1

        # Second pass: write Streams % for all countries
        for r in range(first_data_row, ws.max_row + 1):
            country_val = ws.cell(row=r, column=country_col).value
            if country_val is None or str(country_val).strip() == "":
                continue
            stream_val = _numeric(ws.cell(row=r, column=streams_col_after).value)
            pct = stream_val / total
            cell = ws.cell(row=r, column=streams_col, value=pct)
            cell.number_format = "0.00%"
            chart_data.append((str(country_val).strip(), pct))
        
        # Add Europe row if there are European countries
        if europe_streams > 0:
            europe_row = last_data_row + 1
            europe_pct = europe_streams / total
            
            rank_col = None
            try:
                rank_col = headers.index("Rank") + 1
            except ValueError:
                pass
            
            europe_fill = PatternFill(start_color="1e3a8a", end_color="1e3a8a", fill_type="solid")
            europe_font = Font(color="FFFFFF", bold=True)
            
            if rank_col:
                rank_cell = ws.cell(row=europe_row, column=rank_col, value="")
                rank_cell.fill = europe_fill
                rank_cell.font = europe_font
            country_cell = ws.cell(row=europe_row, column=country_col, value="Europe")
            country_cell.fill = europe_fill
            country_cell.font = europe_font
            pct_cell = ws.cell(row=europe_row, column=streams_col, value=europe_pct)
            pct_cell.number_format = "0.00%"
            pct_cell.fill = europe_fill
            pct_cell.font = europe_font
            streams_cell = ws.cell(row=europe_row, column=streams_col_after, value=europe_streams)
            streams_cell.fill = europe_fill
            streams_cell.font = europe_font
            
            for col in range(1, ws.max_column + 1):
                if col not in [rank_col, country_col, streams_col, streams_col_after]:
                    cell = ws.cell(row=europe_row, column=col)
                    cell.fill = europe_fill
                    cell.font = europe_font
            
            chart_data.append(("Europe", europe_pct))
    
    return wb, chart_data


def create_bar_chart(chart_data):
    """Create bar chart of top 10 countries by Streams %."""
    if not chart_data:
        return None
    
    sorted_data = sorted(chart_data, key=lambda x: x[1], reverse=True)
    top_10 = sorted_data[:10]
    
    countries = [c[0] for c in top_10]
    percentages = [c[1] * 100 for c in top_10]
    
    colors = ['#1e3a8a' if country == 'Europe' else 'steelblue' for country in countries]
    
    fig, ax = plt.subplots(figsize=(12, 7))
    bars = ax.barh(countries, percentages, color=colors)
    ax.set_xlabel('Streams %', fontsize=12, fontweight='bold')
    ax.set_ylabel('Country', fontsize=12, fontweight='bold')
    ax.set_title('Top 10 Countries by Streams %', fontsize=14, fontweight='bold', pad=20)
    ax.invert_yaxis()
    
    for bar, pct in zip(bars, percentages):
        ax.text(bar.get_width() + 0.5, bar.get_y() + bar.get_height()/2, 
                f'{pct:.2f}%', va='center', fontsize=10)
    
    plt.tight_layout()
    return fig


# Streamlit UI
st.set_page_config(page_title="Streams Percentage Tool", page_icon="📊", layout="wide")

st.title("📊 Streams Percentage Tool")
st.markdown("Upload an Activity by Location Excel file to add Streams % column and generate a chart.")

uploaded_file = st.file_uploader("Choose an Excel file", type=['xlsx', 'xls'])

if uploaded_file is not None:
    with st.spinner("Processing file..."):
        try:
            # Process the Excel file
            wb, chart_data = process_excel(uploaded_file.read())
            
            # Extract song/artist for filename
            song_name, artist_name = extract_song_artist(wb)
            
            st.success("✅ File processed successfully!")
            
            # Create chart
            if chart_data:
                st.subheader("📈 Top 10 Countries by Streams %")
                fig = create_bar_chart(chart_data)
                if fig:
                    st.pyplot(fig)
                    plt.close()
                
                # Show data preview
                with st.expander("📋 View Chart Data"):
                    sorted_data = sorted(chart_data, key=lambda x: x[1], reverse=True)
                    top_10 = sorted_data[:10]
                    preview_df = pd.DataFrame({
                        'Country': [c[0] for c in top_10],
                        'Streams %': [f"{c[1]*100:.2f}%" for c in top_10]
                    })
                    st.dataframe(preview_df, use_container_width=True)
            
            # Save to bytes for download
            output = io.BytesIO()
            wb.save(output)
            output.seek(0)
            
            # Download button - fix filename to avoid double extension
            original_name = uploaded_file.name
            # Remove existing extension
            if original_name.endswith('.xlsx'):
                base_name = original_name[:-5]  # Remove .xlsx
            elif original_name.endswith('.xls'):
                base_name = original_name[:-4]  # Remove .xls
            else:
                base_name = original_name
            
            # Remove _pctstr if already present to avoid duplication
            if base_name.endswith('_pctstr'):
                base_name = base_name[:-7]
            
            filename = f"{base_name}_pctstr.xlsx"
            st.download_button(
                label="📥 Download Processed Excel File",
                data=output,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
            st.info(f"💡 Files organized as: **{song_name} - {artist_name}**")
            
        except Exception as e:
            st.error(f"❌ Error processing file: {str(e)}")
            st.exception(e)

else:
    st.info("👆 Please upload an Excel file to get started.")

# Sidebar with instructions
with st.sidebar:
    st.header("ℹ️ Instructions")
    st.markdown("""
    1. **Upload** your Activity by Location Excel file
    2. **View** the generated bar chart
    3. **Download** the processed Excel file with Streams % column
    
    ### Features:
    - ✅ Adds Streams % column
    - ✅ Creates top 10 countries chart
    - ✅ Aggregates European countries
    - ✅ Highlights Europe row in navy blue
    
    ### File Format:
    Excel file must contain:
    - "Country" column
    - "Streams" column
    """)
    
    st.header("🔧 Technical Info")
    st.markdown("""
    **Requirements:**
    - openpyxl
    - matplotlib
    - streamlit
    
    **Run locally:**
    ```bash
    streamlit run pctstr_web.py
    ```
    """)
