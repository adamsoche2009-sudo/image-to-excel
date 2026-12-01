
import io
import json
import re

import pandas as pd
import streamlit as st

from google import genai
from google.genai import types

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from PIL import Image, ImageOps


# ==========================================
# CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="Pic2Excel AI",
    page_icon="📊",
    layout="wide"
)

MODELS = [
    "gemini-3.8-flash",
    "gemini-3.7-flash",
    "gemini-3.5-flash"
]

PROMPT = """
You are an expert document and table extraction AI.

Carefully inspect the uploaded image.

Extract ALL visible:
- Tables
- Lists
- Receipts
- Numbers
- Headings
- Rows and columns

RULES:
1. Copy text and numbers exactly.
2. Never invent missing information.
3. Preserve original row and column order.
4. Preserve leading zeros in codes and identifiers.
5. Keep dates as text exactly as shown.
6. Use JSON numbers for genuine numerical values.
7. Put currency and units in column headers.
8. Create a separate sheet for each distinct table.
9. If there is no table, organise the content logically.
10. Do not silently guess unclear characters.

Return ONLY valid JSON in this format:

{
  "sheets": [
    {
      "name": "Sheet1",
      "headers": ["Name", "Age"],
      "rows": [
        ["Daniel", 17],
        ["John", 20]
      ]
    }
  ]
}
"""


# ==========================================
# GEMINI EXTRACTION
# ==========================================

def extract(image):

    api_key = st.secrets.get("GEMINI_API_KEY")

    if not api_key:
        raise ValueError(
            "Gemini API key is missing. "
            "Add GEMINI_API_KEY to Streamlit secrets."
        )

    client = genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(timeout=90000)
    )

    preferred_model = st.secrets.get(
        "GEMINI_MODEL",
        MODELS[0]
    )

    models = list(dict.fromkeys(
        [preferred_model] + MODELS
    ))

    last_error = None

    for model in models:

        try:

            response = client.models.generate_content(
                model=model,
                contents=[image, PROMPT],
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=0
                )
            )

            if not response.text:
                raise ValueError("Gemini returned an empty response.")

            data = json.loads(response.text)

            if not isinstance(data, dict):
                raise ValueError("Invalid JSON structure.")

            sheets = data.get("sheets")

            if not isinstance(sheets, list) or not sheets:
                raise ValueError("No tables were detected.")

            for sheet in sheets:

                if not isinstance(sheet, dict):
                    raise ValueError("Invalid sheet data.")

                headers = sheet.get("headers", [])
                rows = sheet.get("rows", [])

                if not isinstance(headers, list):
                    raise ValueError("Invalid column headers.")

                if not isinstance(rows, list):
                    raise ValueError("Invalid table rows.")

                if not headers and not rows:
                    raise ValueError("An empty table was detected.")

                for row in rows:
                    if not isinstance(row, list):
                        raise ValueError("Invalid table row.")

            return data

        except Exception as error:
            last_error = error

    raise RuntimeError(
        f"All Gemini models failed. Last error: {last_error}"
    )


# ==========================================
# HEADER CLEANING
# ==========================================

def unique_headers(headers):

    seen = {}
    output = []

    for index, header in enumerate(headers, 1):

        header = str(header).strip()

        if not header:
            header = f"Column {index}"

        original = header
        count = seen.get(original, 0) + 1
        seen[original] = count

        if count > 1:
            header = f"{original} ({count})"

        output.append(header)

    return output


# ==========================================
# DATAFRAME CREATION
# ==========================================

def make_df(sheet):

    headers = list(sheet.get("headers") or [])
    rows = [list(row) for row in (sheet.get("rows") or [])]

    width = max(
        [len(headers)] + [len(row) for row in rows] + [1]
    )

    headers += [""] * (width - len(headers))

    headers = unique_headers(headers)

    fixed_rows = []

    for row in rows:

        row = row + [None] * (width - len(row))

        fixed_rows.append([
            "" if value is None else str(value)
            for value in row
        ])

    return pd.DataFrame(
        fixed_rows,
        columns=headers
    )


# ==========================================
# EXCEL VALUE CONVERSION
# ==========================================

def to_cell(value):

    if value is None:
        return None

    if not isinstance(value, str):

        if pd.isna(value):
            return None

    value = str(value).strip()

    if not value:
        return None

    # Preserve identifiers with leading zeros.
    digits = value.lstrip("-")

    if re.fullmatch(r"-?\d+", value):

        if len(digits) > 1 and digits.startswith("0"):
            return value

        return int(value)

    if re.fullmatch(r"-?\d+\.\d+", value):
        return float(value)

    # Prevent extracted text from becoming an Excel formula.
    if value.startswith("="):
        return "'" + value

    return value


# ==========================================
# UNIQUE EXCEL SHEET NAMES
# ==========================================

def unique_sheet_name(name, used, index):

    name = str(name or f"Sheet{index}")

    name = re.sub(r'[\[\]:*?/\\]', "_", name)

    name = name.strip().strip("'")

    if not name:
        name = f"Sheet{index}"

    base = name[:31]
    candidate = base
    count = 1

    while candidate.lower() in used:

        suffix = f"_{count}"

        candidate = (
            base[:31 - len(suffix)] + suffix
        )

        count += 1

    used.add(candidate.lower())

    return candidate


# ==========================================
# EXCEL GENERATOR
# ==========================================

def build_excel(sheets):

    wb = Workbook()

    wb.remove(wb.active)

    thin = Side(
        style="thin",
        color="BFBFBF"
    )

    border = Border(
        left=thin,
        right=thin,
        top=thin,
        bottom=thin
    )

    header_fill = PatternFill(
        "solid",
        start_color="1F4E78"
    )

    alternate_fill = PatternFill(
        "solid",
        start_color="EAF2F8"
    )

    used_names = set()

    for index, sheet in enumerate(sheets, 1):

        name = unique_sheet_name(
            sheet.get("name"),
            used_names,
            index
        )

        ws = wb.create_sheet(name)

        df = sheet["df"]

        # Write column headings.
        ws.append(list(df.columns))

        # Write data.
        for row in df.itertuples(index=False):

            ws.append([
                to_cell(value)
                for value in row
            ])

        last_row = ws.max_row
        last_column = ws.max_column

        # Format headings.
        for cell in ws[1]:

            cell.font = Font(
                bold=True,
                color="FFFFFF",
                size=11
            )

            cell.fill = header_fill

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True
            )

        ws.row_dimensions[1].height = 25

        # Format rows and alternating colours.
        for row_number in range(2, last_row + 1):

            for cell in ws[row_number]:

                cell.border = border

                cell.alignment = Alignment(
                    vertical="center",
                    wrap_text=True
                )

                if row_number % 2 == 0:
                    cell.fill = alternate_fill

        # Format borders on all cells.
        for row in ws.iter_rows():

            for cell in row:
                cell.border = border

        # Automatic column widths.
        for column in ws.columns:

            longest = max(
                len(str(cell.value))
                if cell.value is not None else 0
                for cell in column
            )

            letter = get_column_letter(
                column[0].column
            )

            ws.column_dimensions[letter].width = min(
                max(longest + 3, 12),
                45
            )

        # Freeze header row.
        ws.freeze_panes = "A2"

        # Enable filtering.
        if last_row > 1 and last_column > 0:

            ws.auto_filter.ref = (
                f"A1:{get_column_letter(last_column)}{last_row}"
            )

    # Create downloadable Excel file.
    buffer = io.BytesIO()

    wb.save(buffer)

    buffer.seek(0)

    return buffer.getvalue()


# ==========================================
# MAIN APPLICATION
# ==========================================

st.title("📊 Pic2Excel AI")

st.write(
    "Transform images, receipts, tables and documents "
    "into editable Excel spreadsheets using AI."
)

st.caption(
    "Upload an image → AI extraction → Edit → Download Excel"
)

uploaded_file = st.file_uploader(
    "Choose an image",
    type=["png", "jpg", "jpeg", "webp"]
)


if uploaded_file:

    file_key = (
        f"{uploaded_file.name}-{uploaded_file.size}"
    )

    if st.session_state.get("file_key") != file_key:

        st.session_state.pop("result", None)

        st.session_state.pop("run", None)

        st.session_state["file_key"] = file_key

    try:

        image = ImageOps.exif_transpose(
            Image.open(uploaded_file)
        ).convert("RGB")

        image.thumbnail((2400, 2400))

        st.image(
            image,
            caption="Uploaded image",
            use_container_width=True
        )

    except Exception as error:

        st.error(f"Could not open image: {error}")

        st.stop()

    if st.button(
        "✨ Convert to Excel",
        type="primary",
        use_container_width=True
    ):

        with st.spinner(
            "AI is reading your image. Please wait..."
        ):

            try:

                result = extract(image)

                st.session_state["result"] = result

                st.session_state["run"] = (
                    st.session_state.get("run", 0) + 1
                )

                st.success("Extraction completed!")

            except Exception as error:

                st.error(
                    f"Conversion failed: {error}"
                )


    # ======================================
    # DISPLAY AND EDIT EXTRACTED TABLES
    # ======================================

    if "result" in st.session_state:

        st.success(
            "Review your extracted data. "
            "You can edit cells before downloading."
        )

        edited_sheets = []

        for index, sheet in enumerate(
            st.session_state["result"]["sheets"]
        ):

            sheet_name = sheet.get(
                "name",
                f"Sheet{index + 1}"
            )

            st.subheader(sheet_name)

            df = make_df(sheet)

            edited_df = st.data_editor(
                df,
                num_rows="dynamic",
                use_container_width=True,
                key=(
                    f"sheet_{st.session_state['run']}_{index}"
                )
            )

            edited_sheets.append({
                "name": sheet_name,
                "df": edited_df
            })

        # ==================================
        # DOWNLOAD
        # ==================================

        try:

            excel_file = build_excel(edited_sheets)

            st.download_button(
                label="⬇️ Download Excel file",
                data=excel_file,
                file_name="Pic2Excel_Converted.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                type="primary",
                use_container_width=True
            )

        except Exception as error:

            st.error(
                f"Could not create Excel file: {error}"
            )


# ==========================================
# FOOTER
# ==========================================

st.divider()

st.caption(
    "Pic2Excel AI | Created by Daniel Oche Adams"
)

st.caption(
    "Powered by Google Gemini, Streamlit and OpenPyXL."
)

