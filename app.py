

import os
import re
import json
import html
import threading
from io import BytesIO
from concurrent.futures import ThreadPoolExecutor

import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
from PIL import Image
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from google import genai
from google.genai import types


# =========================================================
# 1. APP CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="Pic2Excel AI",
    page_icon="📊",
    layout="wide"
)

try:
    API_KEY = st.secrets.get("GEMINI_API_KEY", "")
    MODEL = st.secrets.get("GEMINI_MODEL", "gemini-3.8-flash")
except Exception:
    API_KEY = os.getenv("GEMINI_API_KEY", "")
    MODEL = os.getenv("GEMINI_MODEL", "gemini-3.8-flash")

executor = ThreadPoolExecutor(max_workers=2)


# =========================================================
# 2. DESIGN
# =========================================================

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', sans-serif;
}

.stApp {
    background:
        radial-gradient(circle at top right, #123b49 0%, transparent 35%),
        linear-gradient(135deg, #07111f, #0c1929 60%, #07111f);
    color: #edf5fa;
}

.block-container {
    max-width: 1150px;
    padding-top: 2rem;
    padding-bottom: 3rem;
}

.hero {
    padding: 30px;
    border: 1px solid #24465a;
    border-radius: 22px;
    background: linear-gradient(120deg, #10283a, #102033);
    margin-bottom: 25px;
}

.hero h1 {
    font-size: 42px;
    font-weight: 800;
    margin-bottom: 5px;
    color: #ffffff;
}

.hero p {
    color: #a8c1d1;
    font-size: 16px;
}

.section-card {
    background: #102033;
    border: 1px solid #244257;
    border-radius: 18px;
    padding: 22px;
    margin-bottom: 18px;
}

.small-note {
    color: #9db5c6;
    font-size: 13px;
}

div.stButton > button {
    background: linear-gradient(90deg, #00b894, #00a6a6);
    color: white;
    border: none;
    border-radius: 10px;
    padding: 0.65rem 1.2rem;
    font-weight: 700;
    min-height: 45px;
}

div.stButton > button:hover {
    background: #00cba5;
    color: white;
    border: none;
}

[data-testid="stFileUploader"] {
    background: #102033;
    border: 1px dashed #34718a;
    border-radius: 15px;
    padding: 15px;
}

h1, h2, h3 {
    color: #f2f8fc;
}

footer {
    visibility: hidden;
}
</style>
""", unsafe_allow_html=True)


# =========================================================
# 3. HEADER
# =========================================================

st.markdown("""
<div class="hero">
    <h1>📊 Pic2Excel AI</h1>
    <p>Turn pictures of tables into clean, editable Excel spreadsheets.</p>
    <p class="small-note">Upload an image · Extract the table · Edit the data · Download Excel</p>
</div>
""", unsafe_allow_html=True)


# =========================================================
# 4. SESSION STATE
# =========================================================

defaults = {
    "conversion_future": None,
    "dataframe": None,
    "amount_column": None,
    "table_title": "Extracted Table",
    "conversion_error": None,
    "source_filename": "Pic2Excel_Result.xlsx"
}

for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


# =========================================================
# 5. IMAGE EXTRACTION WITH GEMINI
# =========================================================

def extract_table(image_bytes, mime_type, api_key, model):
    """
    Sends an image to Gemini and extracts its table.
    The AI must not invent missing figures.
    """

    client = genai.Client(api_key=api_key)

    prompt = """
    You are a careful table extraction system.

    Extract the table in this image.

    IMPORTANT RULES:
    1. Do not invent missing figures or words.
    2. Preserve the original numbers as accurately as possible.
    3. Keep the original column headings.
    4. Keep rows in their original order.
    5. If a cell is unreadable, use an empty string.
    6. Do not calculate or change the original figures.
    7. Identify the main monetary/amount column if one exists.
    8. If there is no monetary or amount column, return null for amount_column.
    9. Return valid JSON only. No Markdown or explanation.

    Use this exact JSON structure:

    {
      "title": "A short table title",
      "headers": ["Column 1", "Column 2"],
      "rows": [
        ["Value 1", "Value 2"]
      ],
      "amount_column": "Exact amount column heading or null"
    }
    """

    image_part = types.Part.from_bytes(
        data=image_bytes,
        mime_type=mime_type
    )

    response = client.models.generate_content(
        model=model,
        contents=[prompt, image_part]
    )

    result_text = response.text.strip()

    # Remove Markdown fences if the AI returns them.
    result_text = re.sub(
        r"^```(?:json)?\s*|\s*```$",
        "",
        result_text,
        flags=re.IGNORECASE
    ).strip()

    result = json.loads(result_text)

    headers = result.get("headers", [])
    rows = result.get("rows", [])

    if not headers:
        raise ValueError("No table headings were detected.")

    if not isinstance(headers, list) or not isinstance(rows, list):
        raise ValueError("The AI returned an unexpected table format.")

    cleaned_rows = []

    for row in rows:
        if not isinstance(row, list):
            continue

        row = list(row[:len(headers)])

        while len(row) < len(headers):
            row.append("")

        cleaned_rows.append([
            "" if value is None else str(value)
            for value in row
        ])

    dataframe = pd.DataFrame(
        cleaned_rows,
        columns=[str(h) for h in headers]
    )

    return {
        "dataframe": dataframe,
        "title": str(result.get("title") or "Extracted Table"),
        "amount_column": result.get("amount_column")
    }


# =========================================================
# 6. SMART AMOUNT COLUMN DETECTION
# =========================================================

def find_amount_column(dataframe, ai_column=None):
    """
    First uses Gemini's identified amount heading.
    If unavailable, checks common amount-related headings.
    """

    columns = list(dataframe.columns)

    if ai_column:
        for column in columns:
            if str(column).strip().lower() == str(ai_column).strip().lower():
                return column

    keywords = [
        "amount",
        "total",
        "price",
        "cost",
        "balance",
        "paid",
        "payment",
        "naira",
        "value",
        "sum",
        "₦"
    ]

    for column in columns:
        heading = str(column).lower()

        if any(word in heading for word in keywords):
            return column

    return None


def number_value(value):
    """
    Converts common money formats into numbers.
    Examples:
    ₦2,500 -> 2500
    2,500.50 -> 2500.50
    (500) -> -500
    """

    if pd.isna(value):
        return None

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()

    if not text:
        return None

    negative = text.startswith("(") and text.endswith(")")

    text = text.replace(",", "")
    text = text.replace("₦", "")
    text = text.replace("$", "")
    text = text.replace("£", "")
    text = text.replace("€", "")
    text = text.replace("NGN", "")
    text = text.replace("N", "")
    text = text.replace(" ", "")

    text = text.strip("()")

    try:
        result = float(text)
        return -result if negative else result
    except ValueError:
        return None


def calculate_amount_total(dataframe, amount_column):
    if amount_column is None or amount_column not in dataframe.columns:
        return None

    values = []

    for value in dataframe[amount_column]:
        parsed = number_value(value)

        if parsed is not None:
            values.append(parsed)

    if not values:
        return None

    return sum(values)


# =========================================================
# 7. EXCEL GENERATION
# =========================================================

def build_excel(dataframe, title, amount_column):
    output = BytesIO()

    workbook = Workbook()
    sheet = workbook.active

    sheet.title = "Extracted Data"

    headers = list(dataframe.columns)

    # Title
    sheet.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=max(1, len(headers))
    )

    title_cell = sheet.cell(row=1, column=1)
    title_cell.value = title
    title_cell.font = Font(
        bold=True,
        size=16,
        color="FFFFFF"
    )
    title_cell.fill = PatternFill(
        "solid",
        fgColor="123B50"
    )
    title_cell.alignment = Alignment(
        horizontal="center"
    )

    # Column headings
    for column_index, heading in enumerate(headers, start=1):
        cell = sheet.cell(
            row=3,
            column=column_index,
            value=str(heading)
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="087F8C"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # Table rows
    for row_index, row in enumerate(
        dataframe.itertuples(index=False, name=None),
        start=4
    ):
        for column_index, value in enumerate(row, start=1):

            if pd.isna(value):
                value = ""

            cell = sheet.cell(
                row=row_index,
                column=column_index,
                value=value
            )

            cell.alignment = Alignment(
                vertical="center"
            )

            # Prevent untrusted text from being interpreted as a formula.
            if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
                cell.value = "'" + value

    # Smart total formula
    if amount_column in headers:
        amount_index = headers.index(amount_column) + 1

        first_data_row = 4
        last_data_row = 3 + len(dataframe)

        total_row = last_data_row + 1

        # Put TOTAL in another column where possible.
        label_index = 1 if amount_index != 1 else (
            2 if len(headers) > 1 else 1
        )

        if label_index != amount_index:
            sheet.cell(
                row=total_row,
                column=label_index,
                value="TOTAL"
            )

        formula_cell = sheet.cell(
            row=total_row,
            column=amount_index
        )

        if len(dataframe) > 0:
            column_letter = get_column_letter(amount_index)

            formula_cell.value = (
                f"=SUM({column_letter}{first_data_row}:"
                f"{column_letter}{last_data_row})"
            )
        else:
            formula_cell.value = 0

        formula_cell.font = Font(
            bold=True,
            color="00875A"
        )

        formula_cell.number_format = '#,##0.00'

        for cell in sheet[total_row]:
            cell.fill = PatternFill(
                "solid",
                fgColor="D9F3E8"
            )
            cell.font = Font(bold=True)

    # Borders and column widths
    thin_border = Border(
        bottom=Side(
            style="thin",
            color="D5E0E8"
        )
    )

    for row in sheet.iter_rows():
        for cell in row:
            cell.border = thin_border

    for column_index, heading in enumerate(headers, start=1):
        letter = get_column_letter(column_index)

        values = [
            str(heading)
        ]

        values.extend(
            str(value)
            for value in dataframe.iloc[:, column_index - 1]
            if not pd.isna(value)
        )

        max_length = max(
            [len(value) for value in values] + [12]
        )

        sheet.column_dimensions[letter].width = min(
            max_length + 4,
            35
        )

    sheet.freeze_panes = "A4"
    sheet.auto_filter.ref = (
        f"A3:{get_column_letter(max(1, len(headers)))}"
        f"{3 + len(dataframe)}"
    )

    workbook.save(output)
    output.seek(0)

    return output


# =========================================================
# 8. UPLOAD IMAGE
# =========================================================

st.markdown("## 1. Upload your table")

uploaded_file = st.file_uploader(
    "Choose a picture of a table",
    type=["png", "jpg", "jpeg", "webp"],
    help="Use a clear picture for better extraction."
)

if uploaded_file:
    image = Image.open(uploaded_file)

    col1, col2 = st.columns([1, 1])

    with col1:
        st.image(
            image,
            caption="Your uploaded image",
            use_container_width=True
        )

    with col2:
        st.markdown("### Image information")
        st.write("**Filename:**", uploaded_file.name)
        st.write("**Format:**", image.format)
        st.write("**Dimensions:**", f"{image.width} × {image.height}")

    if st.button(
        "✨ Convert image to Excel",
        use_container_width=True
    ):
        if not API_KEY:
            st.error(
                "Gemini API key not found. Add GEMINI_API_KEY "
                "to your Streamlit secrets."
            )

        else:
            st.session_state.conversion_error = None
            st.session_state.dataframe = None

            st.session_state.conversion_future = executor.submit(
                extract_table,
                uploaded_file.getvalue(),
                uploaded_file.type or "image/jpeg",
                API_KEY,
                MODEL
            )

            st.session_state.source_filename = (
                os.path.splitext(uploaded_file.name)[0]
                + "_Excel.xlsx"
            )


# =========================================================
# 9. BACKGROUND CONVERSION AND RESULTS
# =========================================================

st.markdown("## 2. Extracted spreadsheet")


@st.fragment(run_every="1s")
def conversion_panel():

    future = st.session_state.conversion_future

    if future is not None:

        if not future.done():
            st.info(
                "⏳ Pic2Excel AI is reading your image. "
                "You can play a game below while it works."
            )
            st.progress(0.5)

        else:
            try:
                result = future.result()

                st.session_state.dataframe = result["dataframe"]
                st.session_state.table_title = result["title"]
                st.session_state.amount_column = find_amount_column(
                    result["dataframe"],
                    result["amount_column"]
                )

                st.session_state.conversion_error = None

            except Exception as error:
                st.session_state.conversion_error = str(error)

            st.session_state.conversion_future = None

    if st.session_state.conversion_error:
        st.error(
            "Conversion failed: "
            + st.session_state.conversion_error
        )

    dataframe = st.session_state.dataframe

    if dataframe is not None:

        st.success("Your table has been extracted.")

        st.markdown(
            f"### {st.session_state.table_title}"
        )

        amount_column = st.session_state.amount_column

        if amount_column:
            total = calculate_amount_total(
                dataframe,
                amount_column
            )

            if total is not None:
                st.metric(
                    f"Calculated total — {amount_column}",
                    f"{total:,.2f}"
                )
            else:
                st.warning(
                    "An amount heading was found, but no "
                    "readable numeric values were detected."
                )
        else:
            st.info(
                "No amount column was identified, so "
                "automatic total calculation was skipped."
            )

        st.markdown("### Edit your extracted data")

        edited_dataframe = st.data_editor(
            dataframe,
            num_rows="dynamic",
            use_container_width=True,
            key="pic2excel_editor"
        )

        st.session_state.dataframe = edited_dataframe

        excel_file = build_excel(
            edited_dataframe,
            st.session_state.table_title,
            amount_column
        )

        st.download_button(
            label="⬇️ Download Excel spreadsheet",
            data=excel_file,
            file_name=st.session_state.source_filename,
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            use_container_width=True
        )


conversion_panel()


# =========================================================
# 10. ARCADE GAMES
# =========================================================

ARCADE_HTML = r"""
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
* { box-sizing: border-box; }

body {
    margin: 0;
    background: #0c1929;
    color: #edf5fa;
    font-family: Arial, sans-serif;
}

.wrapper {
    padding: 12px;
    border: 1px solid #24465a;
    border-radius: 16px;
    background: #102033;
}

.top {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
    margin-bottom: 10px;
}

select, button {
    background: #17364a;
    color: white;
    border: 1px solid #34718a;
    padding: 9px 12px;
    border-radius: 8px;
    font-weight: bold;
    cursor: pointer;
}

button:hover, select:hover {
    background: #087f8c;
}

canvas {
    display: block;
    width: 100%;
    max-width: 600px;
    height: auto;
    margin: auto;
    background: #07111f;
    border: 1px solid #24465a;
    border-radius: 10px;
    outline: none;
}

.controls {
    text-align: center;
    color: #a8c1d1;
    font-size: 13px;
    margin-top: 10px;
}

.score {
    color: #00d6ae;
    font-weight: bold;
}
</style>
</head>

<body>
<div class="wrapper">

    <div class="top">
        <select id="gameSelect">
            <option value="snake">Snake</option>
            <option value="tetris">Tetris</option>
            <option value="space">Space Invaders</option>
        </select>

        <div>Score: <span class="score" id="score">0</span></div>

        <div>
            <button id="startBtn">Start / Restart</button>
            <button id="pauseBtn">Pause</button>
        </div>
    </div>

    <canvas id="game" width="600" height="360" tabindex="0"></canvas>

    <div class="controls" id="instructions">
        Snake: Arrow keys or WASD
    </div>

</div>

<script>
const canvas = document.getElementById("game");
const ctx = canvas.getContext("2d");
const scoreBox = document.getElementById("score");
const select = document.getElementById("gameSelect");
const instructions = document.getElementById("instructions");

let mode = "snake";
let running = false;
let over = false;
let score = 0;
let lastTime = 0;
let accumulator = 0;
let keys = {};

let snake = [];
let direction = {x: 1, y: 0};
let nextDirection = {x: 1, y: 0};
let food = {};

let board = [];
let piece = null;

let player = {x: 280};
let invaders = [];
let bullets = [];
let enemyDirection = 1;
let enemyFireTimer = 0;
let shootTimer = 0;


function setScore(value) {
    score = value;
    scoreBox.textContent = score;
}

function randomFood() {
    let position;

    do {
        position = {
            x: Math.floor(Math.random() * 30),
            y: Math.floor(Math.random() * 18)
        }