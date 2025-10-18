# app.py  (replace your existing file with this)
from flask import Flask, request, send_file
import pandas as pd
import re
from PyPDF2 import PdfReader
import io

app = Flask(__name__)

HTML_PAGE = '''
<!doctype html>
<html>
  <head>
    <meta charset="utf-8">
    <title>✈️ Airline Fare Extractor</title>
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <style>
      body { font-family: Inter, system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial; 
             background: linear-gradient(135deg,#eaf6ff,#f7ecff); min-height:100vh; display:flex; align-items:center; justify-content:center; margin:0;}
      .card { background:#fff; padding:28px; border-radius:14px; box-shadow:0 8px 30px rgba(10,10,10,0.08); width:92%; max-width:680px; text-align:center;}
      h1 { margin:0 0 8px 0; font-size:20px; color:#0b2545;}
      p { margin:0 0 20px 0; color:#4b5563;}
      input[type=file] { display:block; margin:12px auto; }
      input[type=submit] { background:#0066cc; color:white; border:0; padding:10px 18px; border-radius:10px; cursor:pointer; font-weight:600; }
      footer { margin-top:14px; color:#8b94a6; font-size:12px; }
    </style>
  </head>
  <body>
    <div class="card">
      <h1>✈️ Airline Fare Extractor</h1>
      <p>Upload one or more airline PDF reports. The tool extracts IATA numbers and the Grand Total <b>FARE</b> (including negatives) into a multi-sheet Excel file.</p>
      <form action="/upload" method="post" enctype="multipart/form-data">
        <input type="file" name="pdfs" multiple accept=".pdf" required>
        <input type="submit" value="Extract & Download Excel">
      </form>
      <footer>Aviareps • Private • Local/Cloud</footer>
    </div>
  </body>
</html>
'''

# Regex to detect agent blocks and IATA code within them
AGENT_BLOCK_RE = re.compile(
    r"(AGENT TOTALS\s*-\s*(81-2\s*\d{3,4}\s*\d).*?)(?=AGENT TOTALS\s*-|$)",
    re.IGNORECASE | re.DOTALL
)

# Number regex: allows optional leading minus, thousand separators (comma or space), and mandatory two decimals (if present)
NUM_RE = re.compile(r"-?\d{1,3}(?:[,\s]\d{3})*(?:\.\d{2})?")

# Function to extract the FARE (second numeric token after GRAND TOTAL) from a block
def extract_fare_from_block(block_text):
    # Look for GRAND TOTAL keyword and capture a snippet after it (200 chars)
    m = re.search(r"GRAND TOTAL(?:\s*[A-Z/*]{0,6})?(.*?)(?:AGENT TOTALS|-{2,}|$)", block_text, re.IGNORECASE | re.DOTALL)
    snippet = None
    if m:
        snippet = m.group(1)[:400]  # limit snippet length
    else:
        # fallback: search for any GRAND TOTAL occurrence and take following 400 chars
        gm = re.search(r"GRAND TOTAL", block_text, re.IGNORECASE)
        if gm:
            start = gm.start()
            snippet = block_text[start:start+400]
    if not snippet:
        return None

    # Find all numeric tokens in snippet (preserves negatives)
    nums = NUM_RE.findall(snippet)
    # Clean each numeric string (remove spaces/commas)
    nums_clean = [n.replace(",", "").replace(" ", "") for n in nums]

    if len(nums_clean) >= 2:
        # The second numeric token is the FARE (as per spec). Keep sign if present.
        try:
            return float(nums_clean[1])
        except:
            try:
                return float(nums_clean[1].replace("−","-"))
            except:
                return None
    elif len(nums_clean) == 1:
        # single numeric token fallback
        try:
            return float(nums_clean[0])
        except:
            return None
    return None

# Airline name detection (simple)
def detect_airline_name(text):
    m = re.search(r"\b([A-Z][A-Z &]{2,50}AIRLINES[^\d\n\r]*)", text, re.IGNORECASE)
    if m:
        name = m.group(1).strip()
        # Title-case for sheet display
        return re.sub(r"\s+", " ", name.title())
    # fallback: look for "ETHIOPIAN AIRLINES" exact
    m2 = re.search(r"ETHIOPIAN AIRLINES", text, re.IGNORECASE)
    if m2:
        return "Ethiopian Airlines"
    return None

@app.route('/', methods=['GET'])
def home():
    return HTML_PAGE

@app.route('/upload', methods=['POST'])
def upload_batch():
    uploaded_files = request.files.getlist('pdfs')
    if not uploaded_files:
        return "No files uploaded", 400

    output = io.BytesIO()
    writer = pd.ExcelWriter(output, engine='openpyxl')
    any_written = False

    for file in uploaded_files:
        # Read PDF pages text
        try:
            reader = PdfReader(file)
            text = " ".join((p.extract_text() or "") for p in reader.pages)
        except Exception as e:
            # fallback: try reading raw bytes and decode
            try:
                file.stream.seek(0)
                raw = file.stream.read().decode(errors="ignore")
                text = raw
            except:
                text = ""

        # normalize spacing
        text = re.sub(r"\s+", " ", text)

        # detect airline
        airline_name = detect_airline_name(text) or file.filename.rsplit(".", 1)[0]
        sheet_name = airline_name[:30]  # Excel sheet name limit

        # find agent blocks
        blocks = AGENT_BLOCK_RE.findall(text)
        # AGENT_BLOCK_RE.findall returns list of tuples: (full_block, iata_in_group)
        rows = []
        if blocks:
            for full_block, iata_raw in blocks:
                iata = re.sub(r"\s+", " ", iata_raw.strip())
                fare = extract_fare_from_block(full_block)
                # If fare is None, try searching entire full_block for the last GRAND TOTAL numeric
                if fare is None:
                    # fallback: search for any GRAND TOTAL in the block and extract numbers
                    gm = re.search(r"GRAND TOTAL.*", full_block, re.IGNORECASE)
                    if gm:
                        nums = NUM_RE.findall(full_block[gm.start():gm.start()+400])
                        nums_clean = [n.replace(",", "").replace(" ", "") for n in nums]
                        if len(nums_clean) >= 2:
                            try:
                                fare = float(nums_clean[1])
                            except:
                                fare = None
                        elif len(nums_clean) == 1:
                            fare = float(nums_clean[0].replace(",", "").replace(" ", ""))

                # Append even if fare is negative or zero; keep None to later flag
                rows.append({"IATA Number": iata, "Fare Amount (Grand Total)": fare})

        else:
            # If AGENT blocks not found, try searching globally for occurrences of "AGENT TOTALS - <IATA>"
            agent_iter = re.finditer(r"AGENT TOTALS\s*-\s*(81-2\s*\d{3,4}\s*\d)", text, re.IGNORECASE)
            for ai in agent_iter:
                iata = re.sub(r"\s+", " ", ai.group(1).strip())
                # take snippet after the match to find GRAND TOTAL
                start = ai.start()
                snippet = text[start:start+800]
                fare = extract_fare_from_block(snippet)
                rows.append({"IATA Number": iata, "Fare Amount (Grand Total)": fare})

        df = pd.DataFrame(rows)
        # If df is empty, create an empty sheet with filename
        if df.empty:
            df = pd.DataFrame([{"IATA Number": "NOT FOUND", "Fare Amount (Grand Total)": None}])
        else:
            # Convert fares to numeric where possible, keep NaN if missing
            df["Fare Amount (Grand Total)"] = pd.to_numeric(df["Fare Amount (Grand Total)"], errors="coerce")

        # Merge duplicates (sum) as per your previous requirement
        df_grouped = df.groupby("IATA Number", as_index=False)["Fare Amount (Grand Total)"].sum(min_count=1)

        # Write sheet
        # Ensure unique sheet name (Excel limit 31 chars)
        safe_sheet = sheet_name if sheet_name not in writer.sheets else f"{sheet_name[:24]}_{file.filename[:6]}"
        try:
            df_grouped.to_excel(writer, index=False, sheet_name=safe_sheet)
        except Exception:
            # ultimate fallback: use filename as sheet name
            df_grouped.to_excel(writer, index=False, sheet_name=file.filename[:30])

        any_written = True

    writer.close()
    output.seek(0)

    if not any_written:
        return "No data extracted from the uploaded files.", 500

    return send_file(output, as_attachment=True, download_name="Batch_IATA_Fares.xlsx")

import os

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)

