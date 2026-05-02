import pdfplumber
import json
import os
from groq import Groq
from dotenv import load_dotenv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# Load the API key from .env file
load_dotenv()
client = Groq(api_key=os.environ.get("GROQ_API_KEY"))


# ── STAGE 1: Read PDF ────────────────────────────────────────────
def read_pdf(file_path):
    all_text = ""
    with pdfplumber.open(file_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                all_text += text + "\n"
    return all_text


# ── STAGE 2: Ask Groq (Mistral) ──────────────────────────────────
def ask_groq(text):
    prompt = f"""
You are a document analysis assistant. You can read documents in any language including German.
Extract key information from the document and respond in ENGLISH.

You MUST return ONLY this exact JSON structure, nothing else:

{{
  "topic": "one sentence describing the main subject in English",
  "key_points": [
    {{"keyword": "Short Label", "detail": "Full explanation in English"}},
    {{"keyword": "Short Label", "detail": "Full explanation in English"}},
    {{"keyword": "Short Label", "detail": "Full explanation in English"}}
  ],
  "summary": "A 2-sentence summary in English as a single string"
}}

RULES:
- Return ONLY the JSON object
- No markdown, no code blocks, no backticks
- No text before or after the JSON
- Always respond in English regardless of document language

Document text:
{text[:3000]}
"""
    response = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[{"role": "user", "content": prompt}],
        temperature=0.1
    )
    return response.choices[0].message.content


# ── STAGE 3: Parse JSON ───────────────────────────────────────────
def parse_response(raw):
    try:
        cleaned = raw.strip()
        # Strip markdown code blocks if present
        if "```" in cleaned:
            cleaned = cleaned.split("```")[1]
            if cleaned.startswith("json"):
                cleaned = cleaned[4:]
        # Find JSON object boundaries
        start = cleaned.find("{")
        end   = cleaned.rfind("}") + 1
        if start != -1 and end != 0:
            cleaned = cleaned[start:end]
        return json.loads(cleaned)
    except json.JSONDecodeError as e:
        print(f"JSON parse error: {e}")
        print(f"Raw response was: {raw}")
        return None


# ── STAGE 4: Write Excel ──────────────────────────────────────────
def write_to_excel(data, source_filename, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AI Analysis Report"

    header_font   = Font(bold=True, color="FFFFFF", size=12)
    header_fill   = PatternFill("solid", fgColor="003366")
    sub_font      = Font(bold=True, color="003366", size=11)
    normal_font   = Font(size=11)
    wrap          = Alignment(wrap_text=True, vertical="top")

    # Title
    ws.merge_cells("A1:B1")
    ws["A1"] = "AI Document Analysis Report"
    ws["A1"].font = Font(bold=True, color="FFFFFF", size=14)
    ws["A1"].fill = header_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # Source file
    ws["A2"] = "Source File"
    ws["B2"] = source_filename
    ws["A2"].font = sub_font
    ws["B2"].font = normal_font

    # Topic
    ws["A3"] = "Topic"
    ws["B3"] = data.get("topic", "N/A")
    ws["A3"].font = sub_font
    ws["B3"].font = normal_font
    ws["B3"].alignment = wrap

    # Key points header
    ws["A4"] = "Key Points"
    ws["B4"] = "Details"
    ws["A4"].font = header_font
    ws["A4"].fill = header_fill
    ws["B4"].font = header_font
    ws["B4"].fill = header_fill

    # Key points rows
    key_points = data.get("key_points", [])
    for i, point in enumerate(key_points, start=1):
        row = 4 + i

        # Handle both formats: new {keyword, detail} or old plain string
        if isinstance(point, dict):
            keyword = point.get("keyword", f"Point {i}")
            detail  = point.get("detail", "")
        else:
            keyword = f"Point {i}"
            detail  = point

        ws[f"A{row}"] = keyword
        ws[f"B{row}"] = detail
        ws[f"A{row}"].font = Font(bold=True, size=11, color="003366")
        ws[f"B{row}"].font = normal_font
        ws[f"B{row}"].alignment = wrap
        if i % 2 == 0:
            ws[f"A{row}"].fill = PatternFill("solid", fgColor="E8F0FE")
            ws[f"B{row}"].fill = PatternFill("solid", fgColor="E8F0FE")

    # Summary
    summary_row = 4 + len(key_points) + 2
    ws[f"A{summary_row}"] = "Summary"
    ws[f"A{summary_row}"].font = header_font
    ws[f"A{summary_row}"].fill = header_fill

    summary = data.get("summary", "N/A")
    if isinstance(summary, list):
        summary = " ".join(summary)

    ws[f"B{summary_row}"] = summary
    ws[f"B{summary_row}"].font = normal_font
    ws[f"B{summary_row}"].alignment = wrap
    ws.row_dimensions[summary_row].height = 60

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 70

    wb.save(output_path)
    return output_path


# ── FULL PIPELINE (called by Flask) ──────────────────────────────
def run_pipeline(pdf_path, output_path):
    """
    This is the single function Flask will call.
    Takes a PDF path, returns a saved Excel file path.
    """
    text    = read_pdf(pdf_path)
    raw     = ask_groq(text)
    data    = parse_response(raw)

    if not data:
        raise ValueError("Could not parse AI response")

    write_to_excel(data, os.path.basename(pdf_path), output_path)
    return output_path