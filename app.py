from flask import Flask, request, render_template, send_file, jsonify
from pipeline import run_pipeline, read_pdf, ask_groq, parse_response, write_to_excel
import os
import uuid

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "output"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/analyse", methods=["POST"])
def analyse():
    if "pdf" not in request.files:
        return "No file uploaded", 400

    file = request.files["pdf"]

    if file.filename == "" or not file.filename.endswith(".pdf"):
        return "Please upload a PDF file", 400

    unique_id   = str(uuid.uuid4())[:8]
    pdf_path    = os.path.join(UPLOAD_FOLDER, f"{unique_id}.pdf")
    output_path = os.path.join(OUTPUT_FOLDER, f"report_{unique_id}.xlsx")

    file.save(pdf_path)

    try:
        # Run pipeline step by step so we can return preview
        text   = read_pdf(pdf_path)
        raw    = ask_groq(text)
        data = parse_response(raw)
        print("DEBUG key_points:", data.get("key_points") if data else "NONE - parse failed")

        if not data:
            return jsonify({"error": "Could not parse AI response. Try a different PDF."}), 500

        write_to_excel(data, file.filename, output_path)

        # Return JSON preview + file ID for download
        preview = request.form.get("preview", "false")
        if preview == "true":
            return jsonify({
            "topic":      data.get("topic"),
            "key_points": [
                p.get("detail") if isinstance(p, dict) else p
                for p in data.get("key_points", [])
            ],
            "summary":    data.get("summary"),
            "file_id":    unique_id
        })

        return send_file(output_path, as_attachment=True,
                         download_name="AI_Analysis_Report.xlsx")

    except Exception as e:
        return f"Something went wrong: {str(e)}", 500

    finally:
        if os.path.exists(pdf_path):
            os.remove(pdf_path)


@app.route("/download/<file_id>")
def download(file_id):
    # Only allow safe alphanumeric IDs to prevent path traversal
    if not file_id.replace("-", "").isalnum():
        return "Invalid file ID", 400
    path = os.path.join(OUTPUT_FOLDER, f"report_{file_id}.xlsx")
    if not os.path.exists(path):
        return "File not found or expired", 404
    return send_file(path, as_attachment=True,
                     download_name="AI_Analysis_Report.xlsx")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)