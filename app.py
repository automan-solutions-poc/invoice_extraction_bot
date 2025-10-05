import os
import re
import tempfile
import shutil
import uuid
import pdfplumber
import pandas as pd
from flask import Flask, request, jsonify, send_file
from werkzeug.utils import secure_filename
from flask_cors import CORS


app = Flask(__name__)
CORS(app, resources={r"/*": {"origins": "*"}}, supports_credentials=True)

# Allowed file types
ALLOWED_EXTENSIONS = {'pdf'}

# --------------------------
# Utility: Check valid file type
# --------------------------
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


# --------------------------
# Helper function for parsing a single PDF
# --------------------------
def extract_invoice_data(pdf_path):
    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = ""
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception as e:
        return {"error": f"Error reading {os.path.basename(pdf_path)}: {str(e)}"}

    text = text.strip()
    lines = [line.strip() for line in text.splitlines() if line.strip()]

    # -------- Invoice No. --------
    invoice_no = ""
    m = re.search(r'Invoice\s*(?:No\.?|Number)\s*[:\-]?\s*(.+)', text, re.I)
    if m:
        invoice_no = m.group(1).splitlines()[0].strip().rstrip('.:')

    # --- Extract Customer Name (3rd line rule) ---
    customer_name = ""
    lines_list = [line.strip() for line in text.splitlines() if line.strip()]
    if len(lines_list) >= 3:
        customer_name = lines_list[2].strip()
    else:
        customer_name = ""

    # -------- GSTIN --------
    gstin = ""
    m = re.search(r'GSTIN\s*[:\-]?\s*([A-Za-z0-9]+)', text, re.I)
    if m:
        gstin = m.group(1).strip()

    # -------- Invoice Date --------
    invoice_date = ""
    m = re.search(r'Dated\s*[:\-]?\s*(.+)', text, re.I)
    if m:
        invoice_date = m.group(1).splitlines()[0].strip().rstrip('.:')

    # -------- Totals & Values --------
    invoice_value, taxable_value, total_qty = "", "", ""
    for line in lines:
        if line.lower().startswith("total"):
            nums = re.findall(r"\d+\.\d+|\d+", line)
            if nums:
                total_qty = nums[0]
                invoice_value = nums[-1]
                if len(nums) == 3:
                    taxable_value = nums[1]
            break

    if not invoice_value:
        m = re.search(r'Invoice\s*Value\s*[:\-]?\s*([\d,\.]+)', text, re.I)
        if m:
            invoice_value = m.group(1).replace(',', '').strip()
    
    if not taxable_value:
        m = re.search(r'Taxable\s*Value\s*[:\-]?\s*([\d,\.]+)', text, re.I)
        if m:
            taxable_value = m.group(1).replace(',', '').strip()

    # -------- Tax Values --------
    igst_amount = ""
    cgst_amount = ""
    sgst_amount = ""

    igst_matches = re.findall(r'IGST\s*[:\-]?\s*([\d,\.]+)', text, re.I)
    if igst_matches:
        igst_amount = igst_matches[-1].replace(',', '').strip()
    cgst_matches = re.findall(r'CGST\s*[:\-]?\s*([\d,\.]+)', text, re.I)
    if cgst_matches:
        cgst_amount = cgst_matches[-1].replace(',', '').strip()
    sgst_matches = re.findall(r'SGST\s*[:\-]?\s*([\d,\.]+)', text, re.I)
    if sgst_matches:
        sgst_amount = sgst_matches[-1].replace(',', '').strip()

    # -------- Tax Rates --------
    cgst_rate = re.search(r'CGST\s*(\d+\.?\d*)\s*%', text, re.I)
    sgst_rate = re.search(r'SGST\s*(\d+\.?\d*)\s*%', text, re.I)
    igst_rate = re.search(r'IGST\s*(\d+\.?\d*)\s*%', text, re.I)

    tax_rate = 0.0
    if cgst_rate and sgst_rate:
        tax_rate = float(cgst_rate.group(1)) + float(sgst_rate.group(1))
    elif igst_rate:
        tax_rate = float(igst_rate.group(1))

    # -------- Taxable, Central & State Tax --------
    try:
        inv_val = float(invoice_value) if invoice_value else 0.0
        rate = float(tax_rate) if tax_rate else 0.0
        cgst_amt = float(cgst_amount) if cgst_amount else 0.0
        sgst_amt = float(sgst_amount) if sgst_amount else 0.0

        if inv_val > 0 and rate > 0:
            taxable_value = inv_val - (inv_val * (rate / (100 + rate)))
            taxable_value = round(taxable_value, 2)
            central_tax = round(inv_val * (cgst_amt / (100 + rate)), 2)
            state_tax = round(inv_val * (sgst_amt / (100 + rate)), 2)
        else:
            central_tax, state_tax = "", ""
    except Exception:
        central_tax, state_tax = "", ""

    # -------- Misc Fields --------
    state_of_supply = ""
    m = re.search(r'State\s*of\s*Supply\s*[:\-]?\s*([A-Za-z ]+)', text, re.I)
    if m:
        state_of_supply = m.group(1).strip()

    hsn = ""
    m = re.search(r'HSN\s*[:\-]?\s*(\d+)', text, re.I)
    if m:
        hsn = m.group(1).strip()

    return {
        "Invoice No.": str(invoice_no).split('Dated')[0],
        "Customer Name": customer_name,
        "GSTIN": gstin,
        "Invoice Date": invoice_date,
        "Invoice Value": invoice_value,
        "Tax Rate (%)": tax_rate,
        "Taxable Value": taxable_value,
        "IGST": igst_amount,
        "Central Tax (CGST)": central_tax,
        "State Tax (SGST)": state_tax,
        "State of Supply": state_of_supply,
        "HSN": hsn,
        "Qty": total_qty
    }


# --------------------------
# Multi-user upload endpoint
# --------------------------
@app.route("/upload_invoices", methods=["POST"])
def upload_invoices():
    """
    Accept multiple PDFs and return an Excel summary as download.
    Each request runs in a separate temporary workspace.
    """
    if 'files' not in request.files:
        return jsonify({"error": "No files uploaded"}), 400

    files = request.files.getlist("files")
    if not files:
        return jsonify({"error": "No PDF files found"}), 400

    # Create unique temp folder for this user
    session_id = str(uuid.uuid4())
    temp_dir = tempfile.mkdtemp(prefix=f"user_{session_id}_")

    data_rows = []
    try:
        # Save uploaded files temporarily
        for file in files:
            if allowed_file(file.filename):
                filename = secure_filename(file.filename)
                pdf_path = os.path.join(temp_dir, filename)
                file.save(pdf_path)

                # Extract data
                result = extract_invoice_data(pdf_path)
                if "error" not in result:
                    result["File Name"] = filename
                    data_rows.append(result)

        if not data_rows:
            shutil.rmtree(temp_dir, ignore_errors=True)
            return jsonify({"error": "No valid invoices processed"}), 400

        # Generate Excel output
        output_path = os.path.join(temp_dir, "invoices_output.xlsx")
        df = pd.DataFrame(data_rows)
        df.to_excel(output_path, index=False)

        # Return Excel file to user
        return send_file(
            output_path,
            as_attachment=True,
            download_name="invoices_output.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    finally:
        # Cleanup after response is sent
        shutil.rmtree(temp_dir, ignore_errors=True)


# --------------------------
# Run Flask app
# --------------------------
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
