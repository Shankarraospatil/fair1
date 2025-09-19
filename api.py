import pytesseract
from flask import Flask, request, jsonify
from flask_cors import CORS
from PIL import Image, ImageEnhance, ImageFilter
import fitz  # PyMuPDF
import docx
import io
import re
import openpyxl  # add at the top with other imports
from flask import Response, stream_with_context
import json


app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 20 * 1024 * 1024   # allow up to 20 MB uploads
CORS(app)

# Helper OCR function
def ocr_image(img, psm=4):
    """Performs OCR on a PIL image with a given Page Segmentation Mode."""
    gray = img.convert('L')
    gray = ImageEnhance.Contrast(gray).enhance(2)
    config = f'--oem 3 --psm {psm}'
    return pytesseract.image_to_string(gray, config=config).strip()

def detect_gdt_symbol(img):
    return None

@app.route('/api/extract-text', methods=['POST'])
def extract_text_from_file():
    if 'file' not in request.files:
        return jsonify({"error": "No file part in the request"}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({"error": "No file selected"}), 400

    filename = file.filename.lower()
    
    try:
        file_content = file.read()
        
        # --- PDF PROCESSING ---
        if filename.endswith(('.xlsm', '.xlsx', '.xls')):
        # Read the uploaded bytes **once**
            xlsm_bytes = io.BytesIO(file_content)

            #xlsm_bytes = io.BytesIO(file.read())

            wb = openpyxl.load_workbook(xlsm_bytes, data_only=True, keep_vba = True, read_only=True)

        # Inspect available sheets
            print("Sheets:", wb.sheetnames)
            ws = wb["Sheet2"]   # adjust if needed

            rows = list(ws.iter_rows(values_only=True))
            header = [h.strip().lower() if isinstance(h, str) else None
                      for h in rows[1]]  # second row is header

            data = []
            for r in rows[2:]:
                rd = dict(zip(header, r))
                op  = rd.get("operation")
                feat= rd.get("feature\nnumber")
                ref = rd.get("drawing ref")
                desc= rd.get("description")
                if op:
                    data.append({
                        "operation":   str(op).strip(),
                        "feature_no":  str(feat).strip() if feat else "",
                        "drawing_ref": str(ref).strip()  if ref else "",
                        "description": str(desc).strip() if desc else "",
                })

            print("FINAL DATA from Excel:", data)
            return jsonify({"extracted_data": data})

        elif filename.endswith('.pdf'):
            pdf_doc = fitz.open(stream=file_content, filetype="pdf")
            
            # Use a list to store all extracted rows from all tables
            all_extracted_data = []

            # Logic for "IPS_REDES"
            if "ips_redes" in filename:
                for page in pdf_doc:
                    page_text = page.get_text().strip()
                    if len(page_text) < 20:
                        pix = page.get_pixmap(dpi=200)
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        page_text = ocr_image(img, psm=4)

                    operations_match = re.search(r"Operations\s+([\d\s]+)", page_text, re.DOTALL)
                    operations = operations_match.group(1).strip().split() if operations_match else []
                    
                    drawing_ref_match = re.search(r"Drawing ref\s+([A-Z0-9\-\s]+)", page_text, re.DOTALL)
                    drawing_refs = drawing_ref_match.group(1).strip().split() if drawing_ref_match else []
                    
                    if operations and drawing_refs:
                        for op, ref in zip(operations, drawing_refs):
                            all_extracted_data.append([op, ref, ""])

                final_data = []
                row_pattern = re.compile(r"^(\d{3,4})\s+(\S+)(?:\s+(SHEET[0-9A-Z\-]+))?(.*)")

                for i, ln in enumerate(lines):
                    m = row_pattern.match(ln)
                    if m:
                        op = m.group(1)
                        feature_no = m.group(2)
                        drawing_ref = m.group(3) or ""
                        desc = m.group(4).strip()

                        # Keep appending description if next lines belong to same row
                        j = i + 1
                        extra_desc = []
                        while j < len(lines) and not re.match(r"^\d{3,4}\s+", lines[j]):
                            extra_desc.append(lines[j])
                            j += 1
                        if extra_desc:
                            desc += " " + " ".join(extra_desc)

                        final_data.append({
                            "operation": op,
                            "feature_no": feature_no,
                            "drawing_ref": drawing_ref,
                            "description": desc.strip()
                        })

                return jsonify({"extracted_data": final_data})
                    # --- EXCEL PROCESSING ---
            

            
            # Corrected Logic for "Inspection Planning Sheet" (5)
            elif "inspection planning sheet" in filename:
                full_text = ""
                for page_num, page in enumerate(pdf_doc, start=1):
                    page_text = page.get_text("text").strip()
                    if len(page_text) < 50:
                        pix = page.get_pixmap(dpi=200)
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        page_text = ocr_image(img, psm=4)
                    
                    full_text += page_text + "\n"
                lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

                  # --- Group tokens into rows ---
                rows = []
                current_row = []
                for ln in lines:
                    if re.match(r"^\d{3,4}\b", ln):# new operation number
                        if current_row:
                            rows.append(" ".join(current_row))
                        current_row = [ln]
                    else:
                        current_row.append(ln)
                if current_row:
                    rows.append(" ".join(current_row))
                
                final_data = []
                pattern = re.compile(r"^(\d{1,4})\s+(\S+)(?:\s+(SHEET[0-9A-Z\-]+))?\s+(.*)$")
                for row in rows:
                # Expecting format: OPERATION FEATURE_NO [SHEET...] DESCRIPTION
                    #m = re.match(r"(\d{3,4})\s+(\S+)\s+(SHEET[0-9A-Z\-]+)?(.*)", row)
                    #m = re.match(r"^(\d{3,4})\s+(\S+)(?:\s+(SHEET[0-9A-Z\-]+))?\s+(.*)$", row)
                    m = pattern.match(row)
                    if m:
                        op = m.group(1)                        # Operation
                        feature_no = m.group(2)                # Feature Number
                        drawing_ref = m.group(3) or ""         # Drawing Reference
                        desc = m.group(4).strip()              # Description
                        final_data.append({
                            "operation": op,
                            "feature_no": feature_no,
                            "drawing_ref": drawing_ref,
                            "description": desc
                        })


                print("FINAL DATA:", final_data)  # Debug log
                if final_data:
                    return jsonify({"extracted_data": final_data})
            else:
                final_text=""
                for page in pdf_doc:
                    page_text = page.get_text().strip()
                    if len(page_text) < 20:
                        pix = page.get_pixmap(dpi=200)
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        page_text = ocr_image(img, psm=4)
                    final_text += page_text + "\n\n"
                return jsonify({"extracted_text": final_text})


        

            
        
                
        # --- End of PDF processing ---

        elif filename.endswith('.docx'):
            doc = docx.Document(io.BytesIO(file_content))
            final_text = "\n".join([para.text for para in doc.paragraphs])
            return jsonify({"extracted_text": final_text})

        elif filename.endswith(('.png', '.jpg', '.jpeg')):
            img = Image.open(io.BytesIO(file_content))
            final_text = ocr_image(img)
            return jsonify({"extracted_text": final_text})

        else:
            return jsonify({"error": "Unsupported file type"}), 400
        
        return jsonify({"extracted_data": []}) # Return empty list if no data is found

    except Exception as e:
        print(f"ERROR in /api/extract-text: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({"error": "Failed to process the file. Check server logs for details."}), 500

@app.route('/api/extract-text-stream', methods=['POST'])
def extract_text_stream():
    """
    Streams rows from a large Excel (xls/xlsx/xlsm) file as JSON array
    so the frontend can render rows incrementally.
    """
    if 'file' not in request.files:
        return jsonify({"error": "No file part in the request"}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({"error": "No file selected"}), 400

    filename = file.filename.lower()
    if not filename.endswith(('.xlsm', '.xlsx', '.xls')):
        return jsonify({"error": "Only Excel files are supported for streaming"}), 400

    def generate():
        xlsm_bytes = io.BytesIO(file.read())
        wb = openpyxl.load_workbook(
            xlsm_bytes, data_only=True, keep_vba=True, read_only=True
        )
        ws = wb["Sheet2"]  # adjust if needed

        # send JSON array start
        yield '{"extracted_data":['
        first = True
        # header row (2nd row)
        rows = ws.iter_rows(values_only=True)
        next(rows)             # skip first row
        header = [h.strip().lower() if isinstance(h, str) else None
                  for h in next(rows)]

        for r in rows:
            rd = dict(zip(header, r))
            op = rd.get("operation")
            feature_no_raw = rd.get("feature\nnumber")
            
            # --- START of the new, more flexible filtering logic ---
            feature_no = str(feature_no_raw).strip() if feature_no_raw else ""
            
            # This regex pattern checks if the string contains at least one digit,
            # and does NOT contain any alphabetic characters.
            # It will match "2", "41", "140-1", "23-1", but not "VI" or "ABC".
            if not feature_no or not re.search(r'\d', feature_no) or re.search(r'[a-zA-Z]', feature_no):
                continue
            
            # --- END of the new filtering logic ---
            if not op:
                continue
            item = {
                "operation": str(op).strip(),
                "feature_no": feature_no,
                "drawing_ref": str(rd.get("drawing ref") or "").strip(),
                "description": str(rd.get("description") or "").strip()
            }
            if not first:
                yield ","
            first = False
            yield json.dumps(item)

        yield "]}"

    return Response(stream_with_context(generate()),
                    mimetype='application/json')


@app.route('/api/ocr-image', methods=['POST'])
def ocr_cropped_image():
    if 'cropped_image' not in request.files:
        return jsonify({"error": "No cropped_image part in the request"}), 400
    
    file = request.files['cropped_image']
    if file.filename == '':
        return jsonify({"error": "No file selected for cropping"}), 400

    try:
        img = Image.open(file.stream)
        
        extracted_text = ocr_image(img, psm=6)
        
        return jsonify({"extracted_text": extracted_text})

    except Exception as e:
        print(f"ERROR in /api/ocr-image: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({"error": "Failed to perform OCR on the cropped image."}), 500


if __name__ == '__main__':
    app.run(debug=True)
