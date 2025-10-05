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
import os
import csv
from typing import List




def _normalize_feature_no(s):
    """Keep only digits and hyphens (e.g., '140-1'); trim spaces."""
    if s is None:
        return ""
    import re
    return re.sub(r"[^0-9\-]", "", str(s)).strip()

def _pick_first_actual(v):
    s = "" if v is None else str(v).strip()
    if not s:
        return ""
    import re
    m = re.search(r'[+-]?\d+(?:\.\d+)?', s)
    if m:
        return m.group(0)
    return re.split(r'[,;|\s/]+', s)[0].strip()




def _to_float(v):
    """Extract first numeric token and return as float; None if not found."""
    if v is None:
        return None
    import re
    m = re.search(r'[+-]?\d+(?:\.\d+)?', str(v))
    if not m:
        return None
    try:
        return float(m.group(0))
    except Exception:
        return None





def _is_numeric_like(v):
    if v is None:
        return False
    if isinstance(v, (int, float)):
        return True
    try:
        float(str(v).strip())
        return True
    except Exception:
        return False

def _is_feature_like(v):
    txt = _normalize_feature_no(v)
    return bool(txt) and (1 <= len(txt) <= 12)

def _is_refer_only(s: str) -> bool:
    """Return True if the feature text is marked as 'Refer Only'."""
    if s is None:
        return False
    t = str(s).replace("\u00A0", " ")            # NBSP → space
    t = re.sub(r"\s+", " ", t).strip().lower()   # collapse whitespace
    t = re.sub(r"[.,;:()\[\]{}/_-]+", " ", t)    # drop punctuation-ish
    return re.search(r"\bref(?:er(?:ence)?)?\s*only\b", t) is not None



# === Supplier store (from api1.py) ===
DATA_DIR = os.path.join(os.path.dirname(__file__), "data")
SUPPLIER_NAMES: List[str] = []

def _norm(s: str) -> str:
    """Normalize a string for loose comparisons (squash whitespace, strip)."""
    if s is None:
        return ""
    return " ".join(str(s).split()).strip()

def _load_suppliers_on_boot() -> List[str]:
    
    names: List[str] = []

    # 1) JSON
    json_path = os.path.join(DATA_DIR, "suppliers.json")
    if os.path.isfile(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                payload = json.load(f)
        # Accept {"suppliers": [...]}, {"names": [...]}, or a raw list
            if isinstance(payload, dict):
                if "suppliers" in payload and isinstance(payload["suppliers"], list):
                    names.extend([_norm(x) for x in payload["suppliers"]])
                elif "names" in payload and isinstance(payload["names"], list):   # <-- NEW branch
                    names.extend([_norm(x) for x in payload["names"]])
            elif isinstance(payload, list):
                names.extend([_norm(x) for x in payload])
        except Exception:
            pass  # ignore and fall through


    # 2) Excel
    if not names:
        try:
            import openpyxl
            for fname in ("suppliers.xlsx", "suppliers.xlsm", "suppliers.xls"):
                x_path = os.path.join(DATA_DIR, fname)
                if os.path.isfile(x_path):
                    wb = openpyxl.load_workbook(x_path, read_only=True, keep_vba=True, data_only=True)
                    ws = wb.active
                    rows = list(ws.iter_rows(values_only=True))
                    if not rows:
                        continue
                    header = [(_norm(h).lower() if h is not None else "") for h in rows[0]]
                    # choose a likely supplier column
                    choices = ("supplier name", "supplier", "vendor", "vendor name", "name")
                    col_idx = 0
                    for i, h in enumerate(header):
                        if any(h.startswith(c) for c in choices):
                            col_idx = i
                            break
                    if col_idx == 0 and header and header[0] == "":
                        col_idx = 0
                    for r in rows[1:]:
                        if r and col_idx < len(r) and r[col_idx]:
                            names.append(_norm(r[col_idx]))
                    if names:
                        break
        except Exception:
            pass

    # 3) CSV
    if not names:
        for fname in ("suppliers.csv",):
            c_path = os.path.join(DATA_DIR, fname)
            if os.path.isfile(c_path):
                try:
                    with open(c_path, "r", encoding="utf-8", errors="ignore", newline="") as f:
                        rdr = csv.DictReader(f)
                        
                        if rdr.fieldnames:
                            fn = [(_norm(h).lower() if h else "") for h in rdr.fieldnames]
                            choices = ("supplier name", "supplier", "vendor", "vendor name", "name")
                            col = None
                            for i, h in enumerate(fn):
                                if any(h.startswith(c) for c in choices):
                                    col = rdr.fieldnames[i]
                                    break
                            
                            if col is None:
                                col = rdr.fieldnames[0]
                            for row in rdr:
                                val = row.get(col)
                                if val:
                                    names.append(_norm(val))
                    if names:
                        break
                except Exception:
                    pass

   
    if not names:
        names = [
            _norm("Acme Components"),
            _norm("Globex Engineering"),
            _norm("Initech Precision"),
            _norm("Umbrella Machining"),
        ]

    
    uniq = sorted({n for n in names if n})
    return uniq




def _find_header_row_and_cols(ws, max_scan_rows=50):
    
    import re

    
    feature_syns = [
        r"feature.?number",
        r"\bfeature\s*n(?:o|c)\b",      
        r"\bfeature\s*nu",              
        r"\bfeature\b",
        r"\bballoon\b",
        r"\bbubble\b",
        r"char(?:\.|acteristic)?\s*no",
        r"\bchar\s*no\b",
        r"\bdim(?:\.|ension)?\s*no\b",
        r"\bfeat\s*no\b",
        r"\bid\b"
    ]
    actual_syns = [
        r"\bactual\b",
        r"\bactua\b",                  
        r"\bmeasured\b",
        r"\bresult\b",
        r"\bvalue\b",
        r"\bmeasurement\b",
        r"\bread\b"
    ]

    
    best_row = None
    best_score = -1
    cand_feat_idx = None
    cand_act_idx = None

    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if i > max_scan_rows:
            break
        row_vals = [str(c).strip().lower() if c is not None else "" for c in row]
        if not any(row_vals):
            continue

        feat_idx, act_idx = None, None
        score = 0
        for idx, cell in enumerate(row_vals):
            if not cell:
                continue

           
            if any(re.search(p, cell) for p in feature_syns):
                if feat_idx is None:
                    feat_idx = idx
                score += 2
            if any(re.search(p, cell) for p in actual_syns):
                if act_idx is None:
                    act_idx = idx
                score += 2

            
            if feat_idx is None and (cell.startswith("feature n") or cell.startswith("feature nu") or cell == "feature"):
                feat_idx = idx
                score += 1
            if act_idx is None and (cell.startswith("actua") or cell.startswith("meas") or cell.startswith("resul") or cell == "value"):
                act_idx = idx
                score += 1

        if feat_idx is not None and act_idx is not None and score > best_score:
            best_row, best_score = i, score
            cand_feat_idx, cand_act_idx = feat_idx, act_idx

    if cand_feat_idx is not None and cand_act_idx is not None:
        return best_row, cand_feat_idx, cand_act_idx

    
    col_stats = {}
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if i > max_scan_rows:
            break
        vals = list(row)
        for idx, v in enumerate(vals):
            st = col_stats.setdefault(idx, {"feature_like": 0, "numeric_like": 0, "nonempty": 0})
            if v is not None and str(v).strip() != "":
                st["nonempty"] += 1
                if _is_feature_like(v):
                    st["feature_like"] += 1
                if _is_numeric_like(v):
                    st["numeric_like"] += 1

    feature_col = None
    actual_col = None
    best_feat = -1
    best_num = -1
    for idx, st in col_stats.items():
        if st["feature_like"] > best_feat and st["feature_like"] >= 3:
            best_feat = st["feature_like"]
            feature_col = idx
        if st["numeric_like"] > best_num and st["numeric_like"] >= 3:
            best_num = st["numeric_like"]
            actual_col = idx

    if feature_col is not None and actual_col is not None and feature_col != actual_col:
        return None, feature_col, actual_col

    return None, None, None




app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 20 * 1024 * 1024   
CORS(app)

SUPPLIER_NAMES = _load_suppliers_on_boot()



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
        
        
        if filename.endswith(('.xlsm', '.xlsx', '.xls')):
        
            xlsm_bytes = io.BytesIO(file_content)

            

            wb = openpyxl.load_workbook(xlsm_bytes, data_only=True, keep_vba = True, read_only=True)

        
            print("Sheets:", wb.sheetnames)
            ws = wb["Sheet2"]  

            rows = list(ws.iter_rows(values_only=True))
            header = [h.strip().lower() if isinstance(h, str) else None
                      for h in rows[1]]  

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
            
            
            all_extracted_data = []

            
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

                  
                rows = []
                current_row = []
                for ln in lines:
                    if re.match(r"^\d{3,4}\b", ln):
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
                
                    m = pattern.match(row)
                    if m:
                        op = m.group(1)                        
                        feature_no = m.group(2)                
                        drawing_ref = m.group(3) or ""         
                        desc = m.group(4).strip()              
                        final_data.append({
                            "operation": op,
                            "feature_no": feature_no,
                            "drawing_ref": drawing_ref,
                            "description": desc
                        })


                print("FINAL DATA:", final_data)  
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
        
        return jsonify({"extracted_data": []}) 

    except Exception as e:
        print(f"ERROR in /api/extract-text: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({"error": "Failed to process the file. Check server logs for details."}), 500

@app.route('/api/extract-text-stream', methods=['POST'])
def extract_text_stream():
    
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
        ws = wb["Sheet2"]  

        
        yield '{"extracted_data":['
        first = True
        
        rows = ws.iter_rows(values_only=True)
        next(rows)             
        header = [h.strip().lower() if isinstance(h, str) else None
                  for h in next(rows)]

        for r in rows:
            rd = dict(zip(header, r))
            op = rd.get("operation")
            feature_no_raw = rd.get("feature\nnumber")
            
            
            feature_no = str(feature_no_raw).strip() if feature_no_raw else ""
            
            
            if not feature_no or not re.search(r'\d', feature_no) or re.search(r'[a-zA-Z]', feature_no):
                continue
            
            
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



@app.route('/api/parse-cmm', methods=['POST'])
def parse_cmm_report():
    """
    Accepts an Excel CMM measurement report and returns a merged mapping
    { normalized_feature_no: actual_value } across all sheets.
    Does NOT affect IPS upload speed or existing endpoints.
    """
    if 'file' not in request.files:
        return jsonify({"error": "No file part in the request"}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({"error": "No file selected"}), 400

    filename = file.filename.lower()
    if not filename.endswith(('.xlsm', '.xlsx', '.xls')):
        return jsonify({"error": "Only Excel files are supported"}), 400

    try:
        xls_bytes = io.BytesIO(file.read())
        wb = openpyxl.load_workbook(
            xls_bytes, data_only=True, read_only=True, keep_vba=True
        )

        feature_map = {}       
        feature_range_map = {}
        refer_only_keys = set()
        detector_debug = []    

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            header_row_idx, feat_col_idx, act_col_idx = _find_header_row_and_cols(ws)

            detector_debug.append({
                "sheet": sheet_name,
                "header_row_idx": header_row_idx,
                "feature_col_idx": feat_col_idx,
                "actual_col_idx": act_col_idx,
            })

            if feat_col_idx is None or act_col_idx is None:
                continue

            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if header_row_idx is not None and r_idx <= header_row_idx:
                    continue

                vals = list(row)
                feat_raw = vals[feat_col_idx] if feat_col_idx < len(vals) else None
                act_val = vals[act_col_idx] if act_col_idx < len(vals) else None
                key = _normalize_feature_no(feat_raw)
                # mark normalized feature as 'refer only' if the raw cell says so
                if _is_refer_only(feat_raw) and key:
                    refer_only_keys.add(key)
                if not key:
                    continue

                val = _pick_first_actual(act_val)
                
                if key not in feature_map or (not feature_map[key] and val):
                    feature_map[key] = val
                    
                
                fv = _to_float(val)
                if fv is not None:
                    rng = feature_range_map.get(key)
                    if rng is None:
                        feature_range_map[key] = {"min": fv, "max": fv}
                    else:
                        if fv < rng["min"]:
                            rng["min"] = fv
                        if fv > rng["max"]:
                            rng["max"] = fv



        if not feature_map:
            return jsonify({
                "error": "Could not detect 'Feature Number' and 'Actual' columns in any sheet",
                "detector_debug": detector_debug
            }), 400

        return jsonify({
            "feature_actual_map": feature_map,
            "feature_range_map": feature_range_map,
            "refer_only_keys": sorted(refer_only_keys),
            "detector_debug": detector_debug
        })

    except Exception as e:
        print(f"ERROR in /api/parse-cmm: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({"error": "Failed to parse CMM report."}), 500

# --- Supplier autocomplete (from api1.py) ---
@app.route("/api/suppliers", methods=["GET"])
def suppliers():

    try:
        prefix = request.args.get("prefix", "", type=str) or ""
        limit = request.args.get("limit", default=10, type=int)
        p = _norm(prefix).lower()
        # startswith match on normalized names
        matches = [s for s in SUPPLIER_NAMES if s.lower().startswith(p)] if p else SUPPLIER_NAMES[:]
        if limit is not None and limit >= 0:
            matches = matches[:limit]
        return jsonify({"suppliers": matches})
    except Exception as e:
        return jsonify({"error": str(e)}), 500



if __name__ == '__main__':
    app.run(debug=True)
