import pytesseract
from flask import Flask, request, jsonify, Response, stream_with_context
from flask_cors import CORS
from PIL import Image, ImageEnhance, ImageFilter
import fitz  # PyMuPDF
import docx
import io
import re
import openpyxl
import json
import os
import csv
from typing import List
import pandas as pd


def _normalize_feature_no(s):
    """Keep only digits and hyphens (e.g., '140-1'); trim spaces."""
    if s is None:
        return ""
    import re as _re
    return _re.sub(r"[^0-9\-]", "", str(s)).strip()

def _pick_first_actual(v):
    s = "" if v is None else str(v).strip()
    if not s:
        return ""
    import re as _re
    m = _re.search(r'[+-]?\d+(?:\.\d+)?', s)
    if m:
        return m.group(0)
    return _re.split(r'[,;|\s/]+', s)[0].strip()

def _to_float(v):
    """Extract first numeric token and return as float; None if not found."""
    if v is None:
        return None
    import re as _re
    m = _re.search(r'[+-]?\d+(?:\.\d+)?', str(v))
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
    t = str(s).replace("\u00A0", " ")
    t = re.sub(r"\s+", " ", t).strip().lower()
    t = re.sub(r"[.,;:()\[\]{}/_-]+", " ", t)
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
                elif "names" in payload and isinstance(payload["names"], list):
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
    import re as _re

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

            if any(_re.search(p, cell) for p in feature_syns):
                if feat_idx is None:
                    feat_idx = idx
                score += 2
            if any(_re.search(p, cell) for p in actual_syns):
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

        # === Excel handling ===
        if filename.endswith(('.xlsm', '.xlsx', '.xls')):
            xlsm_bytes = io.BytesIO(file_content)
            wb = openpyxl.load_workbook(
                xlsm_bytes, data_only=True, keep_vba=True, read_only=True
            )

            print("Sheets:", wb.sheetnames)
            ws = wb["Sheet2"]

            rows = list(ws.iter_rows(values_only=True))
            if len(rows) < 3:
                return jsonify({"extracted_data": []})

            # Normalize headers: collapse inner whitespace/newlines and lowercase
            header = [
                re.sub(r"\s+", " ", h).strip().lower() if isinstance(h, str) else None
                for h in rows[1]
            ]

            data = []
            for r in rows[2:]:
                rd = dict(zip(header, r))

                # --- Extract fields robustly, including Operation ---
                feature_no = (
                    rd.get("feature number")
                    or rd.get("feature\nnumber")
                    or rd.get("featurenumber")
                )
                drawing_ref = rd.get("drawing ref")
                description = rd.get("description")

                # CMM Program ID variants
                cmm_program_id = (
                    rd.get("cmm program id")
                    or rd.get("cmm programid")
                    or rd.get("program id")
                    or rd.get("programid")
                )

                # Operation column variants
                operation_no = (
                    rd.get("operation")
                    or rd.get("operation no")
                    or rd.get("operation number")
                    or rd.get("operation#")
                )
                special_instructions = (
                    rd.get("special instructions")
                    or rd.get("special instruction")
                    or rd.get("notes")
                    or rd.get("note")
                    or rd.get("remarks")
                    or rd.get("remark")
                )

                # --- Build combined entry ---
                feature_no = str(feature_no).strip() if feature_no else ""
                program_str = str(cmm_program_id).strip() if cmm_program_id else ""
                operation_str = str(operation_no).strip() if operation_no else ""

                instructions_str = str(special_instructions or "").strip()

                # Combine like (ProgramID,Operation)
                combined_program = ""
                if program_str and operation_str:
                    combined_program = f"({program_str},{operation_str})"
                elif program_str:
                    combined_program = program_str
                elif operation_str:
                    combined_program = operation_str

                item = {
                    "cmm_program_id": combined_program,
                    "feature_no": feature_no,
                    "drawing_ref": str(drawing_ref or "").strip(),
                    "description": str(description or "").strip(),
                    "special_instructions": instructions_str,
                }
                data.append(item)

            print("FINAL DATA from Excel:", data)
            return jsonify({"extracted_data": data})

        # === PDF handling ===
        elif filename.endswith('.pdf'):
            pdf_doc = fitz.open(stream=file_content, filetype="pdf")

            # Special IPS flavor
            if "ips_redes" in filename:
                # 1) Gather all text (OCR fallback if needed)
                full_text = ""
                for page in pdf_doc:
                    page_text = page.get_text().strip()
                    if len(page_text) < 20:
                        pix = page.get_pixmap(dpi=200)
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        page_text = ocr_image(img, psm=4)
                    full_text += page_text + "\n"

                # 2) Split to non-empty lines
                lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

                # Row header: 3–4 digits (Operation No.) + feature token [+ optional SHEET...]
                row_header = re.compile(
                    r"^(\d{3,4})\s+(\S+)(?:\s+(SHEET[0-9A-Z\-]+))?\s*(.*)$",
                    re.I
                )

                final_data = []
                i = 0
                while i < len(lines):
                    m = row_header.match(lines[i])
                    if not m:
                        i += 1
                        continue

                    # Keep Operation No. so we can pair it with Program ID
                    op_no = m.group(1)
                    feature_no = m.group(2)
                    drawing_ref = m.group(3) or ""
                    desc_parts = [m.group(4).strip()] if m.group(4) else []

                    j = i + 1
                    block_lines = [lines[i]]
                    while j < len(lines) and not row_header.match(lines[j]):
                        block_lines.append(lines[j])
                        desc_parts.append(lines[j])
                        j += 1

                    block_text = " ".join(block_lines)

                    # Extract CMM Program ID (if present) within this block
                    cmm_match = re.search(
                        r"(?:CMM\s*Program\s*ID|Program\s*ID)\s*[:\-]?\s*([A-Za-z0-9._\-\/]+)",
                        block_text,
                        re.I,
                    )
                    cmm_program_id_raw = cmm_match.group(1).strip() if cmm_match else ""

                    # Clean description by removing explicit "CMM Program ID ..." fragments
                    description = " ".join(p for p in desc_parts if p).strip()
                    description = re.sub(
                        r"(?:CMM\s*Program\s*ID|Program\s*ID)\s*[:\-]?\s*[A-Za-z0-9._\-\/]+",
                        "",
                        description,
                        flags=re.I,
                    ).strip()

                    # Only output (ProgramID,Operation) when a Program ID exists; otherwise empty string
                    combined_program = f"({cmm_program_id_raw},{op_no})" if cmm_program_id_raw else ""

                    final_data.append({
                        "cmm_program_id": combined_program,  # "(ID,Operation)" or ""
                        "feature_no": feature_no,
                        "drawing_ref": drawing_ref,
                        "description": description,
                    })

                    i = j  # advance to next block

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

                # === PARSING STARTS HERE ===
                lines = [ln.strip() for ln in full_text.splitlines() if ln.strip()]

                # Gather logical "rows" starting when a line begins with an operation number
                rows = []
                current_row = []
                for ln in lines:
                    if re.match(r"^\d{3,4}\b", ln):  # operation at start of line
                        if current_row:
                            rows.append(" ".join(current_row))
                        current_row = [ln]
                    else:
                        current_row.append(ln)
                if current_row:
                    rows.append(" ".join(current_row))

                final_data = []
                # op, feature, optional SHEET..., then remainder
                row_pattern = re.compile(r"^(\d{1,4})\s+(\S+)(?:\s+(SHEET[0-9A-Z\-]+))?\s+(.*)$")
                # Find a Program ID anywhere in the row text
                pid_pattern = re.compile(
                    r"(?:CMM\s*Program\s*ID|Program\s*ID)\s*[:\-]?\s*([A-Za-z0-9._\-\/]+)",
                    re.I,
                )

                for row in rows:
                    m = row_pattern.match(row)
                    if not m:
                        continue

                    op = m.group(1)
                    feature_no = m.group(2)
                    drawing_ref = m.group(3) or ""
                    desc = m.group(4).strip()

                    # Extract Program ID if present
                    pid_match = pid_pattern.search(row)
                    pid = pid_match.group(1).strip() if pid_match else ""

                    # Only set (PID,op) when PID exists; else empty string
                    combined_program = f"({pid},{op})" if pid else ""

                    # Optionally clean the PID phrase from description
                    desc_clean = re.sub(pid_pattern, "", desc).strip()

                    final_data.append({
                        "cmm_program_id": combined_program,  # "(ID,Operation)" or ""
                        "feature_no": feature_no,
                        "drawing_ref": drawing_ref,
                        "description": desc_clean
                    })

                print("FINAL DATA:", final_data)
                if final_data:
                    return jsonify({"extracted_data": final_data})

                # If nothing parsed, return raw text as a fallback
                return jsonify({"extracted_text": full_text})

            else:
                final_text = ""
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

        # Fallback (shouldn’t be reached in normal flow)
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
        next(rows)  # skip title row

        # Normalize headers like in non-stream
        header = [
            re.sub(r"\s+", " ", h).strip().lower() if isinstance(h, str) else None
            for h in next(rows)
        ]

        for r in rows:
            rd = dict(zip(header, r))

            feature_no_raw = (
                rd.get("feature number")
                or rd.get("feature\nnumber")
                or rd.get("featurenumber")
            )
            feature_no = str(feature_no_raw).strip() if feature_no_raw else ""

            # keep your numeric-ish filter for feature_no
            if not feature_no or not re.search(r'\d', feature_no) or re.search(r'[A-Za-z]', feature_no):
                continue

            drawing_ref = rd.get("drawing ref")
            description = rd.get("description")

            # ✅ ONLY CMM Program ID (no operation)
            cmm_program_id = (
                rd.get("cmm program id")
                or rd.get("cmm programid")
                or rd.get("program id")
                or rd.get("programid")
            )

            item = {
                "cmm_program_id": (str(cmm_program_id).strip() if cmm_program_id is not None else ""),
                "feature_no": feature_no,
                "drawing_ref": str(drawing_ref or "").strip(),
                "description": str(description or "").strip(),
                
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

# --- Helpers: program-ID header finder + key normalizer ----------------------

def _find_programid_actual_cols(ws, max_scan_rows=50):
    """
    Detect headers for Program ID and Actual:
      Program ID aliases: Tol.PosNo, PosNo, Position, Program ID, CMM Program ID, ProgID
      Actual aliases    : Tol.Actual, Actual, Measured, Result, Value
    Returns: (header_row_idx, prog_col_idx, actual_col_idx)
    """
    import re

    def norm(s):
        return re.sub(r"\s+", " ", str(s or "")).strip().lower()

    prog_aliases   = ("tol.posno", "posno", "position", "program id", "cmm program id", "progid")
    actual_aliases = ("tol.actual", "actual", "measured", "result", "value")

    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if r_idx > max_scan_rows:
            break
        vals = [norm(c) for c in row]
        if not any(vals):
            continue

        prog_col = None
        act_col  = None
        for i, v in enumerate(vals):
            if prog_col is None and any(a in v for a in prog_aliases):
                prog_col = i
            if act_col is None and any(a in v for a in actual_aliases):
                act_col = i

        if prog_col is not None and act_col is not None:
            return (r_idx, prog_col, act_col)

    return (None, None, None)


def _normalize_program_id(v):
    """Extract first run of digits so keys like '105.0' or 'P105' normalize to '105'."""
    import re
    m = re.search(r"\d+", str(v or ""))
    return m.group(0) if m else ""

def _normalize_program_id(raw):
    """Clean and normalize Program ID (TolPosNo)."""
    if not raw:
        return None
    try:
        # Remove spaces and leading zeros
        s = str(raw).strip()
        if not s:
            return None
        if s.isdigit():
            return str(int(s))  # normalize '00120' → '120'
        return s
    except Exception:
        return None


def _pick_first_actual(val):
    """Return first non-empty actual value as string."""
    if val is None:
        return None
    if isinstance(val, (list, tuple)):
        for v in val:
            if v not in ("", None):
                return str(v)
        return None
    return str(val)


def _find_programid_actual_cols(ws):
    """
    Detect columns like 'Tol PosNo' and 'Tol Actual' in sheet.
    Returns (header_row_index, program_col_index, actual_col_index)
    """
    keywords_prog = [
        "tolposno", "tol posno", "tol_posno",
        "programid", "prog id", "program id", "posno", "pos no"
    ]
    keywords_act = [
        "tolactual", "tol actual", "tol_actual",
        "actual", "actual value", "measured", "result"
    ]

    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        vals = [str(v).strip().lower() if v else "" for v in row]
        for i, v in enumerate(vals):
            v_clean = v.replace(" ", "")
            if any(k in v or k in v_clean for k in keywords_prog):
                for j, v2 in enumerate(vals):
                    v2_clean = v2.replace(" ", "")
                    if any(k in v2 or k in v2_clean for k in keywords_act):
                        print(f"[DEBUG] Found ProgramID='{v}' Actual='{v2}' on row {r_idx}")
                        return (r_idx, i, j)

    print("[DEBUG] No ProgramID / Actual headers found.")
    return (None, None, None)



# --- Route: /api/parse-cmm ---------------------------------------------------
@app.route('/api/parse-cmm', methods=['POST'])
def parse_cmm_report():
    """
    Extract Program IDs and Actuals from one or MULTIPLE Excel files.
    File name must contain the operation number (e.g., 'fw1176-3385-...').
    Program IDs may appear as '(prog,op)' or 'prog'.
      - '(prog,opInId)' is accepted ONLY if opInId == fileOp (from filename).
      - 'prog' (no op) is bound as '(prog,fileOp)' so ops never collide.

    Response:
      {
        "program_actual_map": { "(prog,op)": float, ... },
        "stats": {
          "count": int,
          "min": { "value": float|null, "items": [{"program_id":"(p,o)","file":"..."}] },
          "max": { "value": float|null, "items": [{"program_id":"(p,o)","file":"..."}] }
        },
        "file_ops": ["3385", ...]  # ops detected for each uploaded file, in order
      }
    """
    import os
    import io
    import re
    import openpyxl
    from flask import jsonify, request

    def extract_op_from_filename(name: str) -> str:
        """
        Prefer the FIRST hyphen/underscore/space-delimited pure-numeric token
        of length 3–6 (e.g., 'FW71169-3385-DD0050-1,1.xls' -> '3385').
        Fallback: any pure 3–6 digit token anywhere.
        """
        stem = os.path.splitext(os.path.basename(name or ""))[0]
        tokens = re.split(r'[-_\s]+', stem)
        digit_tokens = [t for t in tokens if re.fullmatch(r'\d{3,6}', t)]
        if digit_tokens:
            return digit_tokens[0]
        m = re.findall(r'(?<!\d)(\d{3,6})(?!\d)', stem)
        return m[0] if m else ""

    def parse_prog_and_op(pid_raw):
        """
        '(110,2285)' -> ('110','2285')
        '110'        -> ('110', None)
        else         -> (None, None)
        """
        if pid_raw is None:
            return (None, None)
        s = str(pid_raw).strip()
        m = re.fullmatch(r'\(\s*([0-9]+)\s*,\s*([0-9]{3,6})\s*\)', s)
        if m:
            return (m.group(1), m.group(2))
        if re.fullmatch(r'[0-9]+', s):
            return (s, None)
        m2 = re.fullmatch(r'([0-9]+)\.0+', s)  # Excel sometimes shows 110.0
        if m2:
            return (m2.group(1), None)
        return (None, None)

    def open_workbook(fs_storage):
        name = fs_storage.filename or "uploaded.xls"
        ext = os.path.splitext(name.lower())[1]
        raw = fs_storage.read()
        if not raw:
            raise ValueError(f"Empty file: {name}")
        bio = io.BytesIO(raw)
        if ext in ('.xlsx', '.xlsm'):
            wb = openpyxl.load_workbook(bio, data_only=True, read_only=True)
            return wb, name
        elif ext == '.xls':
            import xlrd
            bio.seek(0)
            wb_xls = xlrd.open_workbook(file_contents=bio.read())

            class XlsShim:
                def __init__(self, book):
                    self.book = book
                    self.sheetnames = book.sheet_names()
                def __getitem__(self, sname):
                    sh = self.book.sheet_by_name(sname)
                    def _rows():
                        for r in range(sh.nrows):
                            yield [sh.cell_value(r, c) for c in range(sh.ncols)]
                    class WS:
                        def iter_rows(self_inner, values_only=True):
                            return _rows()
                    return WS()
            return XlsShim(wb_xls), name
        else:
            raise ValueError(f"Only Excel files supported: {name}")

    # Accept multiple files
    files = request.files.getlist('file')
    if not files:
        return jsonify({"error": "No file uploaded"}), 400

    program_actual_map = {}  # "(prog,op)" -> float
    records = []             # ( "(prog,op)", value, filename )
    file_ops = []            # ops detected per file (for debugging)

    try:
        for fs in files:
            wb, name = open_workbook(fs)
            file_op = extract_op_from_filename(name)  # e.g., "3385"
            file_ops.append(file_op)

            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                hdr_row, prog_col, act_col = _find_programid_actual_cols(ws)
                if prog_col is None or act_col is None:
                    continue

                for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                    if hdr_row and r_idx <= hdr_row:
                        continue

                    vals = list(row)
                    prog_raw = vals[prog_col] if prog_col < len(vals) else None
                    act_raw  = vals[act_col]  if act_col  < len(vals) else None

                    prog, op_in_id = parse_prog_and_op(prog_raw)
                    if not prog:
                        continue

                    # Gate by op from filename
                    if op_in_id:
                        if file_op and op_in_id != file_op:
                            continue  # belongs to another operation, skip
                        op_final = op_in_id
                    else:
                        if not file_op:
                            continue  # cannot bind reliably
                        op_final = file_op

                    try:
                        val = float(str(act_raw).strip())
                    except Exception:
                        continue

                    key = f"({prog},{op_final})"
                    program_actual_map[key] = val
                    records.append((key, val, os.path.basename(name)))

        # Global min/max across all accepted records
        stats = {
            "count": len(records),
            "min": {"value": None, "items": []},
            "max": {"value": None, "items": []},
        }
        if records:
            records_sorted = sorted(records, key=lambda t: t[1])
            min_val = records_sorted[0][1]
            max_val = records_sorted[-1][1]
            stats["min"] = {
                "value": min_val,
                "items": [{"program_id": pid, "file": fn} for (pid, v, fn) in records_sorted if v == min_val],
            }
            stats["max"] = {
                "value": max_val,
                "items": [{"program_id": pid, "file": fn} for (pid, v, fn) in records_sorted if v == max_val],
            }

        return jsonify({
            "program_actual_map": program_actual_map,
            "stats": stats,
            "file_ops": file_ops
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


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
    

# --- BEGIN: add to api.py ---
@app.post("/api/parse-manual-inspection")
def parse_manual_inspection():
    """
    Accept one or more Excel files and return features that should be
    auto-marked as Attribute + Pass in Form 3, plus the per-feature
    Instrument/Gauge text used to fill Field 10 (Designed / Qualified Tooling).

    Rule (OK-only):
      - Status contains 'Ok' (case-insensitive)
      - BUT NOT 'Not Ok'
      - AND NOT anything with 'pass'

    Response:
      {
        "ok": True,
        "auto_pass_features": {"<featKey>": [{"file":..., "sheet":..., "row":...}], ...},
        "auto_tooling": {"<featKey>": "<instrument/gauge text>", ...}
      }
    """
    import re
    import pandas as pd

    # tolerate both 'files' and 'files[]'
    files = request.files.getlist("files") or request.files.getlist("files[]")
    if not files:
        return jsonify({"ok": False, "error": "no files provided"}), 400

    # use your existing helpers if present; otherwise local fallbacks
    def _digits_only(s: str) -> str:
        return re.sub(r"\D+", "", s or "")

    def _use_col(df, aliases):
        # exact -> contains
        if '_col' in globals() and callable(globals()['_col']):
            return _col(df, aliases)
        cols = {str(c).strip().lower(): c for c in df.columns}
        # exact match
        for a in aliases:
            if a in cols:
                return cols[a]
        # substring match
        for c in df.columns:
            lc = str(c).strip().lower()
            if any(a in lc for a in aliases):
                return c
        return None

    def _use_norm_feature_no(s):
        if '_norm_feature_no' in globals() and callable(globals()['_norm_feature_no']):
            return _norm_feature_no(s)
        if s is None:
            return ""
        # keep digits & hyphens, normalize, strip leading zeros per segment
        t = re.sub(r"[^0-9\-]", "", str(s)).strip()
        t = re.sub(r"\-+", "-", t).strip("-")
        parts = [re.sub(r"^0+(?=\d)", "", p) or "0" for p in t.split("-") if p != ""]
        return "-".join(parts)

    auto_pass = {}
    auto_tooling = {}  # NEW: feature key -> instrument/gauge text
    auto_actuals = {}
    auto_remarks = {}

    # column aliases
    FEATURE_ALIASES = [
        "feature #", "feature no", "feature number",
        "balloon no", "balloon number", "balloon#"
    ]
    ACTUAL_ALIASES = [
        "actual measured", "actual/ measured", "actual",
        "measured", "result", "remarks"
    ]
    STATUS_ALIASES = [
        "status (ok/not ok)", "status", "ok/not ok",
        "inspection status", "pass/fail"
    ]
    # NEW: generous aliases for the instrument/gauge column
    INSTRUMENT_ALIASES = [
        "instrument id / gauge reference",
        "instrument id/gauge reference",
        "instrument id", "gauge reference",
        "gauge / instrument", "gauge/instrument",
        "instrument", "gauge"
    ]
    REMARKS_ALIASES = [		
        "remarks",
        "remark",
        "notes",
        "note",
        "additional data",
        "comments",
        "comment"		
    ]

    for f in files:
        try:
            xls = pd.ExcelFile(f)
        except Exception:
            continue

        for sheet in xls.sheet_names:
            try:
                df = xls.parse(sheet)
            except Exception:
                continue
            if df is None or df.empty:
                continue

            feature_col    = _use_col(df, FEATURE_ALIASES)
            actual_col     = _use_col(df, ACTUAL_ALIASES)   # read but not used by rule
            status_col     = _use_col(df, STATUS_ALIASES)
            instrument_col = _use_col(df, INSTRUMENT_ALIASES)  # may be None if absent
            remarks_col    = _use_col(df, REMARKS_ALIASES)

            if not feature_col or not actual_col or not status_col:
                continue

            for idx, row in df.iterrows():
                feat_raw = row.get(feature_col)
                feat_key = _use_norm_feature_no(feat_raw)
                if not feat_key:
                    continue

                # NEW: Read raw actual value and filter for purely numerical results
                actual_raw = row.get(actual_col)
                actual_value_clean = ""
                s_raw = str(actual_raw or "").strip()
                
                # Filter: Must not contain letters (case-insensitive) but can contain digits, dots, slashes, or signs
                if s_raw and not re.search(r"[a-z]", s_raw, re.I):
                    # Final check to ensure it looks like a number or a number/number pattern
                    if re.fullmatch(r"^[+-]?\d+(?:\.\d+)?[/]?([+-]?\d+(?:\.\d+)?)*$", s_raw):
                         actual_value_clean = s_raw
                # --- END NEW FILTER ---

                # keep reading 'actual' for future-proofing (not used in rule)
                # actual = str(row.get(actual_col, "") or "").lower().strip()
                status = str(row.get(status_col, "") or "").lower().strip()

                # strict OK-only: includes 'ok', excludes 'not ok' and excludes any 'pass'
                ok_only = (
                    re.search(r"\bok\b", status) is not None
                    and re.search(r"\bnot\s*ok\b", status) is None
                    and "pass" not in status
                )

                if ok_only:
                    evidence = {
                        "file": getattr(f, "filename", "upload"),
                        "sheet": sheet,
                        "row": int(idx) + 2,  # account for header row
                    }
                    # store under both normalized with hyphens and digits-only to match FE variants
                    for key_variant in {feat_key, _digits_only(feat_key)}:
                        auto_pass.setdefault(key_variant, []).append(evidence)

                        # capture instrument/gauge text (first non-empty wins)
                        if instrument_col is not None and key_variant not in auto_tooling:
                            tool_text = str(row.get(instrument_col, "") or "").strip()
                            if tool_text:
                                auto_tooling[key_variant] = tool_text
                                
                        # NEW: capture clean numerical actuals (first non-empty wins)
                        if actual_value_clean and key_variant not in auto_actuals:
                            auto_actuals[key_variant] = actual_value_clean
                            
                        if remarks_col is not None and key_variant not in auto_remarks:
                            remarks_text = str(row.get(remarks_col, "") or "").strip()
                            if remarks_text:
                                auto_remarks[key_variant] = remarks_text
    return jsonify({
        "ok": True,
        "auto_pass_features": auto_pass,
        "auto_tooling": auto_tooling,
        "auto_actuals": auto_actuals ,# NEW
        "auto_remarks": auto_remarks
    })


if __name__ == '__main__':
    app.run(debug=True)
