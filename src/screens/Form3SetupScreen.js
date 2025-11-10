import React, { useState, useEffect, useRef, useCallback } from 'react';
import { Document, Page, pdfjs } from 'react-pdf';
import { Chip } from "@mui/material";
import {
  Box,Stack,  Typography, Table, TableBody, TableCell, TableContainer,
  TableHead, TableRow, Paper, TextField, IconButton, Button,
  MenuItem, Select, InputAdornment, Dialog, DialogTitle,
  DialogContent, DialogActions, CircularProgress,
  FormControl, InputLabel, Divider,
} from '@mui/material';
import AddIcon from '@mui/icons-material/Add';
import DeleteIcon from '@mui/icons-material/Delete';
import ZoomOutIcon from "@mui/icons-material/ZoomOut";
import ZoomInIcon from "@mui/icons-material/ZoomIn";
import RotateLeftIcon from "@mui/icons-material/RotateLeft";
import RotateRightIcon from "@mui/icons-material/RotateRight";
import RestartAltIcon from "@mui/icons-material/RestartAlt";
import jsPDF from "jspdf";
import MicIcon from '@mui/icons-material/Mic';
import CameraAltIcon from '@mui/icons-material/CameraAlt';
import ReactCrop from 'react-image-crop';
import 'react-image-crop/dist/ReactCrop.css';
import * as XLSX from 'xlsx';
import { saveAs } from 'file-saver';
import axios from 'axios';
import { useLocation, useNavigate } from 'react-router-dom';
import { TablePagination } from '@mui/material';
// Add these two
import ArrowUpwardIcon from '@mui/icons-material/ArrowUpward';
import ArrowDownwardIcon from '@mui/icons-material/ArrowDownward';

// ---- Global Tolerance Helper Functions (FIXES NO-UNDEF ERROR) ----

// Function to safely convert string/null to a number (allowing "0" to be 0)
const safeParseFloat = (v) => {
  const n = parseFloat(String(v).trim());
  return isNaN(n) ? 0 : n; // Default to 0 if not a valid number
};

// Function implementing the user's tolerance rules
const determineToleranceFields = (dimStr, lslStr, uslStr) => {
  const dim = safeParseFloat(dimStr);
  const lsl = safeParseFloat(lslStr);
  const usl = safeParseFloat(uslStr);
  
  const result = {
    toleranceType: "",
    // Symmetrical
    reqSymNom: "",
    reqSymTol: "",
    // Bilateral
    reqBilatNom: "",
    reqBilatHigh: "",
    reqBilatLow: "",
    // Unilateral
    reqUpper: "",
    reqLower: "",
    // Basic
    reqBasic: ""
  };
  
  // All cases require Dimension > 0
  if (dim <= 0) {
      return result;
  }

  // Case 1: Symmetrical (Dimension > 0, LSL == USL, LSL > 0)
  // Action: set Nominal to Dim, High/Low Tol to LSL value.
  if (lsl > 0 && lsl === usl) {
    result.toleranceType = "Symmetrical";
    result.reqSymNom = dimStr;
    // FIX: Use LSL string value directly for High/Low Tol
    result.reqSymTol = lslStr; 
    return result;
  }
  
  // Case 2: Bilateral (Dimension > 0, LSL != USL, LSL/USL are not zero)
  // Action: set Nominal to Dim, High Tol to (USL - Dim), Low Tol to (Dim - LSL).
  if (lsl > 0 && usl > 0 && lsl !== usl) {
    result.toleranceType = "Bilateral";
    result.reqBilatNom = dimStr;
    
    const highTol = (usl - dim);
    const lowTol = (dim - lsl);

    result.reqBilatHigh = highTol.toFixed(3); 
    result.reqBilatLow = lowTol.toFixed(3);
    
    return result;
  }

  // Case 3: Unilateral Lower (Dimension > 0, LSL > 0, USL == 0)
  // Action: set Lower Specification to (Dimension - LSL).
  if (lsl > 0 && usl === 0) {
    result.toleranceType = "Unilateral Upper";
    
    // Rule: subtract dimension and LSL value and place it under the lower specification.
    const upperSpec = (dim + usl);
    result.reqUpper = upperSpec.toFixed(3);
     
    
    return result;
  }

  // Case 4: Unilateral Upper (Dimension > 0, LSL == 0, USL > 0)
  // Action: set Upper Specification to (Dimension + USL).
  if (lsl === 0 && usl > 0) {
    result.toleranceType = "Unilateral Lower";
    
    // Rule: add the dimension value and usl value and place under upper specification.
    const lowerSpec = (dim - lsl);
    result.reqLower = lowerSpec.toFixed(3);
    
    return result;
  }
  
  // Case 5: Basic Dimension (Dimension > 0, LSL == 0, USL == 0)
  // Action: set Basic Value to Dimension value.
  if (lsl === 0 && usl === 0) {
    result.toleranceType = "Basic Dimension";
    result.reqBasic = dimStr;
    return result;
  }

  return result;
};


// ---- End Global Tolerance Helper Functions ----


// ---- Helpers: numeric + tolerance acceptance -------------------


// ============================================================
// ðŸ”§ Global constants (must be declared before any usage)
// ============================================================
var API_BASE =
  (typeof process !== "undefined" && process.env && process.env.REACT_APP_API_BASE) ||
  (typeof window !== "undefined" && window.API_BASE) ||
  "http://127.0.0.1:5000";

var EPS = 1e-6; // small numeric tolerance constant
// ============================================================


function toNum(v) {
  if (v === "" || v == null) return null;
  const n = Number(String(v).replace(/[^\d.+-]/g, ""));
  return Number.isFinite(n) ? n : null;
}

function equalWithin(a, b, eps = EPS) {
  if (a == null || b == null) return false;
  return Math.abs(a - b) <= eps;
}


function acceptanceModel(req) {
  if (!req || !req.toleranceType) return { mode: "none", kind: "none" };

  const mode = (req.toleranceType || "").toLowerCase();
  const nominal = toNum(req.nominal);
  const plus = toNum(req.plus);
  const minus = toNum(req.minus);
  const minv = toNum(req.min);
  const maxv = toNum(req.max);

  switch (mode) {
    case "symmetrical":
      if (nominal == null || plus == null) return { mode, kind: "none" };
      return { mode, kind: "band", lo: nominal - plus, hi: nominal + plus };

    case "bilateral":
      if (nominal == null) return { mode, kind: "none" };
      return {
        mode,
        kind: "band",
        lo: minus == null ? nominal : nominal - minus,
        hi: plus == null ? nominal : nominal + plus,
      };

    // Your definitions:
    case "unilateral upper": {
      const upperAbs = toNum(req.upper);
      if (upperAbs != null) return { mode, kind: "lte", threshold: upperAbs };
      if (nominal == null || plus == null) return { mode, kind: "none" };
      return { mode, kind: "lte", threshold: nominal + plus };
    }
    case "unilateral lower": {
      const lowerAbs = toNum(req.lower);
      if (lowerAbs != null) return { mode, kind: "gte", threshold: lowerAbs };
      if (nominal == null || minus == null) return { mode, kind: "none" };
      return { mode, kind: "gte", threshold: nominal - minus };
    }
    case "basic dimension": {
      if (nominal == null) return { mode, kind: "none" };
      return { mode, kind: "eq", threshold: nominal };
    }

    case "range inclusion":
      if (minv == null || maxv == null) return { mode, kind: "none" };
      return {
        mode,
        kind: "band",
        lo: Math.min(minv, maxv),
        hi: Math.max(minv, maxv),
      };

    default:
      return { mode: "none", kind: "none" };
  }
}

function passesAcceptance(measured, model) {
  const x = toNum(measured);
  if (x == null || !model || model.kind === "none") return null; // unknown

  switch (model.kind) {
    case "band":
      return x + EPS >= model.lo && x - EPS <= model.hi;
    case "lte":
      return x - EPS <= model.threshold;
    case "gte":
      return x + EPS >= model.threshold;
    case "eq":
      return Math.abs(x - model.threshold) <= EPS;
    default:
      return null;
  }
}

// ---- Series grouping -------------------------------------------
function featureBaseKey(featureNo) {
  if (!featureNo) return null;
  return String(featureNo).trim().split("-")[0]; // "44-5.2" -> "44"
}

/** Build series stats: min/max by base key among numeric measured values */


// Tailwind classes for backgrounds/borders; adjust to your palette
const COLORS = {
  seriesMinIn: "bg-blue-100",      // light blue
  seriesMinOut: "bg-pink-100",     // light pink
  seriesMaxIn: "bg-blue-400",      // dark blue
  seriesMaxOut: "bg-pink-400",     // dark pink
  indepOut: "bg-red-100",          // light red
};

/**
 * Decide cell color for a row:
 * - rows: all rows
 * - i: current index
 * - seriesStats: Map from buildSeriesStats
 */



// --- helper to clean up spoken text ---
const processSpokenText = (text) =>
  text
    .replace(/\bhash\b/gi, '#')
    .replace(/\bhyphen\b/gi, '-')
    .replace(/\bdot\b/i, '.')
    .replace(/\bslash\b/gi, '/')
    .replace(/\bcolon\b/gi, ':')
    .replace(/\bcomma\b/gi, ',')
    .replace(/\bat\b/gi, '@')
    .replace(/\bpercent\b/gi, '%')
    .replace(/\band\b/gi, '')
    .trim();
// ---- helper to normalize feature numbers like backend (ADD) ----
const normalizeFeatureNo = (s) =>
  s ? String(s).replace(/[^0-9\-]/g, "").trim() : "";
// Return only the first actual value when a cell contains multiple readings
// Keep only the first actual value from a cell that has multiple readings
// Parse the leading "series base" from a feature number, e.g. "44-5.2" -> "44"
const getSeriesBase = (feat) => {
  if (!feat) return "";
  const m = String(feat).trim().match(/^(\d+)/);
  return m ? m[1] : "";
};
const normalizeProgramId = (val) => {
  const m = String(val ?? "").match(/\d+/);
  return m ? m[0] : "";
};


// Extract a numeric value from any "Actual" text (first number only)
const numberFromValue = (val) => {
  if (val == null) return NaN;
  const m = String(val).match(/[+-]?\d+(?:\.\d+)?/);
  return m ? parseFloat(m[0]) : NaN;
};

const pickFirstActual = (val) => {
  if (!val) return "";
  if (Array.isArray(val)) return String(val[0] ?? "").trim();
  const s = String(val).trim();
  const m = s.match(/[+-]?\d+(?:\.\d+)?/);
  if (m) return m[0];
  return s.split(/[,;|\s/]+/)[0].trim();
};



const formatRange = (min, max) => {
  if (min == null || max == null) return "";
  return `${min} - ${max}`;
};





const SmartTextField = React.memo(({ label, name, formData, setField, multiline, rows, allowSnapshot, sx }) => {
  const [showIcons, setShowIcons] = useState(false);
  const fileRef = useRef(null);
  const [imageSrc, setImageSrc] = useState(null);
  const [pdfSrc, setPdfSrc] = useState(null);
  const [crop, setCrop] = useState();
  const imgRef = useRef(null);
  const pageRef = useRef(null);
  const [open, setOpen] = useState(false);
  const [pdfDialogOpen, setPdfDialogOpen] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [speechError, setSpeechError] = useState(null);
  const [numPages, setNumPages] = useState(null);
  const [pageNumber, setPageNumber] = useState(1);
  const [isPdfWorkerLoaded, setIsPdfWorkerLoaded] = useState(false);
  const [imgZoom, setImgZoom] = useState(1);
  const [imgRotation, setImgRotation] = useState(0);
  const [pdfScale, setPdfScale] = useState(1.2);
  const [pdfRotation, setPdfRotation] = useState(0);
  const [openDialog, setOpenDialog] = useState(false);
  const [cmmProgramMap, setCmmProgramMap] = useState({});

  

  
  const isExtractButtonDisabled = !crop?.width || !crop?.height;

  let textValue = "";
let snapshotValue = null;

if (allowSnapshot) {
  if (typeof formData === "object") {
    textValue = formData.text || "";
    snapshotValue = formData.snapshot || null;
  } else if (typeof formData === "string" && formData.startsWith("data:image")) {
    snapshotValue = formData;
  } else {
    textValue = formData || "";
  }
} else {
  textValue = formData || "";
}


  useEffect(() => {
    pdfjs.GlobalWorkerOptions.workerSrc =
      `//cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js`;
    setIsPdfWorkerLoaded(true);
  }, []);

  const handleSpeechInput = () => {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
      setSpeechError('Speech recognition not supported in this browser.');
      return;
    }
    const recognition = new SpeechRecognition();
    recognition.lang = 'en-US';
    recognition.onresult = (ev) => {
      const processed = processSpokenText(ev.results[0][0].transcript || '');
// âœ… Append voice result
if (allowSnapshot) {
  // GD&T field â†’ keep both text & snapshot
  setField(name, {
    ...(typeof formData === "object" ? formData : { snapshot: null }),
    text: ((typeof formData === "object" ? formData.text : formData) || "") + " " + processed
  });
} else {
  // Normal fields â†’ just plain text
  setField(name, (formData || "") + " " + processed);
}


    };
    recognition.onerror = (ev) => {
      setSpeechError('Speech recognition error: ' + (ev.error || 'unknown'));
    };
    recognition.start();
  };

  const handleCameraClick = () => {
    fileRef.current?.click();
  };

  const onSelectFile = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setError(null);

    if (file.type === 'application/pdf') {
      if (!isPdfWorkerLoaded) {
        setError('PDF viewer not ready yet.');
        return;
      }
      setPdfSrc(file);
      setPdfDialogOpen(true);
      setCrop(undefined);
      setPdfScale(1.2);
      setPdfRotation(0);
    } else if (file.type.startsWith('image/')) {
      const reader = new FileReader();
      reader.onload = (event) => {
        setImageSrc(event.target.result);
        setOpen(true);
        setCrop(undefined);
        setImgZoom(1);
        setImgRotation(0);
      };
            reader.onerror = (err) => {
        console.error('FileReader error:', err);
        setError('Failed to read the image file.');
      };
      reader.readAsDataURL(file);
    } else {
      setError('Unsupported file type. Please select an image or PDF.');
    }
      // âœ… Important: reset file input so same file can be re-selected
  e.target.value = "";
  };

  const onDocumentLoadSuccess = ({ numPages }) => {
    setNumPages(numPages);
    setPageNumber(1);
    setError(null);
    setCrop(undefined);
  };
    const onDocumentLoadError = useCallback((error) => {
      console.error('Failed to load PDF document:', error);
      setError('Failed to load PDF file. The file may be corrupted or invalid.');
      setPdfSrc(null);
    }, []);
  
    const onPageRenderSuccess = useCallback(() => {
      setCrop(undefined);
    }, []);
  


  const toBlobAsync = (canvas, type = 'image/jpeg', quality = 0.9) =>
    new Promise((resolve) => {
      if (!canvas.toBlob) {
        const dataURL = canvas.toDataURL(type, quality);
        const byteString = atob(dataURL.split(',')[1]);
        const ab = new ArrayBuffer(byteString.length);
        const ia = new Uint8Array(ab);
        for (let i = 0; i < byteString.length; i++) ia[i] = byteString.charCodeAt(i);
        resolve(new Blob([ab], { type }));
      } else {
        canvas.toBlob((blob) => resolve(blob), type, quality);
      }
    });

  const handlePdfCropComplete = async () => {
    if (!pageRef.current || !crop?.width || !crop?.height) return;

    setLoading(true);
    setError(null);
    try {
      const canvas = pageRef.current;
      const scaleX = canvas.width / canvas.clientWidth;
      const scaleY = canvas.height / canvas.clientHeight;
      const croppedCanvas = document.createElement('canvas');
      croppedCanvas.width = Math.round(crop.width * scaleX);
      croppedCanvas.height = Math.round(crop.height * scaleY);
      const ctx = croppedCanvas.getContext('2d');
      ctx.drawImage(
        canvas,
        Math.round(crop.x * scaleX),
        Math.round(crop.y * scaleY),
        Math.round(crop.width * scaleX),
        Math.round(crop.height * scaleY),
        0,
        0,
        croppedCanvas.width,
        croppedCanvas.height
      );

      const croppedImageBlob = await toBlobAsync(croppedCanvas, 'image/jpeg', 0.9);
      const requestFormData = new FormData();
      requestFormData.append('cropped_image', croppedImageBlob, 'cropped.jpg');
      const response = await axios.post('http://127.0.0.1:5000/api/ocr-image', requestFormData);
      const extractedText = (response.data.extracted_text || '').trim();
    if (allowSnapshot) {
  // GD&T field â†’ keep both text & snapshot
  setField(name, {
    ...(typeof formData === "object" ? formData : { snapshot: null }),
    text: ((typeof formData === "object" ? formData.text : formData) || "") + " " + extractedText
  });
} else {
  // Normal fields â†’ just plain text
  setField(name, (formData || "") + " " + extractedText);
}


    } catch (error) {
      console.error('PDF OCR extraction failed:', error);
      if (error.response) {
        setError(`Server Error: ${error.response.status} - ${error.response.data.error || 'Unknown error'}`);
      } else if (error.request) {
        setError('Network Error: The backend server is not running or is unreachable.');
      } else {
        setError(error.message || 'An unexpected error occurred during the OCR process.');
      }
    } finally {
      setLoading(false);
      setCrop(undefined);
      setPdfScale(1.2);
      setPdfRotation(0);
    }
  };

    const rotateCanvas = (srcCanvas, degrees) => {
    const out = document.createElement('canvas');
    const ctx = out.getContext('2d');
    const rad = (degrees % 360) * Math.PI / 180;

    if (degrees % 180 === 0) {
      out.width = srcCanvas.width;
      out.height = srcCanvas.height;
    } else {
      out.width = srcCanvas.height;
      out.height = srcCanvas.width;
    }

    ctx.translate(out.width / 2, out.height / 2);
    ctx.rotate(rad);
    ctx.drawImage(srcCanvas, -srcCanvas.width / 2, -srcCanvas.height / 2);
    return out;
  };

  const handleImageCropComplete = async () => {
    if (!imgRef.current || !crop?.width || !crop?.height) return;

    setLoading(true);
    setError(null);
    try {
      const image = imgRef.current;
      const scaleX = image.naturalWidth / image.width;
      const scaleY = image.naturalHeight / image.height;
const cropCanvas = document.createElement('canvas');
cropCanvas.width = Math.round(crop.width * scaleX);
cropCanvas.height = Math.round(crop.height * scaleY);
const ctx = cropCanvas.getContext('2d');
ctx.drawImage(
  image,
  crop.x * scaleX,
  crop.y * scaleY,
  crop.width * scaleX,
  crop.height * scaleY,
  0,
  0,
  cropCanvas.width,
  cropCanvas.height
);

const finalCanvas = imgRotation ? rotateCanvas(cropCanvas, imgRotation) : cropCanvas;


      const croppedImageBlob = await toBlobAsync(finalCanvas, 'image/jpeg', 0.9);
      const requestFormData = new FormData();
      requestFormData.append('cropped_image', croppedImageBlob, 'cropped.jpg');
      const response = await axios.post('http://127.0.0.1:5000/api/ocr-image', requestFormData);
      const extractedText = (response.data.extracted_text || '').trim();
      if (allowSnapshot) {
  // GD&T field â†’ keep both text & snapshot
  setField(name, {
    ...(typeof formData === "object" ? formData : { snapshot: null }),
    text: ((typeof formData === "object" ? formData.text : formData) || "") + " " + extractedText
  });
} else {
  // Normal fields â†’ just plain text
  setField(name, (formData || "") + " " + extractedText);
}


    } catch (error) {
      console.error('OCR extraction failed:', error);
      if (error.response) {
        setError(`Server Error: ${error.response.status} - ${error.response.data.error || 'Unknown error'}`);
      } else if (error.request) {
        setError('Network Error: The backend server is not running or is unreachable.');
      } else {
        setError(error.message || 'An unexpected error occurred during the OCR process.');
      }
    } finally {
      setLoading(false);
      setCrop(undefined);
      setImgZoom(1);
      setImgRotation(0);
    }
  };

const handlePdfSnapshot = async () => {
  if (!pageRef.current || !crop?.width || !crop?.height) {
    setPdfDialogOpen(false);
    return;
  }

  const canvas = pageRef.current;
  const scaleX = canvas.width / canvas.clientWidth;
  const scaleY = canvas.height / canvas.clientHeight;

  const croppedCanvas = document.createElement('canvas');
  croppedCanvas.width = Math.round(crop.width * scaleX);
  croppedCanvas.height = Math.round(crop.height * scaleY);

  const ctx = croppedCanvas.getContext('2d');
  ctx.drawImage(
    canvas,
    Math.round(crop.x * scaleX),
    Math.round(crop.y * scaleY),
    Math.round(crop.width * scaleX),
    Math.round(crop.height * scaleY),
    0,
    0,
    croppedCanvas.width,
    croppedCanvas.height
  );

  const snapshotUrl = croppedCanvas.toDataURL("image/png");

  if (allowSnapshot) {
    // âœ… Special handling for GD&T
    setField(name, {
      ...(typeof formData === "object" ? formData : { text: formData || "" }),
      snapshot: snapshotUrl
    });
  } else {
    // âœ… Other fields keep old behavior
    setField(name, snapshotUrl);
  }

  setPdfDialogOpen(false);
  setPdfSrc(null);
  setCrop(undefined);
};


return (
  <>
    {snapshotValue && (
      <Box sx={{ border: "1px solid #ccc", p: 1, textAlign: "center", mb: 1 }}>
        <img
          src={snapshotValue}
          alt="GD&T Snapshot"
          style={{ maxWidth: "100%", maxHeight: "120px", objectFit: "contain" }}
        />
      </Box>
    )}

    <TextField
    sx={sx}
      fullWidth
      size="small"
      label={label}
      value={textValue}
      onChange={(e) =>
        allowSnapshot
          ? setField(name, { text: e.target.value, snapshot: snapshotValue })
          : setField(name, e.target.value)
      }
      onFocus={() => setShowIcons(true)}
      onBlur={() => setTimeout(() => setShowIcons(false), 180)}
      multiline={multiline}
      rows={rows}
      InputProps={{
        endAdornment: showIcons && (
          <InputAdornment position="end">
            <IconButton size="small" onMouseDown={(e) => e.preventDefault()} onClick={handleSpeechInput}>
              <MicIcon sx={{ color: '#1976d2' }} />
            </IconButton>
            <IconButton size="small" onMouseDown={(e) => e.preventDefault()} onClick={handleCameraClick}>
              <CameraAltIcon sx={{ color: '#1976d2' }} />
            </IconButton>
          </InputAdornment>
        )
      }}
      disabled={loading}
    />


      
      <input
        ref={fileRef} type="file" accept="image/*, .pdf" capture="environment"
        style={{ display: 'none' }} onChange={onSelectFile}
      />

      {/* Dialog for Image Cropping */}
      <Dialog open={open} onClose={() => { setOpen(false); setImageSrc(null); setCrop(undefined); }} maxWidth="md" fullWidth>
        <DialogTitle>
          Crop Image for OCR
          {isExtractButtonDisabled && (
            <Typography variant="caption" color="text.secondary" sx={{ ml: 2 }}>
              Please select a crop area.
            </Typography>
          )}
        </DialogTitle>
        <DialogContent dividers>
          <Box sx={{ display: "flex", justifyContent: "center", gap: 2, mb: 2, flexWrap: "wrap" }}>
            <Button startIcon={<ZoomOutIcon />} onClick={() => setImgZoom((z) => Math.max(0.5, +(z - 0.1).toFixed(2)))}>ZOOM OUT</Button>
            <Button startIcon={<ZoomInIcon />} onClick={() => setImgZoom((z) => Math.min(3, +(z + 0.1).toFixed(2)))}>ZOOM IN</Button>
            <Button startIcon={<RotateLeftIcon />} onClick={() => setImgRotation((r) => (r + 270) % 360)}>ROTATE -90Â°</Button>
            <Button startIcon={<RotateRightIcon />} onClick={() => setImgRotation((r) => (r + 90) % 360)}>ROTATE +90Â°</Button>
            <Button startIcon={<RestartAltIcon />} onClick={() => { setImgZoom(1); setImgRotation(0); }}>RESET</Button>
          </Box>
          {imageSrc && (
            <ReactCrop crop={crop} onChange={(c) => setCrop(c)}>
              <img
                ref={imgRef}
                src={imageSrc}
                alt="Crop Me"
                style={{ width: `${imgZoom * 100}%`, display: 'block' }}
              />
            </ReactCrop>
          )}
        </DialogContent>
        <DialogActions>
          <Button onClick={() => { setOpen(false); setImageSrc(null); setCrop(undefined); }} color="secondary">
            Cancel
          </Button>
          <Button
            onClick={handleImageCropComplete}
            color="primary"
            variant="contained"
            disabled={isExtractButtonDisabled}
          >
            Extract Text
          </Button>
        </DialogActions>
      </Dialog>

{/* PDF crop with zoom, rotate, reset, snapshot, extract */}
<Dialog
  open={pdfDialogOpen}
  onClose={() => { setPdfDialogOpen(false); setPdfSrc(null); setCrop(undefined); }}
  maxWidth="md"
  fullWidth
>
  <DialogTitle>
    Crop PDF for OCR
    {isExtractButtonDisabled && (
      <Typography variant="caption" color="text.secondary" sx={{ ml: 2 }}>
        Please select a crop area.
      </Typography>
    )}
  </DialogTitle>

  <DialogContent dividers>
    <Box sx={{ display: "flex", justifyContent: "center", gap: 2, mb: 2, flexWrap: "wrap" }}>
      <Button disabled={pageNumber <= 1} onClick={() => setPageNumber((p) => p - 1)}>PREVIOUS</Button>
      <Typography variant="body1" sx={{ alignSelf: "center" }}>
        Page {pageNumber} of {numPages}
      </Typography>
      <Button disabled={pageNumber >= numPages} onClick={() => setPageNumber((p) => p + 1)}>NEXT</Button>

      {/* Zoom controls */}
      <Button startIcon={<ZoomOutIcon />} onClick={() => setPdfScale((s) => Math.max(0.5, +(s - 0.1).toFixed(2)))}>ZOOM OUT</Button>
      <Button startIcon={<ZoomInIcon />} onClick={() => setPdfScale((s) => Math.min(3, +(s + 0.1).toFixed(2)))}>ZOOM IN</Button>

      {/* Rotate controls */}
      <Button startIcon={<RotateLeftIcon />} onClick={() => setPdfRotation((r) => (r + 270) % 360)}>ROTATE -90Â°</Button>
      <Button startIcon={<RotateRightIcon />} onClick={() => setPdfRotation((r) => (r + 90) % 360)}>ROTATE +90Â°</Button>

      {/* Reset */}
      <Button startIcon={<RestartAltIcon />} onClick={() => { setPdfScale(1.2); setPdfRotation(0); }}>RESET</Button>
    </Box>

    {/* PDF Viewer with Crop */}
    <Box sx={{ display: 'flex', flexDirection: 'column', alignItems: 'center' }}>
      <ReactCrop crop={crop} onChange={(c) => setCrop(c)}>
        <Box>
          {pdfSrc && (
            <Document file={pdfSrc} onLoadSuccess={onDocumentLoadSuccess} onLoadError={onDocumentLoadError}>
              <Page
                pageNumber={pageNumber}
                renderTextLayer={false}
                renderAnnotationLayer={false}
                onRenderSuccess={onPageRenderSuccess}
                scale={pdfScale}
                rotate={pdfRotation}
                canvasRef={(el) => {
                  pageRef.current = el;
                }}
              />
            </Document>
          )}
        </Box>
      </ReactCrop>
    </Box>
  </DialogContent>

  <DialogActions>
    <Button onClick={() => { setPdfDialogOpen(false); setPdfSrc(null); setCrop(undefined); }} color="secondary">
      Cancel
    </Button>

    {allowSnapshot && (
      <Button
        onClick={handlePdfSnapshot}
        disabled={isExtractButtonDisabled}
        variant="outlined"
      >
        Insert Snapshot
      </Button>
    )}

    <Button
      onClick={handlePdfCropComplete}
      color="primary"
      variant="contained"
      disabled={isExtractButtonDisabled}
    >
      Extract Text
    </Button>
  </DialogActions>
</Dialog>


      {/* Loading */}
      <Dialog open={loading}>
        <DialogContent sx={{ display: 'flex', alignItems: 'center', gap: 2 }}>
          <CircularProgress /> <Typography>Extracting text...</Typography>
        </DialogContent>
      </Dialog>
      

      {/* Errors */}
      <Dialog open={!!error} onClose={() => setError(null)}><DialogTitle>Error</DialogTitle><DialogContent><Typography>{error}</Typography></DialogContent></Dialog>
      <Dialog open={!!speechError} onClose={() => setSpeechError(null)}><DialogTitle>Speech Error</DialogTitle><DialogContent><Typography>{speechError}</Typography></DialogContent></Dialog>
    </>
  );
});

// ---- Main Form3 component ----
export default function Form3SetupScreen() {
  const [rows, setRows] = useState([{ id: 1 }]);
  // â¬‡ï¸  Add this at the top with your other states
const [ipsFile, setIpsFile] = useState(null);
const [ipsLoading, setIpsLoading] = useState(false);
// ---- CMM state (ADD) ----
const [cmmMap, setCmmMap] = useState({}); // { normalizedFeatureNo: "actualValue" }
const [cmmFile, setCmmFile] = useState(null);
const [cmmFiles, setCmmFiles] = useState([]); // â†  new: all picked files
const fileKey = (f) => `${f.name}|${f.size}|${f.lastModified}`;
const [cmmLoading, setCmmLoading] = useState(false);
const [cmmRangeMap, setCmmRangeMap] = useState({});
const [manualFiles, setManualFiles] = useState([]);
const [manualSheetLoading, setManualSheetLoading] = useState(false);
const handleSubmit = () => {
  // TODO: replace with real submit logic (API call, etc.)
  alert("Form 3 submitted.");
  };
const [cmmProgramMap, setCmmProgramMap] = useState({});




  const [resultsValue, setResultsValue] = useState({});
  const [secondaryResults, setSecondaryResults] = useState({}); // New state for nested values
  const [extraField, setExtraField] = useState({});
  const [values, setValues] = useState({}); // holds all SmartTextField values
  const location = useLocation();

  const navigate = useNavigate();
  const [page, setPage] = useState(0);
  
  // === Series min/max coloring (lives in the parent) ===
const [seriesExtrema, setSeriesExtrema] = useState({});

// --- BEGIN: add inside Form3SetupScreen component ---

// ... State definitions (rows, values, resultsValue, etc.)

// --- BEGIN: Robust Row Management Logic (REPLACE ANY OLD addRow/deleteRow) ---

/**
 * Helper to safely re-index state keys when a row is added (+1) or deleted (-1).
 * @param {object} prevState - The previous state object (e.g., values, resultsValue).
 * @param {number} startRowIndex - The 0-based index where the change occurs.
 * @param {number} shiftAmount - +1 for addition, -1 for deletion.
 * @param {boolean} isRowKeyOnly - True if keys are just the row index, false for composite keys (e.g., 'cell-bubble-2').
 * @returns {object} The new state object with re-indexed keys.
 */
/**
 * Safely shifts row-related keys when a row is inserted or deleted.
 * Supports both "field-2" and "cell-2-1" style keys.
 */
const shiftRowState = (prevState, startRowIndex, shiftAmount, isRowKeyOnly = false) => {
  const nextState = {};

  for (const key in prevState) {
    const val = prevState[key];

    // --- 1. Keys that are purely numeric (used in resultsValue, etc.)
    if (isRowKeyOnly) {
      const idx = parseInt(key, 10);
      if (!isNaN(idx)) {
        if (idx < startRowIndex) {
          nextState[idx] = val;
        } else if (idx >= startRowIndex) {
          if (shiftAmount === -1 && idx === startRowIndex) continue; // delete row
          nextState[idx + shiftAmount] = val;
        }
      } else {
        nextState[key] = val;
      }
      continue;
    }

    // --- 2. Keys like "cell-2-1" (with row index in middle)
    const cellMatch = key.match(/^(\D+)-(\d+)-(\d+)$/);
    if (cellMatch) {
      const [_, prefix, rowIndexStr, colIndexStr] = cellMatch;
      const rowIndex = parseInt(rowIndexStr, 10);

      if (rowIndex < startRowIndex) {
        nextState[key] = val;
      } else if (rowIndex >= startRowIndex) {
        if (shiftAmount === -1 && rowIndex === startRowIndex) continue;
        const newKey = `${prefix}-${rowIndex + shiftAmount}-${colIndexStr}`;
        nextState[newKey] = val;
      }
      continue;
    }

    // --- 3. Keys like "field-2" or "req-desc-3"
    const parts = key.match(/^(.*?)-(\d+)$/);
    if (parts && !key.startsWith('top-')) {
      const prefix = parts[1];
      const idx = parseInt(parts[2], 10);

      if (idx < startRowIndex) {
        nextState[key] = val;
      } else if (idx >= startRowIndex) {
        if (shiftAmount === -1 && idx === startRowIndex) continue;
        nextState[`${prefix}-${idx + shiftAmount}`] = val;
      }
    } else {
      // --- 4. Keep all other keys (top-row, metadata, etc.)
      nextState[key] = val;
    }
  }

  return nextState;
};


// Core function to add a row at a specific index
const addRow = useCallback((insertIndex) => {
  setRows(prevRows => {
    const newRowId = Math.max(0, ...prevRows.map(r => r.id)) + 1; // Find a unique ID
    const newRow = { id: newRowId };
    
    const newRows = [
      ...prevRows.slice(0, insertIndex),
      newRow,
      ...prevRows.slice(insertIndex)
    ];
    return newRows;
  });

  // Re-index all dependent state objects by +1 shift
  setValues(prev => shiftRowState(prev, insertIndex, 1));
  setResultsValue(prev => shiftRowState(prev, insertIndex, 1, true));
  setSecondaryResults(prev => shiftRowState(prev, insertIndex, 1, true));
  setExtraField(prev => shiftRowState(prev, insertIndex, 1, true));
}, []);

// Functions called by the icons
const addRowAbove = useCallback((trueRowIndex) => addRow(trueRowIndex), [addRow]);
const addRowBelow = useCallback((trueRowIndex) => addRow(trueRowIndex + 1), [addRow]);

// Deletes the row at the given index and shifts state by -1
const deleteRow = useCallback((deleteIndex) => {
  if (rows.length === 1) {
    alert("Cannot delete the last row.");
    return;
  }
  setRows(prevRows => prevRows.filter((_, i) => i !== deleteIndex));
  
  // Re-index all dependent state objects by -1 shift
  setValues(prev => shiftRowState(prev, deleteIndex, -1));
  setResultsValue(prev => shiftRowState(prev, deleteIndex, -1, true));
  setSecondaryResults(prev => shiftRowState(prev, deleteIndex, -1, true));
  setExtraField(prev => shiftRowState(prev, deleteIndex, -1, true));
}, [rows.length]); 

// --- END: Robust Row Management Logic ---

// ... rest of your Form3SetupScreen component functions

// optional: define EPS if itâ€™s not already in your file
  // 👇 add these two lines
  const valuesRef = useRef(values);
  useEffect(() => { valuesRef.current = values; }, [values]);


// Helper to normalize balloon/feature numbers
const __normalizeFeatureNo = (s) =>
  s ? String(s).replace(/[^0-9\-]/g, "").trim() : "";
// Return only the first actual value when a cell contains multiple readings
// Keep only the first actual value from a cell that has multiple readings
// Parse the leading "series base" from a feature number, e.g. "44-5.2" -> "44"
const getSeriesBase = (feat) => {
  if (!feat) return "";
  const m = String(feat).trim().match(/^(\d+)/);
  return m ? m[1] : "";
};
// Return only the first actual value when a cell contains multiple readings
// Keep only the first actual value from a cell that has multiple readings
// Parse the leading "series base" from a feature number, e.g. "44-5.2" -> "44"
const normalizeProgramId = (val) => {
  const m = String(val ?? "").match(/\d+/);
  return m ? m[0] : "";
};


// Extract a numeric value from any "Actual" text (first number only)
const numberFromValue = (val) => {
  if (val == null) return NaN;
  const m = String(val).match(/[+-]?\d+(?:\.\d+)?/);
  return m ? parseFloat(m[0]) : NaN;
};

// ... (existing helper functions) ...


// Handle Manual Inspection upload
// Manual Inspection Sheet upload handler (with file chip UI)
const handleUploadManualSheets = async (eOrFiles) => {
  try {
    const files =
      (eOrFiles?.target?.files && Array.from(eOrFiles.target.files)) ||
      (eOrFiles && Array.from(eOrFiles)) ||
      [];
    if (!files.length) return;

    // Accumulate files in the state (FIXED LOGIC to show all files)
    setCmmFiles(prev => {
      const existingKeys = new Set(prev.map(f => `${f.name}|${f.size}`));
      const newFiles = files.filter(f => !existingKeys.has(`${f.name}|${f.size}`));
      return [...prev, ...newFiles];
    });

    const fd = new FormData();
    files.forEach(f => fd.append("files", f, f.name));

    setManualSheetLoading(true);

    const res = await fetch(`${API_BASE}/api/parse-manual-inspection`, {
      method: "POST",
      body: fd,
    });
    const payload = await res.json();
    if (!res.ok) throw new Error(payload?.error || "manual sheet parse failed");

    // Retrieve all maps from the backend
    const autoMap    = payload?.auto_pass_features || {};
    const toolingMap = payload?.auto_tooling || {};
    const actualsMap = payload?.auto_actuals || {};
    const remarksMap = payload?.auto_remarks || {}; // Retrieved and defined here

    // Build map: featureKey -> [rowIdx...]
    const featureToRows = new Map();
    const uniq = (rows || []).map((_, i) => i);

    for (const idx of uniq) {
      const raw =
        values?.[`cell-bubble-${idx}`] ??
        values?.[`cell-char-${idx}`] ??
        values?.[`Feature #-${idx}`] ??
        values?.[`feature-${idx}`] ??
        "";
      const key = __normalizeFeatureNo(raw);
      if (!key) continue;

      if (!featureToRows.has(key)) featureToRows.set(key, []);
      featureToRows.get(key).push(idx);

      const digitsOnly = key.replace(/\D+/g, "");
      if (digitsOnly && digitsOnly !== key) {
        if (!featureToRows.has(digitsOnly)) featureToRows.set(digitsOnly, []);
        featureToRows.get(digitsOnly).push(idx);
      }
    }

    // Collect matches (by normalized feature key)
    const hits = [];
    Object.keys(autoMap).forEach(k => {
      const found = featureToRows.get(k);
      if (found && found.length) hits.push({ k, rows: found });
    });

    if (!hits.length) {
      console.log("Manual sheet: no Attribute/Pass matches.");
      if (eOrFiles?.target) eOrFiles.target.value = "";
      setManualSheetLoading(false);
      return;
    }

    // Auto-select Attribute + Pass
    setResultsValue(prev => {
      const next = { ...prev };
      hits.forEach(h => h.rows.forEach(r => { next[r] = "Attribute"; }));
      return next;
    });
    setSecondaryResults(prev => {
      const next = { ...prev };
      hits.forEach(h => h.rows.forEach(r => { 
        const actualVal = actualsMap[h.k];
        next[r] = actualVal || "Pass";
      }));
      return next;
    });

    // --- PATCH CONSTRUCTION START ---

    // 1. Tooling Patch (Field 10)
    const toolingPatch = {};
    const pickToolingKey = (rowIdx) => {
      const rowKeys = Object.keys(values || {}).filter(k =>
        k.startsWith(`${rowIdx}-`) || k.endsWith(`-${rowIdx}`)
      );
      const hit = rowKeys.find(k => /tool|qualif|instrument|gauge/i.test(k));
      if (hit) return [hit];
      return [ `cell-${rowIdx}-5` ];
    };
    
    if (toolingMap && Object.keys(toolingMap).length) {
      hits.forEach(h => {
        const txt = toolingMap[h.k];
        if (!txt) return;
        h.rows.forEach(r => {
          const candidates = pickToolingKey(r);
          candidates.forEach(keyName => {
            const already = valuesRef.current?.[keyName];
            if (!already || String(already).trim() === "") {
              toolingPatch[keyName] = txt;
            }
          });
        });
      });
    }

    // 2. Comments/Remarks Patch (Field 12) – Robust NAN-safe version
const commentsPatch = {};
if (remarksMap && Object.keys(remarksMap).length) {
  hits.forEach(h => {
    const manualCommentRaw = remarksMap[h.k];
    const manualComment = String(manualCommentRaw ?? "").trim();

    // Skip empty, hyphen, NaN, or undefined-like values
    if (
      !manualComment ||
      manualComment === "-" ||
      manualComment.toLowerCase() === "nan" ||
      manualComment.toLowerCase() === "undefined" ||
      manualComment.toLowerCase() === "null"
    ) {
      return;
    }

    h.rows.forEach(r => {
      const keyName = `cell-${r}-7`; // comment field
      const existingRaw = valuesRef.current?.[keyName];
      const existing = String(existingRaw ?? "").trim();

      // Replace only if IPS comment is empty, "-", "NaN", or undefined
      const shouldReplace =
        !existing ||
        existing === "-" ||
        existing.toLowerCase() === "nan" ||
        existing.toLowerCase() === "undefined" ||
        existing.toLowerCase() === "null";

      if (shouldReplace) {
        commentsPatch[keyName] = manualComment;
      }
    });
  });
}


    // --- PATCH CONSTRUCTION END ---
    
    // 3. Apply all updates (Tooling + Comments)
    if (Object.keys(toolingPatch).length || Object.keys(commentsPatch).length) {
        setValues(prev => ({ 
            ...prev, 
            ...toolingPatch, 
            ...commentsPatch, 
        }));
    }

    console.log(`Manual sheet: auto-marked ${hits.length} features and filled tooling/comments where available.`);
    if (eOrFiles?.target) eOrFiles.target.value = "";
  } catch (err) {
    console.error(err);
    alert(err?.message || "Manual inspection upload failed");
  } finally {
    // Stop loading spinner
    setManualSheetLoading(false);
  }
};



// --- END: add inside Form3SetupScreen component ---


 

const getFeatureRawForRow = useCallback(
  (rowIndex) =>
    (values?.[`cell-bubble-${rowIndex}`] ||
     values?.[`cell-char-${rowIndex}`] ||
     "").toString(),
  [values]
);

const getVariableAutoValueForRow = useCallback(
  (rowIndex) => {
    const featureRaw = getFeatureRawForRow(rowIndex);
    const key = normalizeFeatureNo(featureRaw);
    const v = secondaryResults?.[rowIndex] ?? (key ? cmmMap?.[key] : "");
    return pickFirstActual(v);
  },
  [getFeatureRawForRow, secondaryResults, cmmMap]
);

// If you keep dynamic row count:
const getAllRowIndices = useCallback(() => {
  const idx = new Set();
  Object.keys(values || {}).forEach((k) => {
    const m =
      k.match(/^cell-(?:char|bubble)-(\d+)$/) ||
      k.match(/^cell-(\d+)-\d+$/) ||
      k.match(/^req-(?:desc|tol)-(\d+)$/);
    if (m && m[1]) idx.add(parseInt(m[1], 10));
  });
  if (typeof rows === "number" && rows > 0) {
    for (let r = 1; r <= rows; r++) idx.add(r);
  }
  return Array.from(idx);
}, [values, rows]);

useEffect(() => {
  const groups = {};
  const rowIndices = getAllRowIndices();

  for (const r of rowIndices) {
    if (resultsValue?.[r] !== "Variable") continue;

    const featureRaw = getFeatureRawForRow(r);
    const base = getSeriesBase(featureRaw);
    if (!base) continue;

    const valStr = getVariableAutoValueForRow(r);
    const num = numberFromValue(valStr);
    if (!Number.isFinite(num)) continue;

    if (!groups[base]) groups[base] = [];
    groups[base].push(num);
  }

  const ext = {};
  for (const [base, arr] of Object.entries(groups)) {
    if (arr.length < 2) continue;          // only color true series
   let min = arr[0], max = arr[0];
    for (let i = 1; i < arr.length; i++) {
      if (arr[i] < min) min = arr[i];
      if (arr[i] > max) max = arr[i];
    }
    if (min === max) continue;              // all identical values â†’ no highlight
    ext[base] = { min, max };
  }
  setSeriesExtrema(ext);
}, [resultsValue, secondaryResults, getAllRowIndices, getFeatureRawForRow, getVariableAutoValueForRow]);

const getRequirementsForRow = useCallback((rowIndex) => {
  const tol = (values[`req-tol-${rowIndex}`] || "").toLowerCase();

  switch (tol) {
    case "symmetrical":
      return {
        toleranceType: "symmetrical",
        nominal: values[`req-sym-nom-${rowIndex}`],
        plus:    values[`req-sym-tol-${rowIndex}`],
      };

    case "bilateral":
      return {
        toleranceType: "bilateral",
        nominal: values[`req-bilat-nom-${rowIndex}`],
        plus:    values[`req-bilat-high-${rowIndex}`],
        minus:   values[`req-bilat-low-${rowIndex}`],
      };

    case "unilateral upper":
      // absolute â‰¤ threshold
      return { toleranceType: "unilateral upper", upper: values[`req-upper-${rowIndex}`] };

    case "unilateral lower":
      // absolute â‰¥ threshold
      return { toleranceType: "unilateral lower", lower: values[`req-lower-${rowIndex}`] };

    case "basic dimension":
      return { toleranceType: "basic dimension", nominal: values[`req-basic-${rowIndex}`] };

    case "range inclusive":
      return {
        toleranceType: "range inclusion",
        min: values[`req-range-low-${rowIndex}`],
        max: values[`req-range-up-${rowIndex}`],
      };

    default:
      return { toleranceType: "none" };
  }
}, [values]);

// % deviation from the relevant bound when OUT OF RANGE.
// Returns a number (0..âˆž) or null if we can't compute.
function deviationPercentFromBound(x, model) {
  if (!model || x == null) return null;

  // choose the violated bound based on the model
  let bound = null;
  if (model.kind === "band") {
    if (x < model.lo) bound = model.lo;
    else if (x > model.hi) bound = model.hi;
    else return 0; // in range
  } else if (model.kind === "lte") {
    if (x <= model.threshold) return 0;
    bound = model.threshold;
  } else if (model.kind === "gte") {
    if (x >= model.threshold) return 0;
    bound = model.threshold;
  } else if (model.kind === "eq") {
    // treat the target value as the "bound"
    bound = model.threshold;
    if (Math.abs(x - bound) <= EPS) return 0;
  } else {
    return null;
  }

  // guard against 0 to avoid division-by-zero explosions
  const denom = Math.abs(bound) > EPS ? Math.abs(bound) : 1;
  return Math.abs((x - bound) / denom) * 100;
}

// REPLACE your existing getSeriesStyleForRow with this:
const getSeriesStyleForRow = useCallback(
  (rowIndex) => {
    // Only color for Variable
    if (resultsValue?.[rowIndex] !== "Variable") return {};

    // Feature + series extrema you already compute
    const featureRaw = getFeatureRawForRow(rowIndex);
    const base = getSeriesBase(featureRaw);
    const ext = base ? seriesExtrema?.[base] : null;

    // Measured value in Field 9 (Variable)
    const measured = numberFromValue(getVariableAutoValueForRow(rowIndex));
    if (!Number.isFinite(measured)) return {};

    // ---- Field 8 acceptance (from your tolerance dropdown) ----
    // Try to read requirements for this row. If you store them elsewhere,
    // replace the line below with your own getter.
    const req = getRequirementsForRow(rowIndex);


    const model = acceptanceModel(req);                 // uses your helper
    const inRange = passesAcceptance(measured, model);  // true | false | null

    // --- helpers ---
    const EPS_LOCAL = 1e-9;
    const isEq = (a, b) => a != null && b != null && Math.abs(a - b) <= EPS_LOCAL;

    // ---------------- Independent feature numbers ----------------
    // No series extrema (or only one item): only color when OUT of range (light red)
    
 // helper to style MUI TextField root
const root = (bg, dark=false) => ({
  "& .MuiInputBase-root": { backgroundColor: bg },
  ...(dark ? { "& .MuiInputBase-input": { color: "#fff" } } : {}),
});

// ---------------- Independent feature numbers ----------------
if (!ext || ext.min === ext.max || (ext.count != null && ext.count < 2)) {
  if (inRange === false) {
    // NEW: near-miss = yellow if within 10% of the violated bound
    const pct = deviationPercentFromBound(measured, model);
    if (pct != null && pct <= 10) {
      return root("#FEF08A"); // yellow
    }
    return root("#F87171");   // red (as before)
  }
  return {};
}


    // ---------------- Series feature numbers ----------------
    const { min, max } = ext;

    // If value is max in the series
    if (isEq(measured, max)) {
   return inRange === false ? root("#F472B6", true) : root("#5282B8", true);
 }

    // If value is min in the series
    if (isEq(measured, min)) {
   return inRange === false ? root("#FCE7F3") : root("#e6f2ff");
 }

    // Non-extreme series values: no color
    return {};
  },
  [
    resultsValue,
    getFeatureRawForRow,
    seriesExtrema,
    getVariableAutoValueForRow,
    rows,                   // include if you use rows[rowIndex]?.requirements
  ]
);

// put this near your other useCallback helpers (same place you have getSeriesStyleForRow)
const getAttributeStyleForRow = useCallback((rowIndex) => {
  // Only color when this row is Attribute
  if ((resultsValue?.[rowIndex] ?? "") !== "Attribute") return {};

  const raw = (secondaryResults?.[rowIndex] ?? "")
    .toString()
    .trim()
    .toLowerCase();

  const isPass = raw === "pass" || raw === "ok";
  const isFail = raw === "fail" || raw === "not ok" || raw === "nok" || raw === "ng";

  if (!isPass && !isFail) return {};

  // Color ONLY the selectâ€™s inner content + outline (not the root/container)
  return {
    backgroundColor: "unset", // important: do NOT color the root
    "& .MuiSelect-select": {
      backgroundColor: isPass ? "#c8e6c9" : "#ffcdd2", // green/red chip
      color: isFail ? "#b00020" : undefined,
      fontWeight: 600,
    },
    "& .MuiOutlinedInput-notchedOutline": {
      borderColor: isPass ? "#2e7d32" : "#b00020",
    },
  };
}, [resultsValue, secondaryResults]);








  // Tracks the current page index
const [rowsPerPage, setRowsPerPage] = useState(50); // Number of rows per page
const displayedRows = rows.slice(
  page * rowsPerPage,
  page * rowsPerPage + rowsPerPage
);
//const trueRowIndex = page * rowsPerPage + rowIndex;
  // ---- auto-scroll refs/hooks ----
const rowsEndRef = useRef(null);
const cmmInputRef = useRef(null);

useEffect(() => {
  if (rowsEndRef.current) {
    rowsEndRef.current.scrollIntoView({ behavior: "smooth" });
  }
}, [rows]);  // rows is your state array
// --------------------------------


  const goToForm2 = () => {
    if (location.state && location.state.form2Data) {
      navigate("/form2setup", {
        state: {
          form2Data: location.state.form2Data,
        },
      });
    } else {
      navigate("/form2setup");
    }
  };
  
useEffect(() => {
    const savedFull = sessionStorage.getItem("form3Data");
    const savedTop = sessionStorage.getItem("form3Top");
    const fullSavedObj = savedFull ? JSON.parse(savedFull) : null;
    const topSavedObj = savedTop ? JSON.parse(savedTop) : {};

    const fromForm2 = {
      partNumber: location.state?.form2Data?.partNumber || topSavedObj.partNumber || "",
      partName: location.state?.form2Data?.partName || topSavedObj.partName || "",
      serialNumber: location.state?.form2Data?.serialNumber || topSavedObj.serialNumber || "",
      fairIdentifier: location.state?.form2Data?.fairIdentifier || topSavedObj.fairIdentifier || "",
    };

    try {
      sessionStorage.setItem("form3Top", JSON.stringify(fromForm2));
    } catch (e) {}

    // ðŸš© Corrected Logic starts here
    let restoredValues = {};
    if (fullSavedObj) {
      // Restore all values from a full save
      restoredValues = {
        ...fullSavedObj,
        "top-0": fromForm2.partNumber,
        "top-1": fromForm2.partName,
        "top-2": fromForm2.serialNumber,
        "top-3": fromForm2.fairIdentifier,
      };
      
      // âœ… Count rows from the saved data and update the `rows` state
      let maxRowIndex = -1;
      Object.keys(fullSavedObj).forEach(key => {
        // Find keys that match the table cells, e.g., 'cell-0-1', 'cell-1-5', etc.
        const match = key.match(/^cell-char-(\d+)|cell-bubble-(\d+)|cell-(\d+)-(\d+)|req-desc-(\d+)|req-tol-(\d+)/);
        if (match) {
          const rowIndex = parseInt(match[1] || match[2] || match[3] || match[5] || match[6], 10);
          if (rowIndex > maxRowIndex) {
            maxRowIndex = rowIndex;
          }
        }
      });
      
      // If data for multiple rows was found, update the `rows` state
      if (maxRowIndex >= 0) {
        const newRows = Array.from({ length: maxRowIndex + 1 }, (_, i) => ({ id: i + 1 }));
        setRows(newRows);
      }
      
      // âœ… Also restore the `resultsValue` and `secondaryResults`
      const savedResultsValue = JSON.parse(sessionStorage.getItem("resultsValue") || "{}");
      const savedSecondaryResults = JSON.parse(sessionStorage.getItem("secondaryResults") || "{}");
      const savedExtraField = JSON.parse(sessionStorage.getItem("extraField") || "{}");
      
      setResultsValue(savedResultsValue);
      setSecondaryResults(savedSecondaryResults);
      setExtraField(savedExtraField);

    } else {
      // No full save yet, only initialize the top 4 fields
      restoredValues = {
        "top-0": fromForm2.partNumber,
        "top-1": fromForm2.partName,
        "top-2": fromForm2.serialNumber,
        "top-3": fromForm2.fairIdentifier,
      };
    }

    setValues(prev => ({ ...prev, ...restoredValues }));
  }, [location.state, setRows]); // Added setRows to the dependency array



  const performAction = (action) => {
    if (action === "save") {
      sessionStorage.setItem("form3Data", JSON.stringify(values));
      sessionStorage.setItem("resultsValue", JSON.stringify(resultsValue));
      sessionStorage.setItem("secondaryResults", JSON.stringify(secondaryResults));
      sessionStorage.setItem("extraField", JSON.stringify(extraField));

    // Also persist top 4 separately
    try {
      const top = {
        partNumber: values["top-0"] || "",
        partName: values["top-1"] || "",
        serialNumber: values["top-2"] || "",
        fairIdentifier: values["top-3"] || "",
      };
      sessionStorage.setItem("form3Top", JSON.stringify(top));
    } catch (e) {}

    alert("Form 3 data saved locally!");
  } else if (action === "back") {
    navigate("/form2setup", { state: { form3Data: values } });
    try {
      const top = {
        partNumber: values["top-0"] || "",
        partName: values["top-1"] || "",
        serialNumber: values["top-2"] || "",
        fairIdentifier: values["top-3"] || "",
      };
      sessionStorage.setItem("form3Top", JSON.stringify(top));
    } catch (e) {}
  } else if (action === "next") {
    navigate("/form4setup", { state: { form3Data: values } });
    try {
      const top = {
        partNumber: values["top-0"] || "",
        partName: values["top-1"] || "",
        serialNumber: values["top-2"] || "",
        fairIdentifier: values["top-3"] || "",
      };
      sessionStorage.setItem("form3Top", JSON.stringify(top));
    } catch (e) {}
  }
};


 // ---- Results change with auto-fill for Variable (REPLACE) ----
 const handleResultsChange = (rowIndex, value) => {
  setResultsValue(prev => ({ ...prev, [rowIndex]: value }));

  if (value === "Variable") {
    // Use balloon/feature number from the row to look up in CMM map
    const featureRaw =
      values[`cell-bubble-${rowIndex}`] || values[`cell-char-${rowIndex}`] || "";
    const key = normalizeFeatureNo(featureRaw);
    const autoVal = pickFirstActual((key && cmmMap[key]) ? cmmMap[key] : "");

    setSecondaryResults(prev => ({ ...prev, [rowIndex]: autoVal }));
  } else {
    // Behave exactly as before for non-variable
    setSecondaryResults(prev => ({ ...prev, [rowIndex]: null }));
  }
};



  const handleSecondaryResultsChange = (rowIndex, value) => {
    setSecondaryResults(prev => ({ ...prev, [rowIndex]: value }));
  };
  
  const handleCellChange = (name, value) => {
    setValues(prev => ({ ...prev, [name]: value }));
  };
  // Turn "(105.0,3385.0)" -> "(105,3385)" and "3385.0" -> "3385"
const normalizeCombinedId = (s) => {
  const str = String(s || "").trim();
  // If it's a tuple "(prog,op)"
  const m = str.match(/^\(\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*\)$/);
  if (m) {
    const prog = m[1].replace(/\.0+$/, "");
    const op = m[2].replace(/\.0+$/, "");
    return `(${prog},${op})`;
  }
  // Otherwise, strip trailing .0 from any lone number(s)
  return str.replace(/\b(\d+)\.0+\b/g, "$1");
};


  const handleIpsUpload = async (e) => {
  const file = e.target.files?.[0];
  if (!file) return;

  // ✅ reset per upload
  window.__featureProgramMap = {};
  window.__featureMetaMap = {};

  setIpsFile(file);
  setIpsLoading(true);

  try {
    const formData = new FormData();
    formData.append("file", file);

    const response = await fetch("http://127.0.0.1:5000/api/extract-text", {
      method: "POST",
      body: formData,
    });

    // Collect parsed items here regardless of mode (JSON or stream)
    const items = [];

    // ---- Prefer simple JSON if available
    try {
      const data = await response.clone().json();

      if (Array.isArray(data.extracted_data)) {
        items.push(...data.extracted_data);
      } else if (typeof data.extracted_text === "string") {
        // PDF fallback text only — you can show this somewhere
        console.warn("Only extracted_text received (no structured rows).");
        // e.g. showToast("No structured rows found in IPS; showing raw text.");
        // You could store it: setRawText(data.extracted_text);
        setIpsLoading(false);
        return;
      } else {
        console.warn("Unexpected JSON payload shape:", data);
      }
    } catch {
      // ---- Fallback: attempt stream parsing (useful if you later call /api/extract-text-stream)
      if (!response.body) throw new Error("No response body");

      const reader = response.body.getReader();
      const decoder = new TextDecoder();
      let buffer = "";
      let firstBatch = true;

      while (true) {
        const { value, done } = await reader.read();
        if (done) break;

        buffer += decoder.decode(value, { stream: true });

        // peel complete objects
        const parts = buffer.split(/}\s*,\s*/);
        for (let i = 0; i < parts.length - 1; i++) {
          const chunk =
            (i === 0 && firstBatch
              ? parts[i].replace(/^\{"extracted_data":\[/, "")
              : parts[i]) + "}";

          firstBatch = false;
          try {
            const item = JSON.parse(chunk);
            items.push(item);
          } catch {
            // incomplete JSON fragment; wait for more data
          }
        }

        buffer = parts[parts.length - 1];
      }
    }

    // === Consolidate by base feature ===
    const featureProgramMap = window.__featureProgramMap;
    const featureMetaMap = window.__featureMetaMap;

    for (const item of items) {
      // ✅ base feature is the numeric prefix of feature_no
      const rawFeature = String(item.feature_no || "").trim();
      const baseFeatureMatch = rawFeature.match(/^(\d+)/);
      const base = baseFeatureMatch ? baseFeatureMatch[1] : "";
      if (!base) continue;

      // init maps once
      if (!featureProgramMap[base]) featureProgramMap[base] = new Set();
      if (!featureMetaMap[base]) featureMetaMap[base] = { 
          ref: new Set(), 
          descSet: new Set(), 
          instSet: new Set(),
          dimension: "", // ADDED
          lsl: "",       // ADDED
          usl: "",       // ADDED
          unit: "",      // ADDED
      };

      // In case of duplicate features, keep the first non-empty value for the new fields.
      const existingMeta = featureMetaMap[base];
      
      if (item.dimension && !existingMeta.dimension) existingMeta.dimension = item.dimension;
      if (item.lsl && !existingMeta.lsl) existingMeta.lsl = item.lsl;
      if (item.usl && !existingMeta.usl) existingMeta.usl = item.usl;
      if (item.unit && !existingMeta.unit) existingMeta.unit = item.unit;


      // ✅ backend already returns "(PID,OP)" or "" for IPS; just use it
      const combinedRaw = String(item.cmm_program_id || "").trim();
      const combined = normalizeCombinedId(combinedRaw);
      if (combined) featureProgramMap[base].add(combined);


      // merge refs and descs
      if (item.drawing_ref) existingMeta.ref.add(item.drawing_ref);
      if (item.description) existingMeta.descSet.add(item.description);
      if (item.special_instructions) existingMeta.instSet.add(item.special_instructions);
    }

    // === Build final rows/values once ===
    const groupedValues = {};
    const bases = Object.keys(featureProgramMap).sort((a, b) => Number(a) - Number(b));
    const newRows = bases.map((_, i) => ({ id: i + 1 }));

    bases.forEach((base, idx) => {
      const progSet = featureProgramMap[base] || new Set();
      // optional: normalizeProgramId if you have it; otherwise join directly
      const combined = Array.from(progSet).join(", ");

      groupedValues[`cell-bubble-${idx}`] = base;
      groupedValues[`cell-cmm-program-id-${idx}`] = combined;

      const meta = featureMetaMap[base];

      // Existing IPS fields
      groupedValues[`cell-${idx}-1`] = Array.from(meta.ref).join(", ");
      // pick first non-empty description deterministically
      groupedValues[`req-desc-${idx}`] = Array.from(meta.descSet)[0] || "";

      const commentsParts = [];
      const descriptions = Array.from(meta.descSet);
      const instructions = Array.from(meta.instSet);
      if (descriptions.length > 1) {
        commentsParts.push(...descriptions.slice(1));
    }
    // Add ALL special instructions
    if (instructions.length) {
        commentsParts.push(...instructions);
    }
    groupedValues[`cell-${idx}-7`] = commentsParts.join("\\n");

      // leave Char No. empty for manual entry
    groupedValues[`cell-char-${idx}`] = "";

      // === NEW: Map extracted values to the new placeholders ===
      // 1. Map Geometric Zone data to its column
      groupedValues[`req-gdt-dim-${idx}`] = meta.dimension;
      groupedValues[`req-gdt-lsl-${idx}`] = meta.lsl;
      groupedValues[`req-gdt-usl-${idx}`] = meta.usl;
      
      // Units field is already existing in the template, map to it.
      groupedValues[`req-units-${idx}`] = meta.unit;
      
      // 2. DETERMINE TOLERANCE TYPE AND MAP TO REQUIREMENT SECTION (COLUMN 8)
      const toleranceFields = determineToleranceFields(
          meta.dimension,
          meta.lsl,
          meta.usl
      );
      
      // Map Tolerance Type selection
      groupedValues[`req-tol-${idx}`] = toleranceFields.toleranceType;
      
      // Map Tolerance specific fields (Symmetrical, Bilateral, Unilateral, Basic)
      
      // Symmetrical fields (used by Case 1)
      groupedValues[`req-sym-nom-${idx}`] = toleranceFields.reqSymNom;
      groupedValues[`req-sym-tol-${idx}`] = toleranceFields.reqSymTol;
      
      // Bilateral fields (used by Case 2)
      groupedValues[`req-bilat-nom-${idx}`] = toleranceFields.reqBilatNom;
      groupedValues[`req-bilat-high-${idx}`] = toleranceFields.reqBilatHigh;
      groupedValues[`req-bilat-low-${idx}`] = toleranceFields.reqBilatLow;
      
      // Unilateral fields (Upper/Lower, used by Case 3 and Case 4)
      groupedValues[`req-upper-${idx}`] = toleranceFields.reqUpper;
      groupedValues[`req-lower-${idx}`] = toleranceFields.reqLower;
      
      // Basic dimension field (used by Case 5)
      groupedValues[`req-basic-${idx}`] = toleranceFields.reqBasic;
      
    });

    setRows(newRows);
    setValues((prev) => ({ ...prev, ...groupedValues }));
  } catch (err) {
    console.error("IPS upload failed", err);
    // showToast(err.message || "Upload failed");
  } finally {
    setIpsLoading(false);
  }
};

  

// 💾 Add this new state near your other useStates (top of Form3SetupScreen)
const [cmmFileOriginMap, setCmmFileOriginMap] = useState({});
const cmmFileOriginMapRef = useRef({});
useEffect(() => {
  cmmFileOriginMapRef.current = cmmFileOriginMap;
}, [cmmFileOriginMap]);

// 🧠 Updated CMM upload handler
// 🧠 Updated CMM upload handler — only mark "Variable" when updatedFromThisFile is true
const handleCmmUpload = async (e) => {
  const picked = Array.from(e?.target?.files ?? []);
  if (!picked.length) return;

  const fileKey = (f) => `${f.name}-${f.size}-${f.lastModified}`;

  const safeNormalizeKey = (k) => {
    const s = String(k || "").trim();
    const m = s.match(/^\(\s*(\d+)\s*,\s*(\d{3,6})\s*\)$/);
    return m ? `(${m[1]},${m[2]})` : s;
  };

  const parseProgramIdList = (cellValue) => {
    const s = String(cellValue || "");
    const tuples = s.match(/\(\s*\d+\s*,\s*\d{3,6}\s*\)/g) || [];
    const remainder = s.replace(/\(\s*\d+\s*,\s*\d{3,6}\s*\)/g, " ");
    const plains = remainder.match(/\b\d+\b/g) || [];
    const cleanTuples = tuples
      .map((t) => {
        const m = t.match(/\(\s*(\d+)\s*,\s*(\d{3,6})\s*\)/);
        return m ? `(${m[1]},${m[2]})` : null;
      })
      .filter(Boolean);
    return cleanTuples.length ? cleanTuples : plains;
  };

  const parseNumbers = (s) => {
    const m = String(s ?? "").match(/-?\d+(?:\.\d+)?/g);
    return m ? m.map(Number).filter((x) => !Number.isNaN(x)) : [];
  };

  // show file names (dedupe)
  setCmmFiles((prev) => {
    const seen = new Set(prev.map(fileKey));
    const deduped = picked.filter((f) => !seen.has(fileKey(f)));
    return [...prev, ...deduped];
  });

  setCmmLoading(true);
  try {
    const accProgramActualMap = {};
    const uploadedOps = new Set();

    for (const file of picked) {
      const fd = new FormData();
      fd.append("file", file);

      const res = await fetch("http://127.0.0.1:5000/api/parse-cmm", {
        method: "POST",
        body: fd,
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || `Failed to parse ${file.name}`);

      const mapRaw = data.program_actual_map || {};
      for (const [k, v] of Object.entries(mapRaw)) {
        const kk = safeNormalizeKey(k);
        accProgramActualMap[kk] = v;

        const m = kk.match(/^\(\d+,\s*(\d{3,6})\)$/);
        if (m) uploadedOps.add(m[1]);
      }
    }

    const currentValues = valuesRef.current || {};
    const rowIndices = Array.from(
      new Set(
        Object.keys(currentValues)
          .map((k) => (k.match(/^cell-(?:bubble|char|cmm-program-id)-(\d+)$/) || [])[1])
          .filter(Boolean)
          .map(Number)
      )
    );

    const newDropdowns = {};
    const newResults = {};
    const toolingPatch = {}; // 👈 to store file name updates

    for (const i of rowIndices) {
      const programCell = currentValues[`cell-cmm-program-id-${i}`];
      if (!programCell) continue;

      const ids = parseProgramIdList(programCell);
      const tupleOps = ids.map((id) => {
        const mm = String(id).match(/^\(\s*\d+\s*,\s*(\d{3,6})\s*\)$/);
        return mm ? mm[1] : null;
      });

      const actuals = ids.map((id) =>
        Number.parseFloat(accProgramActualMap[safeNormalizeKey(id)])
      );

      let updatedFromThisFile = false;

      if (ids.length === 1) {
        const val = actuals[0];
        if (!Number.isNaN(val)) {
          newResults[i] = val.toFixed(3);
          updatedFromThisFile = true;
        } else if (secondaryResults?.[i] != null) {
          newResults[i] = secondaryResults[i];
        }
      } else if (ids.length === 2) {
        const prevStr = secondaryResults?.[i] ?? "";
        const prevLines = String(prevStr).split(/\r?\n/);
        const lines = [null, null];

        for (let pos = 0; pos < 2; pos++) {
          const op = tupleOps[pos];
          const val = actuals[pos];
          const hasNew = op && uploadedOps.has(op) && !Number.isNaN(val);

          if (hasNew) {
            lines[pos] = val.toFixed(3);
            updatedFromThisFile = true;
          } else {
            lines[pos] = prevLines[pos] ?? "";
          }
        }

        newResults[i] = lines.join("\n");
      } else {
        const freshVals = ids
          .map((id) => Number.parseFloat(accProgramActualMap[safeNormalizeKey(id)]))
          .filter((v) => !Number.isNaN(v));

        if (freshVals.length === 0) {
          if (secondaryResults?.[i] != null) newResults[i] = secondaryResults[i];
          continue;
        }

        const newMin = Math.min(...freshVals);
        const newMax = Math.max(...freshVals);
        const prevStr = secondaryResults?.[i] ?? "";
        const nums = parseNumbers(prevStr);
        let mergedMin = newMin;
        let mergedMax = newMax;

        if (nums.length >= 2) {
          const prevMin = Math.min(...nums);
          const prevMax = Math.max(...nums);
          mergedMin = Math.min(prevMin, newMin);
          mergedMax = Math.max(prevMax, newMax);
        } else if (nums.length === 1) {
          const prev = nums[0];
          mergedMin = Math.min(prev, newMin);
          mergedMax = Math.max(prev, newMax);
        }

        newResults[i] = `${mergedMin.toFixed(3)}\n${mergedMax.toFixed(3)}`;
        updatedFromThisFile = true;
      }

      // 👇 Only mark dropdown as "Variable" if row was updated from this file
      if (updatedFromThisFile) {
        newDropdowns[i] = "Variable";

        // 👇 Fill Designed / Qualified Tooling column only if updated
        const toolingKey = `cell-${i}-5`; // Adjust if your tooling column index differs
        const currentVal = currentValues[toolingKey];
        if (!currentVal || String(currentVal).trim() === "") {
          toolingPatch[toolingKey] = picked[picked.length - 1].name;
        }
      }
    }

    // Apply updates
    setResultsValue((prev) => {
      const merged = { ...prev };
      for (const [iStr, v] of Object.entries(newDropdowns)) {
        if (!merged[iStr]) merged[iStr] = v;
      }
      return merged;
    });

    setSecondaryResults((prev) => ({ ...prev, ...newResults }));

    // ✅ Update tooling cells with file names
    if (Object.keys(toolingPatch).length) {
      setValues((prev) => ({ ...prev, ...toolingPatch }));
    }
  } catch (err) {
    console.error("❌ Error parsing CMM:", err);
    alert(err.message || "Error processing CMM file");
  } finally {
    setCmmLoading(false);
    if (e?.target) e.target.value = "";
  }
};




  
const handlePdfExport = () => {
    
  // =========================================================================
  // 1. HELPER FUNCTIONS (COPIED FROM Form3SetupScreen.js)
  // =========================================================================
  
  
  const EPS_LOCAL = 1e-9;
  
  function toNum(v) {
      if (v === "" || v == null) return null;
      const n = Number(String(v).replace(/[^\d.+-]/g, ""));
      return Number.isFinite(n) ? n : null;
  }

  const numberFromValue = (val) => {
      if (val == null) return NaN;
      const m = String(val).match(/[+-]?\d+(?:\.\d+)?/);
      return m ? parseFloat(m[0]) : NaN;
  };
  
  const pickFirstActual = (val) => {
      if (!val) return "";
      if (Array.isArray(val)) return String(val[0] ?? "").trim();
      const s = String(val).trim();
      const m = s.match(/[+-]?\d+(?:\.\d+)?/);
      if (m) return m[0];
      return s.split(/[,;|\s/]+/)[0].trim();
  };
  
  const getSeriesBase = (feat) => {
      if (!feat) return "";
      const m = String(feat).trim().match(/^(\d+)/);
      return m ? m[1] : "";
  };

  const isEq = (a, b) => a != null && b != null && Math.abs(a - b) <= EPS_LOCAL;

  // --- Core Acceptance Logic ---
  function acceptanceModel(req) {
      if (!req || !req.toleranceType) return { mode: "none", kind: "none" };

      const mode = (req.toleranceType || "").toLowerCase();
      const nominal = toNum(req.nominal);
      const plus = toNum(req.plus);
      const minus = toNum(req.minus);
      const minv = toNum(req.min);
      const maxv = toNum(req.max);

      switch (mode) {
          case "symmetrical":
              if (nominal == null || plus == null) return { mode, kind: "none" };
              return { mode, kind: "band", lo: nominal - plus, hi: nominal + plus };

          case "bilateral":
              if (nominal == null) return { mode, kind: "none" };
              return {
                  mode,
                  kind: "band",
                  lo: minus == null ? nominal : nominal - minus,
                  hi: plus == null ? nominal : nominal + plus,
              };
          case "unilateral upper": {
              const upperAbs = toNum(req.upper);
              if (upperAbs != null) return { mode, kind: "lte", threshold: upperAbs };
              // Fallback logic not implemented for PDF as it relies on nominal/plus fields
              return { mode, kind: "none" }; 
          }
          case "unilateral lower": {
              const lowerAbs = toNum(req.lower);
              if (lowerAbs != null) return { mode, kind: "gte", threshold: lowerAbs };
              // Fallback logic not implemented for PDF as it relies on nominal/minus fields
              return { mode, kind: "none" }; 
          }
          case "basic dimension": {
              if (nominal == null) return { mode, kind: "none" };
              return { mode, kind: "eq", threshold: nominal };
          }

          case "range inclusion":
              if (minv == null || maxv == null) return { mode, kind: "none" };
              return {
                  mode,
                  kind: "band",
                  lo: Math.min(minv, maxv),
                  hi: Math.max(minv, maxv),
              };

          default:
              return { mode: "none", kind: "none" };
      }
  }

  function passesAcceptance(measured, model) {
      const x = toNum(measured);
      if (x == null || !model || model.kind === "none") return null;

      switch (model.kind) {
          case "band":
              return x + EPS >= model.lo && x - EPS <= model.hi;
          case "lte":
              return x + EPS <= model.threshold;
          case "gte":
              return x + EPS >= model.threshold;
          case "eq":
              return Math.abs(x - model.threshold) <= EPS;
          default:
              return null;
      }
  }
  
  function deviationPercentFromBound(x, model) {
      if (!model || x == null) return null;

      let bound = null;
      if (model.kind === "band") {
          if (x < model.lo) bound = model.lo;
          else if (x > model.hi) bound = model.hi;
          else return 0;
      } else if (model.kind === "lte") {
          if (x - EPS <= model.threshold) return 0;
          bound = model.threshold;
      } else if (model.kind === "gte") {
          if (x + EPS >= model.threshold) return 0;
          bound = model.threshold;
      } else if (model.kind === "eq") {
          bound = model.threshold;
          if (Math.abs(x - bound) <= EPS) return 0;
      } else {
          return null;
      }

      const denom = Math.abs(bound) > EPS ? Math.abs(bound) : 1;
      return Math.abs((x - bound) / denom) * 100;
  }

  const getRequirementsForRow = (rowIndex) => {
      const tol = (values[`req-tol-${rowIndex}`] || "").toLowerCase();

      switch (tol) {
          case "symmetrical":
              return {
                  toleranceType: "symmetrical",
                  nominal: values[`req-sym-nom-${rowIndex}`],
                  plus: values[`req-sym-tol-${rowIndex}`],
              };

          case "bilateral":
              return {
                  toleranceType: "bilateral",
                  nominal: values[`req-bilat-nom-${rowIndex}`],
                  plus: values[`req-bilat-high-${rowIndex}`],
                  minus: values[`req-bilat-low-${rowIndex}`],
              };

          case "unilateral upper":
              return { toleranceType: "unilateral upper", upper: values[`req-upper-${rowIndex}`] };

          case "unilateral lower":
              return { toleranceType: "unilateral lower", lower: values[`req-lower-${rowIndex}`] };

          case "basic dimension":
              return { toleranceType: "basic dimension", nominal: values[`req-basic-${rowIndex}`] };

          case "range inclusion":
              return {
                  toleranceType: "range inclusion",
                  min: values[`req-range-low-${rowIndex}`],
                  max: values[`req-range-up-${rowIndex}`],
              };

          default:
              return { toleranceType: "none" };
      }
  };
  
  const getFeatureRawForRow = (rowIndex) =>
      (values?.[`cell-bubble-${rowIndex}`] ||
       values?.[`cell-char-${rowIndex}`] ||
       "").toString();

  // =========================================================================
  // 2. SERIES EXTREMA CALCULATION (NEEDED FOR SERIES COLORING)
  // =========================================================================
  
  // This replicates the useEffect that calculates seriesExtrema in your component
  const calculateSeriesExtrema = () => {
      const groups = {};
      const rowIndices = rows.map((_, i) => i); // indices are 0-based for the rows array

      for (const r of rowIndices) {
          const index = r;
          // Only consider rows set to "Variable"
          if (resultsValue?.[index] !== "Variable") continue;

          const featureRaw = getFeatureRawForRow(index);
          const base = getSeriesBase(featureRaw);
          if (!base) continue;

          // Get the value that was put into the secondaryResults, or just the main value
          const valStr = pickFirstActual(secondaryResults?.[index] ?? values[`cell-${index}-4`] ?? "");
          const num = numberFromValue(valStr);
          if (!Number.isFinite(num)) continue;

          if (!groups[base]) groups[base] = [];
          groups[base].push(num);
      }

      const ext = {};
      for (const [base, arr] of Object.entries(groups)) {
          if (arr.length < 2) continue;
          let min = arr[0], max = arr[0];
          for (let i = 1; i < arr.length; i++) {
              if (arr[i] < min) min = arr[i];
              if (arr[i] > max) max = arr[i];
          }
          if (min === max) continue;
          ext[base] = { min, max };
      }
      return ext;
  };
  
  const seriesExtrema = calculateSeriesExtrema();

  // =========================================================================
  // 3. CORE PDF COLORING LOGIC (MAPPING FRONT-END TO PDF RGB)
  // =========================================================================
  
  const getPDFColorCodes = (rowIndex) => {
      let fillRgb = [255, 255, 255]; // Default: White
      let textRgb = [51, 51, 51];    // Default: Dark Gray/Black

      // --- ATTRIBUTE Logic (Attribute coloring takes precedence) ---
      if (resultsValue?.[rowIndex] === "Attribute") {
          const raw = (secondaryResults?.[rowIndex] ?? "")
              .toString()
              .trim()
              .toLowerCase();
          const isFail = raw === "fail" || raw === "failed" || raw === "ng" || raw === "no" || raw === "not ok" || raw === "nok";

          if (isFail) {
              // F87171 (Red)
              fillRgb = [248, 113, 113];
              textRgb = [255, 255, 255]; // White text
          }
          return { fill: fillRgb, text: textRgb };
      }

      // --- VARIABLE Logic ---
      if (resultsValue?.[rowIndex] === "Variable") {
          const featureRaw = getFeatureRawForRow(rowIndex);
          const base = getSeriesBase(featureRaw);
          const ext = base ? seriesExtrema?.[base] : null;

          // Get the value that was put into the secondaryResults, or just the main value
          const valStr = pickFirstActual(secondaryResults?.[rowIndex] ?? values[`cell-${rowIndex}-4`] ?? "");
          const measured = numberFromValue(valStr);
          if (!Number.isFinite(measured)) return { fill: fillRgb, text: textRgb };

          const req = getRequirementsForRow(rowIndex);
          const model = acceptanceModel(req);
          const inRange = passesAcceptance(measured, model); // true | false | null

          // 1. Independent Feature Coloring (No series, or series of 1)
          if (!ext || ext.min === ext.max || (ext.count != null && ext.count < 2)) {
              if (inRange === false) { // OUT OF RANGE
                  const pct = deviationPercentFromBound(measured, model);
                  if (pct != null && pct <= 10) {
                      // #FEF08A (Yellow: Near Miss)
                      fillRgb = [254, 240, 138];
                      textRgb = [0, 0, 0];
                  } else {
                      // #FEE2E2 (Light Red: Fail)
                      fillRgb = [254, 226, 226];
                      textRgb = [51, 51, 51];
                  }
              }
              // If inRange is true or null, it falls through to the default white
              return { fill: fillRgb, text: textRgb };
          }


          // 2. Series Feature Coloring (Min/Max highlights)
          const { min, max } = ext;

          if (isEq(measured, max)) {
              if (inRange === false) {
                  // #F472B6 (Dark Pink: Max Out)
                  fillRgb = [244, 114, 182];
                  textRgb = [255, 255, 255]; // White text
              } else {
                  // #5282B8 (Dark Blue: Max In)
                  fillRgb = [82, 130, 184];
                  textRgb = [255, 255, 255]; // White text
              }
          } else if (isEq(measured, min)) {
              if (inRange === false) {
                  // #FCE7F3 (Light Pink: Min Out)
                  fillRgb = [252, 231, 243];
                  textRgb = [51, 51, 51];
              } else {
                  // #e6f2ff (Light Blue: Min In)
                  fillRgb = [230, 242, 255];
                  textRgb = [51, 51, 51];
              }
          }

          // Non-extreme series values: falls through to default white
          return { fill: fillRgb, text: textRgb };
      }
      
      // Final default for all other cases (e.g., 'Not Applicable' or blank)
      return { fill: fillRgb, text: textRgb };
  };
  
  // =========================================================================
  // 4. PDF GENERATION LOGIC (WITH NEW COLORS APPLIED)
  // =========================================================================

  console.log('Values object:', values);
  const doc = new jsPDF("p", "mm", "a4");
  let yPos = 15;
  const margin = 10;
  const pageWidth = doc.internal.pageSize.getWidth();

  doc.setFont("helvetica");
  doc.setTextColor(51, 51, 51);

  // ---------- Title ----------
  doc.setFontSize(12);
  doc.setFont("helvetica", "normal");
  doc.text(
      "Form 3: Characteristic Accountability, Verification and Compatibility Evaluation",
      pageWidth / 2,
      yPos,
      { align: "center" }
  );
  yPos += 10;

  // ---------- Utility functions (drawBox, calculateBoxHeight) ----------
  const drawBox = (label, value, x, y, width, height) => {
      doc.setFontSize(8);
      doc.setFont("helvetica", "normal");
      doc.text(label, x + 2, y + 4);
      doc.setFontSize(10);
      doc.setFont("helvetica", "bold");
      const lines = doc.splitTextToSize(value || "", width - 4);
      doc.rect(x, y, width, height);
      doc.text(lines, x + 2, y + 8);
  };

  const calculateBoxHeight = (value, width, minHeight) => {
      const lines = doc.splitTextToSize(value || "", width - 4);
      const textHeight = lines.length * 4;
      return Math.max(minHeight, textHeight + 6);
  };

  // ---------- Top Fields ----------
  const fieldWidth = (pageWidth - margin * 2) / 4;
  const topFields = [
      { label: "1. Part Number", value: values["top-0"] || "" },
      { label: "2. Part Name", value: values["top-1"] || "" },
      { label: "3. Serial Number", value: values["top-2"] || "" },
      { label: "4. FAIR Identifier", value: values["top-3"] || "" },
  ];

  const maxTopHeight = Math.max(
      ...topFields.map((f) => calculateBoxHeight(f.value, fieldWidth, 10))
  );
  topFields.forEach((field, i) => {
      drawBox(
          field.label,
          field.value,
          margin + i * fieldWidth,
          yPos,
          fieldWidth,
          maxTopHeight
      );
  });
  yPos += maxTopHeight + 5;
  
  // ---------- Table Drawing ----------
  const headers = [
      "5. Char. No.",
      "6. Reference Location",
      "7. Characteristic Designator",
      "8. Requirement",
      "9. Results", // Index 4
      "10. Designed / Qualified Tooling",
      "11. Nonconformance Number",
      "12. Additional Data / Comments",
      "13. CMM Program ID", // Index 8
      "14. Geometric Tolerance Zone", // Index 9
  ];

  const drawTable = () => {
      if (yPos + 20 > doc.internal.pageSize.getHeight() - margin) {
          doc.addPage();
          yPos = margin;
      }

      doc.setFontSize(11);
      doc.setFont("helvetica", "bold");
      doc.text("Characteristics", margin, yPos);
      yPos += 5;

      doc.setFontSize(8);
      doc.setFont("helvetica", "bold");
      const tableWidth = pageWidth - margin * 2;
      const colWidths = [
          tableWidth * 0.07, // Char. No.
          tableWidth * 0.12, // Ref Location
          tableWidth * 0.10, // Characteristic Designator
          tableWidth * 0.22, // Requirement (Reduced size)
          tableWidth * 0.12, // Results (Index 4)
          tableWidth * 0.10, // Tooling
          tableWidth * 0.08, // Nonconformance
          tableWidth * 0.10, // Comments
          tableWidth * 0.07, // CMM Program ID (Index 8)
          tableWidth * 0.04, // Geometric Tolerance Zone (Placeholder size)
      ];

      const headerHeight = 12;
      let x = margin;
      headers.forEach((header, i) => {
          doc.rect(x, yPos, colWidths[i], headerHeight);
          const headerLines = doc.splitTextToSize(header, colWidths[i] - 2);
          const headerYOffset = (headerHeight - headerLines.length * 3.5) / 2;
          doc.text(headerLines, x + 1, yPos + 4 + headerYOffset);
          x += colWidths[i];
      });
      yPos += headerHeight;

      doc.setFontSize(8);
      doc.setFont("helvetica", "normal");

      // Iterate through rows using the index for data access
      rows.forEach((_, index) => {
          // ... (Requirement text calculation remains the same)
          let requirementText = `${values[`req-desc-${index}`] || ""}`;
          
          const tolType = values[`req-tol-${index}`];
          
          if (tolType === "Symmetrical") {
              const nominal = values[`req-sym-nom-${index}`] || "";
              const tol = values[`req-sym-tol-${index}`] || "";
              if (nominal && tol) {
                  requirementText += `\n${nominal} +/- ${tol}`;
              }
          } else if (tolType === "Bilateral") {
              const nominal = values[`req-bilat-nom-${index}`] || "";
              const highTol = values[`req-bilat-high-${index}`] || "";
              const lowTol = values[`req-bilat-low-${index}`] || "";
              const highTolFormatted = parseFloat(highTol) >= 0 ? `+${highTol}` : highTol;
              const lowTolFormatted = parseFloat(lowTol) <= 0 ? lowTol : `-${lowTol}`;
              if (nominal) {
                  requirementText += `\n${nominal}`;
              }
              requirementText += `,${highTolFormatted},${lowTolFormatted}`;
          } else if (tolType === "Unilateral Upper") {
              const upper = values[`req-upper-${index}`] || "";
              requirementText += `\n <= ${upper}`;
          } else if (tolType === "Unilateral Lower") {
              const lower = values[`req-lower-${index}`] || "";
              requirementText += `\n >= ${lower}`;
          } else if (tolType === "Basic Dimension") {
              const basic = values[`req-basic-${index}`] || "";
              requirementText += `\n${basic}`;
          } else if (tolType === "Range Inclusive") {
              const rangeUp = values[`req-range-up-${index}`] || "";
              const rangeLow = values[`req-range-low-${index}`] || "";
              requirementText += `\n${rangeLow}-${rangeUp}`;
          }

          if (values[`req-units-${index}`]) {
              requirementText += `\nUnits: ${values[`req-units-${index}`]}`;
          }
          
          const gdt = values[`req-gdt-${index}`];
          let gdtText = "";
          if (typeof gdt === "string" && !gdt.startsWith("data:image/")) {
              gdtText = gdt;
          } else if (gdt?.text) {
              gdtText = gdt.text;
          }
          if (gdtText) {
              requirementText += `\nGD&T: ${gdtText}`;
          }
          
          // NEW FIELDS - Dimension, LSL, USL (Now in their own column, but print for safety/reference)
          const dim = values[`req-gdt-dim-${index}`];
          const lsl = values[`req-gdt-lsl-${index}`];
          const usl = values[`req-gdt-usl-${index}`];
          
          // The Geometric Tolerance Zone values for the new Column 14 (Index 9)
          const geometricZoneText = `Dim: ${dim||'-'} LSL: ${lsl||'-'} USL: ${usl||'-'}`;


          let hasImage = false;
          let gdtSnapshot = null;

          if (gdt?.snapshot) {
              hasImage = true;
              gdtSnapshot = gdt.snapshot;
          }
          // ... (End of requirement text calculation)

          // Result values (Field 9)
          let resultText = secondaryResults[index] || values[`cell-${index}-4`] || "";
          
          // Collect all cell texts to determine the max height
          const textLines = [
              doc.splitTextToSize(values[`cell-bubble-${index}`] || "", colWidths[0] - 2), // Char No
              doc.splitTextToSize(values[`cell-${index}-1`] || "", colWidths[1] - 2),   // Ref Location
              doc.splitTextToSize(extraField[`${index}-2`] || "", colWidths[2] - 2),   // Designator
              doc.splitTextToSize(requirementText, colWidths[3] - 2),                    // Requirement
              doc.splitTextToSize(resultText, colWidths[4] - 2),                         // Results (Index 4)
              doc.splitTextToSize(values[`cell-${index}-5`] || "", colWidths[5] - 2),   // Tooling
              doc.splitTextToSize(values[`cell-${index}-6`] || "", colWidths[6] - 2),   // Nonconformance
              doc.splitTextToSize(values[`cell-${index}-7`] || "", colWidths[7] - 2),   // Comments
              doc.splitTextToSize(values[`cell-cmm-program-id-${index}`] || "", colWidths[8] - 2), // CMM Program ID (Index 8)
              doc.splitTextToSize(geometricZoneText, colWidths[9] - 2), // Geometric Zone (Index 9)
          ];
          
          const cellHeights = textLines.map((lines) => lines.length * 4.5);
          
          let requirementCellHeight = cellHeights[3];
          let gdtImageHeight = 0;
          if (hasImage) {
              // Estimate image height, assuming a max width of colWidths[3]
              // This is an approximation since jsPDF doesn't calculate aspect ratio on its own without loading the image
              gdtImageHeight = 20; // safe default
              requirementCellHeight += gdtImageHeight + 2;
          }
          cellHeights[3] = requirementCellHeight; // Update Height for Requirement

          const rowHeight = Math.max(10, ...cellHeights);

          // Add new page if not enough space
          if (yPos + rowHeight > doc.internal.pageSize.getHeight() - margin) {
              doc.addPage();
              yPos = margin;
              // Redraw headers on new page
              doc.setFontSize(8);
              doc.setFont("helvetica", "bold");
              let xHeader = margin;
              headers.forEach((header, i) => {
                  doc.rect(xHeader, yPos, colWidths[i], headerHeight);
                  const headerLines = doc.splitTextToSize(header, colWidths[i] - 2);
                  const headerYOffset = (headerHeight - headerLines.length * 3.5) / 2;
                  doc.text(headerLines, xHeader + 1, yPos + 4 + headerYOffset);
                  xHeader += colWidths[i];
              });
              yPos += headerHeight;
          }


          let xCurrent = margin;
          textLines.forEach((lines, i) => {
              const cellWidth = colWidths[i];
              const cellY = yPos;
              const textYPos = cellY + 4;
              const textHeightInCell = lines.length * 4.5;
              
              // --- Apply Coloring to Results Column (Index 4) ---
              if (i === 4) {
                  const { fill: fillRgb, text: textRgb } = getPDFColorCodes(index);
                  
                  // 1. Set fill color and draw the filled rectangle ('F')
                  doc.setFillColor(fillRgb[0], fillRgb[1], fillRgb[2]);
                  doc.rect(xCurrent, cellY, cellWidth, rowHeight, 'F'); 

                  // 2. REDRAW THE BORDER (DIVIDER LINES)
                  // Set draw color to black (or your preferred border color) and draw the stroke ('S')
                  doc.setDrawColor(0, 0, 0); // Black borders
                  doc.rect(xCurrent, cellY, cellWidth, rowHeight, 'S'); 
                  
                  // 3. Set text color
                  doc.setTextColor(textRgb[0], textRgb[1], textRgb[2]);

              } else {
                  // All other columns only draw the border
                  doc.rect(xCurrent, cellY, cellWidth, rowHeight);
                  doc.setTextColor(51, 51, 51); // Default text color
              }
              
              doc.setFontSize(8);
              doc.setFont("helvetica", "normal");
              
              doc.text(lines, xCurrent + 2, textYPos);

              // Handle GD&T Image inside Requirement column (index 3)
              if (i === 3 && hasImage) {
                  try {
                      let tempImg = new Image();
                      tempImg.src = gdtSnapshot;
                      const aspectRatio = tempImg.height / tempImg.width;
                      let imgWidth = cellWidth - 4;
                      let imgHeight = imgWidth * aspectRatio;
                      
                      // Limit image height to prevent overflow, but use the full rowHeight
                      if (imgHeight > rowHeight - textHeightInCell - 6) {
                          imgHeight = rowHeight - textHeightInCell - 6;
                          imgWidth = imgHeight / aspectRatio;
                      }

                      doc.addImage(
                          gdtSnapshot,
                          "PNG",
                          xCurrent + 2,
                          textYPos + textHeightInCell,
                          imgWidth,
                          imgHeight
                      );
                  } catch (e) {
                      doc.text("Image load error", xCurrent + 2, textYPos + textHeightInCell + 10);
                  }
              }

              xCurrent += cellWidth;
          });

          yPos += rowHeight;
      });

      yPos += 5;
  };
  drawTable();

  // ---------- Save ----------
  doc.save("Form3_FAIR.pdf");
};

const generateExcel = () => {
  const form1Data = [
      ["Form 1"],
      ["Field", "Value"],
      ["Part Number", values["top-0"] || ""],
      ["Part Name", values["top-1"] || ""],
      ["Serial Number", values["top-2"] || ""],
      ["FAIR ID", values["top-3"] || ""],
  ];

  const form3HeaderRow1 = [
      "5. Char. No.",
      "6. Reference Location",
      "7. Characteristic Designator",
      "8. Requirement",
      "",
      "",
      "",
      "9. Results",
      "10. Tooling",
      "11. Nonconformance No.",
      "12. Comments",
      "13. CMM Program ID",
      "14. Geometric Tolerance Zone", // Added new column to Excel export
  ];

  const form3HeaderRow2 = [
      "",
      "",
      "",
      "Description / Note text",
      "Specification",
      "GD&T Callout",
      "Unit of measurement",
      "",
      "",
      "",
      "",
      "",
      "Dimension / LSL / USL", // Added new sub-header
  ];

  const form3Data = [
      ["Form 3 - Characteristic Accountability, Verification and Compatibility Evaluation"],
      form3HeaderRow1,
      form3HeaderRow2,
      ...rows.map((_, index) => {
          let results = secondaryResults[index] || resultsValue[index] || "";

          const characteristicDesignator = extraField[`${index}-2`] || "";
          const tolType = values[`req-tol-${index}`] || "";
          let specificationText = "";
          let gdtText = "";

          if (tolType === "Symmetrical") {
              const nominal = values[`req-sym-nom-${index}`] || "";
              const tol = values[`req-sym-tol-${index}`] || "";
              if (nominal && tol) {
                  specificationText = `${nominal} +/- ${tol}`;
              }
          } else if (tolType === "Bilateral") {
              const nominal = values[`req-bilat-nom-${index}`] || "";
              const highTol = values[`req-bilat-high-${index}`] || "";
              const lowTol = values[`req-bilat-low-${index}`] || "";
              const highTolFormatted = parseFloat(highTol) >= 0 ? `+${highTol}` : highTol;
              const lowTolFormatted = parseFloat(lowTol) <= 0 ? lowTol : `-${lowTol}`;
              if (nominal) {
                  specificationText += `${nominal}`;
              }
              specificationText += `,${highTolFormatted},${lowTolFormatted}`;
          } else if (tolType === "Unilateral Upper") {
              const upper = values[`req-upper-${index}`] || "";
              specificationText = `\u2264 ${upper}`; // Unicode for <=
          } else if (tolType === "Unilateral Lower") {
              const lower = values[`req-lower-${index}`] || "";
              specificationText = `\u2265 ${lower}`; // Unicode for >=
          } else if (tolType === "Basic Dimension") {
              const basic = values[`req-basic-${index}`] || "";
              specificationText = basic;
          } else if (tolType === "Range Inclusive") {
              const rangeUp = values[`req-range-up-${index}`] || "";
              const rangeLow = values[`req-range-low-${index}`] || "";
              specificationText = `${rangeLow}-${rangeUp}`;
          }

          const gdtValue = values[`req-gdt-${index}`];
          if (typeof gdtValue === "object" && gdtValue.text) {
              gdtText = gdtValue.text;
          } else if (typeof gdtValue === "string") {
              gdtText = gdtValue;
          }
          
          // Geometric Tolerance Zone Values
          const dim = values[`req-gdt-dim-${index}`] || "";
          const lsl = values[`req-gdt-lsl-${index}`] || "";
          const usl = values[`req-gdt-usl-${index}`] || "";
          const geometricZoneText = `Dim: ${dim} / LSL: ${lsl} / USL: ${usl}`;


          const unit = values[`req-units-${index}`] || "";
          const combinedCharNo = values[`cell-bubble-${index}`] || "";
          const cmmProgramId = values[`cell-cmm-program-id-${index}`] || "";


          return [
              combinedCharNo,
              values[`cell-${index}-1`] || "",
              characteristicDesignator,
              values[`req-desc-${index}`] || "",
              specificationText,
              gdtText,
              unit,
              results,
              values[`cell-${index}-5`] || "",
              values[`cell-${index}-6`] || "",
              values[`cell-${index}-7`] || "",
              cmmProgramId,
              geometricZoneText // New column 14 content
          ];
      })
  ];

  const wb = XLSX.utils.book_new();
  const form1Sheet = XLSX.utils.aoa_to_sheet(form1Data);
  const form3Sheet = XLSX.utils.aoa_to_sheet(form3Data);

  if (!form3Sheet["!merges"]) form3Sheet["!merges"] = [];
  form3Sheet["!merges"].push({ s: { r: 0, c: 0 }, e: { r: 0, c: 12 } }); // Expanded merge for title

  // Merge headers for multi-row headers
  form3Sheet["!merges"].push({ s: { r: 1, c: 0 }, e: { r: 2, c: 0 } }); // Char No
  form3Sheet["!merges"].push({ s: { r: 1, c: 1 }, e: { r: 2, c: 1 } }); // Ref Location
  form3Sheet["!merges"].push({ s: { r: 1, c: 2 }, e: { r: 2, c: 2 } }); // Designator
  form3Sheet["!merges"].push({ s: { r: 1, c: 3 }, e: { r: 1, c: 6 } }); // Requirement Span
  form3Sheet["!merges"].push({ s: { r: 1, c: 7 }, e: { r: 2, c: 7 } }); // Results
  form3Sheet["!merges"].push({ s: { r: 1, c: 8 }, e: { r: 2, c: 8 } }); // Tooling
  form3Sheet["!merges"].push({ s: { r: 1, c: 9 }, e: { r: 2, c: 9 } }); // Nonconformance
  form3Sheet["!merges"].push({ s: { r: 1, c: 10 }, e: { r: 2, c: 10 } }); // Comments
  form3Sheet["!merges"].push({ s: { r: 1, c: 11 }, e: { r: 2, c: 11 } }); // CMM Program ID
  form3Sheet["!merges"].push({ s: { r: 1, c: 12 }, e: { r: 2, c: 12 } }); // Geometric Zone


  XLSX.utils.book_append_sheet(wb, form1Sheet, "Form 1");
  XLSX.utils.book_append_sheet(wb, form3Sheet, "Form 3");

  const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  saveAs(new Blob([wbout], { type: "application/octet-stream" }), "Form3_FAIR.xlsx");
};
    

  return (
    <Box sx={{ padding: 4, backgroundColor: '#f5f5f5', minHeight: '100vh', color: 'black' }}>
      <Typography variant="h6" gutterBottom>
        Form 3: Characteristic Accountability, Verification and Compatibility Evaluation
      </Typography>
      
{/* ---- Upload IPS ---- */}
<Box mb={3}>
  <Typography variant="subtitle1" sx={{ fontWeight: 600, mb: 1 }}>
    Upload IPS
  </Typography>

  <Box sx={{ display: "flex", alignItems: "center", gap: 1.5, flexWrap: "wrap" }}>
    <Button variant="outlined" component="label" disabled={ipsLoading}>
      {ipsLoading ? "Processing..." : "Upload IPS"}
      <input
        type="file"
        hidden
        onChange={handleIpsUpload}
        accept=".pdf,.jpg,.jpeg,.png,.xls,.xlsx,.xlsm,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      />
    </Button>

    {/* Filename sits directly beside the IPS button (or below on wrap) */}
    {ipsFile && (
      <Typography
        variant="body2"
        sx={{ color: "primary.main", textDecoration: "underline", cursor: "pointer" }}
        onClick={() => window.open(URL.createObjectURL(ipsFile), "_blank")}
      >
        {ipsFile.name}
      </Typography>
    )}
  </Box>
</Box>


<Box mb={3}>
  <Typography variant="subtitle1" sx={{ fontWeight: 600, mb: 1 }}>
    Upload CMM Report
  </Typography>

  <Box sx={{ display: "flex", alignItems: "center", gap: 1.5, flexWrap: "wrap" }}>
    <Button variant="outlined" component="label" disabled={cmmLoading}>
      {cmmLoading ? "Processing..." : "Upload CMM (you can pick multiple)"}
      <input
  type="file"
  hidden
  multiple
  onChange={handleCmmUpload}
  onClick={(ev) => (ev.target.value = null)}
  accept=".xls,.xlsx,.xlsm,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
/>

    </Button>

    {/* Optional count beside the button */}
    {cmmFiles.length > 0 && (
      <Typography variant="body2">
        {cmmFiles.length} file{cmmFiles.length > 1 ? "s" : ""} added
      </Typography>
    )}
  </Box>

  {/* Show ALL picked files instead of only last one */}
  {cmmFiles.length > 0 && (
    <Box mt={1} sx={{ display: "flex", gap: 1, flexWrap: "wrap" }}>
      {cmmFiles.map((f) => (
        <Chip
          key={fileKey(f)}
          label={f.name}
          variant="outlined"
          onClick={() => window.open(URL.createObjectURL(f), "_blank")}
          onDelete={() =>
            setCmmFiles((prev) =>
              prev.filter((x) => fileKey(x) !== fileKey(f))
            )
          }
        />
      ))}
    </Box>
  )}
</Box>

{/* ===== Manual Inspection Upload (add directly below the CMM block) ===== */}
<Box mb={3}>
  <Typography variant="subtitle1" sx={{ fontWeight: 600, mb: 1 }}>
    Upload Manual Inspection Sheet
  </Typography>

  <Box sx={{ display: "flex", alignItems: "center", gap: 1.5, flexWrap: "wrap" }}>
    <Button
      variant="outlined"
      component="label"
      disabled={manualSheetLoading}
    >
      {manualSheetLoading ? "Processing..." : "Upload Manual Inspection Sheet"}
      <input
        type="file"
        hidden
        multiple
        accept=".xls,.xlsx"
        onChange={(e) => e.target.files && handleUploadManualSheets(e.target.files)}
      />
    </Button>

    {manualFiles.length > 0 && (
      <Typography variant="body2">
        {manualFiles.length} file{manualFiles.length > 1 ? "s" : ""} added
      </Typography>
    )}
  </Box>

  {manualFiles.length > 0 && (
    <Box mt={1} sx={{ display: "flex", gap: 1, flexWrap: "wrap" }}>
      {manualFiles.map((f) => (
        <Chip
          key={f.name}
          label={f.name}
          variant="outlined"
          onClick={() => window.open(URL.createObjectURL(f), "_blank")}
          onDelete={() =>
            setManualFiles((prev) => prev.filter((x) => x.name !== f.name))
          }
        />
      ))}
    </Box>
  )}
</Box>
<Dialog open={manualSheetLoading}>
  <DialogContent sx={{ display: "flex", alignItems: "center", gap: 2 }}>
    <CircularProgress />
    <Typography>Parsing Manual Inspection Sheet...</Typography>
  </DialogContent>
</Dialog>



<Dialog open={cmmLoading}>
  <DialogContent sx={{ display: "flex", alignItems: "center", gap: 2 }}>
    <CircularProgress />
    <Typography>Parsing CMM report...</Typography>
  </DialogContent>
</Dialog>




<Dialog open={ipsLoading}>
  <DialogContent sx={{ display: 'flex', alignItems: 'center', gap: 2 }}>
    <CircularProgress /> 
    <Typography>Extracting IPS data...</Typography>
  </DialogContent>
</Dialog>




      <Box mb={3} display="flex" flexWrap="wrap" gap={2}>
        {['1.Part Number', '2.Part Name', '3.Serial Number', '4.FAIR Identifier'].map((label, index) => (
          <Box key={index} sx={{ width: 220 }}>
            <SmartTextField
              label={label}
              name={`top-${index}`}
              formData={values[`top-${index}`] || ''}
              setField={handleCellChange}
            />
          </Box>
        ))}
      </Box>

      <TableContainer component={Paper} sx={{ backgroundColor: 'white', overflowX: 'auto' }}>
        <Table sx={{ tableLayout: 'auto' }}>
<TableHead>
  <TableRow>
    {[
      '5.Char. No.', 
      '6.Reference Location', 
      '7.Characteristic Designator',
      '8.Requirement', 
      '9.Results', 
      '10.Designed / Qualified Tooling',
      '11.Nonconformance Number', 
      '12.Additional Data / Comments',
      '13.CMM Program ID', // <-- New position: index 8
      '14.Geometric Tolerance Zone' // <-- New position: index 9
    ].map((header, i) => {
      // --- Existing logic unchanged ---
      
      // Update Widths for Requirement (Column 8, index 3)
      if (header === '8.Requirement') {
        return (
          <TableCell
            key={i}
            sx={{
              color: 'black',
              fontWeight: 'bold',
              border: '1px solid #ddd',
              width: "350px", // Reduced width
              minWidth: "350px", // Reduced minWidth
              textAlign: "center"
            }}
          >
            <Typography variant="subtitle1" sx={{ fontWeight: 'bold' }}>
              {header}
            </Typography>
          </TableCell>
        );
      }

      // Add/Update Widths for the last two new columns (Index 8 and 9)
      if (
        header === '10.Designed / Qualified Tooling' ||
        header === '11.Nonconformance Number' ||
        header === '12.Additional Data / Comments' ||
        header === '13.CMM Program ID' || // Index 8
        header === '14.Geometric Tolerance Zone' // Index 9
      ) {
        return (
          <TableCell
            key={i}
            sx={{
              color: 'black',
              fontWeight: 'bold',
              border: '1px solid #ddd',
              width: header === '14.Geometric Tolerance Zone' ? "200px" : "120px",
              minWidth: header === '14.Geometric Tolerance Zone' ? "200px" : "120px",
              textAlign: "center"
            }}
          >
            <Typography variant="subtitle1" sx={{ fontWeight: 'bold' }}>
              {header}
            </Typography>
          </TableCell>
        );
      }
      
      return (
        <TableCell
          key={i}
          sx={{ color: 'black', fontWeight: 'bold', border: '1px solid #ddd' }}
        >
          {header}
        </TableCell>
      );
    })}
    <TableCell sx={{ color: 'black', fontWeight: 'bold', border: '1px solid #ddd', width: "50px" }} /> {/* Control column */}
  </TableRow>
</TableHead>



<TableBody>
  {/* [CHANGE 2: Change Array size to 10 for columns 5-14 (index 0-9)] */}
  

  {displayedRows.map((row, rowIndex) => { 
    const trueRowIndex = page * rowsPerPage + rowIndex;
    
    return (
      <TableRow key={row.id}>
        {Array(10).fill().map((_, colIndex) => {
          const renderCell = () => {
            if (colIndex === 0) { 
              return (
                <Box sx={{ display: 'flex', flexDirection: 'column', gap: 1 }}>
                  <SmartTextField
                    label="Operation No."
                    name={`cell-char-${trueRowIndex}`}
                    formData={values[`cell-char-${trueRowIndex}`] || ''}
                    setField={handleCellChange}
                  />
                  <SmartTextField
                    label="Balloon No"
                    name={`cell-bubble-${trueRowIndex}`}
                    formData={values[`cell-bubble-${trueRowIndex}`] || ''}
                    setField={handleCellChange}
                  />
                </Box>
              );
            }
            if (colIndex === 1) { // 6. Reference Location
                return (
                    <SmartTextField
                        label=""
                        name={`cell-${trueRowIndex}-${colIndex}`}
                        formData={values[`cell-${trueRowIndex}-${colIndex}`] || ''}
                        setField={handleCellChange}
                        multiline
                        rows={2}
                    />
                );
            }
            if (colIndex === 2) { // 7. Characteristic Designator
              return (
                <FormControl fullWidth size="small">
                  <Select
                    value={extraField[`${trueRowIndex}-2`] || ''}
                    onChange={(e) => setExtraField(prev => ({
                      ...prev,
                      [`${trueRowIndex}-2`]: e.target.value
                    }))}
                     sx={{
   
   color: 'black',
   '.MuiOutlinedInput-notchedOutline': { borderColor: 'lightgray' },
   '.MuiSvgIcon-root': { color: 'black' }
 }}

                  >
                    {['Minor', 'Note', 'Significant', 'Critical'].map(opt => (
                      <MenuItem key={opt} value={opt}>{opt}</MenuItem>
                    ))}
                  </Select>
                </FormControl>
              );
            }
            if (colIndex === 3) { // 8. Requirement
              return (
                <Box
                  sx={{
                    display: "grid",
                    gridTemplateColumns: "1fr 2.5fr 0.8fr",
                    border: "1px solid #ddd",
                    "& > div": {
                      borderRight: "1px solid #ddd",
                      padding: 1,
                    },
                    "& > div:last-child": { borderRight: "none" },
                  }}
                >
                  {/* Description */}
                  <Box>
                    <Typography
                      variant="caption"
                      sx={{ fontWeight: "bold", display: "block", mb: 0.5, textAlign: "center", width: "100px", minWidth: "100px" }}
                    >
                      Description
                    </Typography>
                    <SmartTextField
                      label=""
                      name={`req-desc-${trueRowIndex}`}
                      formData={values[`req-desc-${trueRowIndex}`] || ""}
                      setField={handleCellChange}
                      multiline
                      rows={3}
                    />
                  </Box>
                  {/* Specification */}
                  <Box>
                    <Typography
                      variant="caption"
                      sx={{ fontWeight: "bold", display: "block", mb: 0.5, textAlign: "center" }}
                    >
                      Specification
                    </Typography>
                    <FormControl size="small" fullWidth sx={{ mb: 1 }}>
                      <Select
                        value={values[`req-tol-${trueRowIndex}`] || ""}
                        onChange={(e) => handleCellChange(`req-tol-${trueRowIndex}`, e.target.value)}
                        displayEmpty
                      >
                        <MenuItem value="">Tolerance Type</MenuItem>
                        <MenuItem value="Symmetrical">Symmetrical</MenuItem>
                        <MenuItem value="Bilateral">Bilateral</MenuItem>
                        <MenuItem value="Unilateral Upper">Unilateral Upper</MenuItem>
                        <MenuItem value="Unilateral Lower">Unilateral Lower</MenuItem>
                        <MenuItem value="Basic Dimension">Basic Dimension</MenuItem>
                        <MenuItem value="Range Inclusive">Range Inclusive</MenuItem>
                      </Select>
                    </FormControl>
                    {/* Conditional fields */}
                    {values[`req-tol-${trueRowIndex}`] === "Symmetrical" && (
                      <Box sx={{ display: "flex", gap: 1 }}>
                        <SmartTextField
                          label="Nominal"
                          name={`req-sym-nom-${trueRowIndex}`}
                          formData={values[`req-sym-nom-${trueRowIndex}`] || ""}
                          setField={handleCellChange}
                        />
                        <SmartTextField
                          label="High/Low Tol"
                          name={`req-sym-tol-${trueRowIndex}`}
                          formData={values[`req-sym-tol-${trueRowIndex}`] || ""}
                          setField={handleCellChange}
                        />
                      </Box>
                    )}
                    {values[`req-tol-${trueRowIndex}`] === "Bilateral" && (
                      <Box sx={{ display: "flex", gap: 1 }}>
                        <SmartTextField
                          label="Nominal"
                          name={`req-bilat-nom-${trueRowIndex}`}
                          formData={values[`req-bilat-nom-${trueRowIndex}`] || ""}
                          setField={handleCellChange}
                        />
                        <SmartTextField
                          label="High Tol"
                          name={`req-bilat-high-${trueRowIndex}`}
                          formData={values[`req-bilat-high-${trueRowIndex}`] || ""}
                          setField={handleCellChange}
                        />
                        <SmartTextField
                          label="Low Tol"
                          name={`req-bilat-low-${trueRowIndex}`}
                          formData={values[`req-bilat-low-${trueRowIndex}`] || ""}
                          setField={handleCellChange}
                        />
                      </Box>
                    )}
                    {values[`req-tol-${trueRowIndex}`] === "Unilateral Upper" && (
                      <SmartTextField
                        label="Upper Specification"
                        name={`req-upper-${trueRowIndex}`}
                        formData={values[`req-upper-${trueRowIndex}`] || ""}
                        setField={handleCellChange}
                      />
                    )}
                    {values[`req-tol-${trueRowIndex}`] === "Unilateral Lower" && (
                      <SmartTextField
                        label="Lower Specification"
                        name={`req-lower-${trueRowIndex}`}
                        formData={values[`req-lower-${trueRowIndex}`] || ""}
                        setField={handleCellChange}
                      />
                    )}
                    {values[`req-tol-${trueRowIndex}`] === "Basic Dimension" && (
                      <SmartTextField
                        label="Basic Value"
                        name={`req-basic-${trueRowIndex}`}
                        formData={values[`req-basic-${trueRowIndex}`] || ""}
                        setField={handleCellChange}
                      />
                    )}
                    {values[`req-tol-${trueRowIndex}`] === "Range Inclusive" && (
                      <Box sx={{ display: "flex", gap: 1 }}>
                        <SmartTextField
                          label="Upper Specification"
                          name={`req-range-up-${trueRowIndex}`}
                          formData={values[`req-range-up-${trueRowIndex}`] || ""}
                          setField={handleCellChange}
                        />
                        <SmartTextField
                          label="Lower Specification"
                          name={`req-range-low-${trueRowIndex}`}
                          formData={values[`req-range-low-${trueRowIndex}`] || ""}
                          setField={handleCellChange}
                        />
                      </Box>
                    )}
                    {/* GD&T Callout always visible */}
                    <SmartTextField
                      label="GD&T Callout"
                      name={`req-gdt-${trueRowIndex}`}
                      formData={values[`req-gdt-${trueRowIndex}`] || ""}
                      setField={handleCellChange}
                      allowSnapshot
                      sx={{ mt: 1 }}
                    />

                    {/* *** Geometric Tolerance Zone block is REMOVED from here *** */}
                  </Box>
                  {/* Units */}
                  <Box>
                    <Typography
                      variant="caption"
                      sx={{ fontWeight: "bold", display: "block", mb: 0.5, textAlign: "center" }}
                    >
                      Units
                    </Typography>
                    <FormControl size="small" fullWidth>
                      <Select
                        value={values[`req-units-${trueRowIndex}`] || ""}
                        onChange={(e) => handleCellChange(`req-units-${trueRowIndex}`, e.target.value)}
                        displayEmpty
                      >
                        <MenuItem value="">Units</MenuItem>
                        <MenuItem value="mm">mm</MenuItem>
                        <MenuItem value="in">in</MenuItem>
                        <MenuItem value="cm">cm</MenuItem>
                        <MenuItem value="deg">deg</MenuItem>
                      </Select>
                    </FormControl>
                  </Box>
                </Box>
              );
            }
            if (colIndex === 4) {
              const mainDropdown = (
                <FormControl fullWidth size="small">
                  <Select
                    value={resultsValue[trueRowIndex] || ''}
                    onChange={(e) => handleResultsChange(trueRowIndex, e.target.value)}
                    sx={{
                      color: 'black',
                      '.MuiOutlinedInput-notchedOutline': { borderColor: 'lightgray' },
                      '.MuiSvgIcon-root': { color: 'black' }
                    }}
                  >
                    <MenuItem value="">- Select -</MenuItem>
                    <MenuItem value="Variable">Variable</MenuItem>
                    <MenuItem value="Attribute">Attribute</MenuItem>
                    <MenuItem value="Not Reportable">Not Reportable</MenuItem>
                  </Select>
                </FormControl>
              );
             if (resultsValue[trueRowIndex] === 'Attribute') {
                
                // --- NEW Dynamic Rendering Logic for Attribute/Pass ---
                const secondaryValue = String(secondaryResults[trueRowIndex] || "");
                // Matches pure numbers/decimals optionally separated by a single slash
                const isNumericActual = secondaryValue.match(/^[+-]?\d+(?:\.\d+)?[/]?([+-]?\d+(?:\.\d+)?)*$/); 
                const actuals = isNumericActual ? secondaryValue.split('/') : [];

                // If actuals array has 1 or 2 purely numerical values, show Pass and the text fields
                if (actuals.length > 0 && actuals.length <= 2) {
                    return (
                        <Box>
                           {mainDropdown}
                           <Stack spacing={1} sx={{ mt: 1 }}>
                               
                               {/* --- NEW: Display the word 'Pass' in a read-only field --- */}
                               <SmartTextField
                                   label="Status"
                                   name={`attribute-status-${trueRowIndex}`}
                                   formData="Pass" // Hardcoded to Pass as per logic
                                   setField={() => {}} // No change allowed
                                   size="small"
                                   disabled={true} 
                                   sx={{
                                       // Apply styling to make 'Pass' stand out like a success chip
                                       "& .MuiInputBase-root": { backgroundColor: "#c8e6c9" }, 
                                       "& .MuiInputBase-input": { fontWeight: "bold" },
                                   }}
                               />
                               
                               {/* --- Display the numerical measured values --- */}
                               {actuals.map((val, idx) => (
                                   <SmartTextField
                                       key={idx}
                                       label={`Measured Value ${idx + 1}`}
                                       name={`attribute-actual-${trueRowIndex}-${idx}`}
                                       formData={val || ""}
                                       // Update the secondaryResults string with the new value
                                       setField={(name, newValue) => {
                                           const newActuals = [...actuals];
                                           const currentIdx = parseInt(name.split('-').pop(), 10); 
                                           newActuals[currentIdx] = String(newValue);

                                           // Re-join as a slash-separated string
                                           handleSecondaryResultsChange(trueRowIndex, newActuals.join('/'));
                                       }}
                                       size="small"
                                   />
                               ))}
                           </Stack>
                       </Box>
                    );
                }

                // Fallback (for non-numerical Attribute/Pass, like "Ra 1.6 Verified" or just "Pass")
                return (
                  <Box>
                    {mainDropdown}
                    <FormControl fullWidth size="small" sx={{ mt: 1 }}>
                      <InputLabel id={`attribute-label-${trueRowIndex}`}>Pass/Fail</InputLabel>
                      <Select
                        labelId={`attribute-label-${trueRowIndex}`}
                        value={secondaryResults[trueRowIndex] || ''}
                        onChange={(e) => handleSecondaryResultsChange(trueRowIndex, e.target.value)}
                        label="Pass/Fail"
                        sx={{
                            ...getAttributeStyleForRow(trueRowIndex), 
                            color: 'black',
                            '.MuiOutlinedInput-notchedOutline': { borderColor: 'lightgray' },
                            '.MuiSvgIcon-root': { color: 'black' }
                        }}
                      >
                        <MenuItem value="Pass">Pass</MenuItem>
                        <MenuItem value="Fail">Fail</MenuItem>
                      </Select>
                    </FormControl>
                  </Box>
                );
              } else if (resultsValue[trueRowIndex] === 'Variable') { // Starts the next logic block // Starts the next logic block
                return (
                  <Box>
                    {mainDropdown}
                  

<Box sx={{ mt: 1 }}>
  {String(secondaryResults[trueRowIndex] ?? "").includes("\n") ? (
    <Stack spacing={0.5}>
      {String(secondaryResults[trueRowIndex] ?? "")
        .split("\n")
        .filter(Boolean)
        .map((txt, idx) => (
          <Box
            key={idx}
            sx={{
              border: "1px solid",
              borderColor: "divider",
              borderRadius: 1,
              px: 1.25,
              py: 0.5,
              fontSize: 13,
            }}
          >
            {txt}
          </Box>
        ))}
    </Stack>
  ) : (
    <SmartTextField
      label="Enter Value"
      name={`secondary-result-${trueRowIndex}`}
      formData={secondaryResults[trueRowIndex] || ""}
      setField={(name, value) => handleSecondaryResultsChange(trueRowIndex, value)}
      size="small"
      sx={getSeriesStyleForRow(trueRowIndex)}
    />
  )}
</Box>


                  </Box>
                );
              } else {
                return mainDropdown;
              }
            }
            if (colIndex >= 5 && colIndex <= 7) { // 10, 11, 12
                // ... (Existing logic for these columns remains) ...
                return (
                    <SmartTextField
                        label=""
                        name={`cell-${trueRowIndex}-${colIndex}`}
                        formData={values[`cell-${trueRowIndex}-${colIndex}`] || ''}
                        setField={handleCellChange}
                        multiline
                        rows={colIndex === 7 ? 3 : 2}
                    />
                );
            }
            
            // [CHANGE 5: Add CMM Program ID (Column 13) at colIndex 8]
            if (colIndex === 8) { 
                return (
                    <SmartTextField
                        label="CMM Program ID"
                        name={`cell-cmm-program-id-${trueRowIndex}`}
                        formData={values[`cell-cmm-program-id-${trueRowIndex}`] || ""}
                        setField={(name, value) =>
                            setValues((prev) => ({ ...prev, [name]: value }))
                        }
                    />
                );
            }
            
            // [CHANGE 6: Add Geometric Tolerance Zone (Column 14) at colIndex 9]
            if (colIndex === 9) { 
                return (
                    <Box>
                        <Typography
                            variant="caption"
                            sx={{ fontWeight: "bold", display: "block", mb: 0.5, textAlign: "center" }}
                        >
                            Nominal / LSL / USL
                        </Typography>
                        <Box sx={{ display: "flex", flexDirection: "column", gap: 0.5, alignItems: "flex-start" }}>
                            {/* Dimension Field (Nominal) */}
                            <SmartTextField
                                label="Dimension"
                                name={`req-gdt-dim-${trueRowIndex}`}
                                formData={values[`req-gdt-dim-${trueRowIndex}`] || ""}
                                setField={handleCellChange}
                                sx={{ width: '100%' }}
                            />
                            {/* LSL and USL Fields side-by-side */}
                            <Box sx={{ display: "flex", gap: 1, width: '100%' }}>
                                <SmartTextField
                                    label="LSL"
                                    name={`req-gdt-lsl-${trueRowIndex}`}
                                    formData={values[`req-gdt-lsl-${trueRowIndex}`] || ""}
                                    setField={handleCellChange}
                                />
                                <SmartTextField
                                    label="USL"
                                    name={`req-gdt-usl-${trueRowIndex}`}
                                    formData={values[`req-gdt-usl-${trueRowIndex}`] || ""}
                                    setField={handleCellChange}
                                />
                            </Box>
                        </Box>
                    </Box>
                );
            }

            // Fallback for column 1 and 0 is handled above, but include a final robust fallback
             return (
                <SmartTextField
                    label=""
                    name={`cell-${trueRowIndex}-${colIndex}`}
                    formData={values[`cell-${trueRowIndex}-${colIndex}`] || ''}
                    setField={handleCellChange}
                    multiline
                    rows={2}
                />
            );
          };
          return (
            <TableCell key={colIndex} sx={{ border: '1px solid #ddd' }}>
              {renderCell()}
            </TableCell>
          );
        })}
        {/* Existing delete/add button column (now column 15) */}
        <TableCell sx={{ border: '1px solid #ddd', textAlign: 'center', whiteSpace: 'nowrap', p: 0.5 }}>
          <Stack direction="row" spacing={0.5} justifyContent="center" alignItems="center">
            <IconButton
              size="small"
              title="Add row above"
              onClick={() => addRowAbove(trueRowIndex)}
              sx={{ color: 'success.main' }}
            >
              <ArrowUpwardIcon fontSize="inherit" />
            </IconButton>
            <IconButton
              size="small"
              title="Add row below"
              onClick={() => addRowBelow(trueRowIndex)}
              sx={{ color: 'success.main' }}
            >
              <ArrowDownwardIcon fontSize="inherit" />
            </IconButton>
            <IconButton
              onClick={() => deleteRow(trueRowIndex)}
              size="small"
              title="Delete row"
              sx={{ color: 'red' }}
            >
              <DeleteIcon />
            </IconButton>
          </Stack>
        </TableCell>
      </TableRow>
    );
  })}
 
</TableBody>
        </Table>
      </TableContainer>

      <TablePagination
  rowsPerPageOptions={[10, 25, 50]}
  component="div"
  count={rows.length} // total number of rows
  rowsPerPage={rowsPerPage}
  page={page}
  onPageChange={(event, newPage) => setPage(newPage)}
  onRowsPerPageChange={(event) => {
    setRowsPerPage(parseInt(event.target.value, 10));
    setPage(0); // reset to the first page when rows per page changes
  }}
/>

<Box sx={{
  mt: 2,
  mb: 3,
  p: 2,
  borderRadius: 2,
  bgcolor: "#fff",
  boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
}}>
  <Box sx={{ display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 2 }}>
    {/* Order: Save â†’ Download â†’ Download PDF â†’ Submit â†’ Go to Form 2 */}
    <Button
      variant="contained"
      onClick={() => performAction("save")}
      sx={{ flex: 1, minWidth: "150px" }}
    >
      Save
    </Button>

    <Button
      variant="outlined"
      onClick={generateExcel}
      sx={{ flex: 1, minWidth: "150px" }}
    >
      Download Excel
    </Button>

    <Button
      variant="outlined"
      onClick={handlePdfExport}
      sx={{ flex: 1, minWidth: "150px" }}
    >
      Download PDF
    </Button>

    <Button
      variant="contained"
      color="success"
      onClick={handleSubmit}
      sx={{ flex: 1, minWidth: "150px" }}
    >
      Submit
    </Button>

    <Button
      variant="text"
      color="primary"
      onClick={goToForm2}
      sx={{ flex: 1, minWidth: "150px" }}
    >
      Go to Form 2
    </Button>
  </Box>
</Box>

    </Box>
  );
}
