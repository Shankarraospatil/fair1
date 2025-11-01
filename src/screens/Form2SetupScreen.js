// src/screens/Form2SetupScreen.js
import React, { useState, useRef, useEffect, useCallback } from 'react';
import {
  TextField,
  Typography,
  Grid,
  Box,
  Button,
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableRow,
  TableContainer,
  Paper,
  Stack,
  IconButton,
  InputAdornment,
  Dialog,
  DialogActions,
  DialogContent,
  DialogTitle,
  CircularProgress,
  MenuItem,
} from '@mui/material';
import { useNavigate, useLocation } from 'react-router-dom';
import MicIcon from '@mui/icons-material/Mic';
import CameraAltIcon from '@mui/icons-material/CameraAlt';
import AddIcon from '@mui/icons-material/Add';
import DeleteIcon from '@mui/icons-material/Delete';
import RotateLeftIcon from '@mui/icons-material/RotateLeft';
import RotateRightIcon from '@mui/icons-material/RotateRight';
import ZoomInIcon from '@mui/icons-material/ZoomIn';
import ZoomOutIcon from '@mui/icons-material/ZoomOut';
import RestartAltIcon from '@mui/icons-material/RestartAlt';
import ReactCrop from 'react-image-crop';
import 'react-image-crop/dist/ReactCrop.css';
import axios from 'axios';
import { Document, Page, pdfjs } from 'react-pdf';
import 'react-pdf/dist/Page/TextLayer.css';
import 'react-pdf/dist/Page/AnnotationLayer.css';
import { jsPDF } from 'jspdf';
import UploadFileIcon from '@mui/icons-material/UploadFile';
import CloseIcon from '@mui/icons-material/Close';
  import * as XLSX from 'xlsx';

function FieldWithDismissableHelper({ label, name, formData, setField, error, helperText, suggestions, sx }) {
  const [showHelper, setShowHelper] = React.useState(true);

  return (
    <SmartTextField
      label={label}
      name={name}
      formData={formData}
      setField={setField}
      error={error}
      helperText={
        showHelper && helperText ? (
          <Box display="flex" alignItems="center" justifyContent="space-between">
            <span>{helperText}</span>
            <IconButton
              size="small"
              onClick={() => setShowHelper(false)}
              sx={{ ml: 1 }}
            >
              <CloseIcon fontSize="small" />
            </IconButton>
          </Box>
        ) : ""
      }
      suggestions={suggestions}
      sx={sx}
    />
  );
}



// PDF.js worker setup
pdfjs.GlobalWorkerOptions.workerSrc = `//cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjs.version}/pdf.worker.min.js`;

const processSpokenText = (text) => {
  return text
    .replace(/\bhash\b/gi, '#')
    .replace(/\bhyphen\b/gi, '-')
    .replace(/\bdot\b/gi, '.')
    .replace(/\bslash\b/gi, '/')
    .replace(/\bcolon\b/gi, ':')
    .replace(/\bcomma\b/gi, ',')
    .replace(/\bat\b/gi, '@')
    .replace(/\bpercent\b/gi, '%')
    .replace(/\band\b/gi, '')
    .trim();
};
const newRow = {
  field0: '',
  field1: '',
  field2: '',
  field3: '', // supplier
  vendorCode: '',
  customerApproval: '',
  certNumbers: ["",],
  
    
  refDocFile2: null, // Reference Document 1
  refDocText2: '',   // Reference Document 1
  refDocFile3: null, // ✅ New Reference Document 2
  refDocText3: ''    // ✅ New Reference Document 2
};
const SmartTextField = React.memo(({ label, name, formData, setField, multiline, rows, suggestions = [], ...rest }) => {

  const [showIcons, setShowIcons] = useState(false);
  const fileRef = useRef(null);
  const [imageSrc, setImageSrc] = useState(null);
  const [pdfSrc, setPdfSrc] = useState(null);
  const [crop, setCrop] = useState();
  const imgRef = useRef(null);
  const [open, setOpen] = useState(false);
  const [pdfDialogOpen, setPdfDialogOpen] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [speechError, setSpeechError] = useState(null);
  const [speechInfo, setSpeechInfo] = useState(null);
  const [numPages, setNumPages] = useState(null);
  const [pageNumber, setPageNumber] = useState(1);
  const pageRef = useRef(null);
  const [isPdfWorkerLoaded, setIsPdfWorkerLoaded] = useState(false);
  // New flag to suppress re-opening suggestions right after a selection
const [suppressNextSuggestions, setSuppressNextSuggestions] = useState(false);
useEffect(() => {
  const value = (formData ?? '').toString().trim();

  // If we just selected an option, skip showing suggestions this time.
  if (suppressNextSuggestions) {
    setSuppressNextSuggestions(false);
    setFilteredSuggestions([]);
    setShowSuggestions(false);
    return;
  }

  // If input empty, hide
  if (!value) {
    setFilteredSuggestions([]);
    setShowSuggestions(false);
    return;
  }

  const base = Array.isArray(suggestions) ? suggestions : [];
  const filtered = base
    .filter(s => s && s.toLowerCase().startsWith(value.toLowerCase()))
    .slice(0, 25);

  setFilteredSuggestions(filtered);

  // Show only when there are options and the value isn't already an exact match
  const exactMatch = filtered.length === 1 && filtered[0].toLowerCase() === value.toLowerCase();
  setShowSuggestions(filtered.length > 0 && !exactMatch);
}, [suggestions, formData, suppressNextSuggestions]);

  // New state for suggestions
  const [filteredSuggestions, setFilteredSuggestions] = useState([]);
  const [showSuggestions, setShowSuggestions] = useState(false);

  // Zoom/Rotate states
  const [imgZoom, setImgZoom] = useState(1);
  const [imgRotation, setImgRotation] = useState(0); // 0,90,180,270 (applied on extraction)
  const [pdfScale, setPdfScale] = useState(1.2);
  const [pdfRotation, setPdfRotation] = useState(0); // applied to preview + extraction canvas

  // Flag: after saying "consider COC number", next OCR/voice for this field is prepended, not replaced/appended
  const prependNextFromCamera = useRef(false);

  useEffect(() => {
    if (pdfjs.GlobalWorkerOptions.workerSrc) {
      setIsPdfWorkerLoaded(true);
    }
  }, []);

  // inside SmartTextField, near other hooks
useEffect(() => {
  const value = (formData ?? '').toString().trim();
  // If input empty, hide
  if (!value) {
    setFilteredSuggestions([]);
    setShowSuggestions(false);
    return;
  }

  const base = Array.isArray(suggestions) ? suggestions : [];
  const filtered = base
    .filter(s => s && s.toLowerCase().startsWith(value.toLowerCase()))
    .slice(0, 25);

  setFilteredSuggestions(filtered);
  setShowSuggestions(filtered.length > 0);
}, [suggestions, formData]);


  const handleSpeechInput = () => {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
      setSpeechError('Speech recognition not supported in this browser.');
      return;
    }
    const recognition = new SpeechRecognition();
    recognition.lang = 'en-US';
    recognition.onresult = (ev) => {
      const transcript = ev.results[0][0].transcript || '';
      const processed = processSpokenText(transcript);
      const lower = transcript.toLowerCase();

      // Voice intent: "consider COC number"
      if (lower.includes('consider') && (lower.includes('coc') || lower.includes('c o c'))) {
        prependNextFromCamera.current = true;
        setSpeechInfo('Okay — next OCR/voice number will be added IN FRONT of this COC number.');
        return;
      }

      if (name === 'certNumbers' && prependNextFromCamera.current) {
        setField(name, ((processed + ' ' + (formData || '')).trim()));
        prependNextFromCamera.current = false;
      } else {
        setField(name, (((formData || '') + ' ' + processed).trim()));
      }
    };
    recognition.onerror = (ev) => {
      console.error('Speech error', ev);
      setSpeechError('Speech recognition error: ' + (ev.error || 'unknown'));
    };
    recognition.start();
  };

  const handleCameraClick = () => {
    fileRef.current?.click();
  };

  const onSelectFile = (e) => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;

    setError(null);

    if (file.type === 'application/pdf') {
      if (!isPdfWorkerLoaded) {
        setError('PDF viewer is not ready. Please try again.');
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
      setError('Unsupported file type. Please select an image or a PDF.');
    }
      e.target.value = "";
  };

  const onDocumentLoadSuccess = useCallback(({ numPages }) => {
    setNumPages(numPages);
    setPageNumber(1);
    setError(null);
    setCrop(undefined);
  }, []);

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
        const blob = new Blob([ab], { type });
        resolve(blob);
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
      if (!canvas) throw new Error('Rendered PDF page canvas not available.');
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

      if (name === 'certNumbers' && prependNextFromCamera.current) {
        setField(name, ((extractedText + ' ' + (formData || '')).trim()));
        prependNextFromCamera.current = false;
      } else {
        setField(name, (((formData || '') + ' ' + extractedText).trim()));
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

  // Rotate a canvas by multiples of 90 degrees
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

      // First, crop the selected region into a canvas
      const cropCanvas = document.createElement('canvas');
      cropCanvas.width = Math.round(crop.width * scaleX);
      cropCanvas.height = Math.round(crop.height * scaleY);
      const cctx = cropCanvas.getContext('2d');
      cctx.drawImage(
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

      // Apply rotation to the cropped region if requested (display remains unrotated)
      const finalCanvas = imgRotation ? rotateCanvas(cropCanvas, imgRotation) : cropCanvas;

      const croppedImageBlob = await toBlobAsync(finalCanvas, 'image/jpeg', 0.9);
      const requestFormData = new FormData();
      requestFormData.append('cropped_image', croppedImageBlob, 'cropped.jpg');
      const response = await axios.post('http://127.0.0.1:5000/api/ocr-image', requestFormData);
      const extractedText = (response.data.extracted_text || '').trim();

      if (name === 'certNumbers' && prependNextFromCamera.current) {
        setField(name, ((extractedText + ' ' + (formData || '')).trim()));
        prependNextFromCamera.current = false;
      } else {
        setField(name, (((formData || '') + ' ' + extractedText).trim()));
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

  const isExtractButtonDisabled = !crop?.width || !crop?.height;
  
  // Handle input changes with suggestions
  const handleInputChange = (e) => {
    const value = e.target.value;
    setField(name, value);
    if (suggestions.length > 0 && value) {
        const filtered = suggestions.filter(s => s.toLowerCase().startsWith(value.toLowerCase()));
        setFilteredSuggestions(filtered);
        setShowSuggestions(true);
    } else {
        setShowSuggestions(false);
    }
  };
  
  const handleSuggestionClick = (suggestion) => {
    setField(name, suggestion);
    setSuppressNextSuggestions(true);
    setShowSuggestions(false);
    setFilteredSuggestions([]);
  };

  return (
    <Box sx={{ position: 'relative' }}>
      <TextField
        fullWidth
        size="small"
        label={label}
        value={formData || ''}
        onChange={handleInputChange}
        title={formData || ''}
        onFocus={() => {
          setShowIcons(true);
          if ((formData ?? '').toString().length && (suggestions?.length ?? 0) > 0) {
            setShowSuggestions(true);
          }
        }}
        onBlur={() => setTimeout(() => { setShowIcons(false); setShowSuggestions(false); }, 180)}
        multiline
        minRows={rows || 1}
        maxRows={8} // lets the box grow up to 8 lines
        InputProps={{
          sx: {
            '& .MuiInputBase-input': {
              overflowX: 'auto',     // ✅ horizontal scroll if text too long
              whiteSpace: 'pre-wrap',  // ✅ allow wrapping
              wordBreak: 'break-word', // ✅ break long words
            },
          },
          endAdornment: showIcons && (
            <InputAdornment position="end">
              <IconButton
                size="small"
                onMouseDown={(e) => e.preventDefault()}
                onClick={handleSpeechInput}
                aria-label={`speak ${label}`}
              >
                <MicIcon sx={{ color: '#1976d2' }} />
              </IconButton>
              <IconButton
                size="small"
                onMouseDown={(e) => e.preventDefault()}
                onClick={handleCameraClick}
                aria-label={`camera ${label}`}
              >
                <CameraAltIcon sx={{ color: '#1976d2' }} />
              </IconButton>

              {/* ➕ Add button only for Certificate Number field */}
              {name === 'certNumbers' && rest.onAddExtra && (
                <IconButton
                  size="small"
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={rest.onAddExtra}
                  aria-label="add extra cert number"
                >
                  <AddIcon sx={{ color: 'green' }} />
                </IconButton>
              )}
            </InputAdornment>
          ),
        }}
        disabled={loading}
        {...rest}
      />
      {showSuggestions && filteredSuggestions.length > 0 && (
        <Paper 
          sx={{
            position: 'absolute',
            zIndex: 10,
            width: '100%',
            maxHeight: 200,
            overflowY: 'auto',
            mt: 0.5,
          }}
        >
          {filteredSuggestions.map((suggestion, index) => (
  <MenuItem
    key={`${suggestion}-${index}`}
    onMouseDown={(e) => e.preventDefault()} // keep focus so click works
    onClick={() => {
      handleSuggestionClick(suggestion);
      setField(name, suggestion);
      setShowSuggestions(false);
      
    }}
  >
    {suggestion}
  </MenuItem>
))}

        </Paper>
      )}
      <input
        ref={fileRef}
        type="file"
        accept="image/*, .pdf"
        capture="environment"
        style={{ display: 'none' }}
        onChange={onSelectFile}
      />

      {/* Dialog for Image Cropping */}
<Dialog
  open={open}
  onClose={() => {
    setOpen(false);
    setImageSrc(null);
    setCrop(undefined);
  }}
  fullWidth
  maxWidth="xl"
  PaperProps={{
    sx: {
      overflow: 'visible',      // ✅ dialog paper allows overflow
      maxHeight: '90vh',
      maxWidth: '95vw',
    },
  }}
>
  <DialogTitle>
    Crop Image for OCR
    {isExtractButtonDisabled && (
      <Typography variant="caption" color="text.secondary" sx={{ ml: 2 }}>
        Please select a crop area.
      </Typography>
    )}
  </DialogTitle>

  <DialogContent
    dividers
    sx={{
      overflow: 'auto',         // ✅ enables both horizontal & vertical scroll
      display: 'block',         // ❗ prevent flex clipping
      maxHeight: '80vh',
      maxWidth: '90vw',
      p: 2,
    }}
  >
    {/* Controls: Zoom & Rotation */}
    <Box sx={{ display: "flex", justifyContent: "center", gap: 2, mb: 2, flexWrap: "wrap" }}>
      <Button startIcon={<ZoomOutIcon />} onClick={() => setImgZoom((z) => Math.max(0.5, +(z - 0.1).toFixed(2)))}>ZOOM OUT</Button>
      <Button startIcon={<ZoomInIcon />} onClick={() => setImgZoom((z) => Math.min(3, +(z + 0.1).toFixed(2)))}>ZOOM IN</Button>
      <Button startIcon={<RotateLeftIcon />} onClick={() => setImgRotation((r) => (r + 270) % 360)}>ROTATE -90°</Button>
      <Button startIcon={<RotateRightIcon />} onClick={() => setImgRotation((r) => (r + 90) % 360)}>ROTATE +90°</Button>
      <Button startIcon={<RestartAltIcon />} onClick={() => { setImgZoom(1); setImgRotation(0); }}>RESET</Button>
    </Box>

    {/* ✅ Scrollable image area */}
    <Box
      sx={{
        overflow: 'auto',          // ✅ allow scrollbars to appear
        whiteSpace: 'nowrap',      // ✅ prevent wrapping, critical for horizontal scroll
        width: '100%',
        textAlign: 'center',
      }}
    >
      {imageSrc && (
        <ReactCrop
  crop={crop}
  onChange={(c) => setCrop(c)}
  style={{
    display: 'inline-block',
    width: 'auto',
    height: 'auto',
    maxWidth: 'none',
    maxHeight: 'none',
    overflow: 'visible',
  }}
>

          <img
            ref={imgRef}
            src={imageSrc}
            alt="Crop Me"
            style={{
              width: `${imgZoom * 100}%`,
              height: 'auto',
              display: 'inline-block',
              transform: `rotate(${imgRotation}deg)`,
              transformOrigin: 'center',
            }}
          />
        </ReactCrop>
      )}
    </Box>
  </DialogContent>

  <DialogActions>
    <Button
      onClick={() => {
        setOpen(false);
        setImageSrc(null);
        setCrop(undefined);
      }}
      color="secondary"
    >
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


      {/* Dialog for PDF Cropping */}
      <Dialog open={pdfDialogOpen} onClose={() => { setPdfDialogOpen(false); setPdfSrc(null); setCrop(undefined); }} maxWidth="md" fullWidth>
        <DialogTitle>
          Crop PDF for OCR
          {isExtractButtonDisabled && (
            <Typography variant="caption" color="text.secondary" sx={{ ml: 2 }}>
              Please select a crop area.
            </Typography>
          )}
        </DialogTitle>
        <DialogContent
  dividers
  sx={{
    overflowX: 'auto',   // ✅ enable horizontal scrolling
    overflowY: 'auto',   // ✅ vertical scrolling
    display: 'block',    // ❗ prevent flex shrinking
    maxHeight: '80vh',
    maxWidth: '90vw',    // optional, ensures scrollbars appear when needed
    p: 2,
  }}
>
  {/* Controls */}
  <Box sx={{ display: "flex", justifyContent: "center", gap: 2, mb: 2, flexWrap: "wrap" }}>
    <Button disabled={pageNumber <= 1} onClick={() => setPageNumber((p) => p - 1)}>PREVIOUS</Button>
    <Typography variant="body1" sx={{ alignSelf: "center" }}>
      Page {pageNumber} of {numPages}
    </Typography>
    <Button disabled={pageNumber >= numPages} onClick={() => setPageNumber((p) => p + 1)}>NEXT</Button>
    <Button startIcon={<ZoomOutIcon />} onClick={() => setPdfScale((s) => Math.max(0.5, +(s - 0.1).toFixed(2)))}>ZOOM OUT</Button>
    <Button startIcon={<ZoomInIcon />} onClick={() => setPdfScale((s) => Math.min(3, +(s + 0.1).toFixed(2)))}>ZOOM IN</Button>
    <Button startIcon={<RotateLeftIcon />} onClick={() => setPdfRotation((r) => (r + 270) % 360)}>ROTATE -90°</Button>
    <Button startIcon={<RotateRightIcon />} onClick={() => setPdfRotation((r) => (r + 90) % 360)}>ROTATE +90°</Button>
    <Button startIcon={<RestartAltIcon />} onClick={() => { setPdfScale(1.2); setPdfRotation(0); }}>RESET</Button>
  </Box>

  {/* PDF View Area */}
  <Box
    sx={{
      width: 'fit-content',   // ✅ let content define width
      overflow: 'visible',    // ensure the canvas can overflow
    }}
  >
    <ReactCrop crop={crop} onChange={(c) => setCrop(c)}>
      <Box sx={{ display: 'inline-block' }}>
        {pdfSrc && (
          <Document
            file={pdfSrc}
            onLoadSuccess={onDocumentLoadSuccess}
            onLoadError={onDocumentLoadError}
          >
            <Page
              pageNumber={pageNumber}
              renderTextLayer={false}
              renderAnnotationLayer={false}
              onRenderSuccess={onPageRenderSuccess}
              scale={pdfScale}
              rotate={pdfRotation}
              canvasRef={(el) => { pageRef.current = el; }}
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

      {/* Dialogs for Loading and Errors */}
      <Dialog open={loading} PaperProps={{ sx: { p: 4, display: 'flex', alignItems: 'center' } }}>
        <CircularProgress />
        <Typography variant="h6" sx={{ ml: 2 }}>
          Extracting text...
        </Typography>
      </Dialog>

      <Dialog open={!!error} onClose={() => setError(null)}>
        <DialogTitle>Error</DialogTitle>
        <DialogContent>
          <Typography>{error}</Typography>
        </DialogContent>
        <DialogActions>
          <Button onClick={() => setError(null)} color="primary">
            Close
          </Button>
        </DialogActions>
      </Dialog>

      <Dialog open={!!speechError} onClose={() => setSpeechError(null)}>
        <DialogTitle>Speech Recognition Error</DialogTitle>
        <DialogContent>
          <Typography>{speechError}</Typography>
        </DialogContent>
        <DialogActions>
          <Button onClick={() => setSpeechError(null)} color="primary">
            Close
          </Button>
        </DialogActions>
      </Dialog>

      <Dialog open={!!speechInfo} onClose={() => setSpeechInfo(null)}>
        <DialogTitle>Voice Mode</DialogTitle>
        <DialogContent>
          <Typography>{speechInfo}</Typography>
        </DialogContent>
        <DialogActions>
          <Button onClick={() => setSpeechInfo(null)} color="primary">
            Got it
          </Button>
        </DialogActions>
      </Dialog>
    </Box>
  );
});

const formStyles = {
  container: {
    padding: 3,
    maxWidth: '90%',
    margin: 'auto',
  },
  box: {
    border: '1px solid #ccc',
    borderRadius: '8px',
    padding: 2,
    marginBottom: 2,
  },
  title: {
    textAlign: 'center',
    marginBottom: 2,
  },
  tableHeader: {
    fontWeight: 'bold',
    textAlign: 'center',
    backgroundColor: '#f5f5f5',
    padding: '8px 0',
  },
  tableCell: {
    border: '1px solid #ccc',
    padding: '8px',
    minHeight: '40px',
    verticalAlign: 'top',
  },
  inputField: {
    '& .MuiOutlinedInput-root': {
      '& fieldset': {
        borderWidth: `1px !important`,
      },
    },
  },
};

export default function Form2SetupScreen() {
  const navigate = useNavigate();
  const location = useLocation();
  // Autocomplete state: rowKey -> array of suggestions
const [supplierHints, setSupplierHints] = useState({});
const supplierTimersRef = useRef({}); // rowKey -> timeout id
const handleGoToForm3 = () => {
  // Reuse your existing Next navigation (same destination)
  handleNextToForm3();
  };
const fetchSuppliers = useCallback((prefix, rowKey) => {
  // debounce per row
  if (supplierTimersRef.current[rowKey]) {
    clearTimeout(supplierTimersRef.current[rowKey]);
  }
  supplierTimersRef.current[rowKey] = setTimeout(async () => {
    try {
      const term = (prefix ?? "").trim();
     if (!term) {
        setSupplierHints(prev => ({ ...prev, [rowKey]: [] }));
        return;
      }
      const q = encodeURIComponent(prefix || "");
      const { data } = await axios.get(`http://127.0.0.1:5000/api/suppliers?prefix=${q}&limit=25`);
      setSupplierHints(prev => ({ ...prev, [rowKey]: data?.suppliers || [] }));
    } catch (e) {
      setSupplierHints(prev => ({ ...prev, [rowKey]: [] }));
    }
  }, 75);
}, []);

  const [formData, setFormData] = useState({
    partNumber: '',
    partName: '',
    serialNumber: '',
    fairIdentifier: '',
    materials: [{ field0: '', field1: '', field2: '', field3: '', customerApproval: '', certNumbers: ["",], refDoc: '', refDocFile: null, refDocText: '', refDocFile2: null, refDocText2: '', newRow }],
    processes: [{ field0: '', field1: '', field2: '', field3: '', customerApproval: '', certNumbers: ["",], refDoc: '', refDocFile: null, refDocText: '', refDocFile2: null, refDocText2: '', newRow }],
    inspections: [{ field0: '', field1: '', field2: '', field3: '', customerApproval: '', certNumbers: ["",], refDoc: '', refDocFile: null, refDocText: '', refDocFile2: null, refDocText2: '', newRow }],
    functionalTestNumber: '',
    acceptanceReportNumber: '',
    comments: '',
  });

  // State to track the dragged item
  //const draggedItem = useRef(null);
  
  // States for the validation dialog
  const [openDialog, setOpenDialog] = useState(false);
  const [missingFields, setMissingFields] = useState([]);
  const [actionToPerform, setActionToPerform] = useState(null);

useEffect(() => {
  const savedFull = sessionStorage.getItem("form2Data");   // full form (only after Save)
  const savedTop = sessionStorage.getItem("form2Top");     // always for top 4
  const fullSavedObj = savedFull ? JSON.parse(savedFull) : null;
  const topSavedObj = savedTop ? JSON.parse(savedTop) : {};

  // Base defaults for Form2
  const base = {
    partNumber: '',
    partName: '',
    serialNumber: '',
    fairIdentifier: '',
    materials: [],
    processes: [],
    inspections: [],
    functionalTestNumber: '',
    acceptanceReportNumber: '',
    comments: '',
  };

  // ✅ Always prioritize Form1 values if they exist
  const fromForm1 = {
    partNumber: location.state?.form1Data?.partNumber || topSavedObj.partNumber || '',
    partName: location.state?.form1Data?.partName || topSavedObj.partName || '',
    serialNumber: location.state?.form1Data?.serialNumber || topSavedObj.serialNumber || '',
    fairIdentifier: location.state?.form1Data?.fairIdentifier || topSavedObj.fairIdentifier || '',
  };

  // Save top 4 immediately into sessionStorage
  try {
    sessionStorage.setItem("form2Top", JSON.stringify(fromForm1));
  } catch (e) {}

  if (fullSavedObj) {
    // ✅ Restore everything if form2Data exists, but overwrite top 4
    setFormData({ ...fullSavedObj, ...fromForm1 });
  } else {
    // ✅ No save yet → only top 4 from Form1/session, reset everything else
    setFormData({ ...base, ...fromForm1 });
  }
}, [location.state]);


const TOP_FIELDS = ['partNumber', 'partName', 'serialNumber', 'fairIdentifier'];

const setField = useCallback((name, value, index, section) => {
  setFormData((prev) => {
    if (index !== undefined && section) {
      const newSection = [...prev[section]];
      newSection[index] = { ...newSection[index], [name]: value };
      return { ...prev, [section]: newSection };
    } else {
      const updated = { ...prev, [name]: value };

      // ✅ Only persist top 4 immediately
      if (TOP_FIELDS.includes(name)) {
        try {
          const top = JSON.parse(sessionStorage.getItem("form2Top") || "{}");
          const newTop = { ...top, [name]: value };
          sessionStorage.setItem("form2Top", JSON.stringify(newTop));
        } catch (e) {}
      }

      return updated;
    }
  });
}, []);




  // --- Validation Logic ---
  const validateForm = () => {
    const missing = [];
  
    // Top-level fields
    if (!formData.partNumber) missing.push('1. Part Number');
    if (!formData.partName) missing.push('2. Part Name');
    if (!formData.serialNumber) missing.push('3. Serial Number');
    if (!formData.fairIdentifier) missing.push('4. FAIR Identifier');
    if (!formData.functionalTestNumber) missing.push('11. Functional Test Number');
    if (!formData.acceptanceReportNumber) missing.push('12. Acceptance Report Number');
    if (!formData.comments) missing.push('13. Comments');
  
    // Table rows
    const sections = ['materials', 'processes', 'inspections'];
    sections.forEach(section => {
      formData[section].forEach((row, index) => {
        // Check for required fields in each row
        if (!row.field0) missing.push(`${section} row ${index + 1}: 5. Material/Process Name`);
        if (!row.field1) missing.push(`${section} row ${index + 1}: 6. Specification Number`);
        if (!row.field2) missing.push(`${section} row ${index + 1}: 7. Code`);
        if (!row.field3) missing.push(`${section} row ${index + 1}: 8. Supplier`);
        if (!row.customerApproval) missing.push(`${section} row ${index + 1}: 9. Customer Approval Verification`);
        if (!row.certNumbers || row.certNumbers.every(cert => !cert)) missing.push(`${section} row ${index + 1}: 10. Certificate of Conformance Number`);
        if (row.customerApproval === 'Yes' && !row.vendorCode) {
          missing.push(`${section} row ${index + 1}: 8. Vendor Code`);}
      });
    });
  
    return missing;
  };
  
// --- Actions to be performed after validation ---
const performAction = (action) => {
  if (action === 'save') {
    // ✅ Save full form (top 4 + others)
    sessionStorage.setItem("form2Data", JSON.stringify(formData));

    // ✅ Also persist top fields explicitly
    try {
      const top = {
        partNumber: formData.partNumber || '',
        partName: formData.partName || '',
        serialNumber: formData.serialNumber || '',
        fairIdentifier: formData.fairIdentifier || '',
      };
      sessionStorage.setItem("form2Top", JSON.stringify(top));
    } catch (e) {}

    alert("Form 2 data saved locally!");
    setOpenDialog(false);
  } else if (action === 'next') {
    // ✅ Only pass state to Form3 (do not save form2Data here)
    navigate('/form3setup', {
      state: {
        form2Data: formData,
      }
    });

    // ✅ Still persist top 4 (so they survive refresh)
    try {
      const top = {
        partNumber: formData.partNumber || '',
        partName: formData.partName || '',
        serialNumber: formData.serialNumber || '',
        fairIdentifier: formData.fairIdentifier || '',
      };
      sessionStorage.setItem("form2Top", JSON.stringify(top));
    } catch (e) {}

    setOpenDialog(false);
  }
};




  const handleSave = () => {
    const missing = validateForm();
    if (missing.length > 0) {
      setMissingFields(missing);
      setActionToPerform('save');
      setOpenDialog(true);
    } else {
      performAction('save');
    }
  };

  const handleNextToForm3 = () => {
    const missing = validateForm();
    if (missing.length > 0) {
      setMissingFields(missing);
      setActionToPerform('next');
      setOpenDialog(true);
    } else {
      performAction('next');
    }
  };


  const handlePdfExport = () => {
      const doc = new jsPDF('p', 'mm', 'a4');
      let yPos = 15;
      const margin = 10;
      const pageWidth = doc.internal.pageSize.getWidth();
  
      doc.setFont('helvetica');
      doc.setTextColor(51, 51, 51);
  
      // Title
      doc.setFontSize(12);
      doc.setFont('helvetica', 'normal');
      doc.text(
        'Form 2: Product Accountability – Materials, Special Processes, and Functional Testing',
        pageWidth / 2,
        yPos,
        { align: 'center' }
      );
      yPos += 10;
  
      const drawBox = (label, value, x, y, width, height) => {
        doc.setFontSize(8);
        doc.setFont('helvetica', 'normal');
        doc.text(label, x + 2, y + 4);
        doc.setFontSize(10);
        doc.setFont('helvetica', 'bold');
        const lines = doc.splitTextToSize(value || '', width - 4);
        doc.rect(x, y, width, height);
        doc.text(lines, x + 2, y + 8);
      };
  
      const calculateBoxHeight = (value, width, minHeight) => {
        const lines = doc.splitTextToSize(value || '', width - 4);
        const textHeight = lines.length * 4;
        return Math.max(minHeight, textHeight + 6);
      };
  
      // ---------- Top Fields ----------
      const fieldWidth = (pageWidth - margin * 2) / 4;
      const topFields = [
        { label: '1. Part Number', value: formData.partNumber },
        { label: '2. Part Name', value: formData.partName },
        { label: '3. Serial Number', value: formData.serialNumber },
        { label: '4. FAIR Identifier', value: formData.fairIdentifier },
      ];
  
      const maxTopHeight = Math.max(
        ...topFields.map((f) => calculateBoxHeight(f.value, fieldWidth, 10))
      );
      topFields.forEach((field, i) => {
        drawBox(field.label, field.value, margin + i * fieldWidth, yPos, fieldWidth, maxTopHeight);
      });
      yPos += maxTopHeight + 5;
  
      // ---------- Table Drawing ----------
      const drawTable = (title, sectionData, headers) => {
        if (yPos + 20 > doc.internal.pageSize.getHeight() - margin) {
          doc.addPage();
          yPos = margin;
        }
  
        doc.setFontSize(11);
        doc.setFont('helvetica', 'bold');
        doc.text(title, margin, yPos);
        yPos += 5;
  
        doc.setFontSize(8);
        doc.setFont('helvetica', 'bold');
        const tableWidth = pageWidth - margin * 2;
        const colWidths = [
          tableWidth * 0.12, // 5. Material/Process Name
          tableWidth * 0.15, // 6. Specification Number
          tableWidth * 0.09, // 7. Code
          tableWidth * 0.15, // 8. Supplier
          tableWidth * 0.15, // 8a. Supplier List
          tableWidth * 0.10, // 9. Customer Approval Verification
          tableWidth * 0.13, // 10. Certificate of Conformance Number
          tableWidth * 0.13, // Reference Document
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
        doc.setFont('helvetica', 'normal');
        sectionData.forEach((row) => {
          // IMPORTANT: map to your actual fields
          // Suppliers List value lives in refDocFile/refDocText
          const suppliersListValue =
            (row.refDocFile && row.refDocFile.name) || row.refDocText || '';
  
  // ✅ MODIFIED: Combine both reference document file names
  const refDocNames = [];
  if (row.refDocFile2 && row.refDocFile2.name) {
    refDocNames.push('Balloon Diagram: ' + row.refDocFile2.name);
  }
  if (row.refDocFile3 && row.refDocFile3.name) {
    refDocNames.push('COC: ' + row.refDocFile3.name);
  }
  const referenceDocValue = refDocNames.join('\n');
  
          const certs = (row.certNumbers || []).filter(Boolean).join('\n');
  
        // ✅ MODIFIED: Combine Supplier and Vendor Code
        const supplierValue = row.field3 || '';
        const finalSupplierValue = row.vendorCode 
              ? `${supplierValue} , Vendor Code: ${row.vendorCode}` 
              : supplierValue;
  
          const textLines = [
            doc.splitTextToSize(row.field0 || '', colWidths[0] - 2),
            doc.splitTextToSize(row.field1 || '', colWidths[1] - 2),
            doc.splitTextToSize(row.field2 || '', colWidths[2] - 2),
            doc.splitTextToSize(finalSupplierValue, colWidths[3] - 2), // Use the new combined value here
            doc.splitTextToSize(suppliersListValue, colWidths[4] - 2),  // Suppliers List (file name or OCR text)
            doc.splitTextToSize(row.customerApproval || '', colWidths[5] - 2), // 9
            doc.splitTextToSize(certs, colWidths[6] - 2),    // 10
            doc.splitTextToSize(referenceDocValue, colWidths[7] - 2),   // Reference Document
          ];
  
          const cellHeights = textLines.map((lines) => lines.length * 4.5 + 2);
          const rowHeight = Math.max(...cellHeights, 7);
  
          if (yPos + rowHeight > doc.internal.pageSize.getHeight() - margin) {
            doc.addPage();
            yPos = margin;
  
            // re-draw headers on new page
            doc.setFontSize(8);
            doc.setFont('helvetica', 'bold');
            let currentX = margin;
            headers.forEach((header, i) => {
              doc.rect(currentX, yPos, colWidths[i], headerHeight);
              const headerLines = doc.splitTextToSize(header, colWidths[i] - 2);
              const headerYOffset = (headerHeight - headerLines.length * 3.5) / 2;
              doc.text(headerLines, currentX + 1, yPos + 4 + headerYOffset);
              currentX += colWidths[i];
            });
            yPos += headerHeight;
            doc.setFont('helvetica', 'normal');
          }
  
          let currentX = margin;
          textLines.forEach((lines, i) => {
            doc.rect(currentX, yPos, colWidths[i], rowHeight);
            const textHeight = lines.length * 4.5;
            const verticalOffset = (rowHeight - textHeight) / 2;
            doc.text(lines, currentX + 1, yPos + verticalOffset + 4);
            currentX += colWidths[i];
          });
  
          yPos += rowHeight;
        });
  
        yPos += 5;
      };
  
      // ---------- Table Headers (for PDF) ----------
      const pdfTableHeaders = [
        '5. Material/Process Name',
        '6. Specification Number',
        '7. Code',
        '8. Supplier',
        '8a. Supplier List',
        '9. Customer Approval Verification',
        '10. Certificate of Conformance Number',
        'Reference Document',
      ];
  
      drawTable('Materials', formData.materials, pdfTableHeaders);
      drawTable('Processes', formData.processes, pdfTableHeaders);
      drawTable('Inspections', formData.inspections, pdfTableHeaders);
  
      // ---------- Bottom Fields ----------
      const bottomFieldWidth = (pageWidth - margin * 2) / 2;
      const maxBottomHeight = Math.max(
        calculateBoxHeight(formData.functionalTestNumber, bottomFieldWidth, 10),
        calculateBoxHeight(formData.acceptanceReportNumber, bottomFieldWidth, 10)
      );
  
      if (yPos + maxBottomHeight > doc.internal.pageSize.getHeight() - margin) {
        doc.addPage();
        yPos = margin;
      }
  
      drawBox('11. Functional Test Number', formData.functionalTestNumber, margin, yPos, bottomFieldWidth, maxBottomHeight);
      drawBox('12. Acceptance Report Number', formData.acceptanceReportNumber, margin + bottomFieldWidth, yPos, bottomFieldWidth, maxBottomHeight);
  
      yPos += maxBottomHeight + 5;
  
      const commentsHeight = calculateBoxHeight(formData.comments, pageWidth - margin * 2, 20);
      if (yPos + commentsHeight > doc.internal.pageSize.getHeight() - margin) {
        doc.addPage();
        yPos = margin;
      }
      drawBox('13. Comments', formData.comments, margin, yPos, pageWidth - margin * 2, commentsHeight);
  
      doc.save('FAIR_Form2_Report.pdf');
    };


// Add this function inside the Form2SetupScreen component,
// for example, right after the handleNextToForm3 function
// Place this function inside your Form2SetupScreen component
const handleExcelExport = () => {
  const workbook = XLSX.utils.book_new();
  const worksheet = XLSX.utils.json_to_sheet([]);
  const wsData = [
    ['', '', '', 'Form 2: Product Accountability – Materials, Special Processes, and Functional Testing'],
    [],
    ['1. Part Number', '2. Part Name', '3. Serial Number', '4. FAIR Identifier'],
    [formData.partNumber, formData.partName, formData.serialNumber, formData.fairIdentifier],
  ];
  XLSX.utils.sheet_add_aoa(worksheet, wsData, { origin: 'A1' });
  const merges = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 3 } }];
  let rowIndex = wsData.length;

  const addTable = (title, sectionData, headers) => {
    XLSX.utils.sheet_add_aoa(worksheet, [['']], { origin: -1 });
    rowIndex++;
    XLSX.utils.sheet_add_aoa(worksheet, [[title]], { origin: -1 });
    rowIndex++;
    XLSX.utils.sheet_add_aoa(worksheet, [headers], { origin: -1 });
    rowIndex++;

    const tableData = sectionData.map(row => {
      
      const certs = (row.certNumbers || []).filter(Boolean).join('\n');
      const refDocNames = [];
      if (row.refDocFile2 && row.refDocFile2.name) {
        refDocNames.push('Balloon Diagram: ' + row.refDocFile2.name);
      }
      if (row.refDocFile3 && row.refDocFile3.name) {
        refDocNames.push('COC: ' + row.refDocFile3.name);
      }
      const referenceDocValue = refDocNames.join('\n');

            const supplierValue = row.field3 || '';
const finalSupplierValue = row.vendorCode 
    ? `${supplierValue} , Vendor Code: ${row.vendorCode}` 
    : supplierValue;

      return [
        row.field0 || '',
        row.field1 || '',
        row.field2 || '',
        finalSupplierValue,
        row.customerApproval || '',
        certs,
        referenceDocValue,
      ];
    });
    XLSX.utils.sheet_add_aoa(worksheet, tableData, { origin: -1 });
    rowIndex += tableData.length;
  };

  const pdfTableHeaders = [
    '5. Material/Process Name',
    '6. Specification Number',
    '7. Code',
    '8. Supplier', // This header now represents both values
    '8a. Supplier List',
    '9. Customer Approval Verification',
    '10. Certificate of Conformance Number',
    'Reference Document',
  ];

  addTable('Materials', formData.materials || [], pdfTableHeaders);
  addTable('Processes', formData.processes || [], pdfTableHeaders);
  addTable('Inspections', formData.inspections || [], pdfTableHeaders);

  XLSX.utils.sheet_add_aoa(worksheet, [['']], { origin: -1 });
  rowIndex++;
  XLSX.utils.sheet_add_aoa(worksheet, [['11. Functional Test Number', '12. Acceptance Report Number']], { origin: -1 });
  rowIndex++;
  XLSX.utils.sheet_add_aoa(worksheet, [[formData.functionalTestNumber, formData.acceptanceReportNumber]], { origin: -1 });
  rowIndex++;
  XLSX.utils.sheet_add_aoa(worksheet, [['']], { origin: -1 });
  rowIndex++;
  XLSX.utils.sheet_add_aoa(worksheet, [['13. Comments']], { origin: -1 });
  rowIndex++;
  XLSX.utils.sheet_add_aoa(worksheet, [[formData.comments]], { origin: -1 });
  rowIndex++;
  merges.push({ s: { r: rowIndex - 1, c: 0 }, e: { r: rowIndex - 1, c: 7 } });
  worksheet['!merges'] = merges;
  XLSX.utils.book_append_sheet(workbook, worksheet, 'FAIR Form 2');
  XLSX.writeFile(workbook, 'FAIR_Form2_Report.xlsx');
};

  const handleGoToForm1 = () => {
    navigate('/form1setup', {
      state: {
        form2Data: {
          partNumber: formData.partNumber,
          partName: formData.partName,
          serialNumber: formData.serialNumber,
          fairIdentifier: formData.fairIdentifier,
        }
      }
    });
  };

  const addTableRow = useCallback((section) => {
    const newRow = { field0: '', field1: '', field2: '', field3: '', customerApproval: '', certNumbers: ["",], refDoc: '', refDocFile: null, refDocText: '', refDocFile2: null, refDocText2: '' };
    setFormData((prev) => ({
      ...prev,
      [section]: [...prev[section], newRow],
    }));
  }, []);

  const deleteTableRow = useCallback((section, index) => {
    setFormData((prev) => ({
      ...prev,
      [section]: prev[section].filter((_, i) => i !== index),
    }));
  }, []);

  // --- Drag and Drop Handlers ---
  const draggedItem = useRef(null);

  const handleDragStart = useCallback((section, index) => {
    draggedItem.current = { section, index };
  }, []);

  const handleDragOver = useCallback((event) => {
    event.preventDefault(); // This is necessary to allow dropping
  }, []);

  const handleDrop = useCallback((section, index) => {
    if (draggedItem.current && draggedItem.current.section === section && draggedItem.current.index !== index) {
      setFormData((prev) => {
        const newRows = [...prev[section]];
        const [removed] = newRows.splice(draggedItem.current.index, 1);
        newRows.splice(index, 0, removed);
        return {
          ...prev,
          [section]: newRows,
        };
      });
    }
    draggedItem.current = null;
  }, []);

  const customerApprovalDropdown = useCallback((section, index) => (
    <select
      style={{
        width: '100%',
        color: '#333',
        backgroundColor: '#fff',
        border: '1px solid #ccc',
        borderRadius: 4,
        padding: '6px',
      }}
      value={formData[section][index]?.customerApproval || ''}
      onChange={(e) => setField('customerApproval', e.target.value, index, section)}
    >
      <option value="">Select</option>
      <option value="Yes">Yes</option>
      <option value="No">No</option>
      <option value="N/A">N/A</option>
    </select>
  ), [formData, setField]);

  // Removed 'Order' header
  const tableHeaders = [
    '5. Material/Process Name',
    '6. Specification Number',
    '7. Code',
    '8. Supplier',
    '9. Customer Approval Verification',
    '10. Certificate of Conformance Number',
    'Reference Document',
    'Actions'
  ];

  const renderTableRows = useCallback(
    (section) => {
      return formData[section].map((row, index) => (
        <TableRow
          key={index}
          draggable
          onDragStart={() => handleDragStart(section, index)}
          onDragOver={handleDragOver}
          onDrop={() => handleDrop(section, index)}
          sx={{
            cursor: 'grab',
            backgroundColor: draggedItem.current && draggedItem.current.section === section && draggedItem.current.index === index ? '#e0e0e0' : 'inherit',
          }}
        >
          {/* 4 Generic fields (e.g., materials, processes, etc.) */}
          {[...Array(4)].map((_, i) => {
            const fieldName = `field${i}`;
            const fieldValue = row[fieldName];
            const isVerificationField = i >= 1 && i <= 2; // For fields 6 and 7
const isSupplierField = i === 3;              // For field 8

// Suggestions for supplier field (from backend)
const rowKey = `${section}-${index}`;
const suggestions = isSupplierField ? (supplierHints[rowKey] || []) : [];

// ---------------- Supplier Field Validation ----------------
const isSupplierMatch =
  isSupplierField &&
  row.refDocText &&
  fieldValue &&
  row.refDocText.toLowerCase().includes(fieldValue.toLowerCase());

// ---------------- Spec (6) and Code (7) Validation ----------------
let isSuccess = false;
let isError = false;
let helperText = "";
let isWarning = false;

if (isVerificationField && fieldValue) {
  const textCOC = (row.refDocText2 || "").toLowerCase();   // Only first file
  const val = fieldValue.toLowerCase();

  if (textCOC.includes(val)) {
    // ✅ Found in first file → fully green
    isSuccess = true;
    helperText = "";
  } else {
    // ⚠ Not found in first file → light green with custom message
    isWarning = true;
    helperText = "Not found in the Ballon diagram";
  }
}


// ---------------- Supplier Success/Error ----------------
if (isSupplierField) {
  if (isSupplierMatch) {
    isSuccess = true;
    helperText = "";
  } else if (row.refDocText && fieldValue) {
    isError = true;
    helperText = "⚠ Not found in document";
  }
}


            return (
              <TableCell key={i} sx={{ border: '1px solid #ccc', minWidth: i === 0 ? 150 : 'auto' }}>
                <Box sx={{ display: 'flex', flexDirection: 'column', gap: 1 }}>
                {(() => {
  const rowKey = `${section}-${index}`;
  const isSupplier = isSupplierField; // you already set this above (i === 3)
  const supplierSuggestions = isSupplier ? (supplierHints[rowKey] || []) : [];

  return (
    <FieldWithDismissableHelper
      label=""
      name={fieldName}
      formData={fieldValue || ''}
      setField={(name, value) => {
        setField(name, value, index, section);
        if (isSupplier) fetchSuppliers(value || '', rowKey); // 🔑 fetch as you type
      }}
      error={isError}
      helperText={helperText}
      suggestions={supplierSuggestions}
      sx={
        isSuccess
          ? {
              '& .MuiOutlinedInput-root': {
                '& fieldset': { borderColor: 'green !important' },
                '&:hover fieldset': { borderColor: 'green !important' },
                '&.Mui-focused fieldset': { borderColor: 'green !important' },
              },
              '& .MuiFormHelperText-root': { color: 'green !important' },
            }
          : isWarning
          ? {
              '& .MuiOutlinedInput-root': {
                '& fieldset': { borderColor: 'lightgreen !important' },
                '&:hover fieldset': { borderColor: 'lightgreen !important' },
                '&.Mui-focused fieldset': { borderColor: 'lightgreen !important' },
              },
              '& .MuiFormHelperText-root': { color: 'red !important' },
            }
          : isError
          ? {
              '& .MuiOutlinedInput-root': {
                '& fieldset': { borderColor: 'red !important' },
                '&:hover fieldset': { borderColor: 'red !important' },
                '&.Mui-focused fieldset': { borderColor: 'red !important' },
              },
              '& .MuiFormHelperText-root': { color: 'red !important' },
            }
          : {}
      }
    />
  );
})()}


{/* CONDITIONAL VENDOR CODE FIELD within the same cell */}
{isSupplierField && row.customerApproval === 'Yes' && (
                                    <SmartTextField
                                        label="Vendor Code"
                                        name="vendorCode"
                                        formData={row.vendorCode || ''}
                                        setField={(name, value) => setField('vendorCode', value, index, section)}
                                        error={!row.vendorCode}
                                        helperText={!row.vendorCode ? 'Please enter the vendor code.' : ''}
                                    />
                                )}
                            </Box>

              </TableCell>
            );
          })}

          {/* Supplier's List Field with file upload functionality */}
          

          {/* Customer Approval Dropdown */}
          <TableCell sx={{ border: '1px solid #ccc' }}>{customerApprovalDropdown(section, index)}</TableCell>
          
          

          {/* Certificate Number (Field 10) with SmartTextField */}
          <TableCell sx={{ border: '1px solid #ccc' }}>
            <Box display="flex" flexDirection="column" gap={1}>
              {row.certNumbers.map((cert, idx) => (
                <Box key={idx} display="flex" alignItems="center" gap={1}>
                  <SmartTextField
                    label=""
                    name="certNumbers"
                    formData={cert}
                    setField={(name, value) => {
                      const newCerts = [...row.certNumbers];
                      newCerts[idx] = value;
                      setField("certNumbers", newCerts, index, section);
                    }}
                    onAddExtra={() => {
                      const newCerts = [...row.certNumbers, ""];
                      setField("certNumbers", newCerts, index, section);
                    }}
                  />
                  {idx > 0 && (
                    <IconButton
                      color="error"
                      size="small"
                      onClick={() => {
                        const newCerts = row.certNumbers.filter((_, i) => i !== idx);
                        setField("certNumbers", newCerts, index, section);
                      }}
                    >
                      <DeleteIcon />
                    </IconButton>
                  )}
                </Box>
              ))}
            </Box>
          </TableCell>
          {/* NEW Reference Document Column */}
          <TableCell sx={{ border: '1px solid #ccc' }}>
  {/* Ballon diagram upload */}
  <Typography variant="caption" sx={{ fontWeight: 'bold', mb: 0.5, display: 'block' }}>
    Ballon diagram
  </Typography>
  <Box display="flex" alignItems="center">
    <input
      id={`ref-doc-file-upload-${index}-${section}`}
      type="file"
      accept=".pdf,.doc,.docx,.jpg,.png"
      style={{ display: "none" }}
      onChange={async (e) => {
        const file = e.target.files[0];
        if (!file) return;
        setField("refDocFile2", file, index, section);

        const formDataFile = new FormData();
        formDataFile.append("file", file);

        try {
          const response = await axios.post("http://127.0.0.1:5000/api/extract-text", formDataFile);
          const extractedText = response.data.extracted_text || "";
          setField("refDocText2", extractedText, index, section);
        } catch (err) {
          console.error("OCR error:", err);
          setField("refDocText2", "", index, section);
        }
      }}
    />
    <label htmlFor={`ref-doc-file-upload-${index}-${section}`}>
      <IconButton component="span" color="primary" size="small">
        <UploadFileIcon />
      </IconButton>
    </label>
    {row.refDocFile2 && (
      <Box display="flex" alignItems="center" ml={1}>
        <Typography
          variant="caption"
          sx={{ mr: 1, cursor: 'pointer', textDecoration: 'underline' }}
          onClick={() => window.open(URL.createObjectURL(row.refDocFile2))}
        >
          {row.refDocFile2.name}
        </Typography>
        <IconButton
          size="small"
          color="error"
          onClick={() => {
            setField("refDocFile2", null, index, section);
            setField("refDocText2", "", index, section);
          }}
        >
          <DeleteIcon fontSize="small" />
        </IconButton>
      </Box>
    )}
  </Box>

  {/* COC upload */}
  <Typography variant="caption" sx={{ fontWeight: 'bold', mt: 1, mb: 0.5, display: 'block' }}>
    COC
  </Typography>
  <Box display="flex" alignItems="center">
    <input
      id={`ref-doc-file-upload2-${index}-${section}`}
      type="file"
      accept=".pdf,.doc,.docx,.jpg,.png"
      style={{ display: "none" }}
      onChange={async (e) => {
        const file = e.target.files[0];
        if (!file) return;
        setField("refDocFile3", file, index, section);

        const formDataFile = new FormData();
        formDataFile.append("file", file);

        try {
          const response = await axios.post("http://127.0.0.1:5000/api/extract-text", formDataFile);
          const extractedText = response.data.extracted_text || "";
          setField("refDocText3", extractedText, index, section);
        } catch (err) {
          console.error("OCR error:", err);
          setField("refDocText3", "", index, section);
        }
      }}
    />
    <label htmlFor={`ref-doc-file-upload2-${index}-${section}`}>
      <IconButton component="span" color="primary" size="small">
        <UploadFileIcon />
      </IconButton>
    </label>
    {row.refDocFile3 && (
      <Box display="flex" alignItems="center" ml={1}>
        <Typography
          variant="caption"
          sx={{ mr: 1, cursor: 'pointer', textDecoration: 'underline' }}
          onClick={() => window.open(URL.createObjectURL(row.refDocFile3))}
        >
          {row.refDocFile3.name}
        </Typography>
        <IconButton
          size="small"
          color="error"
          onClick={() => {
            setField("refDocFile3", null, index, section);
            setField("refDocText3", "", index, section);
          }}
        >
          <DeleteIcon fontSize="small" />
        </IconButton>
      </Box>
    )}
  </Box>
</TableCell>

          {/* Delete Button */}
          <TableCell sx={{ border: '1px solid #ccc' }}>
            {formData[section].length > 1 && (
              <IconButton
                onClick={() => deleteTableRow(section, index)}
                color="error"
                size="small"
              >
                <DeleteIcon />
              </IconButton>
            )}
          </TableCell>
        </TableRow>
      ));
    },
    [formData, setField, deleteTableRow, customerApprovalDropdown, draggedItem, handleDragStart, handleDragOver, handleDrop]
  );

  return (
    <Box p={4} bgcolor="#f9f9f9" minHeight="100vh" className="tailwind-bg-gray-100">
      <Paper elevation={3} sx={{ p: 4, backgroundColor: '#fff', color: '#333' }}>
        <Typography
          variant="h6"
          gutterBottom
          align="center"
          sx={{ fontWeight: 'bold' }}
        >
          Form 2: Product Accountability – Materials, Special Processes, and Functional Testing
        </Typography>

        <Grid container spacing={2} mb={4}>
  <Grid item xs={12} sm={6} md={3}>
    <SmartTextField
      label="1. Part Number"
      name="partNumber"
      formData={formData.partNumber}
      setField={setField}
    />
  </Grid>
  <Grid item xs={12} sm={6} md={3}>
    <SmartTextField
      label="2. Part Name"
      name="partName"
      formData={formData.partName}
      setField={setField}
    />
  </Grid>
  <Grid item xs={12} sm={6} md={3}>
    <SmartTextField
      label="3. Serial Number"
      name="serialNumber"
      formData={formData.serialNumber}
      setField={setField}
    />
  </Grid>
  <Grid item xs={12} sm={6} md={3}>
    <SmartTextField
      label="4. FAIR Identifier"
      name="fairIdentifier"
      formData={formData.fairIdentifier}
      setField={setField}
    />
  </Grid>
</Grid>


        <Box>
          {['materials', 'processes', 'inspections'].map((section) => (
            <React.Fragment key={section}>
              <Table sx={{ minWidth: 650, backgroundColor: '#fff', border: '1px solid #ccc', mt: 4 }}>
                <TableContainer component={Paper} sx={{ maxHeight: 600, overflowX: 'auto' }}>
                <TableHead>
                  <TableRow>
                    <TableCell
                      colSpan={7}
                      align="center"
                      sx={{ border: '1px solid #ccc', color: '#333', backgroundColor: '#e0e0e0', fontWeight: 'bold' }}
                    >
                      {section.charAt(0).toUpperCase() + section.slice(1)}
                    </TableCell>
                    <TableCell sx={{ border: '1px solid #ccc', color: '#333', backgroundColor: '#e0e0e0', textAlign: 'center' }}>
                      <IconButton onClick={() => addTableRow(section)} color="primary" size="small">
                        <AddIcon />
                      </IconButton>
                    </TableCell>
                  </TableRow>
                  <TableRow>
                    {tableHeaders.map((head, idx) => (
                      <TableCell
                        key={idx}
                        sx={{ border: '1px solid #ccc', color: '#333', backgroundColor: '#f5f5f5', fontWeight: 'medium' }}
                      >
                        {head}
                      </TableCell>
                    ))}
                  </TableRow>
                </TableHead>
                <TableBody>{renderTableRows(section)}</TableBody>
                </TableContainer>
              </Table>
            </React.Fragment>
          ))}
        </Box>

        <Grid container spacing={2} mt={4}>
          <Grid item xs={12} sm={6}>
            <SmartTextField
              label="11. Functional Test Number"
              name="functionalTestNumber"
              formData={formData.functionalTestNumber}
              setField={setField}
            />
          </Grid>
          <Grid item xs={12} sm={6}>
            <SmartTextField
              label="12. Acceptance Report Number"
              name="acceptanceReportNumber"
              formData={formData.acceptanceReportNumber}
              setField={setField}
            />
          </Grid>
          <Grid item xs={12}>
            <SmartTextField
              label="13. Comments"
              name="comments"
              multiline
              rows={4}
              formData={formData.comments}
              setField={setField}
            />
          </Grid>
        </Grid>

        {/* Footer toolbar – keeps the same placement */}
<Box sx={{ mt: 4 }}>
  <Box
    sx={{
      display: "flex",
      justifyContent: "space-between",
      flexWrap: "wrap",
      gap: 2,
      p: 2,
      bgcolor: "#fff",
      borderRadius: 2,
      boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
    }}
  >
    {/* Save */}
    <Button
      variant="contained"
      onClick={handleSave}
      sx={{ flex: 1, minWidth: 160 }}
    >
      Save
    </Button>

    

    {/* Download Excel */}
    <Button
      variant="outlined"
      onClick={() => handleExcelExport(formData)}
      sx={{ flex: 1, minWidth: 160 }}
    >
      Download Excel
    </Button>

    {/* Download PDF */}
    <Button
      variant="outlined"
      onClick={handlePdfExport}
      sx={{ flex: 1, minWidth: 160 }}
    >
      Download PDF
    </Button>

    {/* Go to Form 1 */}
    <Button
      variant="text"
      onClick={handleGoToForm1}
      sx={{ flex: 1, minWidth: 160 }}
    >
      Go to Form 1
    </Button>

    {/* Go to Form 3 (explicit link, same as Next) */}
    <Button
      variant="text"
      onClick={handleNextToForm3}
      sx={{ flex: 1, minWidth: 160 }}
    >
      Go to Form 3
    </Button>
  </Box>
</Box>

      </Paper>

      {/* Validation Dialog */}
      <Dialog open={openDialog} onClose={() => setOpenDialog(false)}>
        <DialogTitle>Required Fields Missing</DialogTitle>
        <DialogContent>
          <Typography>The following required fields are missing:</Typography>
          <ul>
            {missingFields.map((field, index) => (
              <li key={index}>{field}</li>
            ))}
          </ul>
          <Typography sx={{ mt: 2 }}>Are you sure you want to proceed?</Typography>
        </DialogContent>
        <DialogActions>
          <Button onClick={() => setOpenDialog(false)} color="error">
            Cancel
          </Button>
          <Button onClick={() => performAction(actionToPerform)} color="primary" variant="contained">
            Proceed Anyway
          </Button>
        </DialogActions>
      </Dialog>
    </Box>
  );
}
