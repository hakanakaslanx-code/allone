# backend_logic.py
import os
import re
import sys
import logging
import shutil
import tempfile
import traceback
import platform
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd
from PIL import Image, ImageDraw, ImageFont, ImageOps
import pillow_heif
import qrcode
import time
import pyautogui
pyautogui.FAILSAFE = True  # Move mouse to top-left corner to stop

try:
    import win32print  # type: ignore
except ImportError:  # pragma: no cover - platform dependent
    win32print = None  # type: ignore[assignment]

try:
    import cups  # type: ignore
except ImportError:  # pragma: no cover - platform dependent
    cups = None  # type: ignore[assignment]

try:
    import barcode  # type: ignore
    from barcode.writer import ImageWriter  # type: ignore
    _BARCODE_IMPORT_ERROR: Optional[Exception] = None
except Exception as exc:  # pragma: no cover - handled at runtime for user feedback
    barcode = None  # type: ignore[assignment]
    ImageWriter = None  # type: ignore[assignment]
    _BARCODE_IMPORT_ERROR = exc

try:
    from pdf2docx import Converter
except ImportError:
    Converter = None

try:
    from docx2pdf import convert as docx_to_pdf_lib
except ImportError:
    docx_to_pdf_lib = None

try:
    import fitz # PyMuPDF
except ImportError:
    fitz = None

try:
    import PyPDF2
except ImportError:
    PyPDF2 = None

try:
    import win32com.client
except ImportError:
    win32com = None


if hasattr(Image, "Resampling"):
    _RESAMPLE_NEAREST = Image.Resampling.NEAREST
else:  # pragma: no cover - Pillow < 9 compatibility
    _RESAMPLE_NEAREST = Image.NEAREST


if ImageWriter is not None:

    class _SafeImageWriter(ImageWriter):
        """Image writer that falls back to PIL's default font when unavailable.

        The python-barcode ``ImageWriter`` attempts to load a TrueType font for
        rendering the human readable text under the barcode. In minimal
        environments the bundled DejaVu fonts may be missing which would
        normally raise an :class:`OSError`. The application should keep
        rendering the barcode even in that scenario, therefore this helper
        wraps the font loading logic to gracefully fall back to Pillow's
        default bitmap font and records a user-friendly warning message.
        """

        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.font_fallback_used = False
            self.font_warning_message: Optional[str] = None

        def _load_font(self, font_path=None, size=10):  # type: ignore[override]
            candidates = []
            if font_path:
                candidates.append(font_path)

            for candidate in candidates:
                try:
                    return ImageFont.truetype(candidate, size=size)
                except OSError:
                    logging.debug("Unable to load barcode font '%s'", candidate)
                    continue

            try:
                font = ImageFont.truetype("DejaVuSans.ttf", size=size)
            except OSError:
                self.font_fallback_used = True
                self.font_warning_message = "Font not found, default font used."
                logging.warning(self.font_warning_message)
                font = ImageFont.load_default()
            return font

else:  # pragma: no cover - barcode library unavailable

    class _SafeImageWriter:  # type: ignore[too-few-public-methods]
        font_fallback_used = False
        font_warning_message: Optional[str] = None


# This file contains no Tkinter code.

# --- Helper Functions ---


def get_resource_path(*path_parts: str) -> Optional[str]:
    """Return an absolute path for bundled resources (PyInstaller friendly).

    The function searches several likely locations including the PyInstaller
    temporary directory (``sys._MEIPASS``), the package directory, and optional
    ``resources`` sub-directories. ``None`` is returned if the resource cannot
    be resolved.
    """

    if not path_parts:
        return None

    if len(path_parts) == 1 and isinstance(path_parts[0], (list, tuple)):
        path_parts = tuple(path_parts[0])  # type: ignore[assignment]

    relative_path = os.path.join(*map(str, path_parts))

    if os.path.isabs(relative_path):
        return relative_path if os.path.exists(relative_path) else None

    search_roots: List[Path] = []

    try:
        search_roots.append(Path(sys._MEIPASS))  # type: ignore[attr-defined]
    except AttributeError:
        pass

    module_dir = Path(__file__).resolve().parent
    search_roots.extend([module_dir, module_dir.parent])

    seen: Set[str] = set()
    for root in search_roots:
        for candidate in (
            root / relative_path,
            root / "resources" / relative_path,
        ):
            candidate_str = str(candidate)
            if candidate_str in seen:
                continue
            seen.add(candidate_str)
            if candidate.exists():
                return candidate_str

    return None


def list_printers() -> List[str]:
    """Return available printers using platform-specific backends."""

    printers: List[str] = []
    system = platform.system()

    try:
        if system == "Windows":
            if win32print is None:
                return printers
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            for _, _, name, _ in win32print.EnumPrinters(flags):
                printers.append(name)
        else:
            if cups is None:
                return printers
            connection = cups.Connection()
            for name in connection.getPrinters().keys():
                printers.append(name)
    except Exception as exc:  # pragma: no cover - platform dependent
        logging.warning("Unable to list printers: %s", exc)

    return printers


def rinven_barcode_dependency_issue() -> Optional[str]:
    """Return a human friendly description if barcode generation is unavailable."""

    return _verify_barcode_dependencies()

def clean_file_path(file_path: str) -> str:
    """Cleans quotes and spaces from the file path string."""
    return file_path.strip().strip('"').strip("'")

def parse_feet_inches(value_str: str):
    """Converts various string formats (e.g., 5'2", 5.2', 8") to a decimal feet value."""
    if not isinstance(value_str, str) or not value_str.strip(): return None
    try:
        s = value_str.strip().lower().replace("”",'"').replace("″",'"').replace("′","'").replace("’","'").replace("inches",'"').replace("inch",'"').replace("in",'"')
        s = re.sub(r"\s+", "", s)
        m = re.fullmatch(r"(\d+(?:\.\d+)?)\'(\d+(?:\.\d+)?)?\"?", s)
        if m: return float(m.group(1)) + (float(m.group(2)) if m.group(2) else 0.0) / 12.0
        m = re.fullmatch(r'(\d+(?:\.\d+)?)"', s)
        if m: return float(m.group(1)) / 12.0
        if "'" not in s and "." in s: p=s.split(".",1); return float(p[0] or 0) + float(p[1] or 0) / 12.0
        if re.fullmatch(r'\d+(?:\.\d+)?', s): return float(s)
    except: return None

def size_to_inches_wh(s: str):
    """Converts a dimension string (e.g., "5'2" x 8'") to a (width_in, height_in) tuple."""
    if not isinstance(s, str): return (None, None)
    m = re.match(r"^\s*(.+?)\s*[xX×]\s*(.+?)\s*$", s)
    if not m: return (None, None)
    w = parse_feet_inches(m.group(1)); h = parse_feet_inches(m.group(2))
    return (round(w*12, 2), round(h*12, 2)) if w is not None and h is not None else (None, None)

def calculate_sqft(s: str):
    """Calculates the square footage from a dimension string."""
    if not isinstance(s, str): return None
    try:
        m = re.match(r"^\s*(.+?)\s*[xX×]\s*(.+?)\s*$", s)
        if not m: return None
        w, h = parse_feet_inches(m.group(1)), parse_feet_inches(m.group(2))
        return round(w * h, 2) if w is not None and h is not None else None
    except: return None
    
def create_label_image(code_image, label_info, bottom_text=""):
    """Creates a label image for Dymo printers with a centered code and optional text."""
    DPI = 300
    label_width_px = int(label_info['w_in'] * DPI)
    label_height_px = int(label_info['h_in'] * DPI)
    label_bg = Image.new('RGB', (label_width_px, label_height_px), 'white')
    padding = int(0.1 * DPI)
    text_area_height = int(0.25 * DPI) if bottom_text else 0
    max_code_w = label_width_px - (2 * padding)
    max_code_h = label_height_px - (2 * padding) - text_area_height
    # Preserve the barcode's sharp edges when resizing for the preview label.
    code_image.thumbnail((max_code_w, max_code_h), _RESAMPLE_NEAREST)
    paste_x = (label_width_px - code_image.width) // 2
    paste_y = (label_height_px - text_area_height - code_image.height) // 2
    label_bg.paste(code_image, (paste_x, paste_y))
    if bottom_text:
        draw = ImageDraw.Draw(label_bg)
        font, font_size = None, int(0.15 * DPI)
        for font_name in ["arial.ttf", "calibri.ttf", "Helvetica.ttf", "Verdana.ttf"]:
            try: font = ImageFont.truetype(font_name, size=font_size); break
            except IOError: continue
        if not font: font = ImageFont.load_default()
        text_bbox = draw.textbbox((0, 0), bottom_text, font=font)
        text_width = text_bbox[2] - text_bbox[0]
        text_x = (label_width_px - text_width) // 2
        text_y = paste_y + code_image.height + int(padding * 0.2)
        draw.text((text_x, text_y), bottom_text, font=font, fill='black')
    return label_bg

def convert_units_logic(input_string):
    """Takes a conversion string and returns the result string."""
    i = input_string.lower()
    if not i:
        return ""
    
    m = re.match(r"^\s*(.+?)\s*(cm|m|ft|in)\s+to\s+(cm|m|ft|in)\s*$", i, re.I)
    if not m:
        return "Invalid Format"

    v_str, fu, tu = m.groups()
    cm = None
    try:
        if fu == 'ft':
            cm = parse_feet_inches(v_str) * 30.48 if parse_feet_inches(v_str) else None
        else:
            val = float(v_str)
            cm = val if fu == 'cm' else val * 100 if fu == 'm' else val * 2.54 if fu == 'in' else None
    except:
        pass
    
    if cm is None:
        return f"Could not parse '{v_str}'."
    
    res = ""
    if tu == 'cm': res = f"{cm:.2f} cm"
    elif tu == 'm': res = f"{cm / 100:.2f} m"
    elif tu == 'in': res = f"{cm / 2.54:.2f} in"
    elif tu == 'ft':
        total_in = cm / 2.54
        res = f"{int(total_in // 12)}' {total_in % 12:.2f}\""
    
    return f"--> {res}"

# --- Task Functions ---

def process_files_task(src, tgt, nums_f, action, log_callback, completion_callback):
    """Finds and copies or moves files based on a list."""
    log_callback(f"Starting file {action} process...")
    try:
        p = clean_file_path(nums_f)
        if not os.path.exists(p):
            log_callback(f"Error: Numbers file not found at '{p}'")
            completion_callback("Error", f"Numbers file not found at '{p}'")
            return
        if p.lower().endswith((".xlsx",".xls")):
            df = pd.read_excel(p, header=None, usecols=[0], dtype=str)
        else:
            df = pd.read_csv(p, header=None, usecols=[0], dtype=str, on_bad_lines='skip', sep=r'\s+|\t|,', engine='python')
        nums = df[0].dropna().str.strip().tolist()
    except Exception as e:
        log_callback(f"Error reading numbers file: {e}")
        completion_callback("Error", f"Could not read the numbers file: {e}")
        return

    if not nums:
        log_callback("No numbers found in the file to process."); return
    
    proc, missing = [], set(nums)
    exts = {'.jpg', '.jpeg', '.png', '.webp', '.gif', '.bmp', '.tiff'}
    files = [f for f in os.listdir(src) if os.path.isfile(os.path.join(src, f))]
    map_ = {n: [f for f in files if n in f and os.path.splitext(f)[1].lower() in exts] for n in nums}
    
    total_files = len(nums)
    log_callback(f"Processing {total_files} items from list...")
    for i, n in enumerate(nums):
        if (i + 1) % (total_files // 10 or 1) == 0:
            percentage = (i + 1) * 100 / total_files
            log_callback(f"  ...Progress: {percentage:.0f}% ({i + 1}/{total_files})")
            
        if map_.get(n):
            for f in map_[n]:
                try:
                    if action == "copy": shutil.copy2(os.path.join(src, f), os.path.join(tgt, f))
                    else: shutil.move(os.path.join(src, f), os.path.join(tgt, f))
                    proc.append(f)
                    if n in missing: missing.remove(n)
                except Exception as e: log_callback(f"Error processing '{f}': {e}")
        else:
            logging.warning(f"No match for: {n}")
    
    summary = f"--- Summary ---\nProcessed: {len(proc)}\nNot Found: {len(missing)}"
    log_callback(summary)
    if missing: log_callback(f"Unfound: {', '.join(list(missing))}")
    completion_callback("Complete", f"File {action} process finished. See log for details.")


def convert_heic_task(folder, log_callback, completion_callback):
    """Converts all HEIC and WEBP files in a folder to JPG."""
    log_callback("Starting HEIC/WEBP to JPG conversion...")
    try:
        files = [
            f
            for f in os.listdir(folder)
            if os.path.isfile(os.path.join(folder, f))
            and os.path.splitext(f)[1].lower() in {".heic", ".webp"}
        ]
        if not files:
            log_callback("No HEIC or WEBP files found."); return

        total_files = len(files)
        for i, f in enumerate(files):
            log_callback(f"Converting ({i+1}/{total_files}): {f}")
            src, dst = os.path.join(folder, f), f"{os.path.splitext(os.path.join(folder, f))[0]}.jpg"
            try:
                img = None
                ext = os.path.splitext(f)[1].lower()
                if ext == ".heic":
                    heif = pillow_heif.read_heif(src)
                    img = Image.frombytes(heif.mode, heif.size, heif.data, "raw")
                else:
                    with Image.open(src) as opened:
                        if opened.mode not in ("RGB", "L"):
                            img = opened.convert("RGB")
                        else:
                            img = opened.copy()

                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")

                img.save(dst, "JPEG")
            except Exception as e: log_callback(f"Error converting '{f}': {e}")
            finally:
                if img is not None:
                    try:
                        img.close()
                    except Exception:
                        pass

        log_callback("\n✅ Conversion complete.")
        completion_callback("Success", "HEIC/WEBP conversion is complete.")
    except Exception as e:
        log_callback(f"An error occurred: {e}")
        completion_callback("Error", f"An error occurred: {e}")

def get_color_name(rgb: Tuple[int, int, int]) -> str:
    """Find the nearest human-readable name for an RGB color."""
    colors = {
        "White": (255, 255, 255),
        "Off-White": (245, 245, 240),
        "Cream": (255, 253, 208),
        "Ivory": (255, 255, 240),
        "Beige": (245, 245, 220),
        "Sand": (194, 178, 128),
        "Tan": (210, 180, 140),
        "Camel": (193, 154, 107),
        "Wheat": (245, 222, 179),
        "Gold": (212, 175, 55),
        "Yellow": (255, 255, 0),
        "Mustard": (255, 219, 88),
        "Orange": (255, 165, 0),
        "Terracotta": (226, 114, 91),
        "Rust": (183, 65, 14),
        "Red": (255, 0, 0),
        "Burgundy": (128, 0, 32),
        "Maroon": (128, 0, 0),
        "Pink": (255, 192, 203),
        "Rose": (255, 0, 127),
        "Lavender": (230, 230, 250),
        "Purple": (128, 0, 128),
        "Navy": (0, 0, 128),
        "Blue": (0, 0, 255),
        "Royal Blue": (65, 105, 225),
        "Azure": (0, 127, 255),
        "Sky Blue": (135, 206, 235),
        "Teal": (0, 128, 128),
        "Turquoise": (64, 224, 208),
        "Sage": (188, 184, 138),
        "Olive": (128, 128, 0),
        "Green": (0, 128, 0),
        "Forest Green": (34, 139, 34),
        "Mint": (189, 252, 201),
        "Grey": (128, 128, 128),
        "Light Grey": (211, 211, 211),
        "Silver": (192, 192, 192),
        "Charcoal": (54, 69, 79),
        "Dark Grey": (169, 169, 169),
        "Brown": (150, 75, 0),
        "Chocolate": (123, 63, 0),
        "Copper": (184, 115, 51),
        "Black": (0, 0, 0),
    }
    
    r1, g1, b1 = rgb
    min_diff = float('inf')
    best_name = "Unknown"
    
    for name, (r2, g2, b2) in colors.items():
        # Weighted Euclidean distance (human eye is more sensitive to green)
        diff = ((r2 - r1)*0.3)**2 + ((g2 - g1)*0.59)**2 + ((b2 - b1)*0.11)**2
        if diff < min_diff:
            min_diff = diff
            best_name = name
            
    return best_name

def extract_colors_task(image_path: str, num_colors: int = 5) -> List[Tuple[str, str, str]]:
    """Extract dominant colors from an image using quantization, returning a list of (hex, rgb_str, name)."""
    try:
        path = clean_file_path(image_path)
        if not os.path.exists(path):
            logging.error(f"Image not found: {path}")
            return []
        
        with Image.open(path) as img:
            # Ensure RGB mode for color extraction
            if img.mode != "RGB":
                img = img.convert("RGB")
            
            # Sub-sample image to speed up processing without losing color context
            img.thumbnail((250, 250))
            
            # Reduce image to a small palette of representative colors
            # We use a slightly larger N for quantization to pick better representative colors
            try:
                # Pillow's quantize method creates a palette based on color popularity/coverage
                quantized = img.quantize(colors=max(num_colors, 16), method=Image.Quantize.MAXCOVERAGE)
                palette_img = quantized.convert("RGB")
                
                # count how often each color appears in the quantized version
                all_colors = palette_img.getcolors(max(num_colors, 256))
                if not all_colors:
                    return []
                
                # Sort by pixel count (descending)
                all_colors.sort(key=lambda x: x[0], reverse=True)
                
                results = []
                # Avoid near-white or near-black if requested, but generally just take the top ones
                for count, rgb in all_colors[:num_colors]:
                    r, g, b = rgb
                    hex_val = f"#{r:02x}{g:02x}{b:02x}"
                    rgb_str = f"({r}, {g}, {b})"
                    name = get_color_name((r, g, b))
                    results.append((hex_val, rgb_str, name))
                return results
            except Exception as q_err:
                logging.error(f"Quantization failed: {q_err}")
                # Fallback to simple getcolors if quantization fails
                colors = img.getcolors(img.width * img.height)
                if not colors: return []
                colors.sort(key=lambda x: x[0], reverse=True)
                return [(f"#{c[1][0]:02x}{c[1][1]:02x}{c[1][2]:02x}", str(c[1]), get_color_name(c[1])) for c in colors[:num_colors]]
                
    except Exception as e:
        logging.error(f"Error extracting colors from {image_path}: {e}")
        return []

def pdf_to_word_task(pdf_path: str, log_callback: Callable[[str], None], completion_callback: Callable[[str, str], None]) -> None:
    """Converts a PDF file to a Word document (.docx)."""
    if Converter is None:
        completion_callback("Error", "pdf2docx library is not installed.")
        return
    
    try:
        pdf_path = clean_file_path(pdf_path)
        docx_path = os.path.splitext(pdf_path)[0] + ".docx"
        
        log_callback(f"Converting PDF to Word: {os.path.basename(pdf_path)}...")
        cv = Converter(pdf_path)
        cv.convert(docx_path)
        cv.close()
        
        log_callback(f"✅ Conversion successful: {docx_path}")
        completion_callback("Success", f"PDF has been converted to Word:\n{docx_path}")
    except Exception as e:
        log_callback(f"❌ Conversion failed: {e}")
        completion_callback("Error", f"Failed to convert PDF to Word: {e}")

def word_to_pdf_task(word_path: str, log_callback: Callable[[str], None], completion_callback: Callable[[str, str], None]) -> None:
    """Converts a Word document (.docx) to a PDF file."""
    if docx_to_pdf_lib is None:
        completion_callback("Error", "docx2pdf library is not installed.")
        return
    
    try:
        word_path = clean_file_path(word_path)
        pdf_path = os.path.splitext(word_path)[0] + ".pdf"
        
        log_callback(f"Converting Word to PDF: {os.path.basename(word_path)}...")
        docx_to_pdf_lib(word_path, pdf_path)
        
        log_callback(f"✅ Conversion successful: {pdf_path}")
        completion_callback("Success", f"Word has been converted to PDF:\n{pdf_path}")
    except Exception as e:
        log_callback(f"❌ Conversion failed: {e}")
        completion_callback("Error", f"Failed to convert Word to PDF: {e}")

def pdf_to_images_task(pdf_path: str, format: str, log_callback: Callable[[str], None], completion_callback: Callable[[str, str], None]) -> None:
    """Converts each page of a PDF to a separate image file."""
    if fitz is None:
        completion_callback("Error", "PyMuPDF (fitz) is not installed.")
        return
    
    try:
        pdf_path = clean_file_path(pdf_path)
        output_dir = os.path.join(os.path.dirname(pdf_path), f"{os.path.splitext(os.path.basename(pdf_path))[0]}_images")
        os.makedirs(output_dir, exist_ok=True)
        
        log_callback(f"Converting PDF pages to {format.upper()} images...")
        doc = fitz.open(pdf_path)
        for i, page in enumerate(doc):
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2)) # Zoom for better quality
            img_path = os.path.join(output_dir, f"page_{i+1}.{format.lower()}")
            pix.save(img_path)
            if (i + 1) % 5 == 0:
                log_callback(f"  ...processed {i+1} pages")
        doc.close()
        
        log_callback(f"✅ Conversion complete. Images saved in: {output_dir}")
        completion_callback("Success", f"PDF pages have been converted to images in:\n{output_dir}")
    except Exception as e:
        log_callback(f"❌ Conversion failed: {e}")
        completion_callback("Error", f"Failed to convert PDF to images: {e}")

def merge_pdfs_task(pdf_paths: List[str], log_callback: Callable[[str], None], completion_callback: Callable[[str, str], None]) -> None:
    """Merges multiple PDF files into a single PDF."""
    if PyPDF2 is None:
        completion_callback("Error", "PyPDF2 is not installed.")
        return
    
    try:
        if not pdf_paths:
            completion_callback("Error", "No PDF files selected for merging.")
            return
            
        output_path = os.path.join(os.path.dirname(pdf_paths[0]), "merged_document.pdf")
        merger = PyPDF2.PdfMerger()
        
        log_callback(f"Merging {len(pdf_paths)} PDF files...")
        for path in pdf_paths:
            log_callback(f"  Adding: {os.path.basename(path)}")
            merger.append(path)
            
        merger.write(output_path)
        merger.close()
        
        log_callback(f"✅ Merging successful: {output_path}")
        completion_callback("Success", f"PDFs merged successfully:\n{output_path}")
    except Exception as e:
        log_callback(f"❌ Merging failed: {e}")
        completion_callback("Error", f"Failed to merge PDFs: {e}")

def split_pdf_task(pdf_path: str, log_callback: Callable[[str], None], completion_callback: Callable[[str, str], None]) -> None:
    """Splits a multi-page PDF into separate single-page PDF files."""
    if PyPDF2 is None:
        completion_callback("Error", "PyPDF2 is not installed.")
        return
    
    try:
        pdf_path = clean_file_path(pdf_path)
        output_dir = os.path.join(os.path.dirname(pdf_path), f"{os.path.splitext(os.path.basename(pdf_path))[0]}_split")
        os.makedirs(output_dir, exist_ok=True)
        
        log_callback(f"Splitting PDF into individual pages...")
        reader = PyPDF2.PdfReader(pdf_path)
        for i, page in enumerate(reader.pages):
            writer = PyPDF2.PdfWriter()
            writer.add_page(page)
            output_path = os.path.join(output_dir, f"page_{i+1}.pdf")
            with open(output_path, "wb") as f:
                writer.write(f)
            if (i+1) % 10 == 0:
                log_callback(f"  ...split {i+1} pages")
        
        log_callback(f"✅ Split complete. PDFs saved in: {output_dir}")
        completion_callback("Success", f"PDF has been split into individual pages in:\n{output_dir}")
    except Exception as e:
        log_callback(f"❌ Splitting failed: {e}")
        completion_callback("Error", f"Failed to split PDF: {e}")

def excel_to_pdf_task(excel_path: str, log_callback: Callable[[str], None], completion_callback: Callable[[str, str], None]) -> None:
    """Converts an Excel spreadsheet to a PDF file."""
    try:
        excel_path = clean_file_path(excel_path)
        pdf_path = os.path.splitext(excel_path)[0] + ".pdf"
        
        # 1. Primary method: COM Object (Requires Excel installed, Windows only)
        if win32com and platform.system() == "Windows":
            try:
                log_callback(f"Attempting conversion via Excel COM: {os.path.basename(excel_path)}...")
                excel = win32com.client.DispatchEx("Excel.Application")
                excel.Visible = False
                excel.DisplayAlerts = False
                wb = excel.Workbooks.Open(excel_path)
                
                # xlTypePDF = 0
                wb.ExportAsFixedFormat(0, pdf_path)
                
                wb.Close(False)
                excel.Quit()
                log_callback(f"✅ Conversion via Excel COM successful: {pdf_path}")
                completion_callback("Success", f"Excel has been converted to PDF via COM:\n{pdf_path}")
                return
            except Exception as com_err:
                log_callback(f"⚠️ COM conversion failed ({com_err}), trying fallback...")
        
        # 2. Fallback method: Pandas (Simpler, works everywhere, but may lose formatting)
        log_callback("Conversion via Pandas/Lib (formatting may vary)...")
        # Note: This is a basic conversion, high fidelity Excel to PDF without native interop is hard.
        # We'll suggest installing Excel if this fails or formatting is bad.
        
        # For a truly cross-platform simple fallback, we might use xlsxwriter for simple data
        # but here we'll just log that it's ideally done on Windows with Excel.
        if platform.system() != "Windows":
            completion_callback("Warning", "Excel to PDF conversion is best supported on Windows with Microsoft Excel installed.")
        else:
            completion_callback("Error", "Excel to PDF requires Microsoft Excel and pywin32 to be installed for best results.")

    except Exception as e:
        log_callback(f"❌ Conversion failed: {e}")
        completion_callback("Error", f"Failed to convert Excel to PDF: {e}")

def image_to_pdf_task(image_paths: List[str], log_callback: Callable[[str], None], completion_callback: Callable[[str, str], None]) -> None:
    """Combines multiple images into a single PDF."""
    try:
        if not image_paths:
            completion_callback("Error", "No images selected.")
            return

        image_paths = [clean_file_path(p) for p in image_paths]
        output_path = os.path.join(os.path.dirname(image_paths[0]), "images_to_pdf.pdf")
        
        log_callback(f"Combining {len(image_paths)} images into PDF: {os.path.basename(output_path)}...")
        
        images = []
        for p in image_paths:
            img = Image.open(p).convert("RGB")
            images.append(img)
            
        if images:
            images[0].save(output_path, save_all=True, append_images=images[1:])
            log_callback(f"✅ Image to PDF conversion successful: {output_path}")
            completion_callback("Success", f"Images converted to PDF:\n{output_path}")
        else:
            completion_callback("Error", "No valid images found to convert.")
            
    except Exception as e:
        log_callback(f"❌ Image to PDF failed: {e}")
        completion_callback("Error", f"Failed to convert images to PDF: {e}")

def resize_images_task(src_folder, mode, value, quality, log_callback, completion_callback):
    """Resizes all images in a folder by width or percentage."""
    tgt_folder = os.path.join(src_folder, "resized")
    os.makedirs(tgt_folder, exist_ok=True)
    log_callback(f"Resized images will be saved in: {tgt_folder}")
    files = [f for f in os.listdir(src_folder) if f.lower().endswith(('.jpg','.jpeg','.png','.webp'))]
    if not files:
        log_callback("No compatible images found."); return
    
    log_callback(f"Starting resize process for {len(files)} images...")
    for i, f in enumerate(files):
        if (i + 1) % 20 == 0: 
            log_callback(f"  ...resizing image {i+1} of {len(files)}")
        try:
            with Image.open(os.path.join(src_folder, f)) as img:
                ow, oh = img.size
                nw, nh = ow, oh
                if mode == "width":
                    if ow > value:
                        ratio = value / float(ow)
                        nw, nh = value, int(float(oh) * ratio)
                else:
                    nw, nh = int(ow * value / 100), int(oh * value / 100)
                
                if nw < 1: nw = 1
                if nh < 1: nh = 1

                if (nw, nh) != (ow, oh):
                    resample = Image.Resampling.LANCZOS if hasattr(Image, 'Resampling') else Image.LANCZOS
                    img = img.resize((nw, nh), resample)

                if img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")
                
                save_path = os.path.join(tgt_folder, f)
                if f.lower().endswith(('.jpg', '.jpeg')):
                    img.save(save_path, "JPEG", quality=quality, optimize=True)
                else:
                    img.save(save_path)
        except Exception as e:
            log_callback(f"Error with {f}: {e}")
            
    log_callback("\n✅ Image resizing complete.")
    completion_callback("Success", "Image processing is complete.")

def format_numbers_task(file_path):
    """Reads a column from a file and formats it into a single line."""
    try:
        p = clean_file_path(file_path)
        if p.lower().endswith((".xlsx",".xls")): df = pd.read_excel(p, header=None, usecols=[0], dtype=str)
        else: df = pd.read_csv(p, header=None, usecols=[0], dtype=str, on_bad_lines='skip', sep=r'\s+|\t|,', engine='python')
        nums = df[0].dropna().str.strip().tolist()
        if not nums: return ("No numbers found.", None)
        out_str = ",".join(nums)
        out_path = "formatted_numbers.txt"
        with open(out_path, "w", encoding='utf-8') as f: f.write(out_str)
        return (None, f"Formatted text saved to {os.path.abspath(out_path)}")
    except Exception as e:
        return (f"Could not process file: {e}", None)

def _process_rug_size_row(s):
    """Safely processes a rug size string."""
    try:
        w_in, h_in = size_to_inches_wh(s)
        area = calculate_sqft(s)
        return {'w': w_in, 'h': h_in, 'a': area}
    except Exception:
        return {'w': None, 'h': None, 'a': None}

def bulk_rug_sizer_task(path, col, log_callback, completion_callback):
    """Processes a sheet of rug sizes and adds calculated columns."""
    log_callback(f"Processing rug sizes from: {path}")
    try:
        df = pd.read_excel(path) if path.lower().endswith((".xlsx",".xls")) else pd.read_csv(path)
        log_callback(f"Successfully loaded {len(df)} rows from the file.")
    except Exception as e:
        log_callback(f"Error reading file: {e}"); completion_callback("Error", f"Could not read file: {e}"); return
    
    sel_col = None
    if len(col) == 1 and col.isalpha():
        idx = ord(col.upper()) - ord('A')
        if idx < len(df.columns): sel_col = df.columns[idx]
    elif col in df.columns: sel_col = col
    
    if not sel_col:
        completion_callback("Error", f"Column '{col}' not found."); return

    total_rows = len(df)
    results = []
    for i, row_value in enumerate(df[sel_col]):
        results.append(_process_rug_size_row(row_value))
        check_interval = min(100, total_rows // 10 or 1)
        if (i + 1) % check_interval == 0:
            percentage = (i + 1) * 100 / total_rows
            log_callback(f"  ...Progress: {percentage:.0f}% ({i + 1}/{total_rows})")

    res = pd.Series(results, index=df.index)
    
    df["Width_in"] = [r['w'] for r in res]; df["Height_in"] = [r['h'] for r in res]; df["Area_sqft"] = [r['a'] for r in res]
    
    out_path = f"{os.path.splitext(path)[0]}_with_sizes.xlsx"
    try:
        df.to_excel(out_path, index=False)
        log_callback(f"✅ Saved to: {out_path}")
        completion_callback("Success", f"Processed file saved to:\n{out_path}")
    except Exception as e:
        csv_path = f"{os.path.splitext(path)[0]}_with_sizes.csv"; df.to_csv(csv_path, index=False)
        log_callback(f"Could not save as Excel ({e}). ✅ Saved as CSV instead: {csv_path}")
        completion_callback("Saved as CSV", f"Could not save as Excel. Saved as CSV instead:\n{csv_path}")

def generate_qr_task(data, fname, output_type, dymo_size_info, bottom_text):
    """Generates a QR code as a PNG or Dymo label image."""
    try:
        img = qrcode.make(data)
        if output_type == "PNG":
            img.save(fname)
        else: # Dymo
            label_image = create_label_image(img, dymo_size_info, bottom_text)
            label_image.save(fname)
        return (f"✅ QR Code saved as '{fname}'", f"QR Code saved to:\n{os.path.abspath(fname)}")
    except Exception as e:
        return (f"Error generating QR Code: {e}", None)

def generate_barcode_task(data, fname, bc_format, output_type, dymo_size_info, bottom_text):
    """Generates a barcode as a PNG or Dymo label image."""
    dependency_issue = _verify_barcode_dependencies()
    if dependency_issue is not None:
        return (f"Error generating barcode: {dependency_issue}", None)

    try:
        fallback_message: Optional[str] = None
        if output_type == "PNG":
            barcode_img, writer = _render_barcode_image(data, bc_format)
            fallback_message = getattr(writer, "font_warning_message", None)
            saved_fname = fname
            if not saved_fname.lower().endswith(".png"):
                saved_fname = f"{saved_fname}.png"
            barcode_img.save(saved_fname)
            log_message = f"✅ Barcode saved as '{saved_fname}'"
            detail_message = f"Barcode saved to:\n{os.path.abspath(saved_fname)}"
        else:  # Dymo
            barcode_pil_img, writer = _render_barcode_image(
                data,
                bc_format,
                writer_options={
                    "module_height": 18.0,
                    "quiet_zone": 6,
                },
            )
            fallback_message = getattr(writer, "font_warning_message", None)
            label_image = create_label_image(barcode_pil_img, dymo_size_info, bottom_text)
            label_image.save(fname)
            log_message = f"✅ Dymo Label saved as '{fname}'"
            detail_message = f"Dymo Label saved to:\n{os.path.abspath(fname)}"

        if fallback_message:
            log_message = f"⚠️ {fallback_message}\n{log_message}"

        return (log_message, detail_message)
    except Exception as e:
        return (f"Error generating barcode: {e}", None)


def _load_font(preferred_names, size):
    for name in preferred_names:
        resource_candidates = [name]
        if not os.path.dirname(name):
            resource_candidates.append(os.path.join("fonts", name))
        for resource_name in resource_candidates:
            resource_path = get_resource_path(resource_name)
            if resource_path:
                try:
                    return ImageFont.truetype(resource_path, size=size)
                except (IOError, OSError):
                    logging.debug(
                        "Failed to load font from resource '%s'", resource_path
                    )

        if os.path.isabs(name) and os.path.exists(name):
            try:
                return ImageFont.truetype(name, size=size)
            except (IOError, OSError):
                logging.debug("Failed to load font from absolute path '%s'", name)
                continue

        try:
            return ImageFont.truetype(name, size=size)
        except (IOError, OSError):
            logging.debug("Failed to load font '%s' from system fonts", name)
            continue

    return ImageFont.load_default()


def _append_barcode_text(barcode_img: Image.Image, text: str) -> Image.Image:
    """Append human readable text below the barcode image using fallback fonts."""

    text = (text or "").strip()
    if not text:
        return barcode_img

    if barcode_img.mode != "RGB":
        barcode_img = barcode_img.convert("RGB")

    width, height = barcode_img.size
    padding = max(4, width // 40)
    font_size = max(10, min(36, width // 10))
    font = _load_font(
        [
            "DejaVuSans.ttf",
            "Arial.ttf",
            "LiberationSans-Regular.ttf",
            "Helvetica.ttf",
            "Verdana.ttf",
        ],
        size=font_size,
    )

    draw = ImageDraw.Draw(barcode_img)
    bbox = draw.textbbox((0, 0), text, font=font)
    text_width = bbox[2] - bbox[0]
    text_height = bbox[3] - bbox[1]

    new_height = height + text_height + padding * 2
    new_image = Image.new("RGB", (width, new_height), "white")
    new_image.paste(barcode_img, (0, 0))

    text_x = max(padding, (width - text_width) // 2)
    text_y = height + padding
    ImageDraw.Draw(new_image).text((text_x, text_y), text, font=font, fill="black")
    return new_image


def _fit_font(draw, text, preferred_names, max_width, initial_size, min_size):
    """Return a font whose rendered width fits inside ``max_width``."""

    size = initial_size
    while size > min_size:
        font = _load_font(preferred_names, size=size)
        bbox = draw.textbbox((0, 0), text, font=font)
        text_width = bbox[2] - bbox[0]
        if text_width <= max_width:
            return font, size
        size -= 1

    return _load_font(preferred_names, size=min_size), min_size


def _exception_details(exc: BaseException) -> Tuple[str, str]:
    """Return a ``(message, stack)`` tuple for the provided exception."""

    message = f"{exc.__class__.__name__}: {exc}"
    stack = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))
    return message, stack


def _is_font_resource_error(exc: BaseException) -> bool:
    """Return ``True`` when the exception chain indicates a missing font resource."""

    target = "cannot open resource"
    to_check: List[BaseException] = [exc]
    seen: Set[int] = set()

    while to_check:
        current = to_check.pop()
        identifier = id(current)
        if identifier in seen:
            continue
        seen.add(identifier)

        if target in str(current).lower():
            return True

        if getattr(current, "__cause__", None) is not None:
            to_check.append(current.__cause__)  # type: ignore[arg-type]
        if getattr(current, "__context__", None) is not None:
            to_check.append(current.__context__)  # type: ignore[arg-type]

    return False


def _verify_barcode_dependencies() -> Optional[str]:
    """Return ``None`` if barcode dependencies are available, else an error message."""

    dependency_hint = "Install Pillow, python-barcode, and reportlab if needed."

    if _BARCODE_IMPORT_ERROR is not None:
        message, _stack = _exception_details(_BARCODE_IMPORT_ERROR)
        return f"python-barcode unavailable ({message}). {dependency_hint}"

    if barcode is None or ImageWriter is None:  # pragma: no cover - defensive guard
        return f"python-barcode ImageWriter is not available. {dependency_hint}"

    try:
        ImageWriter()
    except Exception as exc:  # pragma: no cover - initialization edge case
        message, _stack = _exception_details(exc)
        return f"Unable to initialize python-barcode ImageWriter ({message}). {dependency_hint}"

    return None


def _select_rinven_barcode_formats(_data: str) -> List[str]:
    """Return the barcode symbologies to attempt for Rinven tags.

    Rinven stakeholders require that all barcodes are rendered using Code 128.
    Historically, the code attempted to optimise by preferring other formats
    such as EAN or UPC for numeric data; however, that behaviour caused the
    generated labels to deviate from the mandated Code 128 symbology. The
    implementation now always returns a single-entry list with ``code128`` so
    that every rendered barcode adheres to this requirement.
    """

    return ["code128"]


def _render_barcode_image(
    data: str,
    bc_format: str,
    writer_options: Optional[Dict[str, object]] = None,
) -> Tuple[Image.Image, _SafeImageWriter]:
    """Render a barcode image using the safe writer helper."""

    if barcode is None or ImageWriter is None:  # pragma: no cover - defensive guard
        raise RuntimeError("Barcode dependencies are unavailable")

    barcode_class = barcode.get_barcode_class(bc_format)

    def _render_with_writer(
        active_writer: _SafeImageWriter,
        options: Optional[Dict[str, object]] = None,
    ) -> Tuple[Image.Image, _SafeImageWriter]:
        instance = barcode_class(data, writer=active_writer)
        img = instance.render(writer_options=options)
        return img, active_writer

    effective_writer_options: Dict[str, object] = {
        "write_text": False,
        "module_width": 1.2,
        "module_height": 10.0,
        "quiet_zone": 2.0,
    }

    if writer_options:
        effective_writer_options.update(writer_options)

    try:
        return _render_with_writer(_SafeImageWriter(), effective_writer_options)
    except Exception as exc:  # noqa: BLE001 - barcode library raised an error
        if not _is_font_resource_error(exc):
            raise

        fallback_options = dict(effective_writer_options)
        fallback_options["write_text"] = False

        fallback_writer = _SafeImageWriter()
        try:
            barcode_img, writer = _render_with_writer(
                fallback_writer, fallback_options
            )
        except Exception:
            raise exc

        barcode_img = _append_barcode_text(barcode_img, data)

        warning = (
            writer.font_warning_message
            or "Barcode font unavailable. Text rendered with fallback font."
        )
        writer.font_fallback_used = True
        writer.font_warning_message = warning
        return barcode_img, writer


def _tighten_barcode_whitespace(
    barcode_img: Image.Image, margin_x: int, margin_y: int
) -> Image.Image:
    """Crop redundant whitespace around a rendered barcode image."""

    if margin_x <= 0 and margin_y <= 0:
        return barcode_img

    grayscale = barcode_img if barcode_img.mode == "L" else barcode_img.convert("L")
    bbox = ImageOps.invert(grayscale).getbbox()
    if not bbox:
        return barcode_img

    left, upper, right, lower = bbox
    left = max(left - margin_x, 0)
    upper = max(upper - margin_y, 0)
    right = min(right + margin_x, barcode_img.width)
    lower = min(lower + margin_y, barcode_img.height)

    if (
        left == 0
        and upper == 0
        and right == barcode_img.width
        and lower == barcode_img.height
    ):
        return barcode_img

    return barcode_img.crop((left, upper, right, lower))


def _render_rinven_barcode(data: str, dpi: int) -> Tuple[Image.Image, str, Optional[str]]:
    """Render the barcode image for Rinven tags.

    Returns a tuple of ``(image, format_name, font_warning_message)`` where the
    warning entry is ``None`` when the preferred TrueType font was available.
    """

    dependency_issue = _verify_barcode_dependencies()
    if dependency_issue is not None:
        raise RuntimeError(dependency_issue)

    errors: List[Dict[str, str]] = []
    for bc_format in _select_rinven_barcode_formats(data):
        try:
            barcode_img, writer = _render_barcode_image(
                data,
                bc_format,
                writer_options={
                    "module_height": 18.0,
                    "quiet_zone": 6,
                },
            )
            warning_message = getattr(writer, "font_warning_message", None)
            return barcode_img, bc_format, warning_message
        except Exception as exc:  # noqa: BLE001 - external library
            message, stack = _exception_details(exc)
            errors.append({"format": bc_format, "message": message, "stack": stack})

    if not errors:
        raise RuntimeError("Barcode rendering failed for an unknown reason")

    # Log all errors for transparency before raising the final exception.
    for entry in errors:
        logging.error(
            "Failed to render %s barcode for Rinven tag: %s\n%s",
            entry.get("format", "unknown"),
            entry.get("message", ""),
            entry.get("stack", ""),
        )

    first_error = errors[0]
    summary = first_error.get("message", "Barcode rendering failed")
    format_name = first_error.get("format")
    if format_name:
        summary = f"{format_name}: {summary}"
    combined_stack = first_error.get("stack", "")
    detailed_message = summary
    if combined_stack:
        detailed_message = f"{summary}\n{combined_stack}"

    raise RuntimeError(detailed_message)


def _normalize_tag_value(value: Optional[str]) -> str:
    """Normalize text for Rinven tag rendering by trimming and collapsing spaces."""

    if value is None:
        return ""

    text = str(value).replace("\u00a0", " ")
    collapsed = " ".join(text.split())
    return collapsed.strip()


def _prepare_rinven_fields(
    details: Dict[str, str], only_filled_fields: bool
) -> Tuple[Dict[str, str], List[Tuple[str, str]], List[str]]:
    """Return normalized details and ordered field/value pairs for rendering."""

    dynamic_fields = details.get("_fields")

    normalized_details: Dict[str, str] = {}
    for key, value in details.items():
        if key == "_fields":
            continue
        normalized_details[key] = _normalize_tag_value(value)

    # Bulk (Excel) tags carry their own attribute list in the same order as the
    # Excel columns, so moving a column in the sheet moves the line on the tag.
    if isinstance(dynamic_fields, (list, tuple)):
        included_keys: List[str] = []
        field_entries: List[Tuple[str, str]] = []
        for entry in dynamic_fields:
            try:
                label, value = entry
            except (TypeError, ValueError):
                continue
            label_text = _normalize_tag_value(label)
            value_text = _normalize_tag_value(value)
            if not label_text:
                continue
            if value_text:
                field_entries.append((label_text, value_text))
                included_keys.append(label_text)
            elif not only_filled_fields:
                field_entries.append((label_text, ""))
        return normalized_details, field_entries, included_keys

    field_order: List[Tuple[str, str]] = [
        ("design", "Design"),
        ("color", "Color"),
        ("size", "Size"),
        ("area", "Area"),
        ("origin", "Origin"),
        ("style", "Style"),
        ("content", "Content"),
        ("type", "Type"),
        ("sku", "SKU"),
        ("rug_no", "Rug #"),
    ]

    included_keys: List[str] = []
    field_entries: List[Tuple[str, str]] = []

    for key, label in field_order:
        value = normalized_details.get(key, "")
        if value:
            field_entries.append((label, value))
            included_keys.append(key)
        elif not only_filled_fields:
            field_entries.append((label, ""))

    return normalized_details, field_entries, included_keys


def build_rinven_tag_image(
    details: Dict[str, str],
    include_barcode: bool,
    barcode_data: Optional[str],
    only_filled_fields: bool = True,
    output_format: str = "png",
    label_size_in: Optional[Tuple[float, float]] = None,
):
    """Render the Rinven tag image and return it with rendering metadata."""

    # Pre-format MSRP so it renders as a small currency line within the field
    # list (e.g. "Price: $1,200"). The Sale Price is drawn large separately.
    if details.get("msrp"):
        details = dict(details)
        details["msrp"] = _format_msrp_text(details.get("msrp"))

    normalized_details, field_entries, included_keys = _prepare_rinven_fields(
        details, only_filled_fields
    )

    formatted_price = _format_price_text(normalized_details.get("price"))
    if formatted_price:
        normalized_details["price"] = formatted_price

    included_keys = list(included_keys)
    has_price_value = bool(_normalize_tag_value(normalized_details.get("price")))
    if has_price_value and "price" not in included_keys:
        included_keys.insert(0, "price")

    normalized_barcode = _normalize_tag_value(barcode_data)
    barcode_enabled = bool(include_barcode and normalized_barcode)

    warnings: List[Dict[str, str]] = []
    if include_barcode and not normalized_barcode:
        warnings.append({"code": "barcode_missing"})

    is_dymo_output = output_format.lower() == "dymo"
    DPI = 300
    if label_size_in:
        width_in, height_in = label_size_in
        if width_in <= 0 or height_in <= 0:
            raise ValueError("Label dimensions must be positive values.")
    elif is_dymo_output:
        width_in = 2.3
        height_in = 4.0
    else:
        width_in = 4.0
        height_in = 2.3125  # DYMO 30256 Shipping (4" x 2-5/16")
    width_px = int(round(width_in * DPI))
    height_px = int(round(height_in * DPI))
    padding = int(0.12 * DPI)
    top_extra_padding = int(0.06 * DPI)

    try:
        template_image = None
        if not is_dymo_output:
            template_candidates = [
                ("rinven_tag_template.png",),
                ("templates", "rinven_tag_template.png"),
                ("assets", "rinven_tag_template.png"),
            ]
            for candidate in template_candidates:
                template_path = get_resource_path(*candidate)
                if not template_path:
                    continue
                try:
                    with Image.open(template_path) as img:
                        template_image = img.convert("RGB")
                    break
                except (FileNotFoundError, OSError) as exc:
                    logging.warning(
                        "Failed to load Rinven tag template from '%s': %s",
                        template_path,
                        exc,
                    )
                    template_image = None

        if template_image is not None:
            if template_image.size != (width_px, height_px):
                template_image = template_image.resize(
                    (width_px, height_px), Image.Resampling.LANCZOS
                )
            canvas = template_image.copy()
        else:
            if is_dymo_output:
                canvas = Image.new("1", (width_px, height_px), 1)
            else:
                canvas = Image.new("RGB", (width_px, height_px), "white")

        draw = ImageDraw.Draw(canvas)
        text_fill = 0 if is_dymo_output else "black"

        title_font_size = int(0.18 * DPI)
        title_pref_fonts = [
            "arialbd.ttf",
            "Arial Bold.ttf",
            "Helvetica-Bold.ttf",
            "Verdana Bold.ttf",
            "LiberationSans-Bold.ttf",
        ]
        font_size_value = details.get("font_size", "20")
        try:
            font_size_pt = int(str(font_size_value).strip())
        except (TypeError, ValueError):
            font_size_pt = 20
        base_font_px = max(int(round((font_size_pt / 72.0) * DPI)), 1)
        text_font_size = base_font_px

        def _pt_to_px(value, default_px):
            """Convert a point-size string to pixels, or return ``default_px``."""
            try:
                pt = int(str(value).strip())
            except (TypeError, ValueError):
                return default_px
            if pt <= 0:
                return default_px
            return max(int(round((pt / 72.0) * DPI)), 1)

        text_pref_fonts = [
            "arial.ttf",
            "Helvetica.ttf",
            "Verdana.ttf",
            "LiberationSans-Regular.ttf",
        ]

        def _pt_spacing_to_px(value) -> int:
            """Convert an optional spacing value in points (decimals allowed) to pixels."""
            try:
                pt = float(str(value).strip().replace(",", "."))
            except (TypeError, ValueError):
                return 0
            if pt != pt or pt <= 0:  # NaN or non-positive
                return 0
            return int(round((pt / 72.0) * DPI))

        # Optional extra space above everything, to push the tag content down.
        top_space_px = min(_pt_spacing_to_px(details.get("top_space")), height_px // 2)
        # Optional extra space between attribute lines (e.g. Origin / Style).
        line_spacing_px = _pt_spacing_to_px(details.get("line_spacing"))
        # Optional extra space below the collection name (title).
        collection_gap_px = _pt_spacing_to_px(details.get("collection_gap"))

        # Optional fixed space after the colon, before the value
        # ("Design :   ABC-123"). 0 removes the space; empty keeps the default.
        value_gap_override_px: Optional[int] = None
        raw_colon_gap = str(details.get("colon_gap") or "").strip().replace(",", ".")
        if raw_colon_gap:
            try:
                colon_gap_pt = float(raw_colon_gap)
            except ValueError:
                colon_gap_pt = None
            if colon_gap_pt is not None and colon_gap_pt == colon_gap_pt:
                value_gap_override_px = max(0, int(round((colon_gap_pt / 72.0) * DPI)))

        current_y = padding + top_extra_padding + top_space_px

        # Attributes the Excel/UI asked to print in bold, e.g. "Rug #, Design".
        bold_labels: Set[str] = set()
        bold_all = False
        for raw_name in re.split(r"[,;|/\n]+", str(details.get("bold_fields") or "")):
            name = " ".join(raw_name.split()).strip().lower()
            if not name:
                continue
            if name in ("all", "hepsi", "tumu", "tümü"):
                bold_all = True
                continue
            bold_labels.add(name)
            alias_label = _RINVEN_FIELD_ALIASES.get(name)
            if alias_label:
                bold_labels.add(alias_label.lower())

        def _is_bold(label: str) -> bool:
            return bold_all or label.strip().lower() in bold_labels

        bold_font_cache: Dict[int, Any] = {}

        def _bold_font(size: int):
            if size not in bold_font_cache:
                bold_font_cache[size] = _load_font(title_pref_fonts, size=size)
            return bold_font_cache[size]

        # "top" (default) keeps Sale Price / Price above the barcode;
        # "bottom" moves both lines to the bottom edge of the tag.
        price_position = " ".join(str(details.get("price_position") or "").split()).lower()
        _bottom_words = (
            "bottom", "below", "footer", "end", "alt", "aşağı", "asagi", "alt kisim", "alt kısım",
        )
        prices_at_bottom = price_position in _bottom_words
        # "bottom" moves the barcode to the bottom; above the prices when they
        # are at the bottom too.
        barcode_position = " ".join(str(details.get("barcode_position") or "").split()).lower()
        barcode_at_bottom = barcode_position in _bottom_words

        # Lay out the price lines first: (text, font, x, bbox, gap_after).
        price_lines: List[Tuple[str, Any, int, Tuple[int, int, int, int], int]] = []
        price_text = normalized_details.get("price", "")
        price_drawn = False
        price_font_size = int(0.18 * DPI)
        if price_text:
            price_pref_fonts = title_pref_fonts
            price_font_size = _pt_to_px(details.get("price_font_size"), int(0.18 * DPI))
            min_price_font = min(price_font_size, max(int(0.1 * DPI), 30))
            price_font, price_font_size = _fit_font(
                draw,
                price_text,
                price_pref_fonts,
                width_px - (padding * 2),
                price_font_size,
                min_price_font,
            )
            bbox = draw.textbbox((0, 0), price_text, font=price_font)
            price_x = (width_px - (bbox[2] - bbox[0])) // 2
            price_lines.append((price_text, price_font, price_x, bbox, int(0.03 * DPI)))
            price_drawn = True

        # MSRP ("Price: $x") is a smaller line directly beneath the Sale Price so
        # the two prices read as a stacked block.
        msrp_value = normalized_details.get("msrp", "")
        msrp_drawn = False
        if msrp_value:
            msrp_line = f"Price: {msrp_value}"
            default_msrp_px = (
                max(int(round(price_font_size * 0.7)), 30)
                if price_drawn
                else int(0.14 * DPI)
            )
            msrp_font_size = _pt_to_px(details.get("msrp_font_size"), default_msrp_px)
            min_msrp_font = min(msrp_font_size, max(int(0.09 * DPI), 24))
            msrp_pref_fonts = title_pref_fonts if _is_bold("price") else text_pref_fonts
            msrp_font, msrp_font_size = _fit_font(
                draw,
                msrp_line,
                msrp_pref_fonts,
                width_px - (padding * 2),
                msrp_font_size,
                min_msrp_font,
            )
            bbox = draw.textbbox((0, 0), msrp_line, font=msrp_font)
            msrp_x = (width_px - (bbox[2] - bbox[0])) // 2
            price_lines.append((msrp_line, msrp_font, msrp_x, bbox, int(0.05 * DPI)))
            msrp_drawn = True
            if "msrp" not in included_keys:
                included_keys.append("msrp")

        # Follow the Excel column order: if the Price column comes before
        # Sale Price, print the Price line first. Each line keeps its own size.
        if len(price_lines) == 2 and str(details.get("price_order") or "").strip().lower() == "price_first":
            first_line, second_line = price_lines[1], price_lines[0]
            price_lines = [
                first_line[:4] + (int(0.03 * DPI),),
                second_line[:4] + (int(0.05 * DPI),),
            ]

        def _draw_price_lines(start_y: int) -> int:
            y = start_y
            for line_text, line_font, line_x, line_bbox, gap_after in price_lines:
                draw.text((line_x, y), line_text, fill=text_fill, font=line_font)
                y += (line_bbox[3] - line_bbox[1]) + gap_after
            return y

        bottom_price_block_px = 0
        if price_lines and prices_at_bottom:
            last_index = len(price_lines) - 1
            for index, (_, _, _, line_bbox, gap_after) in enumerate(price_lines):
                if index == last_index:
                    bottom_price_block_px += line_bbox[3]
                else:
                    bottom_price_block_px += (line_bbox[3] - line_bbox[1]) + gap_after
        elif price_lines:
            current_y = _draw_price_lines(current_y)

        barcode_img: Optional[Image.Image] = None
        barcode_format_used: Optional[str] = None
        if barcode_enabled:
            try:
                raw_barcode, barcode_format_used, font_warning_message = _render_rinven_barcode(
                    normalized_barcode,
                    DPI,
                )
                target_mode = "1" if is_dymo_output else "RGB"
                barcode_img = raw_barcode.convert(target_mode)
                # Preserve a generous quiet zone around the barcode to keep it
                # easily scannable even after the surrounding whitespace is
                # trimmed. Empirically a wider horizontal margin greatly
                # improves reliability for handheld scanners, so reserve more
                # space than the bare minimum before cropping.
                # Expand the quiet zone to keep scanners happy even when the label is
                # trimmed closely or printed slightly off-center.
                margin_x = max(18, int(round(0.1 * DPI)))
                margin_y = max(12, int(round(0.06 * DPI)))
                barcode_img = _tighten_barcode_whitespace(barcode_img, margin_x, margin_y)
                if font_warning_message:
                    has_font_warning = any(
                        isinstance(entry, dict) and entry.get("code") == "barcode_font_warning"
                        for entry in warnings
                    )
                    if not has_font_warning:
                        warnings.append(
                            {
                                "code": "barcode_font_warning",
                                "message": font_warning_message,
                            }
                        )
            except Exception as exc:  # pragma: no cover - GUI feedback
                message, stack = _exception_details(exc)
                logging.error(
                    "Unable to render barcode for Rinven tag: %s\n%s",
                    message,
                    stack,
                )
                warnings.append(
                    {
                        "code": "barcode_error",
                        "message": message,
                        "stack": stack,
                    }
                )

        if barcode_img is not None:
            # Draw the barcode before any text so it remains visually on top of the canvas.
            max_barcode_width = width_px - (padding * 2)
            max_barcode_height = int(height_px * 0.34)

            if (
                barcode_img.width > max_barcode_width
                or barcode_img.height > max_barcode_height
            ):
                scale_down = min(
                    max_barcode_width / max(barcode_img.width, 1),
                    max_barcode_height / max(barcode_img.height, 1),
                    1.0,
                )
                if scale_down < 1.0:
                    new_size = (
                        int(round(barcode_img.width * scale_down)),
                        int(round(barcode_img.height * scale_down)),
                    )
                    # Downscaling with NEAREST avoids introducing grey artifacts between bars.
                    barcode_img = barcode_img.resize(new_size, _RESAMPLE_NEAREST)

            barcode_x = (width_px - barcode_img.width) // 2
            if not barcode_at_bottom:
                canvas.paste(barcode_img, (barcode_x, current_y))
                current_y += barcode_img.height + int(0.05 * DPI)

        collection_name = normalized_details.get("collection", "")
        if collection_name:
            title_max_width = width_px - (padding * 2)
            min_title_size = max(int(0.1 * DPI), 30)
            title_font, title_font_size = _fit_font(
                draw,
                collection_name,
                title_pref_fonts,
                title_max_width,
                title_font_size,
                min_title_size,
            )
            bbox = draw.textbbox((0, 0), collection_name, font=title_font)
            title_w = bbox[2] - bbox[0]
            title_h = bbox[3] - bbox[1]
            title_x = (width_px - title_w) // 2
            draw.text((title_x, current_y), collection_name, fill=text_fill, font=title_font)
            current_y += title_h + int(0.07 * DPI) + collection_gap_px

        field_padding_top = max(current_y, padding)
        current_y = field_padding_top

        base_colon_gap = int(0.03 * DPI)
        base_value_gap = int(0.05 * DPI)
        available_line_width = width_px - (padding * 2)
        # Bottom prices sit a little above the edge by default (about 0.15");
        # "Price Bottom Space (pt)" overrides that distance (0 = at the edge).
        price_bottom_space_px = int(0.15 * DPI)
        raw_bottom_space = str(details.get("price_bottom_space") or "").strip().replace(",", ".")
        if raw_bottom_space:
            try:
                bottom_space_pt = float(raw_bottom_space)
            except ValueError:
                bottom_space_pt = None
            if bottom_space_pt is not None and bottom_space_pt == bottom_space_pt:
                price_bottom_space_px = max(0, int(round((bottom_space_pt / 72.0) * DPI)))
        if not bottom_price_block_px:
            price_bottom_space_px = 0
        price_bottom_space_px = min(price_bottom_space_px, height_px // 3)
        price_area_top = height_px - padding - price_bottom_space_px - bottom_price_block_px

        # Bottom barcode: just above the bottom prices, or near the bottom edge.
        bottom_barcode_y: Optional[int] = None
        if barcode_img is not None and barcode_at_bottom:
            # Space between the bottom barcode and the prices under it:
            # about 0.15" by default, "Barcode Gap (pt)" overrides it.
            barcode_gap_px = int(0.15 * DPI)
            raw_barcode_gap = str(details.get("barcode_gap") or "").strip().replace(",", ".")
            if raw_barcode_gap:
                try:
                    barcode_gap_pt = float(raw_barcode_gap)
                except ValueError:
                    barcode_gap_pt = None
                if barcode_gap_pt is not None and barcode_gap_pt == barcode_gap_pt:
                    barcode_gap_px = max(0, int(round((barcode_gap_pt / 72.0) * DPI)))
            barcode_gap_px = min(barcode_gap_px, height_px // 4)
            if bottom_price_block_px:
                barcode_bottom_edge = price_area_top - barcode_gap_px
            else:
                barcode_bottom_edge = height_px - padding - int(0.1 * DPI)
            # On short labels make the bars shorter (never narrower) so the
            # attribute lines still fit above the barcode.
            min_line_px = int(max(int(text_font_size * 0.45), 14) * 1.35) + line_spacing_px
            needed_text_px = min_line_px * len(field_entries) + int(0.05 * DPI)
            room_for_barcode = barcode_bottom_edge - current_y - needed_text_px
            min_barcode_height = int(0.2 * DPI)
            if room_for_barcode < barcode_img.height:
                new_height = max(min_barcode_height, room_for_barcode)
                if new_height < barcode_img.height:
                    barcode_img = barcode_img.resize(
                        (barcode_img.width, new_height), _RESAMPLE_NEAREST
                    )
            bottom_barcode_y = max(current_y, barcode_bottom_edge - barcode_img.height)

        if bottom_barcode_y is not None:
            available_height = bottom_barcode_y - int(0.05 * DPI) - current_y
        elif bottom_price_block_px:
            available_height = price_area_top - int(0.05 * DPI) - current_y
        else:
            available_height = height_px - padding - current_y
        min_text_size = max(int(text_font_size * 0.45), 14)

        max_label_width = colon_width = line_height = colon_gap = value_gap = 0
        max_line_width = 0

        if field_entries:

            def gap_values(font_size):
                local_colon_gap = max(base_colon_gap, int(font_size * 0.2))
                local_value_gap = max(base_value_gap, int(font_size * 0.4))
                if value_gap_override_px is not None:
                    local_value_gap = value_gap_override_px
                return local_colon_gap, local_value_gap

            def measurements(font, font_size):
                local_colon_gap, local_value_gap = gap_values(font_size)
                colon_bbox = draw.textbbox((0, 0), ":", font=font)
                local_colon_width = colon_bbox[2] - colon_bbox[0]
                local_line_height = int(font_size * 1.35) + line_spacing_px
                widest_label = 0
                local_max_line_width = 0
                fits_width = True
                for label, value in field_entries:
                    line_font = _bold_font(font_size) if _is_bold(label) else font
                    label_bbox = draw.textbbox((0, 0), label, font=line_font)
                    label_width = label_bbox[2] - label_bbox[0]
                    value_text = value.strip()
                    value_bbox = draw.textbbox((0, 0), value_text, font=line_font)
                    value_width = value_bbox[2] - value_bbox[0]
                    line_width = (
                        label_width
                        + local_colon_gap
                        + local_colon_width
                        + local_value_gap
                        + value_width
                    )
                    local_max_line_width = max(local_max_line_width, line_width)
                    if line_width > available_line_width:
                        fits_width = False
                        break
                    widest_label = max(widest_label, label_width)
                return (
                    fits_width,
                    widest_label,
                    local_colon_width,
                    local_line_height,
                    local_colon_gap,
                    local_value_gap,
                    local_max_line_width,
                )

            text_font = _load_font(text_pref_fonts, size=text_font_size)
            (
                fits_width,
                max_label_width,
                colon_width,
                line_height,
                colon_gap,
                value_gap,
                max_line_width,
            ) = measurements(text_font, text_font_size)
            total_height = line_height * len(field_entries)

            while (not fits_width or total_height > available_height) and text_font_size > min_text_size:
                text_font_size -= 1
                text_font = _load_font(text_pref_fonts, size=text_font_size)
                (
                    fits_width,
                    max_label_width,
                    colon_width,
                    line_height,
                    colon_gap,
                    value_gap,
                    max_line_width,
                ) = measurements(text_font, text_font_size)
                total_height = line_height * len(field_entries)

            if not fits_width or total_height > available_height:
                longest_value = max(
                    (value.strip() for _, value in field_entries),
                    key=len,
                    default="",
                )
                text_font, text_font_size = _fit_font(
                    draw,
                    longest_value,
                    text_pref_fonts,
                    available_line_width,
                    text_font_size,
                    min_text_size,
                )
                (
                    fits_width,
                    max_label_width,
                    colon_width,
                    line_height,
                    colon_gap,
                    value_gap,
                    max_line_width,
                ) = measurements(text_font, text_font_size)
                total_height = line_height * len(field_entries)

            text_block_width = max_line_width
            start_x = max(padding, (width_px - text_block_width) // 2)

            for label, value in field_entries:
                label_text = label
                value_text = value.strip()
                line_font = _bold_font(text_font_size) if _is_bold(label) else text_font
                draw.text((start_x, current_y), label_text, fill=text_fill, font=line_font)
                colon_x = start_x + max_label_width + colon_gap
                draw.text((colon_x, current_y), ":", fill=text_fill, font=line_font)
                value_x = colon_x + colon_width + value_gap
                draw.text((value_x, current_y), value_text, fill=text_fill, font=line_font)
                current_y += line_height

        if bottom_barcode_y is not None and barcode_img is not None:
            canvas.paste(barcode_img, ((width_px - barcode_img.width) // 2, bottom_barcode_y))

        if price_lines and prices_at_bottom:
            first_bbox = price_lines[0][3]
            _draw_price_lines(price_area_top - first_bbox[1])

        has_content = bool(
            price_drawn
            or msrp_drawn
            or collection_name
            or (barcode_img is not None)
            or any(value for _, value in field_entries)
        )

        metadata = {
            "normalized_details": normalized_details,
            "included_field_keys": included_keys,
            "warnings": warnings,
            "barcode_used": bool(barcode_img),
            "barcode_format": barcode_format_used,
            "has_content": has_content,
            "has_price": price_drawn,
            "has_msrp": msrp_drawn,
        }

        return canvas, metadata

    except Exception:
        logging.exception("Error rendering Rinven tag")
        raise


def generate_rinven_tag_label(
    details,
    fname,
    include_barcode,
    barcode_data,
    only_filled_fields: bool = True,
    output_format: str = "png",
    label_size_in: Optional[Tuple[float, float]] = None,
):
    """Creates a Rinven tag label sized for a portrait 4" x 6" label."""

    try:
        is_dymo_output = output_format.lower() == "dymo"
        canvas, metadata = build_rinven_tag_image(
            details,
            include_barcode,
            barcode_data,
            only_filled_fields=only_filled_fields,
            output_format=output_format,
            label_size_in=label_size_in,
        )

        if not metadata.get("has_content"):
            return ("⚠️ No content available to export.", None, metadata)

        if is_dymo_output:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".bmp") as tmp_file:
                saved_path = Path(tmp_file.name)
            canvas.save(saved_path, format="BMP")
        else:
            canvas.save(fname)
            saved_path = Path(fname)
        metadata = dict(metadata or {})
        metadata["output_path"] = str(saved_path)
        return (
            f"✅ Rinven tag saved as '{saved_path}'",
            f"Rinven tag saved to:\n{saved_path.resolve()}",
            metadata,
        )
    except Exception as exc:  # pragma: no cover - GUI feedback
        logging.exception("Error generating Rinven tag")
        return (f"Error generating Rinven tag: {exc}", None, {"warnings": ["render_error"]})


def send_image_to_printer(printer_name: str, image_path: str) -> None:
    """Send the specified image to a system printer."""

    if not printer_name:
        raise RuntimeError("Printer name is required.")
    if not image_path or not os.path.exists(image_path):
        raise RuntimeError(f"File not found: {image_path}")

    system = platform.system()
    if system == "Windows":
        if win32print is None:
            raise RuntimeError("win32print module is not available.")

        import win32ui  # type: ignore
        from PIL import ImageWin

        handle = win32print.OpenPrinter(printer_name)
        hdc = None
        try:
            hdc = win32ui.CreateDC()
            hdc.CreatePrinterDC(printer_name)

            printable_area = (
                hdc.GetDeviceCaps(8),  # HORZRES
                hdc.GetDeviceCaps(10),  # VERTRES
            )
            printer_size = (
                hdc.GetDeviceCaps(110),  # PHYSICALWIDTH
                hdc.GetDeviceCaps(111),  # PHYSICALHEIGHT
            )

            image = Image.open(image_path)
            if image.mode not in {"RGB", "RGBA"}:
                image = image.convert("RGB")

            scale = min(
                printable_area[0] / image.width if image.width else 1,
                printable_area[1] / image.height if image.height else 1,
            )
            scale = min(scale, 1.0)

            target_size = (
                max(1, int(image.width * scale)),
                max(1, int(image.height * scale)),
            )
            if image.size != target_size:
                image = image.resize(target_size, resample=Image.LANCZOS)

            left = int((printer_size[0] - target_size[0]) / 2)
            top = int((printer_size[1] - target_size[1]) / 2)
            right = left + target_size[0]
            bottom = top + target_size[1]

            hdc.StartDoc("Rinven Tag")
            hdc.StartPage()
            dib = ImageWin.Dib(image)
            dib.draw(hdc.GetHandleOutput(), (left, top, right, bottom))
            hdc.EndPage()
            hdc.EndDoc()
        finally:
            if hdc is not None:
                try:
                    hdc.DeleteDC()
                except Exception:
                    pass
            win32print.ClosePrinter(handle)
    else:
        if cups is None:
            raise RuntimeError("cups module is not available.")
        connection = cups.Connection()
        connection.printFile(printer_name, image_path, "Rinven Tag", {})


# Excel columns that are drawn somewhere other than the attribute list (title,
# prices, barcode) or that only control formatting. They never become a line.
_RINVEN_NON_FIELD_COLUMNS = {
    "collection", "vcollection", "collection name",
    "sale price", "saleprice", "sale", "sp", "amount",
    "price", "msrp", "retail", "list price", "list", "map",
    "barcode",
    "font_size", "font size", "font size (pt)",
    "sale price size", "sale price font size", "sp size",
    "price size", "price font size", "msrp size", "msrp font size",
    "top space", "top space (pt)", "top margin", "top padding",
    "line spacing", "line spacing (pt)", "line gap", "attribute spacing",
    "colon gap", "colon gap (pt)", "colon space", "value gap", "after colon",
    "collection gap", "collection gap (pt)", "collection spacing", "title gap",
    "space below collection",
    "price position", "price location", "prices position",
    "price bottom space", "price bottom space (pt)", "price bottom gap",
    "barcode position", "barcode location",
    "barcode gap", "barcode gap (pt)", "barcode price gap",
    "bold fields", "bold", "bold columns", "bold attributes",
}

# Known column names that share one tag label. Only the first filled column of
# each group is shown, at that column's position.
_RINVEN_FIELD_ALIASES = {
    "design": "Design",
    "color": "Color",
    "colour": "Color",
    "size": "Size",
    "asize": "Size",
    "stsize": "Size",
    "area": "Area",
    "sqft": "Area",
    "sq ft": "Area",
    "square feet": "Area",
    "origin": "Origin",
    "style": "Style",
    "content": "Content",
    "material": "Content",
    "materials": "Content",
    "type": "Type",
    "rug #": "Rug #",
    "rug no": "Rug #",
    "rugno": "Rug #",
    "sku": "SKU",
    "item sku": "SKU",
    "upc": "SKU",
}


def _build_rinven_dynamic_fields(row, columns) -> List[Tuple[str, str]]:
    """Return tag attribute lines in the same order as the Excel columns.

    Every column that is not a title/price/barcode/format column becomes a line
    labelled with its header, so new columns appear on the tag automatically.
    Ground and Border are combined into one Color line when there is no Color.
    """

    lowered = [str(column).strip().lower() for column in columns]
    has_color_column = any(name in ("color", "colour") for name in lowered)
    has_sku_column = any(_RINVEN_FIELD_ALIASES.get(name) == "SKU" for name in lowered)

    def _cell(column) -> str:
        try:
            value = row[column]
        except KeyError:
            return ""
        if value is None or (not isinstance(value, str) and pd.isna(value)):
            return ""
        return _normalize_tag_value(str(value))

    ground_border_value = ""
    if not has_color_column:
        ground = border = ""
        for column, name in zip(columns, lowered):
            if name == "ground" and not ground:
                ground = _cell(column)
            elif name == "border" and not border:
                border = _cell(column)
        if ground and border:
            ground_border_value = f"{ground}/{border}"
        else:
            ground_border_value = ground or border

    fields: List[Tuple[str, str]] = []
    used_labels: Set[str] = set()
    for column, name in zip(columns, lowered):
        if not name or name.startswith("unnamed:") or name in _RINVEN_NON_FIELD_COLUMNS:
            if name == "barcode" and not has_sku_column and "SKU" not in used_labels:
                value = _cell(column)
                if value:
                    fields.append(("SKU", value))
                    used_labels.add("SKU")
            continue

        if name in ("ground", "border") and not has_color_column:
            if "Color" not in used_labels:
                fields.append(("Color", ground_border_value))
                used_labels.add("Color")
            continue

        label = _RINVEN_FIELD_ALIASES.get(name, str(column).strip())
        value = _cell(column)
        if label in used_labels:
            continue
        if not value and label in _RINVEN_FIELD_ALIASES.values():
            # Let a later alias column (e.g. StSize after an empty ASize) fill it.
            if any(
                _RINVEN_FIELD_ALIASES.get(other) == label
                for other in lowered[lowered.index(name) + 1 :]
            ):
                continue
        fields.append((label, value))
        used_labels.add(label)

    return fields


def generate_bulk_rinven_tags(
    file_path: str,
    output_dir: str,
    include_barcode: bool,
    only_filled_fields: bool,
    font_size_value: Optional[str],
    output_format: str,
    label_size_in: Optional[Tuple[float, float]],
    log_callback=None,
    sort_mode: str = "row_order",
) -> Tuple[List[Tuple[Dict[str, str], str]], str, str]:
    """Generate Rinven tags in bulk and return the created files with their details.

    The returned tuple contains ``(generated_files, summary_message, status)`` where
    ``generated_files`` is a list of ``(details, output_path)`` tuples suitable for
    downstream printing, ``summary_message`` is a human readable description of the
    run, and ``status`` is one of ``"Success"`` or ``"Warning"``.
    """

    def _log(message: str) -> None:
        if log_callback is None:
            return
        try:
            log_callback(message)
        except Exception:  # pragma: no cover - defensive logging
            pass

    source = Path(file_path)
    if not source.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    render_format = (output_format or "png").lower()
    normalized_label_size = label_size_in if isinstance(label_size_in, tuple) else None

    try:
        output_path = Path(output_dir) if output_dir else source.parent / "rinven_tags"
        output_path.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise RuntimeError(f"Could not create output folder: {exc}") from exc

    _log(f"Starting Rinven tag generation from: {source}")

    try:
        if source.suffix.lower() in {".xlsx", ".xls"}:
            dataframe = pd.read_excel(source, dtype=str)
        else:
            dataframe = pd.read_csv(source, dtype=str)
    except Exception as exc:
        raise RuntimeError(f"Excel/CSV file could not be read: {exc}") from exc

    if dataframe.empty:
        return [], "The selected file does not contain any rows.", "Warning"

    column_lookup = {str(column).strip().lower(): column for column in dataframe.columns}

    def _first_column_position(candidates: Iterable[str]) -> Optional[int]:
        positions = [
            index
            for index, column in enumerate(dataframe.columns)
            if str(column).strip().lower() in candidates
        ]
        return min(positions) if positions else None

    # Which price line goes first follows the column order in the sheet.
    sale_price_position = _first_column_position(
        {"sale price", "saleprice", "sale", "sp", "amount"}
    )
    list_price_position = _first_column_position(
        {"price", "msrp", "retail", "list price", "list", "map"}
    )
    price_first_in_sheet = (
        sale_price_position is not None
        and list_price_position is not None
        and list_price_position < sale_price_position
    )

    def _coerce_font_size(raw_value: Optional[str]) -> Optional[str]:
        try:
            cleaned = str(raw_value).strip()
        except Exception:
            return None

        if not cleaned:
            return None

        try:
            value = int(cleaned)
        except (TypeError, ValueError):
            return None
        return str(max(value, 1))

    default_font_size = _coerce_font_size(font_size_value)

    total_rows = len(dataframe)
    pad_width = len(str(total_rows))
    generated = 0
    skipped = 0
    failures = 0
    generated_files: List[Tuple[Dict[str, str], str]] = []
    slug_counts: Dict[str, int] = {}
    row_counter = 0

    for index, row in dataframe.iterrows():
        row_counter += 1
        details = {
            "collection": _pick_first_value(row, column_lookup, ["collection", "vcollection", "collection name"]),
            "design": _pick_first_value(row, column_lookup, ["design", "rugno", "rug no", "rug #"]),
            "size": _pick_first_value(row, column_lookup, ["size", "asize", "stsize"]),
            "area": _pick_first_value(row, column_lookup, ["area", "sqft", "sq ft", "square feet"]),
            "origin": _pick_first_value(row, column_lookup, ["origin"]),
            "style": _pick_first_value(row, column_lookup, ["style"]),
            "content": _pick_first_value(row, column_lookup, ["content", "material", "materials"]),
            "type": _pick_first_value(row, column_lookup, ["type"]),
            "rug_no": _pick_first_value(row, column_lookup, ["rug #", "rug no", "rugno"]),
            "sku": _pick_first_value(row, column_lookup, ["sku", "upc", "barcode", "item sku"]),
        }

        color_value = _pick_first_value(row, column_lookup, ["color"])
        if not color_value:
            ground = _pick_first_value(row, column_lookup, ["ground"])
            border = _pick_first_value(row, column_lookup, ["border"])
            if ground and border:
                color_value = f"{ground}/{border}"
            else:
                color_value = ground or border
        details["color"] = color_value
        details["_fields"] = _build_rinven_dynamic_fields(row, list(dataframe.columns))

        # Sale Price is rendered large at the top of the tag; MSRP shows as a
        # small line within the field list.
        sale_price_raw = _pick_first_value(
            row, column_lookup, ["sale price", "saleprice", "sale", "sp", "amount"]
        )
        details["price"] = _format_price_text(sale_price_raw)
        if price_first_in_sheet:
            details["price_order"] = "price_first"
        details["msrp"] = _pick_first_value(
            row, column_lookup, ["price", "msrp", "retail", "list price", "list", "map"]
        )

        row_font_size = _coerce_font_size(
            _pick_first_value(row, column_lookup, ["font_size", "font size", "font size (pt)"])
        )
        font_size = row_font_size or default_font_size
        if font_size:
            details["font_size"] = font_size

        price_font_size = _coerce_font_size(
            _pick_first_value(
                row,
                column_lookup,
                ["sale price size", "sale price font size", "sp size"],
            )
        )
        if price_font_size:
            details["price_font_size"] = price_font_size

        msrp_font_size = _coerce_font_size(
            _pick_first_value(
                row,
                column_lookup,
                ["price size", "price font size", "msrp size", "msrp font size"],
            )
        )
        if msrp_font_size:
            details["msrp_font_size"] = msrp_font_size

        top_space_value = _pick_first_value(
            row, column_lookup, ["top space", "top space (pt)", "top margin", "top padding"]
        )
        if top_space_value:
            details["top_space"] = top_space_value

        line_spacing_value = _pick_first_value(
            row,
            column_lookup,
            ["line spacing", "line spacing (pt)", "line gap", "attribute spacing"],
        )
        if line_spacing_value:
            details["line_spacing"] = line_spacing_value

        colon_gap_value = _pick_first_value(
            row,
            column_lookup,
            ["colon gap", "colon gap (pt)", "colon space", "value gap", "after colon"],
        )
        if colon_gap_value:
            details["colon_gap"] = colon_gap_value

        collection_gap_value = _pick_first_value(
            row,
            column_lookup,
            [
                "collection gap",
                "collection gap (pt)",
                "collection spacing",
                "title gap",
                "space below collection",
            ],
        )
        if collection_gap_value:
            details["collection_gap"] = collection_gap_value

        price_position_value = _pick_first_value(
            row, column_lookup, ["price position", "price location", "prices position"]
        )
        if price_position_value:
            details["price_position"] = price_position_value

        barcode_position_value = _pick_first_value(
            row, column_lookup, ["barcode position", "barcode location"]
        )
        if barcode_position_value:
            details["barcode_position"] = barcode_position_value

        barcode_gap_value = _pick_first_value(
            row, column_lookup, ["barcode gap", "barcode gap (pt)", "barcode price gap"]
        )
        if barcode_gap_value:
            details["barcode_gap"] = barcode_gap_value

        price_bottom_space_value = _pick_first_value(
            row,
            column_lookup,
            ["price bottom space", "price bottom space (pt)", "price bottom gap"],
        )
        if price_bottom_space_value:
            details["price_bottom_space"] = price_bottom_space_value

        bold_fields_value = _pick_first_value(
            row, column_lookup, ["bold fields", "bold", "bold columns", "bold attributes"]
        )
        if bold_fields_value:
            details["bold_fields"] = bold_fields_value

        barcode_value = _pick_first_value(row, column_lookup, ["barcode", "upc", "sku", "rugno"])
        use_barcode = bool(include_barcode and barcode_value)

        try:
            canvas, metadata = build_rinven_tag_image(
                details,
                use_barcode,
                barcode_value,
                only_filled_fields=only_filled_fields,
                output_format=render_format,
                label_size_in=normalized_label_size,
            )
        except Exception as exc:
            failures += 1
            _log(f"Error rendering row {index + 1}: {exc}")
            continue

        if not metadata.get("has_content"):
            skipped += 1
            _log(f"Skipping row {index + 1}: No content available for tag.")
            continue

        slug_source = (
            details.get("rug_no")
            or details.get("design")
            or details.get("sku")
            or f"row-{index + 1}"
        )
        slug = _slugify_tag_filename(slug_source, f"row-{index + 1}")
        slug_occurrence = slug_counts.get(slug, 0)
        slug_counts[slug] = slug_occurrence + 1
        if slug_occurrence:
            new_slug = f"{slug}-{slug_occurrence + 1}"
            _log(
                f"Duplicate filename slug '{slug}' on row {index + 1}; saving as '{new_slug}'."
            )
            slug = new_slug
        if sort_mode == "row_order":
            row_prefix = str(row_counter).zfill(pad_width)
            output_file = output_path / f"rinven_tag_{row_prefix}_{slug}.png"
        else:
            output_file = output_path / f"rinven_tag_{slug}.png"

        try:
            canvas.save(output_file)
        except Exception as exc:
            failures += 1
            _log(f"Failed to save tag for row {index + 1}: {exc}")
            continue

        job_details = dict(details)
        job_details["_include_barcode"] = use_barcode
        job_details["_barcode_value"] = barcode_value
        job_details["_only_filled_fields"] = only_filled_fields
        if normalized_label_size:
            job_details["_label_size_in"] = normalized_label_size

        generated_files.append((job_details, str(output_file)))
        generated += 1

        progress_interval = max(1, total_rows // 10)
        if (index + 1) % progress_interval == 0:
            percentage = ((index + 1) / total_rows) * 100
            _log(f"  ...Progress: {percentage:.0f}% ({index + 1}/{total_rows})")

    summary_parts = [
        f"Processed {total_rows} row(s).",
        f"Generated {generated} tag(s).",
    ]
    if skipped:
        summary_parts.append(f"Skipped {skipped} row(s) with no content.")
    if failures:
        summary_parts.append(f"Encountered {failures} error(s).")
    summary_parts.append(f"Files saved to: {output_path}")

    status = "Success" if failures == 0 and generated == total_rows else "Warning"
    summary_message = "\n".join(summary_parts)
    _log(summary_message)

    return generated_files, summary_message, status


def print_bulk_rinven_tags(
    printer_name: str,
    generated_files: List[Tuple[Dict[str, str], str]],
    font_size_pt: Optional[str],
    progress_callback,
) -> None:
    """Render and print the provided Rinven tag details to a thermal printer."""

    if not generated_files:
        return

    try:
        override_font_size = int(str(font_size_pt).strip()) if font_size_pt else None
    except (TypeError, ValueError):  # pragma: no cover - defensive parsing
        override_font_size = None

    total = len(generated_files)
    for index, (details, path) in enumerate(generated_files, start=1):
        context_details = dict(details or {})
        include_barcode = bool(
            context_details.pop("_include_barcode", context_details.get("include_barcode", False))
        )
        barcode_value = context_details.pop("_barcode_value", None)
        if barcode_value is None:
            barcode_value = context_details.get("barcode_value") or context_details.get("barcode")
        only_filled_fields = bool(context_details.pop("_only_filled_fields", True))
        label_size_in = context_details.pop("_label_size_in", None)

        if override_font_size:
            context_details.setdefault("font_size", str(override_font_size))

        canvas, _ = build_rinven_tag_image(
            context_details,
            include_barcode,
            barcode_value,
            only_filled_fields=only_filled_fields,
            output_format="dymo",
            label_size_in=label_size_in,
        )

        with tempfile.NamedTemporaryFile(delete=False, suffix=".bmp") as tmp:
            temp_path = tmp.name
            canvas.save(temp_path, format="BMP")

        try:
            send_image_to_printer(printer_name, temp_path)
        finally:
            try:
                os.remove(temp_path)
            except OSError:
                pass

        if progress_callback:
            try:
                progress_callback(index, total, os.path.basename(path))
            except Exception:  # pragma: no cover - UI callback safety
                pass


def _pick_first_value(row, column_lookup, candidates: Iterable[str]) -> str:
    """Return the first non-empty candidate value from a row using case-insensitive names."""

    for candidate in candidates:
        key = candidate.strip().lower()
        column_name = column_lookup.get(key)
        if column_name is None:
            continue
        try:
            value = row[column_name]
        except KeyError:
            continue
        if pd.isna(value):
            continue
        text = _normalize_tag_value(str(value))
        if text:
            return text
    return ""


_CURRENCY_PREFIX_PATTERN = re.compile(
    r"^(price|msrp|sale\s*price|sale|sp|retail|list\s*price|list)[:\s\$]*",
    re.IGNORECASE,
)


def _format_currency_amount(raw: str) -> Optional[str]:
    """Return a ``$x.xx`` string for a numeric price, or ``None`` if unparseable."""

    text = _normalize_tag_value(raw)
    if not text:
        return None

    stripped = _CURRENCY_PREFIX_PATTERN.sub("", text)
    cleaned = stripped.replace("$", "").replace(",", "")
    try:
        value = Decimal(cleaned).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        return None

    formatted_value = f"{value:,.2f}".rstrip("0").rstrip(".")
    return f"${formatted_value}"


def _format_price_text(raw: str) -> str:
    """Normalise a raw sale price into a ``Price $x.xx`` format when possible."""

    text = _normalize_tag_value(raw)
    if not text:
        return ""

    amount = _format_currency_amount(text)
    if amount is None:
        prefix_pattern = re.compile(r"^sale\s*price[:\s\$]*", re.IGNORECASE)
        return text if prefix_pattern.match(text) else f"Sale Price {text}"

    return f"Sale Price {amount}"


def _format_msrp_text(raw: str) -> str:
    """Normalise a raw MSRP into a bare ``$x.xx`` currency string when possible."""

    amount = _format_currency_amount(raw)
    if amount is not None:
        return amount
    return _normalize_tag_value(raw)


def _slugify_tag_filename(text: str, fallback: str) -> str:
    """Return a filesystem-safe slug for generated Rinven tag filenames."""

    normalized = _normalize_tag_value(text)
    if normalized:
        slug = re.sub(r"[^A-Za-z0-9]+", "-", normalized).strip("-")
        if slug:
            return slug[:80]
    return fallback


def generate_rinven_tags_from_file_task(
    file_path: str,
    output_dir: str,
    include_barcode: bool,
    only_filled_fields: bool,
    font_size_value: Optional[str],
    output_format: str,
    label_size_in: Optional[Tuple[float, float]],
    log_callback,
    completion_callback,
):
    """Generate Rinven tag images for each row of an Excel/CSV file."""
    try:
        generated_files, summary_message, status = generate_bulk_rinven_tags(
            file_path,
            output_dir,
            include_barcode,
            only_filled_fields,
            font_size_value,
            output_format,
            label_size_in,
            log_callback,
        )
    except Exception as exc:
        log_callback(f"Error: {exc}")
        completion_callback("Error", str(exc))
        return

    completion_callback(status, summary_message)

def add_image_links_task(input_path, links_path, key_col, log_callback, completion_callback):
    log_callback("Starting process to add image links...")
    try:
        if input_path.lower().endswith((".xlsx", ".xls")):
            df_main = pd.read_excel(input_path, dtype={key_col: str})
        else:
            df_main = pd.read_csv(input_path, dtype={key_col: str})
            
        sel_col = None
        if len(key_col) == 1 and key_col.isalpha():
            idx = ord(key_col.upper()) - ord('A')
            if idx < len(df_main.columns):
                sel_col = df_main.columns[idx]
        elif key_col in df_main.columns:
            sel_col = key_col
            
        if not sel_col:
            completion_callback("Error", f"Key column '{key_col}' not found.")
            return

        log_callback("Loading image links file...")
        df_links = pd.read_csv(links_path, header=None, dtype=str)
        
        link_map = {}
        log_callback(f"Read a total of {len(df_links)} links.")
        for link in df_links[0].dropna().tolist():
            match = re.search(r"/files/([^/]+?)(-\d+)?\.(jpg|jpeg|png|webp|gif|bmp|tiff)", link, re.IGNORECASE)
            if match:
                key = match.group(1)
                clean_key = re.sub(r'(-\d+|\.|_|\s+).*$', '', key)
                
                if re.match(r'^\d+$', clean_key):
                    final_key = clean_key
                else:
                    final_key = key
                
                if final_key not in link_map:
                    link_map[final_key] = []
                link_map[final_key].append(link)
        
        log_callback(f"Found a total of {len(link_map)} unique keys.")

        for key in link_map:
            link_map[key].sort()

        log_callback("Matching and adding links to the data...")
        
        for index, row in df_main.iterrows():
            key_val = str(row[sel_col]).strip()
            
            log_callback(f"Searching for key: '{key_val}'")
            
            if key_val in link_map:
                links = link_map[key_val]
                for i, link in enumerate(links):
                    col_name = f"Image_Link_{i + 1}"
                    df_main.loc[index, col_name] = link
                log_callback(f"✅ Added {len(links)} links for key '{key_val}'.")
            else:
                log_callback(f"⚠️ Image link not found for key '{key_val}'.")
                
        out_path = f"{os.path.splitext(input_path)[0]}_with_images.xlsx"
        try:
            df_main.to_excel(out_path, index=False)
            log_callback(f"✅ File successfully saved: {out_path}")
            completion_callback("Success", f"Links have been added and the file is saved to:\n{out_path}")
        except Exception as e:
            csv_path = f"{os.path.splitext(input_path)[0]}_with_images.csv"
            df_main.to_csv(csv_path, index=False)
            log_callback(f"Could not save as Excel ({e}). ✅ Saved as CSV instead: {csv_path}")
            completion_callback("Saved as CSV", f"Could not save as Excel. Saved as CSV instead:\n{csv_path}")

    except Exception as e:
        log_callback(f"An error occurred: {e}")
        completion_callback("Error", f"An error occurred: {e}")


def run_inventory_macro(
    excel_path: str,
    column_name: str,
    start_delay: int = 5,
    entry_delay: float = 1.0,
    log_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[bool, str]:
    """Automates typing of values from an Excel column into another application.
    
    1. Waits for start_delay seconds (to let user focus the target window).
    2. Reads the Excel file.
    3. Types each value from the column and presses Enter.
    4. Waits for entry_delay between items.
    """
    _log = log_callback or (lambda msg: None)

    try:
        # Load Excel
        _log(f"Loading Excel file: {os.path.basename(excel_path)}...")
        df = pd.read_excel(excel_path)
        
        # Check column
        if column_name not in df.columns:
            return False, f"Column '{column_name}' not found in Excel file."
            
        items = df[column_name].dropna().astype(str).tolist()
        if not items:
            return False, "No data found in the selected column."
            
        _log(f"Found {len(items)} items to process.")
        _log(f"Get ready! Starting in {start_delay} seconds. Switch to your inventory application NOW and click the input field.")

        # Delay for user to focus target window
        for i in range(start_delay, 0, -1):
            _log(f"Starting in {i}...")
            time.sleep(1)

        _log("Macro started - DO NOT MOVE MOUSE (except to abort at top-left)!")
        
        for idx, item in enumerate(items):
            # Simulate typing + Enter
            pyautogui.write(item)
            pyautogui.press('enter')
            
            # Wait for system to process
            time.sleep(entry_delay)

        _log("Macro completed successfully.")
        return True, f"Successfully entered {len(items)} items."

    except Exception as exc:
        err_msg = f"Macro failed: {str(exc)}"
        _log(err_msg)
        return False, err_msg