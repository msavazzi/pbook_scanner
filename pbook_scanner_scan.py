# pbook_scanner_merged.py
"""
Merged barcode + OCR scanner with online book lookup and real-time Excel saving.

Requirements:
 - Python 3.8+
 - OpenCV (cv2)
 - pyzbar
 - pytesseract
 - requests
 - beautifulsoup4
 - openpyxl
 - Pillow

Place your Google Books API key in 'google_api.txt' (one line).
"""
import os
import re
import sys
import time
import json
import threading
import datetime
import requests
import queue
import traceback
from io import StringIO

import cv2
from pyzbar.pyzbar import decode
import pytesseract
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from PIL import Image, ImageTk
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook

try:
    import winsound
except Exception:
    winsound = None

# ---- CONFIG ----
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
os.environ["OPENCV_LOG_LEVEL"] = "SILENT"

def get_timestamp():
    return datetime.datetime.now().strftime("%Y%m%d-%H%M%S")

TIMESTAMP = get_timestamp()

SCANNED_BARCODES_FILE = f"scanned_barcodes-{TIMESTAMP}.txt"
SCANNED_TEXT_FILE = f"scanned_text-{TIMESTAMP}.txt"
BOOKS_FROM_BARCODES_XLSX = f"books_from_barcodes-{TIMESTAMP}.xlsx"
BOOKS_FROM_TEXT_XLSX = f"books_from_text-{TIMESTAMP}.xlsx"
DEBUG_FILE = f"debug_log-{TIMESTAMP}.txt"
LOG_DIR = "logs_preview"
os.makedirs(LOG_DIR, exist_ok=True)

# Google API key
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
API_KEY_FILE = os.path.join(SCRIPT_DIR, "google_api.txt")
GOOGLE_BOOKS_API_KEY = None
if os.path.exists(API_KEY_FILE):
    with open(API_KEY_FILE, "r", encoding="utf-8") as f:
        GOOGLE_BOOKS_API_KEY = f.read().strip()
else:
    # Not fatal; searches will fall back to other sources.
    print("Warning: google_api.txt not found. Google Books queries will be skipped.")

# ---- Util / Debug ----
def log_debug(prefix, query, raw_content=None, error=None):
    ts = datetime.datetime.now().isoformat()
    with open(DEBUG_FILE, "a", encoding="utf-8") as f:
        f.write(f"\n[{ts}] {prefix}\n")
        f.write(f"Query: {query}\n")
        if error:
            f.write(f"Error: {repr(error)}\n")
            f.write(traceback.format_exc())
        if raw_content is not None:
            preview_file = f"log_{prefix}_{int(time.time())}.txt"
            f.write(f"Preview saved: {preview_file}\n")
            save_preview(preview_file, raw_content)

def save_preview(filename, content):
    # Add timestamp if not already present
    if not re.search(r"-\d{8}-\d{6}\.txt$", filename):
        base, ext = os.path.splitext(filename)
        filename = f"{base}-{get_timestamp()}{ext}"
    path = os.path.join(LOG_DIR, filename)
    try:
        if isinstance(content, (dict, list)):
            with open(path, "w", encoding="utf-8") as f:
                json.dump(content, f, indent=2, ensure_ascii=False)
        else:
            with open(path, "w", encoding="utf-8") as f:
                f.write(str(content))
    except Exception as e:
        with open(DEBUG_FILE, "a", encoding="utf-8") as f:
            f.write(f"Failed to write preview {path}: {e}\n")

def is_isbn(text):
    return re.fullmatch(r"\d{10}(\d{3})?", text.strip()) is not None

def clean_ocr_text(text):
    # heuristic: "title - author" or "title / author"
    t = text.strip()
    for sep in [" - ", " — ", " – ", "/", "|"]:
        if sep in t:
            parts = t.split(sep, 1)
            return parts[0].strip(), parts[1].strip()
    # fallback: treat the whole line as title
    return t, None

# ---- Fetchers (adapted from second script) ----
def fetch_by_google_books(title=None, author=None, isbn=None):
    if not GOOGLE_BOOKS_API_KEY:
        return None
    try:
        if isbn:
            url = f"https://www.googleapis.com/books/v1/volumes?q=isbn:{isbn}&key={GOOGLE_BOOKS_API_KEY}"
        else:
            q = []
            if title:
                q.append(f"intitle:{title}")
            if author:
                q.append(f"inauthor:{author}")
            if not q:
                return None
            url = f"https://www.googleapis.com/books/v1/volumes?q={' '.join(q)}&key={GOOGLE_BOOKS_API_KEY}"
        r = requests.get(url, timeout=10)
        data = r.json()
        log_debug("GoogleBooks", url, raw_content=data)
        if "items" in data and data["items"]:
            info = data["items"][0]["volumeInfo"]
            return {
                "title": info.get("title"),
                "author": ", ".join(info.get("authors", [])) if info.get("authors") else None,
                "publisher": info.get("publisher"),
                "publishedDate": info.get("publishedDate"),
                "isbn": isbn or extract_isbn_from_volumeinfo(info),
                "language": info.get("language") or "Unknown",
                "source": "GoogleBooks"
            }
    except Exception as e:
        log_debug("GoogleBooks", f"title={title}&author={author}&isbn={isbn}", error=e)
    return None

def extract_isbn_from_volumeinfo(info):
    industry = info.get("industryIdentifiers", [])
    for ident in industry:
        if ident.get("type") in ("ISBN_13", "ISBN_10"):
            return ident.get("identifier")
    return None

def fetch_by_openlibrary(title=None, author=None, isbn=None):
    try:
        if isbn:
            url = f"https://openlibrary.org/isbn/{isbn}.json"
            r = requests.get(url, timeout=10)
            if r.status_code == 200:
                data = r.json()
                log_debug("OpenLibraryISBN", url, raw_content=data)
                authors = []
                if data.get("authors"):
                    # authors are references; try to fetch names
                    for a in data.get("authors", []):
                        try:
                            r2 = requests.get("https://openlibrary.org" + a.get("key") + ".json", timeout=10)
                            if r2.status_code == 200:
                                authors.append(r2.json().get("name"))
                        except:
                            pass
                return {
                    "title": data.get("title"),
                    "author": ", ".join([a for a in authors if a]) or None,
                    "publisher": ", ".join(data.get("publishers", [])) if data.get("publishers") else None,
                    "publishedDate": data.get("publish_date"),
                    "isbn": isbn,
                    "language": ", ".join(data.get("languages", [])) if data.get("languages") else "Unknown",
                    "source": "OpenLibraryISBN"
                }
        else:
            q = []
            if title:
                q.append(f"title={requests.utils.quote(title)}")
            if author:
                q.append(f"author={requests.utils.quote(author)}")
            url = f"https://openlibrary.org/search.json?{'&'.join(q)}"
            r = requests.get(url, timeout=10)
            data = r.json()
            log_debug("OpenLibrary", url, raw_content=data)
            if "docs" in data and data["docs"]:
                doc = data["docs"][0]
                return {
                    "title": doc.get("title"),
                    "author": ", ".join(doc.get("author_name", [])) if doc.get("author_name") else None,
                    "publisher": ", ".join(doc.get("publisher", [])) if doc.get("publisher") else None,
                    "publishedDate": doc.get("first_publish_year"),
                    "isbn": doc.get("isbn", [None])[0],
                    "language": ", ".join(doc.get("language", [])) if doc.get("language") else "Unknown",
                    "source": "OpenLibrary"
                }
    except Exception as e:
        log_debug("OpenLibrary", f"title={title}&author={author}&isbn={isbn}", error=e)
    return None

def fetch_by_opac_sbn(title=None, author=None):
    try:
        # Best-effort search; may return unexpected content structure
        url = f"https://opac.sbn.it/opacsbn/opaclib?db=solr_iccu&select_db=solr_iccu&searchForm=opac/iccu/free.jsp&resultForward=opac/iccu/full.jsp&do_cmd=search_show_cmd&format=xml&from=1&nentries=1&searchType=perfree&fname=none&value={requests.utils.quote((title or '') + ' ' + (author or ''))}"
        r = requests.get(url, timeout=10)
        log_debug("OPAC", url, raw_content=r.text)
        soup = BeautifulSoup(r.text, "html.parser")
        result = soup.find("title")
        if result:
            return {
                "title": result.text.strip(),
                "author": author,
                "publisher": None,
                "publishedDate": None,
                "isbn": None,
                "language": "Unknown",
                "source": "OPAC SBN"
            }
    except Exception as e:
        log_debug("OPAC", f"title={title}&author={author}", error=e)
    return None

def fetch_from_amazon(query):
    try:
        url = f"https://www.amazon.it/s?k={requests.utils.quote(query)}"
        headers = {"User-Agent": "Mozilla/5.0"}
        r = requests.get(url, headers=headers, timeout=10)
        log_debug("Amazon", url, raw_content=r.text[:5000])  # limit size in debug
        soup = BeautifulSoup(r.text, "html.parser")
        title = None
        author = None
        title_tag = soup.select_one("h2 a span")
        if title_tag:
            title = title_tag.text.strip()
        author_tag = soup.select_one(".a-color-secondary .a-size-base")
        if author_tag:
            author = author_tag.text.strip()
        return {
            "title": title,
            "author": author,
            "publisher": None,
            "publishedDate": None,
            "isbn": None,
            "language": "Unknown",
            "source": "Amazon"
        }
    except Exception as e:
        log_debug("Amazon", query, error=e)
    return None

def lookup_book(isbn=None, title=None, author=None):
    """
    Try Google Books (if key), then OpenLibrary (ISBN or title), then OPAC, then Amazon.
    Returns a dict with fields: title, author, publisher, publishedDate, isbn, language, source
    """
    tried = []
    try:
        if isbn:
            if GOOGLE_BOOKS_API_KEY:
                res = fetch_by_google_books(isbn=isbn)
                tried.append(("GoogleBooks", res is not None))
                if res:
                    return res
            res = fetch_by_openlibrary(isbn=isbn)
            tried.append(("OpenLibraryISBN", res is not None))
            if res:
                return res
        # Not ISBN or fallthrough: search by title/author
        if title or author:
            if GOOGLE_BOOKS_API_KEY:
                res = fetch_by_google_books(title=title, author=author)
                tried.append(("GoogleBooks", res is not None))
                if res:
                    return res
            res = fetch_by_openlibrary(title=title, author=author)
            tried.append(("OpenLibrary", res is not None))
            if res:
                return res
            res = fetch_by_opac_sbn(title=title, author=author)
            tried.append(("OPAC SBN", res is not None))
            if res:
                return res
            # Amazon fallback (slower, scraping)
            query = f"{title or ''} {author or ''}".strip()
            if query:
                res = fetch_from_amazon(query)
                tried.append(("Amazon", res is not None))
                if res:
                    return res
    except Exception as e:
        log_debug("lookup_book", f"isbn={isbn},title={title},author={author}", error=e)
    log_debug("lookup_book_tried", f"isbn={isbn},title={title},author={author}", raw_content=tried)
    return None

# ---- Excel helpers ----
from threading import Lock
excel_lock = Lock()

def ensure_xlsx(path, sheet_title="Books"):
    if os.path.exists(path):
        try:
            wb = load_workbook(path)
            ws = wb.active
            return wb, ws
        except Exception:
            # Corrupted or unreadable: re-create
            pass
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    ws.append(["Timestamp", "Title", "Author", "Publisher", "Publication Date", "ISBN", "Language", "Source", "RawQuery"])
    wb.save(path)
    return wb, ws

def append_book_to_xlsx(path, info, raw_query):
    """
    info: dict with keys title, author, publisher, publishedDate, isbn, language, source
    raw_query: original scanned string
    """
    with excel_lock:
        wb, ws = ensure_xlsx(path)
        ts = datetime.datetime.now().isoformat(sep=" ", timespec="seconds")
        ws.append([
            ts,
            info.get("title"),
            info.get("author"),
            info.get("publisher"),
            info.get("publishedDate"),
            info.get("isbn"),
            info.get("language"),
            info.get("source"),
            raw_query
        ])
        wb.save(path)

# ---- Thread-safe UI queue ----
ui_queue = queue.Queue()

def ui_log_message(msg):
    """Push a log message to the UI queue (will be displayed in GUI)."""
    ui_queue.put(("log", msg))

def ui_display_book_info(prefix, info, raw_query):
    ui_queue.put(("book", prefix, info, raw_query))

def play_sound(success=True):
    """
    Play a short non-blocking notification sound.
    On Windows uses winsound.Beep; otherwise falls back to terminal bell.
    Runs in a daemon thread so it won't block GUI or scanning.
    """
    def _play():
        try:
            if winsound:
                if success:
                    # single higher-pitch beep for success
                    winsound.Beep(880, 180)
                else:
                    # two lower beeps for failure/unknown
                    winsound.Beep(440, 140)
                    time.sleep(0.08)
                    winsound.Beep(440, 140)
            else:
                # fallback: terminal bell
                sys.stdout.write("\a")
                sys.stdout.flush()
        except Exception:
            pass
    threading.Thread(target=_play, daemon=True).start()

def is_valid_lookup_result(info, raw_query=None):
    """
    Heuristic to reject generic/placeholder lookup results (e.g. "Risultati ricerca - OPAC SBN")
    Returns True if the result looks like a real metadata hit.
    """
    if not info or not isinstance(info, dict):
        return False
    title = (info.get("title") or "").strip()
    if not title:
        return False
    # reject very short titles
    if len(title) < 3:
        return False
    tl = title.lower()
    # common junk/generic patterns in different languages
    bad_patterns = [
        "risultat", "search result", "search results", "pagina", "not found", "404",
        "risultati ricerca", "risultati", "index", "indice", "catalog", "catalogo",
        "risultato", "results", "pagina non", "errore"
    ]
    for p in bad_patterns:
        if p in tl:
            return False
    # if raw_query is numeric (likely an isbn) and title equals something generic, reject
    if raw_query and re.fullmatch(r"\d+", raw_query.strip()) and tl.isdigit():
        return False
    return True

# ---- Main ScannerApp ----
class ScannerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Barcode + Manual OCR Scanner (Merged)")
        self.camera_index = 0
        self.available_cameras = self.get_available_cameras()
        camera_frame = tk.Frame(root)
        camera_frame.pack(pady=5)
        tk.Label(camera_frame, text="Camera:").pack(side="left")
        self.camera_combo = ttk.Combobox(camera_frame, values=self.available_cameras, state="readonly")
        if self.available_cameras:
            self.camera_combo.current(0)
        self.camera_combo.pack(side="left")
        self.camera_combo.bind("<<ComboboxSelected>>", self.change_camera)

        # --- PanedWindow for resizable video/log ---
        self.paned = tk.PanedWindow(root, orient=tk.VERTICAL, sashrelief=tk.RAISED, sashwidth=6)
        self.paned.pack(fill="both", expand=True, padx=10, pady=5)

        # Video preview frame
        self.video_frame = tk.Frame(self.paned)
        self.video_label = tk.Label(self.video_frame)
        self.video_label.pack(fill="both", expand=True)
        self.paned.add(self.video_frame, minsize=120)  # Minimum height for video

        # Store the latest frame for resizing
        self.latest_frame = None

        # Bind resize event to video_frame
        self.video_frame.bind("<Configure>", self.on_video_frame_resize)

        # Lower frame for controls and log
        self.lower_frame = tk.Frame(self.paned)
        self.paned.add(self.lower_frame, minsize=120)

        # Buttons
        button_frame = tk.Frame(self.lower_frame)
        button_frame.pack(pady=5, anchor="w")
        self.clear_button = tk.Button(button_frame, text="Clear Log", command=self.clear_log)
        self.clear_button.pack(side="left", padx=5)

        # Manual ISBN entry + search (won't stop scanning)
        tk.Label(button_frame, text="ISBN:").pack(side="left", padx=(10, 2))
        self.isbn_entry = tk.Entry(button_frame, width=22)
        self.isbn_entry.pack(side="left", padx=2)
        # Pressing Enter triggers the manual search
        self.isbn_entry.bind("<Return>", self.manual_isbn_search)
        self.search_isbn_button = tk.Button(button_frame, text="Search ISBN", command=self.manual_isbn_search)
        self.search_isbn_button.pack(side="left", padx=5)
        # Optional: keep focus configurable; do not steal focus by default
        # self.isbn_entry.focus_set()

        # Manual Title & Author entry + search (won't stop scanning)
        tk.Label(button_frame, text="Title:").pack(side="left", padx=(10, 2))
        self.title_entry = tk.Entry(button_frame, width=24)
        self.title_entry.pack(side="left", padx=2)
        # Pressing Enter in title triggers the manual title/author search
        self.title_entry.bind("<Return>", self.manual_title_author_search)

        tk.Label(button_frame, text="Author:").pack(side="left", padx=(6, 2))
        self.author_entry = tk.Entry(button_frame, width=20)
        self.author_entry.pack(side="left", padx=2)
        # Pressing Enter in author triggers the manual title/author search
        self.author_entry.bind("<Return>", self.manual_title_author_search)

        self.search_title_author_button = tk.Button(button_frame, text="Search Title/Author", command=self.manual_title_author_search)
        self.search_title_author_button.pack(side="left", padx=5)

        # Current result
        self.result_label = tk.Label(self.lower_frame, text="Highlighted: None", font=("Arial", 14))
        self.result_label.pack(pady=5, anchor="w")

        # Scrollable log
        self.log_box = scrolledtext.ScrolledText(self.lower_frame, wrap=tk.WORD, width=80, height=18, state="disabled")
        self.log_box.pack(padx=0, pady=0, fill="both", expand=True)

        # Camera
        self.cap = self.open_camera(self.camera_index)
        if not self.cap:
            messagebox.showerror("Camera Error", f"Cannot open camera {self.camera_index}")
            self.root.destroy()
            return

        # Files
        self.barcodes_file = SCANNED_BARCODES_FILE
        self.text_file = SCANNED_TEXT_FILE

        # create files if missing
        open(self.barcodes_file, "a", encoding="utf-8").close()
        open(self.text_file, "a", encoding="utf-8").close()

        # barcode stability & de-duplication
        self.stable_count = {}
        self.stable_threshold = 3
        self.current_frame_barcodes = set()
        self.recent_saves = {}  # barcode_data -> last saved timestamp
        self.duplicate_timeout = 15  # seconds before same barcode can be saved again

        # OCR
        self.highlighted_text = None
        self.highlighted_boxes = []
        self.show_ocr_boxes = False
        self.last_ocr_time = 0
        self.ocr_interval = 2
        self.ocr_lock = threading.Lock()

        # track saved items to avoid duplicate XLSX rows in one run
        self.saved_isbns = set()
        self.saved_texts = set()

        # Bind space to save highlighted OCR text
        self.root.bind("<space>", self.save_highlighted_text)

        # Start the periodic UI queue processor
        self.root.after(200, self.process_ui_queue)

        # Start video loop
        self.update_frame()

    # Camera helpers
    def open_camera(self, index):
        cap = cv2.VideoCapture(index, cv2.CAP_DSHOW)
        if cap.isOpened():
            return cap
        cap.release()
        cap = cv2.VideoCapture(index)
        if cap.isOpened():
            return cap
        cap.release()
        return None

    def get_available_cameras(self, max_tested=5):
        cams = []
        for i in range(max_tested):
            cap = self.open_camera(i)
            if cap:
                cams.append(i)
                cap.release()
        if not cams:
            messagebox.showerror("Camera Error", "No cameras found")
            self.root.destroy()
        return cams

    def change_camera(self, event=None):
        try:
            index = int(self.camera_combo.get())
            if index in self.available_cameras:
                self.camera_index = index
                if hasattr(self, "cap") and self.cap:
                    self.cap.release()
                self.cap = self.open_camera(self.camera_index)
                if not self.cap:
                    messagebox.showerror("Camera Error", f"Cannot open camera {self.camera_index}")
                    self.root.destroy()
        except Exception as e:
            messagebox.showerror("Camera Error", f"Failed to switch camera: {e}")

    # Logging & file writes (thread-safe via UI queue for GUI updates)
    def save_raw_barcode(self, text):
        ts = datetime.datetime.now().isoformat(sep=" ", timespec="seconds")
        with open(self.barcodes_file, "a", encoding="utf-8") as f:
            f.write(f"{ts}\t{text}\n")

    def save_raw_text(self, text):
        ts = datetime.datetime.now().isoformat(sep=" ", timespec="seconds")
        with open(self.text_file, "a", encoding="utf-8") as f:
            f.write(f"{ts}\t{text}\n")

    def log_result(self, text):
        # Called from main thread only via UI queue handler
        self.log_box.config(state="normal")
        self.log_box.insert(tk.END, f"{datetime.datetime.now().isoformat(sep=' ', timespec='seconds')}\t{text}\n")
        self.log_box.yview(tk.END)
        self.log_box.config(state="disabled")

        # --- Resize log box content ---
        max_height = 18
        self.log_box.config(height=max_height)
        # ---

    def clear_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete(1.0, tk.END)
        self.log_box.config(state="disabled")

    # OCR thread and save
    def run_ocr_thread(self, gray_frame):
        try:
            data = pytesseract.image_to_data(gray_frame, output_type=pytesseract.Output.DICT)
            n_boxes = len(data['level'])
            text_blocks = []
            boxes = []
            for i in range(n_boxes):
                try:
                    conf = float(data['conf'][i])
                except:
                    continue
                if conf > 50:
                    text = data['text'][i].strip()
                    if text:
                        x, y, w, h = data['left'][i], data['top'][i], data['width'][i], data['height'][i]
                        text_blocks.append(text)
                        boxes.append((x, y, w, h))
            if text_blocks:
                with self.ocr_lock:
                    self.highlighted_text = " ".join(text_blocks)
                    self.highlighted_boxes = boxes
        except Exception as e:
            log_debug("OCR", "image_to_data", error=e)

    def save_highlighted_text(self, event=None):
        with self.ocr_lock:
            if self.highlighted_text:
                raw = self.highlighted_text
                # Save raw text file
                self.save_raw_text(raw)
                # Log to GUI (via queue)
                ui_log_message(f"OCR Saved: {raw}")
                # Schedule lookup in background
                t = threading.Thread(target=self.handle_text_lookup_worker, args=(raw,), daemon=True)
                t.start()
                self.result_label.config(text=f"Saved OCR: {raw}")
                self.show_ocr_boxes = True
                self.root.after(1000, self.clear_ocr_boxes)
            else:
                ui_log_message("No highlighted text to save.")

    def manual_isbn_search(self, event=None):
        """
        Triggered by the Search ISBN button or Enter in the ISBN entry.
        Runs the same barcode lookup worker in a background thread so scanning continues.
        """
        query = ""
        try:
            query = self.isbn_entry.get().strip()
        except Exception:
            pass
        if not query:
            ui_log_message("ISBN entry empty.")
            return

        # Log and save raw (treating manual input like a scanned code)
        ui_log_message(f"Manual ISBN search: {query}")
        try:
            # record in raw barcode file for traceability
            self.save_raw_barcode(query)
        except Exception as e:
            log_debug("ManualISBNSave", query, error=e)

        # Start lookup in background (daemon) so it doesn't block GUI or scanning loop
        t = threading.Thread(target=self.handle_barcode_lookup_worker, args=(query,), daemon=True)
        t.start()
        # Optionally clear entry after launching search:
        # self.isbn_entry.delete(0, tk.END)

    def manual_title_author_search(self, event=None):
        """
        Triggered by the Search Title/Author button or Enter in the title/author entries.
        Behaves like pressing space (save_highlighted_text): saves raw OCR-like text and starts the text lookup worker
        in a background thread so scanning/recognition continue uninterrupted.
        """
        title = ""
        author = ""
        try:
            title = self.title_entry.get().strip()
            author = self.author_entry.get().strip()
        except Exception:
            pass
        if not title and not author:
            ui_log_message("Title/Author entry empty.")
            return

        # Compose a raw string similar to OCR output
        if title and author:
            raw = f"{title} / {author}"
        else:
            raw = title or author

        ui_log_message(f"Manual Title/Author search: {raw}")
        try:
            # save to scanned_text file for traceability (like OCR save)
            self.save_raw_text(raw)
        except Exception as e:
            log_debug("ManualTextSave", raw, error=e)

        # Start lookup in background (daemon) so it doesn't block GUI or scanning loop
        t = threading.Thread(target=self.handle_text_lookup_worker, args=(raw,), daemon=True)
        t.start()
        # Optionally clear fields after launching search:
        # self.title_entry.delete(0, tk.END)
        # self.author_entry.delete(0, tk.END)

    def clear_ocr_boxes(self):
        with self.ocr_lock:
            self.highlighted_boxes = []
            self.highlighted_text = None
            self.show_ocr_boxes = False
            self.last_ocr_time = 0  # <-- Add this line

    def on_video_frame_resize(self, event):
        # Redraw the latest frame to fit the new size, keeping aspect ratio
        if self.latest_frame is not None:
            self.display_frame(self.latest_frame)

    def display_frame(self, frame):
        # Get the size of the video_frame
        frame_h, frame_w = frame.shape[:2]
        widget_w = self.video_frame.winfo_width()
        widget_h = self.video_frame.winfo_height()
        if widget_w < 10 or widget_h < 10:
            return  # Too small to display

        # Compute scale to fit, keeping aspect ratio
        scale = min(widget_w / frame_w, widget_h / frame_h)
        new_w = int(frame_w * scale)
        new_h = int(frame_h * scale)
        resized = cv2.resize(frame, (new_w, new_h), interpolation=cv2.INTER_AREA)

        # Convert to ImageTk and display
        img = cv2.cvtColor(resized, cv2.COLOR_BGR2RGB)
        img = Image.fromarray(img)
        imgtk = ImageTk.PhotoImage(image=img)
        self.video_label.imgtk = imgtk
        self.video_label.config(image=imgtk)

    # Main loop
    def update_frame(self):
        if not hasattr(self, "cap") or not self.cap or not self.cap.isOpened():
            self.cap = self.open_camera(self.camera_index)
            self.current_frame_barcodes.clear()
            self.stable_count.clear()
            self.root.after(100, self.update_frame)
            return

        ret, frame = self.cap.read()
        if not ret:
            self.cap.release()
            self.cap = self.open_camera(self.camera_index)
            self.current_frame_barcodes.clear()
            self.stable_count.clear()
            self.root.after(100, self.update_frame)
            return

        boxes_to_draw = []
        highlighted_text = None
        current_detected = set()
        current_time = time.time()

        # Barcode detection
        try:
            barcodes = decode(frame)
        except Exception as e:
            barcodes = []
            log_debug("ZBar", "decode", error=e)

        for barcode in barcodes:
            if barcode.type == "PDF417":
                continue
            try:
                barcode_data = barcode.data.decode("utf-8")
            except:
                barcode_data = str(barcode.data)
            current_detected.add(barcode_data)
            x, y, w, h = barcode.rect

            # Stability counting
            count = self.stable_count.get(barcode_data, 0) + 1
            self.stable_count[barcode_data] = count
            remaining = max(0, self.stable_threshold - count)

            # Determine box color
            last_saved = self.recent_saves.get(barcode_data, 0)
            elapsed = current_time - last_saved if last_saved else 9999
            if remaining > 0:
                color = (0, 255, 255)  # Yellow
                cv2.putText(frame, str(remaining), (x, y-10),
                            cv2.FONT_HERSHEY_SIMPLEX, 0.8, color, 2)
            else:
                if elapsed < self.duplicate_timeout:
                    color = (255, 0, 0)  # Blue
                else:
                    color = (0, 255, 0)  # Green

            cv2.rectangle(frame, (x, y), (x + w, y + h), color, 2)

            # Save if stable & not recently saved
            if count >= self.stable_threshold and elapsed > self.duplicate_timeout:
                # Raw save
                self.save_raw_barcode(barcode_data)
                self.recent_saves[barcode_data] = current_time
                ui_log_message(f"Barcode Scanned: {barcode_data}")
                # Start lookup in background thread
                t = threading.Thread(target=self.handle_barcode_lookup_worker, args=(barcode_data,), daemon=True)
                t.start()

        # Remove stable counts for barcodes that disappeared
        for old in list(self.stable_count.keys()):
            if old not in current_detected:
                self.stable_count.pop(old, None)

        # OCR detection (throttled)
        if not barcodes and current_time - self.last_ocr_time >= self.ocr_interval:
            self.last_ocr_time = current_time
            gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
            threading.Thread(target=self.run_ocr_thread, args=(gray,), daemon=True).start()

        with self.ocr_lock:
            if self.show_ocr_boxes and self.highlighted_boxes:
                boxes_to_draw = self.highlighted_boxes.copy()
                highlighted_text = self.highlighted_text

        # Draw OCR boxes (blue)
        for (x, y, w, h) in boxes_to_draw:
            cv2.rectangle(frame, (x, y), (x + w, y + h), (255, 0, 0), 2)

        if highlighted_text:
            self.result_label.config(text=f"Highlighted Text: {highlighted_text}")
        elif not barcodes:
            self.result_label.config(text="Highlighted: None")

        # Store the latest frame for resizing
        self.latest_frame = frame.copy()

        # Display the frame, scaled to fit the video_frame widget
        self.display_frame(frame)

        self.root.after(30, self.update_frame)

    # Workers to perform network lookup (background)
    def handle_barcode_lookup_worker(self, barcode_data):
        try:
            # Prefer ISBN detection
            isbn = barcode_data.strip()
            if not is_isbn(isbn):
                # Some barcode formats include prefix; try to extract digits
                digits = re.sub(r"\D", "", isbn)
                if is_isbn(digits):
                    isbn = digits
                else:
                    isbn = None
            if isbn and isbn in self.saved_isbns:
                ui_log_message(f"ISBN {isbn} already saved this session.")
                return

            ui_log_message(f"Looking up ISBN: {isbn or barcode_data}")
            info = lookup_book(isbn=isbn, title=None, author=None)
            # reject generic/unhelpful results (some sources return a search results page)
            if info and not is_valid_lookup_result(info, barcode_data):
                log_debug("LookupRejectedGeneric", barcode_data, raw_content=info)
                info = None
            if not info:
                # as fallback, try searching by raw barcode string
                info = lookup_book(isbn=None, title=barcode_data, author=None)
                if info and not is_valid_lookup_result(info, barcode_data):
                    log_debug("LookupRejectedGenericFallback", barcode_data, raw_content=info)
                    info = None

            if info:
                # queue UI display
                ui_display_book_info("Barcode", info, barcode_data)
                # play success sound for ISBN lookup result
                play_sound(success=True)
                # Append to barcode-derived excel (avoid duplicates)
                if info.get("isbn"):
                    key = info.get("isbn")
                else:
                    key = barcode_data
                if key not in self.saved_isbns:
                    append_book_to_xlsx(BOOKS_FROM_BARCODES_XLSX, info, barcode_data)
                    self.saved_isbns.add(key)
                    log_debug("SavedExcelBarcode", barcode_data, raw_content=info)
            else:
                ui_log_message(f"No metadata found for: {barcode_data}")
                # play failure/unknown sound
                play_sound(success=False)
        except Exception as e:
            log_debug("BarcodeWorker", barcode_data, error=e)

    def handle_text_lookup_worker(self, raw_text):
        try:
            if raw_text in self.saved_texts:
                ui_log_message("Text already saved this session.")
                return
            title_guess, author_guess = clean_ocr_text(raw_text)
            ui_log_message(f"Looking up Title='{title_guess}' Author='{author_guess}'")
            info = lookup_book(isbn=None, title=title_guess, author=author_guess)
            if not info and author_guess:
                # try swapping author -> title (sometimes OCR misplaces)
                info = lookup_book(isbn=None, title=author_guess, author=title_guess)
            if info:
                ui_display_book_info("OCR", info, raw_text)
                # avoid duplicates
                key = info.get("isbn") or (title_guess + "|" + (author_guess or ""))
                if key not in self.saved_texts:
                    append_book_to_xlsx(BOOKS_FROM_TEXT_XLSX, info, raw_text)
                    self.saved_texts.add(key)
                    log_debug("SavedExcelText", raw_text, raw_content=info)
            else:
                ui_log_message(f"No metadata found for OCR text: {raw_text}")
        except Exception as e:
            log_debug("TextWorker", raw_text, error=e)

    # UI queue processing (main thread)
    def process_ui_queue(self):
        try:
            while True:
                item = ui_queue.get_nowait()
                if not item:
                    continue
                kind = item[0]
                if kind == "log":
                    _, msg = item
                    self.log_result(msg)
                elif kind == "book":
                    _, prefix, info, raw_query = item
                    # format nicely into multiline log entry
                    title = info.get("title") or "Unknown Title"
                    author = info.get("author") or "Unknown Author"
                    publisher = info.get("publisher") or ""
                    pubdate = info.get("publishedDate") or ""
                    isbn = info.get("isbn") or ""
                    lang = info.get("language") or ""
                    source = info.get("source") or ""
                    lines = [
                        f"{prefix} Lookup:",
                        f"  Title: {title}",
                        f"  Author: {author}",
                        f"  Publisher: {publisher}",
                        f"  Publication Date: {pubdate}",
                        f"  ISBN: {isbn}",
                        f"  Language: {lang}",
                        f"  Source: {source}",
                        f"  Raw Query: {raw_query}"
                    ]
                    for l in lines:
                        self.log_result(l)
                ui_queue.task_done()
        except queue.Empty:
            pass
        # schedule next run
        self.root.after(200, self.process_ui_queue)

    def __del__(self):
        if hasattr(self, "cap") and self.cap:
            self.cap.release()

# ---- Run ----
if __name__ == "__main__":
    root = tk.Tk()
    app = ScannerApp(root)
    root.mainloop()
