# Barcode + Manual OCR Scanner + Online scan on the fly

A Windows 11 standalone GUI application that uses your webcam to scan barcodes automatically and perform manual OCR. Results are saved to files and Excel while preventing duplicates, with real-time UI feedback and non-blocking manual search controls.
It checks online for ISBN or Title/Author to validate books on the fly. It does have a ISBN as well as Title/Author fields for manual add.

## Features (full, updated)

- Automatic barcode scanning (excludes PDF417 by design).
- Manual ISBN search: type an ISBN and press Enter or click "Search ISBN".
  - Runs in a background thread so camera scanning and recognition continue uninterrupted.
  - Manual ISBN entries are logged and saved the same way scanned barcodes are.
- Manual Title & Author search: type Title and/or Author and press Enter in either field or click "Search Title/Author".
  - Composes a raw query like OCR output (e.g., "Title / Author") and runs the same text lookup worker in a background thread.
  - Does not stop scanning/recognition.
- Keyboard: Spacebar saves highlighted OCR text (existing behavior). Enter triggers manual field searches.
- Non-blocking UI: all network/lookups run in daemon threads so GUI and camera loop remain responsive.
- Two notification sounds (Windows winsound if available):
  - Success sound when a lookup (ISBN) returns metadata.
  - Failure/unknown sound when a lookup returns nothing.
  - Falls back to terminal bell on non-Windows or if winsound unavailable.
- Results saved to two Excel files (no duplicates within a session):
  - books_from_barcodes.xlsx — results derived from barcodes (or manual ISBNs).
  - books_from_text.xlsx — results derived from OCR / manual Title/Author.
- Raw logs:
  - scanned_barcodes.txt and scanned_text.txt store raw scanned/manual entries for traceability.
  - debug_log.txt and logs_preview/ capture debugging and HTML previews for failed fetches.
- Google Books API support:
  - Put your Google Books API key (one line) in `google_api.txt` to enable Google queries.
  - If absent, the app falls back to OpenLibrary / OPAC / Amazon scrapes where available.
- Visual feedback: color states for scanning/ready/saved (existing behavior).
- Multi-camera support, scrollable GUI log, Clear Log button, suggested default save filename printed at startup.

## Requirements

- Windows 11 recommended (winsound used for sounds).
- Python 3.8+ (project tested with 3.10+).
- Dependencies:
  - opencv-python
  - pyzbar
  - pytesseract
  - pillow (PIL)
  - requests
  - beautifulsoup4
  - openpyxl

- Tesseract OCR installed and configured. By default the code uses:
  `pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"`
  Adjust if installed elsewhere.

## Installation

1. Install Python and Tesseract.
2. Install required packages:
   pip install opencv-python pyzbar pytesseract pillow requests beautifulsoup4 openpyxl
3. (Optional) Create a `google_api.txt` file in the project folder with your Google Books API key on a single line.

## Usage

1. Run `pbook_scanner_scan.py`.
2. Console prints suggested default save file name and camera index before opening dialogs.
3. Select save file and camera in the dialogs (as prompted).
4. Use the webcam to scan barcodes automatically.
5. Manual searches:
   - ISBN: type ISBN into the ISBN field and press Enter or click "Search ISBN".
   - Title/Author: enter Title and/or Author and press Enter in either field or click "Search Title/Author".
   - Manual searches run in background threads and do not interrupt scanning.
6. Spacebar still saves highlighted OCR text and triggers the text lookup worker (unchanged).
7. Listen for confirmation sounds: success (metadata found) or failure/unknown (no metadata).
8. Clear GUI log using "Clear Log" button.

## Files Created / Used

All files will have a timestamp to create new files each session.
- scanned_barcodes.txt — raw barcode/manual-ISBN lines (append-only).
- scanned_text.txt — raw OCR/manual title-author lines.
- books_from_barcodes.xlsx — structured results derived from barcodes/ISBNs.
- books_from_text.xlsx — structured results derived from OCR/text lookups.
- debug_log.txt — debug and error traces.
- logs_preview/ — saved HTML previews or responses useful for debugging.

## Behavior Notes

- Manual searches reuse the same lookup workers as scanned inputs to keep behavior consistent.
- Manual entries are optionally cleared after launching a search (commented in code).
- Duplicate prevention works per-session and for Excel writes; detected ISBNs are tracked to avoid duplicate saves.
- Network fetch order: Google Books (if configured) → OpenLibrary → OPAC SBN → Amazon scrape fallback.
- All network IO is threaded; UI queue is used to push messages/results back to the main thread for display.

## Development / Configuration

- Tweak Tesseract path at the top of the script if needed.
- To adjust sound behavior or disable it, modify the play_sound(...) implementation in the script.
- To change Excel column set or filename, update constants at top: BOOKS_FROM_BARCODES_XLSX, BOOKS_FROM_TEXT_XLSX.
- Logs and previews are written under `logs_preview/`. Delete or archive as needed.

## License

MIT License
