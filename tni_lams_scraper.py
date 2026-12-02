#!/usr/bin/env python3
"""
TNI LAMS Contact Scraper
========================

WHAT THIS DOES
--------------
Takes an Excel spreadsheet of laboratories that has a "TNI Lab Code" column
(e.g. TNI00025), looks up each lab on the TNI LAMS website
(https://lams.nelac-institute.org), and writes the lab's contact name and email
(plus any secondary contacts) back into the spreadsheet.

It works for ANY TNI LAMS export: any state, any accreditation body (AB), any
list of labs. The only requirement is a column of TNI Lab Codes.

HOW THE WEBSITE WORKS (and why this script is simple)
-----------------------------------------------------
The LAMS "Search" page (https://lams.nelac-institute.org/Search) is a complex
ASP.NET form. You do NOT need to drive it. When you click a lab in the
search results, the site simply opens:

    https://lams.nelac-institute.org/LabDetails.aspx?id=<TNI Lab Code>

So this script skips the search form and goes straight to that details page
for every code in your spreadsheet.

On the details page, each lab has one or more "Location" blocks. Each block
contains fields in HTML <span> tags with predictable IDs, for example:

    ctl00_MainContent_RadListView1_ctrl0_lblContact   -> contact name (block 0)
    ctl00_MainContent_RadListView1_ctrl0_lblEmail     -> email        (block 0)
    ctl00_MainContent_RadListView1_ctrl1_lblContact   -> contact name (block 1, if any)

The first block (ctrl0) is the PRIMARY contact. Any additional blocks
(ctrl1, ctrl2, ...) are treated as SECONDARY contacts.

Emails on the page are hidden by Cloudflare "email protection": instead of the
address, the HTML contains a scrambled hex string (data-cfemail="..."). This
script decodes it (see decode_cloudflare_email below) to get the real address.

QUICK START
-----------
    python3 tni_lams_scraper.py "My Lab Pull.xlsx"

This writes a NEW file next to the original, named
"My Lab Pull - contacts filled.xlsx". The original is never modified unless
you pass --in-place. See README.md for full instructions and all options.
"""

# ---------------------------------------------------------------------------
# IMPORTS
# Only one non-standard library is needed: openpyxl (reads/writes .xlsx).
# Install it once with:   python3 -m pip install openpyxl
# Everything else ships with Python.
# ---------------------------------------------------------------------------
import argparse      # reads the command-line options (file name, --in-place, ...)
import html          # turns HTML entities like &amp; back into normal characters
import json          # saves progress to a cache file so a run can be resumed
import os
import re            # pattern matching used to pull fields out of the HTML
import ssl           # secure (https) connections
import sys
import time          # pauses between requests so we don't overload the site
import urllib.request

try:
    import openpyxl
except ImportError:
    sys.exit("Missing library 'openpyxl'. Install it with:\n"
             "    python3 -m pip install openpyxl")


# ===========================================================================
# 1. SETTINGS
#    Change these defaults here, or override them on the command line.
# ===========================================================================

# Address of a single lab's details page. "{code}" is replaced with the TNI code.
DETAILS_URL = "https://lams.nelac-institute.org/LabDetails.aspx?id={code}"

# Seconds to wait between page requests. Be polite to the TNI server;
# 0.5 s means ~300 labs take about 3-4 minutes.
DEFAULT_DELAY = 0.5

# Column headers the script looks for / creates in your spreadsheet.
# They are matched by header TEXT (not by column letter), so the columns can be
# anywhere in the sheet. If an output column doesn't exist, it's added at the end.
DEFAULT_CODE_HEADER = "TNI Lab Code"
OUTPUT_HEADERS = {
    "name":            "Contact Name",
    "email":           "Email Address",
    "secondary_name":  "Secondary Contact",
    "secondary_email": "Secondary Email Address",
}

# Every field available in a LAMS location block, keyed by a friendly name.
# The value is the suffix of the <span> ID on the details page.
# Use --extra to also pull any of these into extra columns, e.g. --extra phone,city
AVAILABLE_FIELDS = {
    "contact":  "lblContact",
    "email":    "lblEmail",
    "company":  "lblCompany",
    "address1": "lblAddress1",
    "address2": "lblAddress2",
    "city":     "lblCity",
    "state":    "lblState",
    "zip":      "lblZip",
    "country":  "lblCountry",
    "phone":    "lblPhone",
    "fax":      "lblFax",
}

# Prefix shared by every field span. "{i}" is the location block number (0, 1, 2...).
SPAN_PREFIX = "ctl00_MainContent_RadListView1_ctrl{i}_"


# ===========================================================================
# 2. NETWORK: downloading a page
# ===========================================================================

def make_ssl_context():
    """
    Build an HTTPS context. On macOS, the python.org installer often lacks
    root certificates, which causes 'CERTIFICATE_VERIFY_FAILED'. We try, in
    order: the 'certifi' package, the macOS/Linux system bundle, then Python's
    default.
    """
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        pass
    for path in ("/etc/ssl/cert.pem", "/etc/ssl/certs/ca-certificates.crt"):
        if os.path.exists(path):
            return ssl.create_default_context(cafile=path)
    return ssl.create_default_context()


SSL_CONTEXT = make_ssl_context()


def fetch_page(url, retries=3):
    """
    Download a web page and return its HTML as text.
    Retries a few times on network hiccups, waiting a bit longer each time.
    """
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            # A browser-like User-Agent; some servers reject unnamed clients.
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, context=SSL_CONTEXT, timeout=30) as resp:
                return resp.read().decode("utf-8", "replace")
        except Exception as e:  # timeouts, connection resets, 5xx errors...
            last_error = e
            time.sleep(2 * attempt)
    raise RuntimeError(f"could not download {url}: {last_error}")


# ===========================================================================
# 3. PARSING: pulling contact fields out of the HTML
# ===========================================================================

def decode_cloudflare_email(hex_string):
    """
    Cloudflare hides emails as a hex string. The first byte (2 hex chars) is a
    key; every following byte is a character XOR'd with that key.

    Example: '4a2b...' -> key = 0x4a, then each pair ^ 0x4a = one character.
    """
    key = int(hex_string[:2], 16)
    return "".join(
        chr(int(hex_string[i:i + 2], 16) ^ key)
        for i in range(2, len(hex_string), 2)
    )


def read_span(page_html, span_id):
    """
    Return the visible text of <span id="span_id">...</span>, or None if the
    span isn't on the page. Handles three cases:
      1. Cloudflare-protected email   -> decode it
      2. Plain mailto: link           -> take the address
      3. Normal text                  -> strip tags/whitespace
    """
    match = re.search(r'<span id="%s"[^>]*>(.*?)</span>' % re.escape(span_id),
                      page_html, re.S)
    if not match:
        return None
    inner = match.group(1)

    protected = re.search(r'data-cfemail="([0-9a-fA-F]+)"', inner)
    if protected:
        return decode_cloudflare_email(protected.group(1))

    mailto = re.search(r'mailto:([^"?]+)', inner)
    if mailto:
        return html.unescape(mailto.group(1)).strip()

    text = re.sub(r"<[^>]+>", "", inner)       # drop any inner tags
    return html.unescape(text).strip()


def parse_lab_page(page_html, fields):
    """
    Walk through location blocks 0, 1, 2, ... until one is missing, and
    collect the requested fields from each block.

    Returns a list of dicts, e.g.
        [{"contact": "Jane Doe", "email": "jdoe@examplelab.com", ...}, ...]
    An empty list means the lab code was not found on LAMS.
    """
    blocks = []
    i = 0
    while True:
        prefix = SPAN_PREFIX.format(i=i)
        # Stop when this block number doesn't exist on the page.
        if prefix + "lblContact" not in page_html and prefix + "lblEmail" not in page_html:
            break
        block = {}
        for field in fields:
            block[field] = read_span(page_html, prefix + AVAILABLE_FIELDS[field]) or ""
        blocks.append(block)
        i += 1
    return blocks


def looks_like_email(value):
    """Basic sanity check: something@something.something, no spaces or commas."""
    return bool(re.fullmatch(r"[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+", value or ""))


# ===========================================================================
# 4. SPREADSHEET: finding columns and writing results
# ===========================================================================

def find_header_row(ws, code_header):
    """
    Look through the first 20 rows for the cell containing the TNI-code header.
    Returns (header_row_number, {header_text: column_number}).
    Matching ignores capitalization and extra spaces.
    """
    wanted = code_header.strip().lower()
    for row in range(1, min(ws.max_row, 20) + 1):
        headers = {}
        for col in range(1, ws.max_column + 1):
            value = ws.cell(row, col).value
            if value is not None:
                headers[str(value).strip()] = col
        if any(h.lower() == wanted for h in headers):
            return row, headers
    sys.exit(f"Couldn't find a column headed '{code_header}' in the first 20 rows "
             f"of sheet '{ws.title}'. Use --code-header to give the exact header text.")


def get_or_create_column(ws, header_row, headers, header_text):
    """Return the column number for header_text, adding a new column if needed."""
    for existing, col in headers.items():
        if existing.lower() == header_text.lower():
            return col
    new_col = ws.max_column + 1
    ws.cell(header_row, new_col).value = header_text
    headers[header_text] = new_col
    return new_col


# ===========================================================================
# 5. MAIN PROGRAM
# ===========================================================================

def parse_args():
    p = argparse.ArgumentParser(
        description="Fill contact names/emails into a spreadsheet of TNI Lab Codes "
                    "using the TNI LAMS website.")
    p.add_argument("spreadsheet", help="Path to the .xlsx file")
    p.add_argument("--sheet", help="Worksheet name (default: the first/active sheet)")
    p.add_argument("--code-header", default=DEFAULT_CODE_HEADER,
                   help=f'Header of the lab-code column (default: "{DEFAULT_CODE_HEADER}")')
    p.add_argument("--output", help="Where to save the result "
                   "(default: '<original name> - contacts filled.xlsx')")
    p.add_argument("--in-place", action="store_true",
                   help="Overwrite the original spreadsheet instead of making a new file")
    p.add_argument("--extra", default="",
                   help="Comma-separated extra fields to pull into new columns. "
                        f"Choices: {', '.join(k for k in AVAILABLE_FIELDS if k not in ('contact', 'email'))}")
    p.add_argument("--notes", action="store_true",
                   help="Add a 'Scrape Notes' column flagging missing/invalid data")
    p.add_argument("--overwrite", action="store_true",
                   help="Replace values already in the contact columns "
                        "(default: only fill empty cells)")
    p.add_argument("--delay", type=float, default=DEFAULT_DELAY,
                   help=f"Seconds between requests (default: {DEFAULT_DELAY})")
    p.add_argument("--limit", type=int,
                   help="Only process the first N labs (handy for a test run)")
    return p.parse_args()


def main():
    args = parse_args()

    # --- Which fields to pull --------------------------------------------
    extras = [f.strip().lower() for f in args.extra.split(",") if f.strip()]
    for f in extras:
        if f not in AVAILABLE_FIELDS:
            sys.exit(f"Unknown --extra field '{f}'. Choices: {', '.join(AVAILABLE_FIELDS)}")
    fields = ["contact", "email"] + [f for f in extras if f not in ("contact", "email")]

    # --- Open the spreadsheet and locate columns ---------------------------
    wb = openpyxl.load_workbook(args.spreadsheet)
    ws = wb[args.sheet] if args.sheet else wb.active
    header_row, headers = find_header_row(ws, args.code_header)
    code_col = next(c for h, c in headers.items() if h.lower() == args.code_header.lower())

    out_cols = {k: get_or_create_column(ws, header_row, headers, h)
                for k, h in OUTPUT_HEADERS.items()}
    # Extra fields get a "LAMS " prefix (e.g. "LAMS City") so they never collide
    # with columns already in your sheet, like the export's own "City" column.
    for f in extras:
        out_cols[f] = get_or_create_column(ws, header_row, headers, f"LAMS {f.title()}")
    if args.notes:
        out_cols["notes"] = get_or_create_column(ws, header_row, headers, "Scrape Notes")

    # --- Decide where to save ----------------------------------------------
    if args.in_place:
        output_path = args.spreadsheet
    else:
        base, ext = os.path.splitext(args.spreadsheet)
        output_path = args.output or f"{base} - contacts filled{ext}"

    # --- Resume cache --------------------------------------------------------
    # Every lab's result is saved to a small JSON file as we go. If the run is
    # interrupted (Wi-Fi drops, laptop sleeps), just run the same command again:
    # labs already looked up are read from the cache instead of re-downloaded.
    cache_path = os.path.splitext(output_path)[0] + ".cache.json"
    cache = {}
    if os.path.exists(cache_path):
        with open(cache_path) as fh:
            cache = json.load(fh)

    # --- Collect the rows to process ---------------------------------------
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        code = ws.cell(r, code_col).value
        if code and str(code).strip():           # skip blank rows
            rows.append((r, str(code).strip().upper()))
    if args.limit:
        rows = rows[:args.limit]
    print(f"Found {len(rows)} lab codes in sheet '{ws.title}'. Saving to: {output_path}\n")

    # --- Look up each lab ----------------------------------------------------
    issues = []
    for n, (row, code) in enumerate(rows, 1):
        # Use the cached result if we have one containing every field we need.
        # (An empty list means "not found on LAMS" and is also a valid result.)
        if code in cache and (not cache[code] or all(f in cache[code][0] for f in fields)):
            blocks = cache[code]
        else:
            try:
                page = fetch_page(DETAILS_URL.format(code=code))
            except RuntimeError as e:
                print(f"[{n}/{len(rows)}] {code}: ERROR {e}")
                issues.append((code, "download failed - rerun to retry"))
                continue
            blocks = parse_lab_page(page, fields)
            cache[code] = blocks
            with open(cache_path, "w") as fh:
                json.dump(cache, fh, indent=1)
            time.sleep(args.delay)

        # --- Turn blocks into primary / secondary values ------------------
        notes = []
        if not blocks:
            notes.append("lab code not found on LAMS")
            primary, others = {}, []
        else:
            primary, others = blocks[0], blocks[1:]

        # Secondary = any later blocks whose name/email differ from the primary.
        seen = {(primary.get("contact", ""), primary.get("email", "").lower())}
        sec_names, sec_emails = [], []
        for b in others:
            key = (b["contact"], b["email"].lower())
            if key in seen:
                continue
            seen.add(key)
            if b["contact"]:
                sec_names.append(b["contact"])
            if b["email"]:
                sec_emails.append(b["email"])

        email = primary.get("email", "")
        if blocks and not email:
            notes.append("no email listed on LAMS")
        elif email and not looks_like_email(email):
            notes.append(f"email looks invalid on LAMS: '{email}'")

        values = {
            "name": primary.get("contact", ""),
            "email": email,
            "secondary_name": "; ".join(sec_names),
            "secondary_email": "; ".join(sec_emails),
        }
        for f in extras:
            values[f] = primary.get(f, "")
        if args.notes:
            values["notes"] = "; ".join(notes)

        # --- Write into the sheet (empty cells only, unless --overwrite) ---
        for key, value in values.items():
            cell = ws.cell(row, out_cols[key])
            if value and (args.overwrite or cell.value in (None, "")):
                cell.value = value

        status = values["name"] or "-"
        print(f"[{n}/{len(rows)}] {code}: {status} | {email or '-'}"
              + (f"  (+{len(sec_names)} secondary)" if sec_names else ""))
        for note in notes:
            issues.append((code, note))

    # --- Save and summarize ------------------------------------------------
    wb.save(output_path)
    print(f"\nSaved: {output_path}")
    if issues:
        print(f"\n{len(issues)} item(s) to review by hand:")
        for code, note in issues:
            print(f"  {code}: {note}")
    else:
        print("No issues found.")


if __name__ == "__main__":
    main()
