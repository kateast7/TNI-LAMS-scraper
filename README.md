# TNI LAMS Contact Scraper

Fills in **contact names and email addresses** for a list of environmental labs, using the public
[TNI LAMS](https://lams.nelac-institute.org/Search) database. Give it a spreadsheet with a
**TNI Lab Code** column (e.g. `TNI00025`) and it looks up every lab and writes the contact info back
into the sheet.

It works for any state or accreditation body (AB). A list of about 300 labs takes about 3–4 minutes.

---

## 1. One-time setup

You need **Python 3** and one add-on library.

1. **Check for Python.** Open **Terminal** (Mac: press ⌘+Space, type "Terminal") and run:
   ```
   python3 --version
   ```
   If you see `Python 3.x.x`, you're set. If not, install it from <https://www.python.org/downloads/>.

2. **Install the Excel library:**
   ```
   python3 -m pip install openpyxl
   ```

3. *(Mac only, only if you later see a `CERTIFICATE_VERIFY_FAILED` error)*: run
   `python3 -m pip install certifi`. You can also double-click **Install Certificates.command** in
   your `Applications/Python 3.x` folder.

---

## 2. Get a list of labs from TNI LAMS

Skip this step if you already have a spreadsheet with TNI Lab Codes.

1. Go to <https://lams.nelac-institute.org/Search>.
2. Set your filters. For example, choose an **Accreditation Body** (such as *Florida Department of
   Health…*), a **State**, or both. Then click **Search**.
3. On the results page, click **Save to Excel**. The file it downloads has a **TNI Lab Code** column.
4. *(Optional)* Add the empty headers **Contact Name**, **Email Address**, **Secondary Contact** and
   **Secondary Email Address**. If you don't, the script adds them for you at the end of the sheet.

**Save the file as `.xlsx`.** If the download is `.xls` or `.csv`, open it in Excel and choose
*File → Save As → Excel Workbook (.xlsx)*.

---

## 3. Run the scraper

In Terminal, type `python3 `, a space, the path to `tni_lams_scraper.py`, another space, and the path
to your spreadsheet. Then press Enter.

> **Tip:** You don't need to type the paths. Drag each file from Finder into the Terminal window and
> its full path appears.

```
python3 tni_lams_scraper.py "TNI LAMS - My Pull.xlsx"
```

What happens:

- Each lab is printed as it is processed, e.g. `[12/311] TNI00248: Jane Doe | jdoe@examplelab.com`.
- The script saves a **new file** next to yours named `TNI LAMS - My Pull - contacts filled.xlsx`.
  **Your original file is never changed** unless you add `--in-place`.
- At the end, any rows you should check by hand are listed (see section 5).

**Test it first.** Add `--limit 5` to do only the first 5 labs before running the whole list:
```
python3 tni_lams_scraper.py "TNI LAMS - My Pull.xlsx" --limit 5
```

---

## 4. Options

Add any of these after the file name.

| Option | What it does | Example |
|---|---|---|
| `--limit N` | Only process the first N labs (for testing) | `--limit 5` |
| `--in-place` | Write into the original file instead of making a copy. **Close the file in Excel first.** | `--in-place` |
| `--output PATH` | Choose the name/location of the output file | `--output "Florida done.xlsx"` |
| `--notes` | Add a **Scrape Notes** column that flags problems on each row | `--notes` |
| `--extra FIELDS` | Also pull other LAMS fields into new columns (named `LAMS Phone`, etc.). Choices: `phone, fax, company, address1, address2, city, state, zip, country` | `--extra phone,city` |
| `--overwrite` | Replace values already in the contact columns. By default only empty cells are filled. | `--overwrite` |
| `--sheet NAME` | Use a specific worksheet tab. By default the first one is used. | `--sheet "Labs"` |
| `--code-header TEXT` | Use this if your lab-code column has a different header | `--code-header "Lab Code"` |
| `--delay SECONDS` | Pause between lookups (default 0.5). Don't go lower; be kind to TNI's server. | `--delay 1` |

Full example:
```
python3 tni_lams_scraper.py "Kansas pull.xlsx" --notes --extra phone
```

---

## 5. Reading the results

| Column | Comes from |
|---|---|
| **Contact Name / Email Address** | The lab's first (primary) location block on LAMS |
| **Secondary Contact / Secondary Email Address** | Any extra location blocks with a different person. If there are several, they're separated by `; `. Most labs have only one contact, so these are often empty. |

**Rows to check by hand** are listed at the end of the run. With `--notes`, they're also flagged in
the sheet.

| Message | Meaning / what to do |
|---|---|
| `no email listed on LAMS` | The lab has no email on LAMS. Find it on the lab's own website. |
| `email looks invalid on LAMS: '…'` | LAMS has a typo, e.g. `examplelab,com` or a name in the email field. It's copied exactly as LAMS shows it, so fix it by hand. |
| `lab code not found on LAMS` | Check the code for typos. The lab may also have been removed. |
| `download failed - rerun to retry` | A network error. Run the same command again. |

---

## 6. If it gets interrupted

While running, the script saves its progress to a `… - contacts filled.cache.json` file next to the
output. If Wi-Fi drops or the laptop sleeps, **run the exact same command again**. Labs already looked
up are read from that file, so it continues where it stopped.

After a successful run, you can delete the `.cache.json` file. To force fresh lookups (e.g. months
later, when contacts may have changed), delete it before running.

---

## 7. How it works (for anyone maintaining it)

The code in `tni_lams_scraper.py` is commented section by section. In short:

1. **No search form needed.** Clicking a lab in LAMS search results just opens
   `https://lams.nelac-institute.org/LabDetails.aspx?id=<TNI Lab Code>`. The script requests that
   page directly for each code.
2. **Reading fields.** Each lab page has one or more "Location" blocks. Every field is in a `<span>`
   with a predictable ID, e.g. `ctl00_MainContent_RadListView1_ctrl0_lblContact`. `ctrl0` is block 0
   (primary), `ctrl1` is block 1, and so on. The script reads blocks until one is missing.
3. **Decoding emails.** LAMS uses Cloudflare email protection, so the HTML holds a scrambled hex string
   (`data-cfemail="…"`) instead of the address. The first byte is a key, and every later byte XOR'd
   with that key is one character of the email (`decode_cloudflare_email`).
4. **Writing back.** Columns are found by **header text**, not column letter, so the layout can vary.
   Missing output columns are added at the end.

**If LAMS changes its website** and the script stops finding contacts:

1. Open a lab page in Chrome, right-click the contact name, and choose **Inspect**.
2. Find the new `id` of the element holding the name.
3. Update `SPAN_PREFIX` or `AVAILABLE_FIELDS` (section 1, "SETTINGS", at the top of the script) to
   match. If the page address itself changed, update `DETAILS_URL`.
