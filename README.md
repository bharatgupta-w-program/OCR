# Hindi voter PDF to Excel

This converter reads the supplied ECI PDF and writes a **new Excel workbook with
the same 18 column names and order** as `AC_S04_151_Merged.xlsx`. The reference
workbook is read only for its schema; its existing Bihar voter records are not
copied into the Uttar Pradesh output.

The main script is `voter_pdf_to_excel.py`. Keep `write_excel.mjs` next to it.
`run_conversion.ps1` already contains the paths provided in this conversation.

## Convert the whole PDF folder

From PowerShell on this computer, run these two commands.

```powershell
cd "C:\Users\Lenovo\Downloads\voter_converter"
powershell -NoProfile -ExecutionPolicy Bypass -File .\run_conversion.ps1 -Batch
```

The batch searches `318_Maharajganj\318_Maharajganj` recursively and uses
`C:\Users\Lenovo\Downloads\output.xlsx` as its template. Two PDFs run concurrently.
Each PDF gets a workbook under `outputs\318_Maharajganj`. Subfolders are preserved.
The adjacent `<name>_audit` folder holds the live `conversion.log`, audit, and review files.

Press Ctrl+C to stop. Rerun the same command to resume. The batch reuses cached OCR
pages and skips completed workbooks after checking the source PDF hash and workbook
contents against the audit. It leaves conflicting existing workbooks in place and
reports them. Errors in one PDF do not stop the other files. The final exit code
is 0 on success, 1 for failed jobs, or 2 for structural validation issues.

For another folder or a different concurrency level, use the optional arguments.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\run_conversion.ps1 -Batch -PdfFolder "D:\Voter PDFs" -Workers 1 -OutputDir "D:\Voter Excel"
```

## Convert one PDF

Open PowerShell and run:

```powershell
cd "C:\Users\Lenovo\Downloads\voter_converter"
powershell -ExecutionPolicy Bypass -File .\run_conversion.ps1
```

The execution-policy option applies to this process only. You can also bypass
the launcher and run Python directly:

```powershell
python .\voter_pdf_to_excel.py `
  --pdf "C:\Users\darsh\Downloads\S24_310_001.pdf" `
  --template "C:\Users\darsh\Downloads\AC_S04_151_Merged.xlsx" `
  --output "D:\new_ocr\outputs\voter_conversion\S24_310_001.xlsx" `
  --device gpu:0 --english transliterate
```

Output:

- `outputs/voter_conversion/S24_310_001.xlsx`: exact template columns, one voter per row.
- `outputs/voter_conversion/S24_310_001_audit/audit.json`: original PDF text, both OCR
  readings and model scores, selected values, provenance, missing fields and totals.
- `.../review.csv`: disagreements and other review items; UTF-8 with BOM for Windows Excel.

OCR processes images in memory. To review a flagged entry, open the original PDF
at the page listed in `review.csv`. The `Data` column identifies the card on that page.

The script refuses to overwrite the reference workbook or PDF. An existing output
requires `-Overwrite` on the launcher or `--overwrite` on the Python command.
Completed pages are cached in `.ocr_cache`. After an interruption, rerun the same
command; use `--no-resume` to force fresh recognition. Model/configuration and
script changes are separated from diagnostic text-only caches.

## How recognition works

1. Read the Excel header row without loading all 316,430 reference records into cells.
2. Locate the outer voter boxes from PDF drawing coordinates. Keep each person,
   their relative and identifiers inside the same box.
3. Extract IDs, serial numbers and structured facts directly from the PDF text
   layer. Accept both `ZDD2797785` and older IDs such as `UP/34/168/0000248`.
4. Render each name, relationship, house and age/gender line at **400 and 600 DPI**.
5. Recognize both versions using **`devanagari_PP-OCRv5_mobile_rec` on the GPU**.
   This is the explicit Hindi/Devanagari model, not a Chinese/English default.
   Using the PDF coordinates avoids needing a detector on this digital source.
6. Keep PDF word spacing when normalized OCR agrees. If names differ, select the
   higher-confidence OCR candidate and retain the disagreement in the audit.
   All replacements of PDF spelling remain reviewable, including two-pass agreement.
   A low-confidence reading keeps an apparently intact PDF name; suspicious PDF
   text may use the best OCR reading, always with a review flag.
7. Preserve directly extracted house, age, gender and relationship category when
   OCR conflicts. Record the conflict for manual review. Never guess phone numbers.
8. Check serial gaps, duplicate IDs, missing fields and independently printed PDF
   totals. Reopen the generated XLSX and compare **every saved value** with the
   extracted records, including Unicode strings and leading zeros.

The fallback for missing fields/scans uses `PP-OCRv5_server_det` plus the same
Devanagari recognizer on a single card. Scanned-card results are marked for review.
The current layout support is axis-aligned, three-column ECI voter-card pages.
Rotated, borderless or substantially different layouts need adaptation. Scanned
cover metadata can be supplied with `--metadata-json`; no metadata is invented.

GPU memory use is bounded by processing one page at a time. Recognition defaults
to a batch size of 16 and retries a smaller batch for recognized GPU memory errors.
The first PaddleOCR import can take a few minutes on Windows.

## Exact column mapping

| Excel header | Meaning/source |
|---|---|
| Page | Physical PDF page, four digits, e.g. `0003` |
| Data | Voter-card position on that page, four digits, e.g. `0022` |
| SerialNo | Printed voter serial number |
| LoksabhaName | Parliamentary constituency from the cover |
| AssemblyName | Assembly constituency from the cover |
| Booth | Polling station number/name and its address from the cover |
| Part | Printed part number, stored as text |
| Section | Section heading above the voter cards |
| Epic | Voter ID, stored as text |
| NirvachakName | Hindi voter name |
| RelativeType | `पिता`, `पति`, `माता`, `अन्य`, or printed guardian category |
| RelativeName | Hindi relative name |
| Age | Age as a number |
| House | House identifier as text; preserves `27`, `०२७/क`, slashes and zeros |
| Gender | Printed gender category |
| MobileNo | Blank: not present in this PDF |
| NirvachakNameEng | Derived romanization of the selected Hindi voter name |
| RelativeNameEng | Derived romanization of the selected Hindi relative name |

For your example (actual serial **22**, page **3**):

```text
NirvachakName    महिमा चौधरी
RelativeType    पिता
RelativeName    राम केश चौधरी
House           27
Age             26
Gender          महिला
NirvachakNameEng MAHIMA CHAUDHARI
RelativeNameEng  RAM KESH CHAUDHARI
```

English names use a built-in, deterministic ASCII romanization with simplified
vowels and final-schwa removal. They are **derived, not official English spellings**;
for example `CHAUDHARI` and `CHAUDHARY` can refer to the same Hindi name. Internal
schwa deletion and individual spelling preferences are not inferred. Every audit
record identifies these two columns as derived. Use `--english blank` to omit them.

## Encoding and Excel

- Python source, caches and audit JSON are UTF-8; JSON uses `ensure_ascii=False`.
- Text is normalized to Unicode NFC. Devanagari vowel signs and nukta are retained;
  there is no Latin-1 conversion, ASCII encoding or global repeated-letter deletion.
- XML-illegal control characters are removed from cell text. The original PDF is unchanged.
- XLSX stores Unicode natively. It does not have a CSV-style encoding setting.
- Voter IDs, page/card codes, house numbers and part identifiers remain text.
- Output uses Nirmala UI, which supports Hindi on Windows.
- The optional Codex artifact runtime writes XLSX when available. On other machines,
  the Python script uses openpyxl. Both paths reopen and compare the saved values.

## Dependencies / fresh installation

The installed environment tested in this session has Python 3.11, PaddleOCR 3.7.0,
PaddleX 3.7.2, and GPU PaddlePaddle 3.2.1 with CUDA 12.9. A CUDA tensor operation
passed on the **RTX 5050, 8 GB**. Installed PyTorch is CPU-only; this pipeline uses
Paddle and does not require PyTorch CUDA.

If the existing Python environment works, no setup is necessary. To create an
isolated `.venv` for a fresh installation:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```

The setup script uses the documented Windows CUDA 12.9 Paddle GPU wheel and the
versioned OCR requirements. Downloads require Internet access. Keep CPU and GPU
Paddle distributions out of the same environment. A newer compatible wheel may
be needed if the pinned package is no longer offered by the vendor.

Existing weights at `~/.paddlex/official_models/devanagari_PP-OCRv5_mobile_rec`
are reused when readable. Otherwise PaddleOCR downloads to the project cache.
For a local copy, add:

```powershell
--model-dir "D:\new_ocr\models\devanagari_PP-OCRv5_mobile_rec"
```

The directory must include its configuration and inference weights. Full-card
fallback additionally needs the server detection weights. OCR runs locally;
the PDF and voter records are not uploaded to an OCR service.

## Verification and limitations

```powershell
python -m unittest discover -s tests -v
```

Tests include the supplied 34-page PDF: **921 unique serials, 503 male and 418
female records**, no lost IDs, and exact parsing of the Mahima Chaudhary example.
Tests also cover legacy IDs, Hindi digits, low-confidence/disagreeing OCR readings,
Unicode handling, partial-page selection and missing/duplicate records.

The agent session could execute GPU tensor operations, but its sandbox denied
reading cached OCR weights and denied model-download sockets. Consequently the
full **neural OCR inference has not been validated in this session**. The parser,
all-record count checks and Excel round-trip were tested separately. Run a sample
page in normal PowerShell before the full GPU conversion:

```powershell
.\run_conversion.ps1 -Pages '3' -Output 'D:\new_ocr\outputs\voter_conversion\sample.xlsx'
```

`--text-only` is for diagnostics: it marks every row `ocr_not_run`. It cannot fix
the PDF's faulty Hindi text layer and must not be treated as verified conversion.

Two resolutions use the **same model**; agreement is not independent validation.
No confidence threshold guarantees exact personal-name spelling. Review flagged
entries in the original PDF, and verify all names visually if exact transcription is required.

Exit codes: `0` = structural checks passed (review items may remain); `1` = runtime
failure; `2` = structural problems, or review items when `--fail-on-review` is set;
`130` = interrupted. Partial page runs are explicitly marked in the audit. If
structural checks fail, an inspectable workbook and audit are still written;
the nonzero exit status prevents silently treating that output as complete.

Official documentation:
- [PaddleOCR recognition API and Devanagari model](https://www.paddleocr.ai/v3.6.0/en/version3.x/module_usage/text_recognition.html)
- [PaddleOCR pipeline API](https://www.paddleocr.ai/latest/en/version3.x/pipeline_usage/OCR.html)
- [Paddle Windows installation](https://github.com/PaddlePaddle/docs/blob/develop/docs/install/pip/windows-pip_en.md)
- [PyMuPDF text coordinates](https://pymupdf.readthedocs.io/en/latest/recipes-text.html)
