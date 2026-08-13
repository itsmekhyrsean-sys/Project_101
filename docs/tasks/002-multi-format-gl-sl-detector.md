# Task 002 — Multi-format GL/SL Detector v2

## Task

Multi-format GL/SL Detector v2

## Purpose

Upgrade workbook classification so valid GL and SL files can be recognized across different header names, header-row positions, worksheet names, and layouts. Classification is based on workbook contents rather than filenames or worksheet names, with conservative handling when evidence is weak.

## Files Created

- `docs/tasks/002-multi-format-gl-sl-detector.md`

No new application module was required because the existing `detector.py` and pipeline integration were upgraded in place.

## Files Modified

- `rules.py` — expanded canonical header aliases.
- `detector.py` — implemented/strengthened Detector v2 scanning, metrics, scoring, confidence, diagnostics, and conservative `UNKNOWN` behavior.
- `pipeline.py` — exposes detection confidence, reason, scores, and selected data sheet in the processing result.
- `templates/result.html` — displays detection confidence and detected data sheet.

## Implementation Details

The detector now scans every worksheet and searches approximately the first 30 rows for candidate accounting headers. Recognized headers are normalized to canonical fields, candidate table contents are measured, GL and SL scores are calculated independently, and the strongest candidate across the workbook determines the result when the evidence passes conservative thresholds.

The detector does not use the uploaded filename, filename text such as `GL` or `SL`, or a worksheet name as classification evidence. Worksheet names are returned only as diagnostic metadata.

Downstream cleaning, field validation, business validation, highlighting, preview, audit trail, and download behavior remain connected through the existing pipeline.

## Detection / Scoring Rules

- Canonical fields: `accountcode`, `accounttitle`, `debit`, `credit`, `vcecode`, and `vcename`.
- Candidate headers must contain sufficient accounting structure; the final classification requires all four core fields: Account Code, Account Title, Debit, and Credit.
- The detector scans the first 30 rows of each worksheet and ignores unrelated sheets without usable candidates.
- Metrics include populated rows, Account Code rows, unique Account Codes, uniqueness ratio, amount coverage, VCE code/name rows, VCE pairs, and VCE coverage.
- GL evidence increases with diverse Account Codes, populated direct amounts, and absent or rare VCE details.
- SL evidence increases with repeated Account Codes and heavily populated VCE code/name pairs.
- A VCE header alone does not classify a workbook as SL.
- Fewer than two populated data rows, missing core fields, low scores, or close GL/SL scores return `UNKNOWN`.
- Confidence is returned as a bounded percentage when GL or SL is detected.

## Header Aliases Added

Aliases now include common variants such as:

- Account Code: `Acct No.`, `Account Number`, `GL Account Code`, `chAccntCode`.
- Account Title: `Account Name`, `GL Description`, `chAccntTitle`.
- Debit/Credit: `Dr Amount`, `Cr Amount`, `chDebit`, `chCredit`.
- VCE fields: vendor, customer, client, member, supplier, party, and subledger code/name variants.

Normalization ignores spaces, underscores, hyphens, periods, slashes, and capitalization.

## UI Changes

The result page now displays:

- Detected File Type (`GL`, `SL`, or `UNKNOWN`).
- Detection Confidence as a percentage, or `Needs Review` for `UNKNOWN`.
- Detected Data Sheet, with `Not identified` as fallback.

## Before Behavior

Valid files using alternate aliases, headers below row 1, or template-style headers could be classified incorrectly or return `UNKNOWN`. A workbook with weak evidence could also receive an overly confident classification.

## After Behavior

The detector recognizes multiple supported layouts using content-based evidence, reports diagnostic scores and reasons, and safely returns `UNKNOWN` when core structure or data evidence is insufficient. The actual project samples now classify as `GL.xlsx → GL` and `SL-DEPOSIT-FOR-FUTURE-SHARE-CAPITAL.xlsx → SL`.

## Testing Performed

- Existing known-style GL fixture.
- Existing known-style SL fixture.
- GL fixture using `Acct No.`, `Account Name`, `Dr Amount`, and `Cr Amount`.
- SL fixture using GL/customer aliases.
- Headers several rows below row 1.
- Workbook with an unrelated instruction sheet and a valid data sheet.
- Insufficient evidence fixture.
- VCE headers with no populated VCE detail.
- Existing pipeline processing after successful detection.
- Actual project samples in `sample_files/GL.xlsx` and `sample_files/SL-DEPOSIT-FOR-FUTURE-SHARE-CAPITAL.xlsx`.

## Test Results

All 9 required scenarios passed. Both actual project sample workbooks passed classification:

- `sample_files/GL.xlsx` → `GL`, confidence `99%`.
- `sample_files/SL-DEPOSIT-FOR-FUTURE-SHARE-CAPITAL.xlsx` → `SL`, confidence `99%`.

Python compilation for the detector, rules, pipeline, application, and related modules also passed. Existing pipeline processing produced an output workbook and exposed detection metadata successfully.

## Known Limitations

Layouts using entirely unfamiliar business terminology still return `UNKNOWN` until their aliases or profile rules are added. Formula-heavy workbooks depend on available cached Excel values for downstream value-based analysis. The detector scans the first 30 rows for headers and does not infer arbitrary semantic mappings such as `Movement A = Debit` without an explicit alias/profile.

## Next Recommended Task

Expand supported GL/SL layout profiles from additional real-world samples and add automated regression fixtures for each newly accepted format.
