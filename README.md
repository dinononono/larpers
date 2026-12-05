# Wastewater permit review

Compare a signed wastewater permit amendment with the Excel workbook it affects. An operator sends the proposed change to a reviewer, who can return it or approve a new workbook with an audit log. The original file stays untouched.

## Run the demo

Open [the offline demo](dist/index.html) on GitHub, choose **Download raw file**, and open the saved HTML in a desktop browser. The sample permit and workbook are already loaded. No installation, account, or build is required.

1. Select **September 2022**. The amendment took effect on September 27, so the app blocks handoff for the partial month.
2. Select **October 2022**. As **Operator**, choose **Send for review**. Switch to **Reviewer** to inspect, return, or approve the workbook and download Excel.
3. Compare the two workbooks below. The aluminum entry in `Monthly Report!A2:J2` is cleared, the neighboring formula is intact, and the **Permit Change Log** records the permit evidence, roles, and timestamps.

This historical demo is limited to the signed Lee, Massachusetts amendment for MA0100153, Outfall 001, and the supplied sample workbook layout. Both roles run in the same browser. Uploads stay local, and the app does not file reports. [Signed EPA amendment, page 2](https://www.epa.gov/system/files/documents/2025-06/finalma0100153permitmod-2022.pdf#page=2)

## Sample workbooks

- [Before review (.xlsx)](tests/fixtures/lee-sample.xlsx) is the original uploadable workbook.
- [After October 2022 approval (.xlsx)](examples/lee-2022-10-reviewed.xlsx) is the app-generated export.

## Develop and verify

The interface is in `src/layout.html` and `src/styles.css`. The browser workflow is in `src/app.js`. Rebuild the offline page with `python build.py` using Python 3.

```sh
python build.py
python -m pip install -r requirements-dev.txt
python -m playwright install chromium
python tests/smoke_test.py
```

The browser smoke tests check the review workflow, input validation, keyboard controls, and responsive layout. They reopen the August and October exports with openpyxl to verify workbook contents and formula preservation. They do not run Excel's calculation engine. Set `WORKBOOK_REVIEW_CHROMIUM` to an installed Chromium executable if needed.

Offline dependencies are [Montserrat (OFL)](licenses/montserrat-OFL.txt) and [fflate 0.8.2 (MIT)](licenses/fflate-MIT.txt).
