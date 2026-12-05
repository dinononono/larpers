# Wastewater permit review

This browser-only demo shows how a signed wastewater permit amendment changes the Excel workbook a plant operator already uses. It covers Lee, Massachusetts, permit MA0100153, Outfall 001, and accepts the exact signed Lee amendment and the included Monthly Report layout. It does not parse arbitrary permits, transmit uploads, or file reports.

## Run the demo

Open `dist/index.html` in a browser, or serve it with `python -m http.server 8765 --directory dist`. No build or account is required.

1. Select **September 2022** to see why the change needs manual review. The amendment took effect on September 27, partway through the month.
2. Select **October 2022** and choose **Send for review** as Operator. Switch to Reviewer to return the request or approve and download the workbook. If you return it, the Operator must send it again.
3. Open the downloaded workbook. The aluminum entry is blank, neighboring rows and formulas are unchanged, and the **Permit Change Log** records the evidence, roles, and timestamps.

The roles are local to one browser session, and the workbook is sample data. [Signed EPA amendment, page 2](https://www.epa.gov/system/files/documents/2025-06/finalma0100153permitmod-2022.pdf#page=2)

## Sample workbooks

- [Before review](tests/fixtures/lee-sample.xlsx) is the original uploadable workbook for Lee, Outfall 001.
- [After October 2022 approval](examples/lee-2022-10-reviewed.xlsx) was exported by the app. It clears the aluminum entry in `Monthly Report!A2:J2`, preserves the neighboring formulas, and adds the **Permit Change Log**.

## Develop and verify

Edit `src/layout.html` and `src/styles.css` for the interface. The existing browser workflow is in `src/app.js`. Rebuild the self-contained page with `python build.py`. The build needs only Python 3. Montserrat is bundled for offline use under the [SIL Open Font License](licenses/montserrat-OFL.txt), and fflate 0.8.2 is distributed under its [MIT license](licenses/fflate-MIT.txt).

```sh
python build.py
python -m pip install -r requirements-dev.txt
python -m playwright install chromium
python tests/smoke_test.py
```

The smoke tests cover the workflow, input validation, keyboard controls, and responsive layout. They reopen the August and October exports with openpyxl to compare preserved formulas. They do not run Excel's calculation engine. Set `WORKBOOK_REVIEW_CHROMIUM` to an installed Chromium executable if needed.
