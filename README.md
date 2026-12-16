# Arcus Reconciliation — static browser dashboard

Standalone static HTML/JavaScript dashboard for **CEF ITSD-486690**. No server, Python, Excel macro, ActiveX or PowerShell is needed for the end user. Designed for **GitHub Pages** or IT-approved static hosting.

## Run locally

Open `index.html` in Edge or Chrome. The interface and bundled JSZip library work offline; no CDN or outgoing API calls are used. For automated tests, a local HTTP server is convenient (`python -m http.server 8080`), but **not required for day-to-day use**.

## Deploy to GitHub Pages

1. Create a repository **approved by CEF InfoSec**. The dashboard bundle contains no uploaded invoice data or credentials. Audit the source before publication.
2. Copy `index.html`, `styles.css`, `app.js` and `jszip.min.js` into the repository root.
3. Go to **Settings → Pages** and choose **Deploy from a branch**, `main`, root `/` (or use your organisation's approved deployment pipeline).
4. Open the Pages URL in Edge. The URL is publicly reachable by default. A private GitHub repository does **not** make its GitHub Pages website private. Obtain InfoSec approval for using this website with customer data, or use internal static hosting.

## Thomas's workflow

1. Choose one or more weekly IMS reports from `\\uk-c7files\shared$\Arcus Macro reports\Tier reports` (the browser file picker can browse the mapped shared drive).
2. Choose the monthly statement from the `Statements` folder.
3. Click **Run reconciliation**. Review invoice matches, exceptions, line details and source coverage.
4. Click **Generate consolidated Excel** and save to the shared drive `Consolidated` folder.

A web browser cannot silently enumerate/write a Windows network share. Automatic discovery and direct shared-drive writes require an IT-approved local agent or server component, which this static app intentionally does not have.

## Calculation rules

- Original weekly columns: invoice branch B + number C, work order E, quantity N, product P, description Q, original line net R.
- Statement: invoice transaction D=`Invoice`, invoice number E, gross amount J.
- Derive line unit price as source net / quantity, **round half away from zero to 2 decimals** for column K. Recalculate a comparison net = quantity × rounded unit K and store the variance in the Line Audit. Do **not** silently replace the original IMS invoiced net.
- VAT is calculated at **20% of each original IMS line net, rounded to two decimal places**, then summed with line net and gross into **one document row per invoice number**.
- Compare document gross with the corresponding statement invoice gross. Exact match, penny difference (configurable), mismatch and missing invoice statuses are displayed.
- **Yellow** row in export for any derived rounded-price net difference or penny difference; **red** for mismatches/missing invoices. No VAT figure is automatically changed to force a match. Statement-only documents are informational because the monthly statement may span a different period from the selected weekly files.
- Export includes **Consolidated, Reconciliation, Line Audit, Statement Only, Source Files**. The selected reporting month is a label recorded on the Source Files tab; it does not filter reports automatically.

## Controls / limitations

- Original files remain unmodified, no invoices leave the browser, and no processing data is stored on the site. Source code, scripts and Excel XML are packaged locally (JSZip is bundled).
- Duplicate invoice lines across overlapping weekly files are **not silently deduplicated**; check source date coverage carefully. The app rejects the same filename and byte length twice within a selection, not all possible duplicate report contents.
- Invoice-level K for invoices with different products/prices is a **weighted average indicator**, not a transactional unit price. Original per-line K is visible in Line Audit.
- Reconciliation does not approve or financially post differences. Statement-only records may be outside the selected period.
- Test with synthetic or approved test data before real customer invoices. No authentication is provided by GitHub Pages.

## Test fixture

Regression testing should use synthetic fixtures or approved internal test files; do not commit real customer invoices, statements, or generated reports to this repository.


## Reconciliation refinements (December 2026)

- The generated workbook includes a **Summary** tab with invoice coverage, financial controls, source file context and yellow/red highlighting legend.
- **Weighted avg K (2dp)** in the one-row-per-invoice output is a display-only blended unit price. Actual source-line prices and the variance from rounding are in **Line Audit**; do not multiply the blended K to reconstruct the invoice net amount.
- **Statement Only** rows are dated and classified as before/within/after selected weekly transaction-date coverage. Only within-coverage or undated rows are flagged for review. File coverage should still be checked for missing weeks.
- Source IMS invoice net and line-level VAT remain the reconciliation basis. Financial values are not silently adjusted to force a statement match.

## Arcus template field mapping (December 2026)

The **Consolidated** export keeps the original Arcus template's A–R column positions. Contact name is shown in **D and F** and engineer ID in **Q**, both parsed from the combined text/numeric value in weekly Tier column **F**. Item code (**H**) comes from Tier **P**; item description (**I**) from Tier **Q**. Company comes from Tier **D**. **Card Number** is left blank because the IMS account number is not a card number; the IMS account is retained as a separate audit column.

One row is produced for each invoice. If an invoice contains distinct contacts, engineers, products or descriptions, all distinct values appear separated by ` | `; individual line-to-product mappings remain available in **Line Audit**. VAT, gross, statement checks and highlighted exceptions are unchanged.
