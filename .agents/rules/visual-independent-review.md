# Visual verification and independent AI review policy

## Rule: always validate visually with an independent AI reviewer

Whenever modifications touch analysis, evaluation, documentation, screenshots, or the HTML/CSS/JS viewer:

1. **Mandatory visual inspection at desktop size:**
   - Never rely on unit tests, green exit codes, or headless pass statuses alone for UI/viewer changes.
   - Always launch Playwright/Chromium/Edge browser audits capturing the **desktop (1440×900)** viewport, in English and French. Phone sizes are not tested.
   - Every part of the report (**Discrepancies, Lineage, Overview, Sheets, Visual preview, External workbooks, Coverage**), every sheet and every view of the application must be traversed and captured.

2. **Independent AI reviewer verification:**
   - Inspect rendered components for layout anomalies:
     - Check element bounding boxes (e.g. SVG icons, warning notices, cards, grid tables) to ensure no unbounded stretching or viewport overflow occurs.
     - Verify warning scoping: notices specific to one sheet or entity must never leak onto unrelated sheets.
     - Verify scroll position handling: navigation between items must reset viewports appropriately.
   - Cross-examine AI documentation and image descriptions against actual spreadsheet screenshots and source formulas. Identify and document factual hallucinations or misleading claims.
   - Record findings, discrepancies, and remaining limits honestly in a dedicated independent review report artifact before finalizing any PR.
