EXCEL DATA ANALYZER
===================

FILES
- index.html
- style.css
- script.js

HOW TO RUN
1. Extract this ZIP file.
2. Open the extracted ExcelDataAnalyzer folder in VS Code.
3. Open index.html in a browser, OR use the VS Code Live Server extension and choose "Open with Live Server".
4. Internet is required on first load for the SheetJS library CDN.
5. Upload an .xlsx, .xls or .csv file.

FEATURES
- Workbook sheet selection
- Search across all columns
- Multiple text filters (each filter matches text within its column)
- Summary calculations: Sum, Average, Count, Minimum, Maximum
- Pagination
- Export filtered records to .xlsx or .csv
- Responsive mobile layout

IMPORTANT
- Data is read and processed in your browser; it is not sent to a server by this app.
- The first non-empty row is treated as the column-heading row.
- This is a front-end application. It does not save uploaded files or data permanently.
- Date values are displayed as supplied by the workbook. Date filtering can be added as a dedicated date-range feature in a later version.
- For very large files, browser memory and speed depend on your device.
