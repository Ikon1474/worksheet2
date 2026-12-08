# FY26 ROI Hub (Vercel)

A React + Vite portal for entering case data once and keeping the dashboard and workbook views synchronized.

## Excel export

Export loads `public/FY26_ROI_Template.xlsx` (the original FY26 ROI workbook) and writes records into its existing sheets, preserving the original sheet names, column widths, cell formatting, and quarterly blocks. It uses `xlsx-js-style` for workbook style retention. The source template is included in `public/` and should remain there.

## Deploy

1. Upload this folder to a GitHub repository.
2. Import the repository into Vercel.
3. Framework: Vite; Build command: `npm run build`; Output directory: `dist`.

## Storage note

Records are stored in the current browser's localStorage. This is suitable for a single-user/local workflow, not shared multi-user production. Use a backend/database for shared access.
