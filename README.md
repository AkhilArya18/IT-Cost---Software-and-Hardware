# IT Cost Tracker Dashboard

A premium, high-fidelity web dashboard for tracking Hardware and Software expenditures. Designed as a professional alternative to Power BI with zero licensing costs.

## Features
- **Professional Rebranding**: Corporate "White, Blue, and Orange" theme.
- **Excel Sync**: Directly import and sync data from the standardized `IT_Cost_Tracker_Dashboard.xlsx` template.
- **Persistent Data**: Uses browser `localStorage` to keep your dashboard synchronized after an upload.
- **No-Backend Processing**: All Excel parsing is done client-side using SheetJS, allowing for fast, private processing of files (even those above 5MB).
- **Executive KPI Cards**: Real-time insights into total spend and upcoming renewals.

## How to Deploy to Vercel
1. Push this code to your GitHub repository.
2. Go to [vercel.com](https://vercel.com) and import the repository.
3. No special configuration is required. Vercel will automatically detect the static project and deploy it.

## Local Development
1. Clone the repository.
2. Open `index.html` in any modern web browser or run a simple server:
   ```bash
   python3 -m http.server 8000
   ```
3. Upload the template Excel file using the "Import Excel" button.
