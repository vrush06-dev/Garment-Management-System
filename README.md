# Garment Management System

A Flask web application for managing garment manufacturing workshops, tracking daily worker production, monthly garment sellings, product pricing, and worker salary billing.

## Features

- **Interactive Analytics Dashboard (`/`)**:
  - Monthly Sellings vs. Garment Production comparison charts (toggle between piece counts and ₹ amounts)
  - Garment Production breakdown by product and top workers output
  - Filterable by Year, Month, Garment Product, and Worker
  - Quick modals to record sales or log daily production
  - Downloadable multi-sheet Excel dashboard report (`/download/dashboard-report`)
- **Monthly Sellings (`/sales`)**: Record garment sales, track buyer payments (`Paid` / `Pending`), and export Excel/CSV reports.
- **Work Entry (`/work-entry`)**: Log daily garment production per worker with automatic rate calculation.
- **Workers Directory (`/list`) & Registration (`/register`)**: View, search, filter, toggle billing status, reset monthly billing dates for paid workers, and download worker reports.
- **Products & Pricing (`/products`)**: Add garment products/operations, update piece rates inline, or delete products.
- **Salary & Production Reports (`/salary-report`)**: Filter production and salary logs by worker, date range, or product directly on the web and download `.xlsx` or `.csv` reports.

## Setup & Run

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Run the application:
   ```bash
   python app.py
   ```
3. Open `http://127.0.0.1:5000` in your browser. Empty Excel storage files (`workers.xlsx`, `products.xlsx`, `sales.xlsx`) and the `reports/` folder are initialized automatically on startup.
