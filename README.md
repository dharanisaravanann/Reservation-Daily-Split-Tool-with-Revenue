# Reservation Daily Split Tool

## Overview
A Streamlit app that turns reservation-level booking data into night-level data.
Each booking becomes one row per night stayed, and all revenue and fee values are
split evenly across those nights. This makes daily revenue, occupancy and fee
analysis straightforward.

**Live app:** https://booking-revenue-splitter-3kfhkj86cccxnm7gxhqwk8.streamlit.app

---

## Features
- Creates one row per night (Arrival up to the night before Departure)
- Splits all revenue and fee columns evenly across nights, rounded to 2 decimals,
  with any rounding remainder on the last night so totals always match
- Converts the night date and Booking Date to Excel date values
- Reads money stored as text (e.g. `1,000`, `AED 1,000.50`, `(50)`)
- Lists any rows it couldn't split (missing dates, 0-night stays) and any money
  values it couldn't read, so nothing goes missing silently
- Free Excel template with the expected column headers

---

## Input Requirements
The uploaded Excel file (.xlsx) must contain:
- Reservation Number
- Arrival
- Departure
- Booking Date

Optional columns that are split automatically if present: Base Revenue,
Total Revenue, Room Revenue, SC on Room Revenue, VAT on Room Rev, VAT on SC,
Cleaning Fees Without VAT, VAT on Cleaning Fees, Tourism Dirham Fees, Cleaning Fees.
Apartment, Guest Name and Channel are carried through.

---

## How to Use
1. Open the live app
2. (Optional) Download the template and paste your data under the headers
3. Upload your reservations file
4. Check the summary and any warnings, then preview the daily split
5. Download the Excel file

## Output
The downloaded Excel file contains two sheets:
- **Original Data**: the uploaded reservation-level data
- **Reservations Daily Split**: one row per night with per-night values

---

## Run Locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Built With
Python, pandas, Streamlit

## Author
Dharani Saravanan
