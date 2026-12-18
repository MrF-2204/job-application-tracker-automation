# Job Application Tracker Automation

An automated job application tracker built with **Google Sheets** and **Google Apps Script**. It monitors Gmail for Jobstreet application updates, parses job details automatically, prevents duplicates, and feeds a live executive dashboard.

## Features
* **Auto-Sync from Gmail:** Uses regex parsing in Google Apps Script to detect **Submitted**, **Viewed**, **Rejected / Unlikely to Progress**, and **Closed / Expired** emails from Jobstreet.
* **Duplicate Prevention & Auto-Updates:** Checks existing rows by company + role; updates status and notes in place when an application progresses instead of creating duplicate entries.
* **Smart Gmail Labeling:** Tags processed emails with `JobTracker-Synced` so they are never processed twice.
* **Live Dashboard:** Includes KPI scorecards (**Total Applied**, **In Review / Viewed**, **Pre-Screening**, **Closed / Rejected**), an **Applications by Status** bar chart, and an **Applications by Platform** donut chart powered by `COUNTA`/`COUNTIF` formulas.

## Tech Stack
* Google Sheets
* Google Apps Script (JavaScript)
* Gmail API (`GmailApp`)

## Preview
![Dashboard Preview](dashboard-preview.jpeg)

## How to Set Up
1. Create a Google Sheet with a main tab named **`Job Tracker`** (columns `B:G` for Company, Position, Platform, Location / Notes, Date, Status, starting at row 16).
2. Open **Extensions → Apps Script**, delete the default code, and paste `Code.gs`.
3. Click **Run** once to grant Gmail and Google Sheets permissions.
4. Go to **Triggers** (clock icon) → **+ Add Trigger**:
   * Function: `syncJobstreetEmails`
   * Event source: **Time-driven**
   * Type: **Hour timer** (e.g., Every hour)
5. Save the trigger. New Jobstreet emails will now sync automatically.
