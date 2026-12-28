# IT Request Automation & Weekly Operations Report

An automated IT ticketing and reporting system built with **Google Apps Script**, **Google Forms**, **Google Sheets**, and **Gmail**.

> This is a portfolio edition of a working IT support tool. Email addresses, sites, campaigns, technician names, and the spreadsheet ID have been replaced with placeholders.

## Overview

Handling IT requests manually across multiple sites means creating tickets, deciding who should handle each issue, notifying the right people, and compiling weekly reports by hand. This project replaces those steps with a single automated workflow: every Google Form submission becomes a numbered, assigned ticket, the relevant technicians receive an email, and a weekly report summarizes operations for the previous completed week.

## Key Features

- **Lock-safe ticket IDs:** Generates sequential, per-site ticket IDs such as `SITE-A-000001`. Counters are stored in a hidden `_IT_META` sheet and updated under `LockService` to prevent duplicates when submissions arrive at the same time.
- **Site and campaign routing:** Normalizes location values and routes requests by site or campaign. Main-site tickets alternate between technicians using persistent round-robin counters, while branch tickets are assigned by campaign.
- **Email notifications:** Sends both HTML and plain-text notifications to deduplicated base and site-specific recipients. When the requester provides an email address, it is set as `replyTo`. Submitted answers are HTML-escaped before being included in the email.
- **Automatic Google Sheets write-back:** Records the ticket ID, assignee, and initial `New` status on the submitted row, creating any missing output columns automatically.
- **Weekly operations report:** Emails a report for the previous Monday through Sunday, with overall totals and a breakdown by shift, ticket status, resolution rate, and issue category.
- **Error notifications:** Emails the base recipients if processing a form submission fails, then rethrows the error so it appears in the Apps Script execution log.

## Routing Rules

| Location | Assignment |
| --- | --- |
| `SITE-A`, `SITE-B` | Round-robin between `TECH SUPPORT C` and `TECH SUPPORT B`, with a separate counter for each site |
| `BRANCH-C` / `CAMPAIGN-1` | `BRANCH TECH 1` |
| `BRANCH-C` / `CAMPAIGN-2` | `BRANCH TECH 2` |
| `BRANCH-C` / `CAMPAIGN-3` | `BRANCH TECH 3` |
| `BRANCH-C` / other or blank campaign | `BRANCH TECH 3 / BRANCH TECH 2 / BRANCH TECH 1` |
| `WFH` | `IT` |
| Unrecognized location | `Unassigned` |

The weekly report covers the three main-site shifts:

| Site | Reporting group | Shift |
| --- | --- | --- |
| `SITE-A` | Tech Lead A | Night Shift, 18:00–06:00 |
| `SITE-B` | Tech Support B | Morning Shift, 08:00–20:00 |
| `SITE-B` | Tech Support C | Night Shift, 20:00–08:00 |

All `SITE-A` tickets are reported under Tech Lead A. `SITE-B` tickets are grouped by their assigned technician. Branch, remote, and unrecognized locations are excluded from the weekly report.

## Architecture / Workflow

```mermaid
flowchart TD
    A[User submits Google Form] --> B[Response saved to Google Sheets]
    B --> C[Installable onFormSubmit trigger]
    C --> D[Parse location and determine site]
    D --> E[Generate per-site ticket ID with LockService]
    E --> F[Assign technician by round-robin or campaign]
    F --> G[Build HTML and plain-text email]
    G --> H[Send notification via GmailApp with replyTo]
    H --> I[Write Ticket ID, Assigned To, and Status to sheet]
    C -. On error .-> J[Email error details to IT team]

    K[Weekly time-driven trigger] --> L[sendWeeklyReport]
    I --> M[(Ticket data in Google Sheets)]
    M --> L
    L --> N[Filter previous completed Monday-Sunday]
    N --> O[Aggregate by shift, status, and category]
    O --> P[Email weekly HTML report]
```

## Setup & Configuration

### 1. Create the Google Form

Create a Google Form with these questions:

| Question title | Required | Notes |
| --- | --- | --- |
| `LOCATION` | Yes | Use options such as `SITE-A`, `SITE-B`, `BRANCH-C`, and `WFH`. |
| `Category of the Issue` | Yes | The report recognizes Software, Hardware, Network, and Account Management. Categories containing "Account" or "Password" count as Account Management. |
| `Email Address` | Recommended | Requester's email, used for `replyTo`. Add a short-answer question with this exact title. |
| `BRANCH-C` | Optional | Campaign for branch requests: `CAMPAIGN-1`, `CAMPAIGN-2`, or `CAMPAIGN-3`. |
| Any additional questions | Optional | For example, a description of the issue. All answers are included in the notification email. |

In the form, open **Responses → Link to Sheets** and link it to a Google Sheets spreadsheet. Keep the response tab named **Form Responses 1**, or update the tab name in `sendWeeklyReport()`.

### 2. Prepare the Google Sheet

Row 1 must contain the column headers. Google Forms creates `Timestamp` and the question columns automatically.

| Column | Purpose |
| --- | --- |
| `Timestamp` | Submission time, used to filter the weekly report. The report also accepts `Date` or `Submitted`. |
| `LOCATION`, `Category of the Issue`, `Email Address`, `BRANCH-C` | Form answers; headers must match the question titles. |
| `Ticket ID` | Generated ticket identifier. |
| `Assigned To` | Assigned technician. |
| `Status` | Initialized to `New`. Update manually as work progresses. |

The script creates `Ticket ID`, `Assigned To`, and `Status` if they do not exist. The hidden `_IT_META` sheet is also created automatically; do not delete or edit it, because it stores the ticket and round-robin counters.

Use these status values for consistent reporting: **New**, **In Progress** (or Ongoing), **Resolved** (or Done), **Pending**, **Escalated**, and **Closed**. The resolution rate is the number of resolved tickets divided by the total number of tickets in that reporting group.

### 3. Install and configure the script

1. Open the linked spreadsheet and select **Extensions → Apps Script**. Use a bound script because ticket generation and assignment call `SpreadsheetApp.getActiveSpreadsheet()`.
2. Copy the contents of [Code.gs](Code.gs) into the editor and save.
3. In `CONFIG`, replace the placeholder addresses in `baseRecipients` and `extraRecipientsBySite` with your team's email addresses.
4. In `sendWeeklyReport()`, replace `YOUR_SPREADSHEET_ID_HERE` with your spreadsheet ID, found between `/d/` and `/edit` in the spreadsheet URL. Alternatively, replace that `SpreadsheetApp.openById(...)` call with `SpreadsheetApp.getActiveSpreadsheet()`.
5. Replace the weekly report recipient in the `GmailApp.sendEmail(...)` call at the end of `sendWeeklyReport()`.
6. If needed, adapt the site names, campaign names, technicians, and shift details in `getSiteFromLocation_()`, `pickAssigneeLocked_()`, and the weekly reporting functions. Keep these values consistent across the file.
7. In **Project Settings**, set the time zone to match the spreadsheet's time zone.

### 4. Set up triggers

In the Apps Script editor, open **Triggers → Add Trigger** and create two installable triggers:

| Function | Event source | Event type / schedule |
| --- | --- | --- |
| `onFormSubmit` | From spreadsheet | On form submit |
| `sendWeeklyReport` | Time-driven | Week timer, every Monday, at your preferred time |

Authorize access to Google Sheets and Gmail when prompted. The form trigger must be created from the spreadsheet-bound project so it receives the spreadsheet event object.

Submit a test form response to verify the email and the values written back to the sheet. You can also run `sendWeeklyReport` manually to preview the report email; it sends an actual email to the configured recipient.

## Tech Stack

- **Google Apps Script** — automation, routing, and report generation
- **Google Sheets** — ticket storage and persistent counters
- **Google Forms** — standardized request intake
- **GmailApp** — HTML and plain-text email notifications
- **LockService** — serialized counter updates for concurrent submissions

## License

Released under the [MIT License](LICENSE). Copyright (c) 2026 Mariel Gianan.
