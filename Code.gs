/**
 * MULTI-SITE IT REQUEST AUTOMATION + WEEKLY IT OPERATIONS REPORT
 *
 * SHIFT ROSTER
 * ------------------------------------------------
 * SITE-A
 *   Tech Lead A  : 18:00 - 06:00
 *
 * SITE-B
 *   Tech Support B : 08:00 - 20:00
 *   Tech Support C   : 20:00 - 08:00
 *
 * IMPORTANT:
 * Portfolio edition: all email addresses, locations, campaigns,
 * technician names, and spreadsheet identifiers are placeholders.
 *
 * The ticket assignment rules below are kept intact.
 */

/* =========================================================
   CONFIG
   ========================================================= */

// Replace placeholder recipients and adapt location/campaign names
// throughout this file before deploying to your own spreadsheet.
const CONFIG = {

  fields: {
    locationQuestionTitle: "LOCATION",
    categoryQuestionTitle: "Category of the Issue",
    emailQuestionTitle: "Email Address"
  },

  baseRecipients:
    "it-lead@example.com, it-support@example.com",

  extraRecipientsBySite: {
    "SITE-A": "site-tech@example.com",
    "SITE-B": "site-tech@example.com",
    "BRANCH-C": "branch-tech1@example.com, branch-tech2@example.com"
  },

  columns: {
    ticketId: "Ticket ID",
    assignedTo: "Assigned To",
    status: "Status"
  },

  ticket: {
    padLength: 6
  },

  subjectPrefix: "[IT Request]",

  replyToSubmitterIfAvailable: true,

  metaSheetName: "_IT_META",

  version: "V2026-09-01-MULTI-SITE-SHIFTS"
};

/* =========================================================
   FORM SUBMISSION
   ========================================================= */

// Installable spreadsheet trigger: From spreadsheet -> On form submit.
function onFormSubmit(e) {

  try {

    if (!e || !e.range) {
      throw new Error(
        "No spreadsheet event object. Submit the form to test."
      );
    }

    const nv = buildNamedValuesFromSheetEvent_(e);

    const getVal = (title) =>
      (nv[title] && nv[title].length)
        ? String(nv[title][0])
        : "";

    const rawLocation =
      getVal(CONFIG.fields.locationQuestionTitle);

    const site =
      getSiteFromLocation_(rawLocation);

    const category =
      String(
        getVal(CONFIG.fields.categoryQuestionTitle) || ""
      ).trim();

    const requesterEmail =
      String(
        getVal(CONFIG.fields.emailQuestionTitle) || ""
      ).trim();

    const ticketId =
      generateTicketId_(site || "GEN");

    const assignedTo =
      pickAssigneeLocked_(site || "GEN", nv);

    const status = "New";

    const subject =
      `${CONFIG.subjectPrefix}${site ? ` [${site}]` : ""}${category ? ` ${category}` : " New submission"}`;

    const submittedAt = new Date();

    /* =========================
       HTML EMAIL
       ========================= */

    const htmlBody = `
      <div style="
        font-family:Arial,sans-serif;
        font-size:13px;
        max-width:900px;
        margin:auto;
      ">

        <h2 style="
          margin:0 0 15px 0;
          color:#673ab7;
        ">
          New IT Request
        </h2>

        <p>
          <b>Ticket ID:</b>
          ${escapeHtml_(ticketId)}
          <br/>

          <b>Assigned To:</b>
          ${escapeHtml_(assignedTo)}
          <br/>

          <b>Status:</b>
          ${escapeHtml_(status)}
          <br/>

          <b>Submitted:</b>
          ${escapeHtml_(submittedAt.toString())}
        </p>

        <h3 style="margin-top:20px;">
          All Answers
        </h3>

        ${renderAllAnswersTable_(nv)}

        <hr/>

        <div style="
          color:#999;
          font-size:11px;
        ">
          SCRIPT VERSION:
          ${escapeHtml_(CONFIG.version)}
          <br/>

          Debug:
          raw LOCATION="${escapeHtml_(rawLocation)}"
          →
          site="${escapeHtml_(site)}"
        </div>

      </div>
    `;

    /* =========================
       PLAIN TEXT
       ========================= */

    const textBody =
      buildPlainText_(
        nv,
        submittedAt,
        ticketId,
        assignedTo,
        status
      ) +
      `\n\nSCRIPT VERSION: ${CONFIG.version}` +
      `\nDebug: raw LOCATION="${rawLocation}" -> site="${site}"`;

    /* =========================
       RECIPIENTS
       ========================= */

    const extra =
      CONFIG.extraRecipientsBySite[site] || "";

    const recipients =
      dedupeEmails_(
        [CONFIG.baseRecipients, extra]
          .filter(Boolean)
          .join(", ")
      );

    /* =========================
       SEND
       ========================= */

    const mailOptions = {
      subject: subject,
      htmlBody: htmlBody,
      body: textBody
    };

    if (
      CONFIG.replyToSubmitterIfAvailable &&
      requesterEmail
    ) {
      mailOptions.replyTo = requesterEmail;
    }

    GmailApp.sendEmail(
      recipients,
      subject,
      textBody,
      mailOptions
    );

    /* =========================
       WRITE BACK
       ========================= */

    writeBackToRowFromSheetEvent_(e, {

      [CONFIG.columns.ticketId]:
        ticketId,

      [CONFIG.columns.assignedTo]:
        assignedTo,

      [CONFIG.columns.status]:
        status

    });

  }

  catch (err) {

    GmailApp.sendEmail(
      CONFIG.baseRecipients,
      "[IT Form Script ERROR]",
      String(err.stack || err)
    );

    throw err;
  }
}

/* =========================================================
   SITE PARSER
   ========================================================= */

function getSiteFromLocation_(raw) {

  const s =
    String(raw || "")
      .replace(/\u00A0/g, " ")
      .trim()
      .toUpperCase();

  Logger.log("LOCATION: " + s);

  if (s === "WFH") {
    return "WFH";
  }

  if (s.includes("BRANCH-C")) {
    return "BRANCH-C";
  }

  if (
    s.includes("SITE") &&
    (
      s.includes("-A") ||
      s.includes(" A") ||
      s === "SITE A"
    )
  ) {
    return "SITE-A";
  }

  if (
    s.includes("SITE") &&
    (
      s.includes("-B") ||
      s.includes(" B") ||
      s === "SITE B"
    )
  ) {
    return "SITE-B";
  }

  return "UNKNOWN";
}

/* =========================================================
   EXISTING HARD-LOCKED ASSIGNMENT
   ========================================================= */

function pickAssigneeLocked_(site, nv) {

  site =
    String(site || "").toUpperCase();

  const branchCampaign =
    String(
      (nv["BRANCH-C"] || [""])[0]
    )
      .trim()
      .toUpperCase();

  if (
    site === "SITE-A" ||
    site === "SITE-B"
  ) {

    const list = [
      "TECH SUPPORT C",
      "TECH SUPPORT B"
    ];

    const ss =
      SpreadsheetApp.getActiveSpreadsheet();

    const meta =
      getOrCreateMetaSheet_(ss);

    const key =
      `ASSIGNEE_IDX_${site}`;

    const n =
      incrementCounter_(
        meta,
        key
      );

    return list[
      (n - 1) % list.length
    ];
  }

  if (site === "BRANCH-C") {

    if (branchCampaign === "CAMPAIGN-1") {
      return "BRANCH TECH 1";
    }

    if (branchCampaign === "CAMPAIGN-2") {
      return "BRANCH TECH 2";
    }

    if (branchCampaign === "CAMPAIGN-3") {
      return "BRANCH TECH 3";
    }

    return "BRANCH TECH 3 / BRANCH TECH 2 / BRANCH TECH 1";
  }

  if (site === "WFH") {
    return "IT";
  }

  return "Unassigned";
}

/* =========================================================
   TICKET ID
   ========================================================= */

function generateTicketId_(site) {

  site =
    String(site || "")
      .toUpperCase();

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const meta =
    getOrCreateMetaSheet_(ss);

  const key =
    `TICKET_SEQ_${site}`;

  const next =
    incrementCounter_(
      meta,
      key
    );

  const padded =
    String(next)
      .padStart(
        CONFIG.ticket.padLength,
        "0"
      );

  return `${site}-${padded}`;
}

/* =========================================================
   EVENT PARSING
   ========================================================= */

function buildNamedValuesFromSheetEvent_(e) {

  const sheet =
    e.range.getSheet();

  const row =
    e.range.getRow();

  const lastCol =
    sheet.getLastColumn();

  const headers =
    sheet
      .getRange(
        1,
        1,
        1,
        lastCol
      )
      .getValues()[0];

  const values =
    sheet
      .getRange(
        row,
        1,
        1,
        lastCol
      )
      .getValues()[0];

  const nv = {};

  headers.forEach(
    (h, i) => {

      const key =
        String(h || "").trim();

      if (!key) return;

      nv[key] = [
        String(
          values[i] ?? ""
        ).trim()
      ];
    }
  );

  return nv;
}

/* =========================================================
   WRITE BACK
   ========================================================= */

function writeBackToRowFromSheetEvent_(e, kv) {

  const sheet =
    e.range.getSheet();

  const row =
    e.range.getRow();

  let lastCol =
    sheet.getLastColumn();

  let headers =
    sheet
      .getRange(
        1,
        1,
        1,
        lastCol
      )
      .getValues()[0];

  const colIndex = (name) => {

    let idx =
      headers.indexOf(name) + 1;

    if (idx === 0) {

      sheet
        .getRange(
          1,
          lastCol + 1
        )
        .setValue(name);

      lastCol += 1;

      headers =
        sheet
          .getRange(
            1,
            1,
            1,
            lastCol
          )
          .getValues()[0];

      idx =
        headers.indexOf(name) + 1;
    }

    return idx;
  };

  Object.keys(kv)
    .forEach(
      colName => {

        sheet
          .getRange(
            row,
            colIndex(colName)
          )
          .setValue(
            kv[colName]
          );
      }
    );
}

/* =========================================================
   META SHEET
   ========================================================= */

function getOrCreateMetaSheet_(ss) {

  let sh =
    ss.getSheetByName(
      CONFIG.metaSheetName
    );

  if (!sh) {

    sh =
      ss.insertSheet(
        CONFIG.metaSheetName
      );

    sh
      .getRange(1, 1, 1, 2)
      .setValues([
        ["Key", "Value"]
      ]);

    sh.hideSheet();
  }

  return sh;
}

/* =========================================================
   COUNTER
   ========================================================= */

// Serialize counter updates so concurrent submissions cannot reuse a value.
function incrementCounter_(
  metaSheet,
  key
) {

  const lock =
    LockService.getDocumentLock();

  lock.waitLock(30000);

  try {

    const lastRow =
      metaSheet.getLastRow();

    if (lastRow < 2) {

      metaSheet
        .getRange(2, 1, 1, 2)
        .setValues([
          [key, 1]
        ]);

      return 1;
    }

    const data =
      metaSheet
        .getRange(
          2,
          1,
          lastRow - 1,
          2
        )
        .getValues();

    for (
      let i = 0;
      i < data.length;
      i++
    ) {

      if (
        String(data[i][0]) === key
      ) {

        const next =
          Number(
            data[i][1] || 0
          ) + 1;

        metaSheet
          .getRange(
            i + 2,
            2
          )
          .setValue(next);

        return next;
      }
    }

    metaSheet
      .getRange(
        lastRow + 1,
        1,
        1,
        2
      )
      .setValues([
        [key, 1]
      ]);

    return 1;

  }

  finally {

    lock.releaseLock();
  }
}

/* =========================================================
   EMAIL TABLE
   ========================================================= */

function renderAllAnswersTable_(
  namedValues
) {

  const rows =
    Object.keys(namedValues)
      .map(
        k => {

          const v =
            (
              namedValues[k] &&
              namedValues[k].length
            )
              ? namedValues[k].join(", ")
              : "";

          return `
            <tr>

              <td style="
                border:1px solid #ddd;
                padding:6px;
              ">
                <b>
                  ${escapeHtml_(k)}
                </b>
              </td>

              <td style="
                border:1px solid #ddd;
                padding:6px;
              ">
                ${escapeHtml_(v)}
              </td>

            </tr>
          `;
        }
      )
      .join("");

  return `
    <table
      cellpadding="6"
      cellspacing="0"
      style="
        border-collapse:collapse;
        width:100%;
      "
    >

      <tr>

        <th
          align="left"
          style="
            border:1px solid #ddd;
            background:#f6f6f6;
            padding:6px;
          "
        >
          Question
        </th>

        <th
          align="left"
          style="
            border:1px solid #ddd;
            background:#f6f6f6;
            padding:6px;
          "
        >
          Answer
        </th>

      </tr>

      ${rows}

    </table>
  `;
}

/* =========================================================
   PLAIN TEXT
   ========================================================= */

function buildPlainText_(
  namedValues,
  submittedAt,
  ticketId,
  assignedTo,
  status
) {

  let out =
    `New IT Request\n` +
    `Ticket ID: ${ticketId}\n` +
    `Assigned To: ${assignedTo}\n` +
    `Status: ${status}\n` +
    `Submitted: ${submittedAt}\n\n`;

  Object.keys(namedValues)
    .forEach(
      k => {

        const v =
          (
            namedValues[k] &&
            namedValues[k].length
          )
            ? namedValues[k].join(", ")
            : "";

        out +=
          `${k}: ${v}\n`;
      }
    );

  return out;
}

/* =========================================================
   HTML ESCAPE
   ========================================================= */

function escapeHtml_(str) {

  return String(str || "")

    .replace(
      /&/g,
      "&amp;"
    )

    .replace(
      /</g,
      "&lt;"
    )

    .replace(
      />/g,
      "&gt;"
    )

    .replace(
      /"/g,
      "&quot;"
    )

    .replace(
      /'/g,
      "&#039;"
    );
}

/* =========================================================
   DEDUPE EMAILS
   ========================================================= */

function dedupeEmails_(
  listStr
) {

  const parts =
    String(listStr || "")
      .split(",")
      .map(
        s => s.trim()
      )
      .filter(Boolean);

  const unique =
    [
      ...new Set(
        parts.map(
          e => e.toLowerCase()
        )
      )
    ];

  return unique.join(", ");
}

/* =========================================================
   =========================================================
   WEEKLY IT OPERATIONS REPORT
   =========================================================
   ========================================================= */

/**
 * Sends a report for the PREVIOUS COMPLETED WEEK.
 *
 * Example:
 * If the report runs Monday, September 7,
 * it reports Monday August 31 - Sunday September 6.
 *
 * This prevents a partially completed week
 * from being reported.
 */
function sendWeeklyReport() {

  // Replace YOUR_SPREADSHEET_ID_HERE with the ID from your Google Sheets URL:
  // https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit
  const ss =
    SpreadsheetApp.openById(
      "YOUR_SPREADSHEET_ID_HERE"
    );
  // Alternatively, for a script bound to the spreadsheet, use:
  // const ss = SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getSheetByName(
      "Form Responses 1"
    );

  if (!sheet) {
    throw new Error(
      "Form Responses 1 sheet not found."
    );
  }

  const data =
    sheet
      .getDataRange()
      .getValues();

  if (data.length < 2) {

    Logger.log(
      "No ticket data available."
    );

    return;
  }

  const headers =
    data[0].map(
      h =>
        String(h || "")
          .trim()
    );

  /* =======================================================
     FIND COLUMNS
     ======================================================= */

  const findCol = (possibleNames) => {

    for (
      const name of possibleNames
    ) {

      const index =
        headers.findIndex(
          h =>
            h.toLowerCase() ===
            name.toLowerCase()
        );

      if (index !== -1) {
        return index;
      }
    }

    return -1;
  };

  const timestampCol =
    findCol([
      "Timestamp",
      "Date",
      "Submitted"
    ]);

  const locationCol =
    findCol([
      "LOCATION",
      "Location"
    ]);

  const statusCol =
    findCol([
      "Status"
    ]);

  const assignedCol =
    findCol([
      "Assigned To"
    ]);

  const categoryCol =
    findCol([
      "Category of the Issue",
      "Category"
    ]);

  /* =======================================================
     PREVIOUS COMPLETED WEEK
     ======================================================= */

  const now =
    new Date();

  const day =
    now.getDay();

  /*
   * JavaScript:
   * Sunday = 0
   * Monday = 1
   * ...
   */

  const daysSinceMonday =
    day === 0
      ? 6
      : day - 1;

  const currentMonday =
    new Date(now);

  currentMonday.setHours(
    0,
    0,
    0,
    0
  );

  currentMonday.setDate(
    currentMonday.getDate() -
    daysSinceMonday
  );

  const weekStart =
    new Date(
      currentMonday
    );

  weekStart.setDate(
    weekStart.getDate() - 7
  );

  const weekEnd =
    new Date(
      currentMonday
    );

  weekEnd.setMilliseconds(
    -1
  );

  const formatDate =
    date =>
      Utilities.formatDate(
        date,
        Session.getScriptTimeZone(),
        "MMM dd, yyyy"
      );

  const reportPeriod =
    `${formatDate(weekStart)} – ${formatDate(weekEnd)}`;

  /* =======================================================
     SHIFT OBJECTS
     ======================================================= */

  const shifts = {

    techLeadA: createShiftStats_(
      "🌙",
      "SITE-A",
      "TECH LEAD A",
      "Night Shift",
      "18:00 – 06:00"
    ),

    techSupportB: createShiftStats_(
      "☀️",
      "SITE-B",
      "TECH SUPPORT B",
      "Morning Shift",
      "08:00 – 20:00"
    ),

    techSupportC: createShiftStats_(
      "🌙",
      "SITE-B",
      "TECH SUPPORT C",
      "Night Shift",
      "20:00 – 08:00"
    )

  };

  /* =======================================================
     PROCESS TICKETS
     ======================================================= */

  for (
    let i = 1;
    i < data.length;
    i++
  ) {

    const row =
      data[i];

    /* =========================
       TIMESTAMP
       ========================= */

    let submittedAt = null;

    if (timestampCol >= 0) {

      submittedAt =
        parseSheetDate_(
          row[timestampCol]
        );
    }

    /*
     * If timestamp exists,
     * only include previous completed week.
     */

    if (
      submittedAt &&
      (
        submittedAt < weekStart ||
        submittedAt > weekEnd
      )
    ) {
      continue;
    }

    /*
     * If the sheet has no timestamp,
     * skip it because we cannot safely
     * call it a weekly ticket.
     */

    if (!submittedAt) {
      continue;
    }

    /* =========================
       VALUES
       ========================= */

    const location =
      locationCol >= 0
        ? String(
            row[locationCol] || ""
          )
            .trim()
            .toUpperCase()
        : "";

    const status =
      statusCol >= 0
        ? String(
            row[statusCol] || ""
          )
            .trim()
            .toUpperCase()
        : "";

    const assignedTo =
      assignedCol >= 0
        ? String(
            row[assignedCol] || ""
          )
            .trim()
            .toUpperCase()
        : "";

    const category =
      categoryCol >= 0
        ? String(
            row[categoryCol] || ""
          )
            .trim()
            .toUpperCase()
        : "";

    /* =====================================================
       DETERMINE SHIFT
       ===================================================== */

    let shift = null;

    /*
     * SITE-A
     * Tech Lead A
     */

    if (
      isSiteA_(location)
    ) {

      shift =
        shifts.techLeadA;
    }

    /*
     * SITE-B
     * Tech Support B / Tech Support C
     */

    else if (
      isSiteB_(location)
    ) {

      if (
        assignedTo.includes(
          "TECH SUPPORT B"
        )
      ) {

        shift =
          shifts.techSupportB;

      }

      else if (
        assignedTo.includes(
          "TECH SUPPORT C"
        )
      ) {

        shift =
          shifts.techSupportC;

      }

      /*
       * If Assigned To is blank or
       * something unexpected, don't
       * guess the technician.
       */

      else {

        Logger.log(
          "Site B ticket without Tech Support B/Tech Support C assignment. Row: " +
          (i + 1)
        );

        continue;
      }
    }

    /*
     * Ignore BRANCH-C / WFH / UNKNOWN
     * for this Multi-Site report.
     */

    if (!shift) {
      continue;
    }

    /* =====================================================
       ADD TICKET
       ===================================================== */

    shift.total++;

    /* =========================
       STATUS
       ========================= */

    if (
      status === "NEW"
    ) {
      shift.newTickets++;
    }

    if (
      status.includes(
        "IN PROGRESS"
      ) ||
      status === "ONGOING"
    ) {
      shift.inProgress++;
    }

    if (
      status.includes(
        "RESOLVED"
      ) ||
      status === "DONE"
    ) {
      shift.resolved++;
    }

    if (
      status.includes(
        "PENDING"
      )
    ) {
      shift.pending++;
    }

    if (
      status.includes(
        "ESCALAT"
      )
    ) {
      shift.escalated++;
    }

    if (
      status.includes(
        "CLOSED"
      )
    ) {
      shift.closed++;
    }

    /* =========================
       CATEGORIES
       ========================= */

    if (
      category.includes(
        "SOFTWARE"
      )
    ) {
      shift.software++;
    }

    if (
      category.includes(
        "HARDWARE"
      )
    ) {
      shift.hardware++;
    }

    if (
      category.includes(
        "NETWORK"
      )
    ) {
      shift.network++;
    }

    if (
      category.includes(
        "ACCOUNT"
      ) ||
      category.includes(
        "PASSWORD"
      )
    ) {
      shift.account++;
    }

  }

  /* =======================================================
     REPORT TOTALS
     ======================================================= */

  const allShifts = [
    shifts.techLeadA,
    shifts.techSupportB,
    shifts.techSupportC
  ];

  const overall =
    createShiftStats_(
      "📊",
      "TOTAL",
      "ALL SHIFTS",
      "",
      ""
    );

  allShifts.forEach(
    shift => {

      Object.keys(overall)
        .forEach(
          key => {

            if (
              typeof overall[key] ===
              "number"
            ) {

              overall[key] +=
                shift[key];
            }

          }
        );

    }
  );

  /* =======================================================
     HTML
     ======================================================= */

  const html =
    buildWeeklyReportHtml_(
      shifts,
      overall,
      reportPeriod
    );

  /* =======================================================
     SEND
     ======================================================= */

  GmailApp.sendEmail(

    "it-lead@example.com",

    `Weekly IT Operations Report | ${reportPeriod}`,

    `Weekly IT Operations Report\n${reportPeriod}`,

    {
      htmlBody: html
    }

  );

  Logger.log(
    "Weekly report sent: " +
    reportPeriod
  );
}

/* =========================================================
   SHIFT STATS
   ========================================================= */

function createShiftStats_(
  icon,
  location,
  person,
  shiftName,
  duty
) {

  return {

    icon:
      icon,

    location:
      location,

    person:
      person,

    shiftName:
      shiftName,

    duty:
      duty,

    total:
      0,

    newTickets:
      0,

    inProgress:
      0,

    resolved:
      0,

    pending:
      0,

    escalated:
      0,

    closed:
      0,

    software:
      0,

    hardware:
      0,

    network:
      0,

    account:
      0
  };
}

/* =========================================================
   LOCATION HELPERS
   ========================================================= */

function isSiteA_(
  location
) {

  const s =
    String(location || "")
      .toUpperCase()
      .trim();

  return (
    s === "SITE-A" ||
    s === "SITE A" ||
    s === "SITE - A" ||
    s.includes("SITE-A")
  );
}

function isSiteB_(
  location
) {

  const s =
    String(location || "")
      .toUpperCase()
      .trim();

  return (
    s === "SITE-B" ||
    s === "SITE B" ||
    s === "SITE - B" ||
    s.includes("SITE-B")
  );
}

/* =========================================================
   DATE PARSER
   ========================================================= */

function parseSheetDate_(
  value
) {

  if (
    Object.prototype.toString.call(value) ===
    "[object Date]"
  ) {

    if (
      !isNaN(
        value.getTime()
      )
    ) {

      return new Date(value);
    }

    return null;
  }

  if (
    typeof value ===
    "number"
  ) {

    /*
     * Google Sheets date serial
     */

    const date =
      new Date(
        Math.round(
          (value - 25569) *
          86400 *
          1000
        )
      );

    if (
      !isNaN(
        date.getTime()
      )
    ) {

      return date;
    }

    return null;
  }

  if (
    typeof value ===
    "string" &&
    value.trim()
  ) {

    const date =
      new Date(
        value
      );

    if (
      !isNaN(
        date.getTime()
      )
    ) {

      return date;
    }
  }

  return null;
}

/* =========================================================
   BUILD WEEKLY REPORT
   ========================================================= */

function buildWeeklyReportHtml_(
  shifts,
  overall,
  reportPeriod
) {

  const shiftHtml =
    [
      shifts.techLeadA,
      shifts.techSupportB,
      shifts.techSupportC
    ]
      .map(
        shift =>
          renderShiftSection_(
            shift
          )
      )
      .join("");

  return `

  <div style="
    font-family:Arial,sans-serif;
    background:#f4f5f7;
    padding:30px;
    color:#222;
  ">

    <div style="
      max-width:900px;
      margin:auto;
    ">

      <!-- HEADER -->

      <div style="
        background:#673ab7;
        color:white;
        padding:28px;
        border-radius:14px;
        margin-bottom:20px;
      ">

        <div style="
          font-size:14px;
          opacity:.85;
          margin-bottom:8px;
        ">
          WEEKLY IT OPERATIONS
        </div>

        <h1 style="
          margin:0;
          font-size:28px;
        ">
          Multi-Site IT Operations Report
        </h1>

        <p style="
          margin:10px 0 0;
          font-size:14px;
        ">
          Reporting Period:
          <b>${escapeHtml_(reportPeriod)}</b>
        </p>

      </div>

      <!-- OVERALL -->

      ${renderOverallSection_(overall)}

      <!-- SHIFT REPORTS -->

      ${shiftHtml}

      <!-- COMMON TASKS -->

      <div style="
        background:white;
        padding:22px;
        border-radius:12px;
        margin-top:20px;
      ">

        <h2 style="
          margin-top:0;
        ">
          🔧 Preventive Maintenance
        </h2>

        <ul style="
          line-height:1.8;
        ">

          <li>Windows Update Review</li>

          <li>Security / Antivirus Check</li>

          <li>Workstation Health Check</li>

          <li>Account Audit</li>

          <li>Inventory Verification</li>

          <li>Ticketing Automation Review</li>

        </ul>

      </div>

      <!-- SUPPORT ACTIVITIES -->

      <div style="
        background:white;
        padding:22px;
        border-radius:12px;
        margin-top:20px;
      ">

        <h2 style="
          margin-top:0;
        ">
          💻 Standard IT Support Activities
        </h2>

        <ul style="
          line-height:1.8;
        ">

          <li>User troubleshooting</li>

          <li>Workstation support</li>

          <li>Software installation and configuration</li>

          <li>Network troubleshooting</li>

          <li>Account and password assistance</li>

          <li>Email / Gmail support</li>

          <li>Printer and peripheral support</li>

        </ul>

      </div>

      <!-- NEXT WEEK -->

      <div style="
        background:white;
        padding:22px;
        border-radius:12px;
        margin-top:20px;
      ">

        <h2 style="
          margin-top:0;
        ">
          📌 Suggested Tasks Next Week
        </h2>

        <ol style="
          line-height:1.8;
        ">

          <li>
            Review and resolve pending tickets.
          </li>

          <li>
            Verify workstation inventory.
          </li>

          <li>
            Follow up on unresolved issues.
          </li>

          <li>
            Review recurring technical problems.
          </li>

          <li>
            Conduct preventive maintenance checks.
          </li>

        </ol>

      </div>

      <!-- FOOTER -->

      <div style="
        text-align:center;
        color:#888;
        font-size:11px;
        padding:20px;
      ">

        Multi-Site IT Operations<br>

        Automated Weekly Report<br>

        Script Version:
        ${escapeHtml_(CONFIG.version)}

      </div>

    </div>

  </div>

  `;
}

/* =========================================================
   OVERALL SECTION
   ========================================================= */

function renderOverallSection_(
  stats
) {

  const resolutionRate =
    stats.total > 0
      ? Math.round(
          (
            stats.resolved /
            stats.total
          ) * 100
        )
      : 0;

  return `

  <div style="
    background:white;
    padding:22px;
    border-radius:12px;
    margin-bottom:20px;
  ">

    <h2 style="
      margin-top:0;
    ">
      📊 Overall Ticket Summary
    </h2>

    <table style="
      width:100%;
      border-collapse:collapse;
    ">

      <tr>

        <td style="
          padding:12px;
          border:1px solid #ddd;
        ">
          <b>Total Tickets</b>
        </td>

        <td style="
          padding:12px;
          border:1px solid #ddd;
          text-align:center;
        ">
          ${stats.total}
        </td>

      </tr>

      <tr>

        <td style="
          padding:12px;
          border:1px solid #ddd;
        ">
          Resolved
        </td>

        <td style="
          padding:12px;
          border:1px solid #ddd;
          text-align:center;
        ">
          ${stats.resolved}
        </td>

      </tr>

      <tr>

        <td style="
          padding:12px;
          border:1px solid #ddd;
        ">
          Pending
        </td>

        <td style="
          padding:12px;
          border:1px solid #ddd;
          text-align:center;
        ">
          ${stats.pending}
        </td>

      </tr>

      <tr>

        <td style="
          padding:12px;
          border:1px solid #ddd;
        ">
          Escalated
        </td>

        <td style="
          padding:12px;
          border:1px solid #ddd;
          text-align:center;
        ">
          ${stats.escalated}
        </td>

      </tr>

      <tr>

        <td style="
          padding:12px;
          border:1px solid #ddd;
        ">
          Resolution Rate
        </td>

        <td style="
          padding:12px;
          border:1px solid #ddd;
          text-align:center;
        ">
          <b>${resolutionRate}%</b>
        </td>

      </tr>

    </table>

  </div>

  `;
}

/* =========================================================
   SHIFT SECTION
   ========================================================= */

function renderShiftSection_(
  stats
) {

  const resolutionRate =
    stats.total > 0
      ? Math.round(
          (
            stats.resolved /
            stats.total
          ) * 100
        )
      : 0;

  return `

  <div style="
    background:white;
    padding:24px;
    border-radius:12px;
    margin-bottom:20px;
  ">

    <div style="
      border-bottom:1px solid #eee;
      padding-bottom:15px;
      margin-bottom:18px;
    ">

      <div style="
        font-size:22px;
        font-weight:bold;
      ">
        ${stats.icon}
        ${escapeHtml_(stats.location)}
        —
        ${escapeHtml_(stats.person)}
      </div>

      <div style="
        color:#666;
        margin-top:6px;
      ">
        ${escapeHtml_(stats.shiftName)}
        |
        Duty:
        <b>${escapeHtml_(stats.duty)}</b>
      </div>

    </div>

    <!-- STATUS -->

    <h3>📊 Ticket Status</h3>

    <table style="
      width:100%;
      border-collapse:collapse;
    ">

      ${reportRow_(
        "Total Tickets",
        stats.total
      )}

      ${reportRow_(
        "New",
        stats.newTickets
      )}

      ${reportRow_(
        "In Progress",
        stats.inProgress
      )}

      ${reportRow_(
        "Resolved",
        stats.resolved
      )}

      ${reportRow_(
        "Pending",
        stats.pending
      )}

      ${reportRow_(
        "Escalated",
        stats.escalated
      )}

      ${reportRow_(
        "Closed",
        stats.closed
      )}

      ${reportRow_(
        "Resolution Rate",
        resolutionRate + "%"
      )}

    </table>

    <!-- CATEGORIES -->

    <h3 style="
      margin-top:25px;
    ">
      🛠️ Issue Categories
    </h3>

    <table style="
      width:100%;
      border-collapse:collapse;
    ">

      ${reportRow_(
        "Software",
        stats.software
      )}

      ${reportRow_(
        "Hardware",
        stats.hardware
      )}

      ${reportRow_(
        "Network",
        stats.network
      )}

      ${reportRow_(
        "Account Management",
        stats.account
      )}

    </table>

    <!-- ACCOMPLISHMENTS -->

    <h3 style="
      margin-top:25px;
    ">
      👩‍💻 ${escapeHtml_(stats.person)}'s
      Weekly Operations
    </h3>

    <ul style="
      line-height:1.8;
    ">

      <li>
        Monitored IT support requests.
      </li>

      <li>
        Reviewed ticket status and assignments.
      </li>

      <li>
        Managed support issues and escalations.
      </li>

      <li>
        Maintained ticket documentation.
      </li>

      <li>
        Conducted preventive maintenance activities.
      </li>

    </ul>

    <!-- NEXT WEEK -->

    <h3 style="
      margin-top:25px;
    ">
      📌 Next Shift Priorities
    </h3>

    <ul style="
      line-height:1.8;
    ">

      <li>
        Review pending tickets.
      </li>

      <li>
        Follow up on unresolved issues.
      </li>

      <li>
        Check workstation / equipment issues.
      </li>

      <li>
        Escalate issues requiring additional support.
      </li>

    </ul>

  </div>

  `;
}

/* =========================================================
   REPORT TABLE ROW
   ========================================================= */

function reportRow_(
  label,
  value
) {

  return `

    <tr>

      <td style="
        border:1px solid #ddd;
        padding:9px;
      ">
        ${escapeHtml_(label)}
      </td>

      <td style="
        border:1px solid #ddd;
        padding:9px;
        text-align:center;
        font-weight:bold;
      ">
        ${escapeHtml_(String(value))}
      </td>

    </tr>

  `;
}
