/**
 * ============================================================================
 * BENZ INTEGRATE ICT — UPGRADED PORTAL BACKEND (Code.gs)
 * Features:
 *  - Email & Password Authentication (Admin & Staff roles)
 *  - Admin Staff Account Creation, Enable/Disable & Password Reset
 *  - Executed Jobs Portfolio (Public Visitor Showcase toggle)
 *  - All 16 Benz Integrate ICT Flyer Services + 5-Column Cashbook
 *  - Works Links, AI Prompt Vault, Drive Uploads & Weekly Report
 * ============================================================================
 */

const CONFIG = {
  DEFAULT_ADMIN_EMAIL: "benzintegrateict@gmail.com",
  DEFAULT_ADMIN_PASSWORD: "ChangeMe@2026", // Change after first login or in Staff_Users sheet
  BUSINESS_NAME: "Benz Integrate ICT",
  TAGLINE: "(One PC variety solution) — Your Technology Partner... Always!",
  PHONE: "07087079099",
  ADDRESS: "Usuwe shops Local Government Secretariat street, Godon's house Gbajimba, Guma LGA, Benue State.",
  CURRENCY: "₦",
  DRIVE_FOLDER_NAME: "ICT_Portal_Client_Uploads",
  REPORT_EMAIL: Session.getActiveUser().getEmail()
};

const TABS = {
  CASHBOOK: "Cashbook_Log",
  LINKS: "Works_Links",
  PROMPTS: "Prompt_Vault",
  WEEKLY: "Weekly_Analytics",
  STAFF: "Staff_Users",
  PORTFOLIO: "Executed_Jobs",
  CONFIG: "Config_Auth",
  STUDENTS: "Students_Enrollments"
};

const FLYER_SERVICES = [
  "Typing / Printing",
  "Laminating",
  "Scanning & Uploading",
  "Photocopy / Writing",
  "Checking of Results",
  "Scratch Cards Purchase",
  "JAMB Services",
  "Project Research Typing / Writing",
  "Data Entry & Analysis",
  "Internet Services & Online Applications",
  "Post UTME Registration",
  "Graphics Design",
  "Software Installation",
  "Computer Maintenance",
  "Website Design & Development",
  "Autonomous Agentic AI Development",
  "Computer Training"
];

/**
 * Run ONCE manually from Apps Script editor to provision all tabs & default Admin
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  getOrCreateSheet(ss, TABS.CASHBOOK, [
    "Job_ID", "Date", "Particulars", "Category", "Inflow", "Outflow",
    "Payment_Method", "Status", "ISO_Week", "Logged_By", "Timestamp"
  ]);

  getOrCreateSheet(ss, TABS.LINKS, [
    "Link_ID", "Date", "Title", "Category", "URL", "Client_Notes",
    "Status", "Added_By", "Timestamp"
  ]);

  const promptSheet = getOrCreateSheet(ss, TABS.PROMPTS, [
    "Prompt_ID", "Title", "Category", "Target_AI", "Prompt_Text", "Notes", "Timestamp"
  ]);
  if (promptSheet.getLastRow() === 1) {
    promptSheet.appendRow([
      "PRM-1001",
      "Verbatim Document OCR & Typesetting",
      "Typing / Printing",
      "Gemini",
      "Transcribe the attached document verbatim without altering numbering, spelling, or punctuation. Format cleanly for A4 printing.",
      "Standard cybercafe typesetting prompt",
      new Date()
    ]);
  }

  getOrCreateSheet(ss, TABS.WEEKLY, [
    "Week_ID", "Week_Range", "Total_Inflow", "Total_Outflow", "Net_Profit",
    "Profit_Margin_%", "Top_Revenue_Service", "Top_Expense_Category",
    "Unpaid_Balance", "AI_Business_Insights", "Generated_At"
  ]);

  // Staff & Admin Accounts (Email + Password)
  const staffSheet = getOrCreateSheet(ss, TABS.STAFF, [
    "Staff_ID", "Full_Name", "Email", "Password_Hash", "Role",
    "Assigned_Desk", "Status", "Last_Login", "Created_At"
  ]);
  if (staffSheet.getLastRow() === 1) {
    staffSheet.appendRow([
      "USR-ADMIN-01",
      "Benz Admin",
      CONFIG.DEFAULT_ADMIN_EMAIL.toLowerCase(),
      hashPassword(CONFIG.DEFAULT_ADMIN_PASSWORD),
      "Admin",
      "Main ICT Hub",
      "Active",
      "",
      new Date()
    ]);
  }

  // Executed Jobs (Public Visitor Showcase)
  const portfolioSheet = getOrCreateSheet(ss, TABS.PORTFOLIO, [
    "Job_Item_ID", "Date", "Job_Title", "Category", "Client_Or_Sector",
    "Summary", "Proof_URL", "Show_To_Visitors", "Uploaded_By", "Timestamp"
  ]);
  if (portfolioSheet.getLastRow() === 1) {
    portfolioSheet.appendRow([
      "EXP-1001",
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"),
      "JAMB & O'Level Portal Processing",
      "JAMB Services",
      "Students & Candidates",
      "Fast, accurate registration, O'level uploading, and result printing.",
      "",
      "Yes",
      CONFIG.DEFAULT_ADMIN_EMAIL,
      new Date()
    ]);
  }

  const cfgSheet = getOrCreateSheet(ss, TABS.CONFIG, ["Key", "Value"]);
  if (cfgSheet.getLastRow() === 1) {
    cfgSheet.appendRow(["BUSINESS_NAME", CONFIG.BUSINESS_NAME]);
    cfgSheet.appendRow(["TAGLINE", CONFIG.TAGLINE]);
    cfgSheet.appendRow(["PHONE", CONFIG.PHONE]);
    cfgSheet.appendRow(["ADDRESS", CONFIG.ADDRESS]);
    cfgSheet.appendRow(["CURRENCY", CONFIG.CURRENCY]);
    cfgSheet.appendRow(["REPORT_EMAIL", CONFIG.REPORT_EMAIL]);
  }

  
  // Computer Training Students Enrollment & Verification
  getOrCreateSheet(ss, TABS.STUDENTS, [
    "Admission_ID", "Full_Name", "Course", "Duration_Months", "Phone",
    "Fee_Total", "Fee_Paid", "Balance", "Status", "Enrolled_Date",
    "Expiry_Date", "Passport_URL", "Payments_JSON", "Timestamp"
  ]);

  getOrCreateDriveFolder(CONFIG.DRIVE_FOLDER_NAME);
  Logger.log("Database setup complete with Staff_Users, Executed_Jobs, and all 17 services.");
}

/**
 * HTTP GET: Public showcase, login verification, or authenticated workspace load
 */
function doGet(e) {
  try {
    const params = e.parameter || {};
    const action = params.action || "ping";

    if (action === "ping") {
      return jsonResponse({
        status: "online",
        service: CONFIG.BUSINESS_NAME,
        services: FLYER_SERVICES,
        businessInfo: getBusinessProfile(),
        time: new Date()
      });
    }

    // Public Visitor Endpoint (No login required)
    if (action === "getPublicShowcase") {
      const allJobs = getSheetData(TABS.PORTFOLIO);
      const visibleJobs = allJobs
        .filter(j => String(j.Show_To_Visitors).toLowerCase() === "yes" || j.Show_To_Visitors === true)
        .reverse();

      return jsonResponse({
        status: "success",
        businessInfo: getBusinessProfile(),
        services: FLYER_SERVICES,
        executedJobs: visibleJobs
      });
    }

    
    // Public Student Verification Endpoint
    if (action === "verifyStudent") {
      const admId = (params.admissionId || "").trim().toLowerCase();
      const allStudents = getSheetData(TABS.STUDENTS);
      const stu = allStudents.find(s => String(s.Admission_ID || "").toLowerCase() === admId);
      if (!stu) return jsonResponse({ status: "error", message: "Student ID not found." });
      return jsonResponse({ status: "success", student: stu });
    }

    // Email + Password Login Check
    if (action === "login") {
      const email = (params.email || "").trim().toLowerCase();
      const password = params.password || "";
      const user = authenticateUser(email, password);
      if (!user) {
        return jsonResponse({ status: "error", message: "Invalid email or password, or account inactive." });
      }
      return jsonResponse({
        status: "success",
        user: {
          staffId: user.Staff_ID,
          fullName: user.Full_Name,
          email: user.Email,
          role: user.Role,
          assignedDesk: user.Assigned_Desk
        },
        businessInfo: getBusinessProfile(),
        services: FLYER_SERVICES
      });
    }

    // Protected Data Load
    const authUser = authenticateUser((params.email || "").trim().toLowerCase(), params.password || "");
    if (!authUser) {
      return jsonResponse({ status: "error", message: "Unauthorized: Please sign in with email and password." });
    }

    if (action === "getAll") {
      const cashbook = getSheetData(TABS.CASHBOOK);
      const links = getSheetData(TABS.LINKS);
      const prompts = getSheetData(TABS.PROMPTS);
      const portfolio = getSheetData(TABS.PORTFOLIO);
      const analytics = computeLiveWeeklyAnalytics(cashbook);

      const staffList = authUser.Role === "Admin"
        ? getSheetData(TABS.STAFF).map(s => ({
            Staff_ID: s.Staff_ID,
            Full_Name: s.Full_Name,
            Email: s.Email,
            Role: s.Role,
            Assigned_Desk: s.Assigned_Desk,
            Status: s.Status,
            Last_Login: s.Last_Login
          }))
        : [];

      return jsonResponse({
        status: "success",
        user: {
          staffId: authUser.Staff_ID,
          fullName: authUser.Full_Name,
          email: authUser.Email,
          role: authUser.Role,
          assignedDesk: authUser.Assigned_Desk
        },
        businessInfo: getBusinessProfile(),
        services: FLYER_SERVICES,
        data: {
          cashbook: cashbook.reverse(),
          links: links.reverse(),
          prompts: prompts.reverse(),
          portfolio: portfolio.reverse(),
          students: getSheetData(TABS.STUDENTS).reverse(),
          staff: staffList,
          weeklyHistory: getSheetData(TABS.WEEKLY).reverse(),
          analytics: analytics
        }
      });
    }

    return jsonResponse({ status: "error", message: "Unknown GET action: " + action });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

/**
 * HTTP POST: Handles authenticated Admin/Staff actions & public file drop
 */
function doPost(e) {
  try {
    const raw = e.postData ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = body.action;
    const email = (body.email || "").trim().toLowerCase();
    const password = body.password || "";
    const payload = body.payload || {};

    if (action === "clientUpload") {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      return jsonResponse(handleDriveFileUpload(ss, payload, "Visitor Upload"));
    }

    const authUser = authenticateUser(email, password);
    if (!authUser) {
      return jsonResponse({ status: "error", message: "Unauthorized: Invalid credentials." });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const actor = authUser.Email;

    switch (action) {
      case "addCashbook":
        return jsonResponse(addCashbookEntry(ss, payload, actor));

      case "syncOfflineBatch":
        const results = (payload.entries || []).map(item => addCashbookEntry(ss, item, actor));
        return jsonResponse({ status: "success", syncedCount: results.length, results: results });

      case "updatePaymentStatus":
        return jsonResponse(updateRowStatus(ss, TABS.CASHBOOK, "Job_ID", payload.jobId, "Status", payload.status));

      case "addLink":
        return jsonResponse(addWorkLink(ss, payload, actor));

      case "addPrompt":
        return jsonResponse(addPromptEntry(ss, payload));

      
      case "upsertStudent":
        return jsonResponse(upsertStudentRecord(ss, payload));

      case "deleteStudent":
        if (authUser.Role !== "Admin") {
          return jsonResponse({ status: "error", message: "Admin permission required." });
        }
        return jsonResponse(deleteRowById(ss, TABS.STUDENTS, "Admission_ID", payload.admissionId));

      case "addExecutedJob":
        return jsonResponse(addExecutedJob(ss, payload, actor));

      case "toggleJobVisibility":
        return jsonResponse(
          updateRowStatus(ss, TABS.PORTFOLIO, "Job_Item_ID", payload.jobItemId, "Show_To_Visitors", payload.showToVisitors)
        );

      case "uploadFile":
        return jsonResponse(handleDriveFileUpload(ss, payload, actor));

      case "deleteRecord":
        if (authUser.Role !== "Admin") {
          return jsonResponse({ status: "error", message: "Admin permission required to delete records." });
        }
        return jsonResponse(deleteRowById(ss, payload.tab, payload.idColumn, payload.idValue));

      // Admin-only Staff Account Management
      case "createStaff":
        if (authUser.Role !== "Admin") {
          return jsonResponse({ status: "error", message: "Only Admin can create staff accounts." });
        }
        return jsonResponse(createStaffAccount(ss, payload));

      case "updateStaffStatus":
        if (authUser.Role !== "Admin") {
          return jsonResponse({ status: "error", message: "Only Admin can update staff status." });
        }
        return jsonResponse(updateRowStatus(ss, TABS.STAFF, "Staff_ID", payload.staffId, "Status", payload.status));

      case "resetStaffPassword":
        if (authUser.Role !== "Admin") {
          return jsonResponse({ status: "error", message: "Only Admin can reset staff passwords." });
        }
        return jsonResponse(resetStaffPassword(ss, payload.staffId, payload.newPassword));

      case "runWeeklyReportNow":
        if (authUser.Role !== "Admin") {
          return jsonResponse({ status: "error", message: "Only Admin can trigger weekly reports." });
        }
        const report = generateAndEmailWeeklyReport();
        return jsonResponse({ status: "success", report: report });

      default:
        return jsonResponse({ status: "error", message: "Unknown POST action: " + action });
    }
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

/**
 * ============================================================================
 * AUTHENTICATION & STAFF MANAGEMENT
 * ============================================================================
 */

function authenticateUser(email, password) {
  if (!email || !password) return null;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.STAFF);
  if (!sheet || sheet.getLastRow() < 2) return null;

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const emailIdx = headers.indexOf("Email");
  const hashIdx = headers.indexOf("Password_Hash");
  const statusIdx = headers.indexOf("Status");
  const lastLoginIdx = headers.indexOf("Last_Login");

  const inputHash = hashPassword(password);

  for (let i = 1; i < data.length; i++) {
    const rowEmail = String(data[i][emailIdx] || "").trim().toLowerCase();
    const rowHash = String(data[i][hashIdx] || "");
    const rowStatus = String(data[i][statusIdx] || "Active");

    if (rowEmail === email && rowHash === inputHash && rowStatus.toLowerCase() === "active") {
      if (lastLoginIdx > -1) {
        sheet.getRange(i + 1, lastLoginIdx + 1).setValue(new Date());
      }
      const userObj = {};
      headers.forEach((h, idx) => { userObj[h] = data[i][idx]; });
      return userObj;
    }
  }
  return null;
}

function createStaffAccount(ss, data) {
  const sheet = ss.getSheetByName(TABS.STAFF);
  const email = (data.email || "").trim().toLowerCase();
  const password = data.password || "";
  const fullName = (data.fullName || "").trim();
  const role = data.role === "Admin" ? "Admin" : "Staff";
  const desk = (data.assignedDesk || "Front Desk").trim();

  if (!email || !password || !fullName) {
    return { status: "error", message: "Full name, email, and password are required." };
  }

  const existing = getSheetData(TABS.STAFF).find(u => String(u.Email).toLowerCase() === email);
  if (existing) {
    return { status: "error", message: "A user with that email already exists." };
  }

  const staffId = (role === "Admin" ? "USR-ADM-" : "USR-STF-") + Math.floor(1000 + Math.random() * 9000);
  sheet.appendRow([
    staffId,
    fullName,
    email,
    hashPassword(password),
    role,
    desk,
    "Active",
    "",
    new Date()
  ]);

  return {
    status: "success",
    staff: {
      Staff_ID: staffId,
      Full_Name: fullName,
      Email: email,
      Role: role,
      Assigned_Desk: desk,
      Status: "Active"
    }
  };
}

function resetStaffPassword(ss, staffId, newPassword) {
  if (!newPassword || String(newPassword).length < 6) {
    return { status: "error", message: "Password must be at least 6 characters." };
  }
  const sheet = ss.getSheetByName(TABS.STAFF);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idIdx = headers.indexOf("Staff_ID");
  const hashIdx = headers.indexOf("Password_Hash");

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(staffId)) {
      sheet.getRange(i + 1, hashIdx + 1).setValue(hashPassword(newPassword));
      return { status: "success", staffId: staffId };
    }
  }
  return { status: "error", message: "Staff account not found." };
}

function hashPassword(password) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password));
  return bytes.map(b => ("0" + ((b < 0 ? b + 256 : b).toString(16))).slice(-2)).join("");
}

/**
 * ============================================================================
 * DATABASE & PORTFOLIO OPERATIONS
 * ============================================================================
 */

function addCashbookEntry(ss, data, actor) {
  const sheet = ss.getSheetByName(TABS.CASHBOOK);
  const now = new Date();
  const entryDate = data.date || Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd");
  const jobId = data.jobId || ("JOB-" + Utilities.formatDate(now, Session.getScriptTimeZone(), "yyMMdd") + "-" + Math.floor(100 + Math.random() * 900));
  const isoWeek = getISOWeekString(new Date(entryDate));

  sheet.appendRow([
    jobId,
    entryDate,
    data.particulars || "Untitled Job",
    data.category || "Typing / Printing",
    parseFloat(data.inflow) || 0,
    parseFloat(data.outflow) || 0,
    data.paymentMethod || "Cash",
    data.status || "Paid",
    isoWeek,
    actor || "System",
    now
  ]);

  return { status: "success", jobId: jobId, isoWeek: isoWeek };
}

function addWorkLink(ss, data, actor) {
  const sheet = ss.getSheetByName(TABS.LINKS);
  const now = new Date();
  const linkId = "LNK-" + Math.floor(1000 + Math.random() * 9000);

  sheet.appendRow([
    linkId,
    data.date || Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd"),
    data.title || "Untitled Resource",
    data.category || "Typing / Printing",
    data.url || "",
    data.clientNotes || "",
    data.status || "Active",
    actor || "System",
    now
  ]);

  return { status: "success", linkId: linkId };
}

function addPromptEntry(ss, data) {
  const sheet = ss.getSheetByName(TABS.PROMPTS);
  const now = new Date();
  const promptId = "PRM-" + Math.floor(1000 + Math.random() * 9000);

  sheet.appendRow([
    promptId,
    data.title || "Untitled Prompt",
    data.category || "Typing / Printing",
    data.targetAi || "Gemini",
    data.promptText || "",
    data.notes || "",
    now
  ]);

  return { status: "success", promptId: promptId };
}

function addExecutedJob(ss, data, actor) {
  const sheet = ss.getSheetByName(TABS.PORTFOLIO);
  const now = new Date();
  const jobItemId = "EXP-" + Math.floor(1000 + Math.random() * 9000);
  const showFlag = data.showToVisitors === false || String(data.showToVisitors).toLowerCase() === "no" ? "No" : "Yes";

  sheet.appendRow([
    jobItemId,
    data.date || Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd"),
    data.jobTitle || "Executed ICT Job",
    data.category || "Graphics Design",
    data.clientOrSector || "Client Project",
    data.summary || "",
    data.proofUrl || "",
    showFlag,
    actor || "Admin",
    now
  ]);

  return { status: "success", jobItemId: jobItemId, showToVisitors: showFlag };
}

function handleDriveFileUpload(ss, data, actor) {
  const folder = getOrCreateDriveFolder(CONFIG.DRIVE_FOLDER_NAME);
  const decoded = Utilities.base64Decode(data.base64Data);
  const blob = Utilities.newBlob(decoded, data.mimeType || "application/octet-stream", data.fileName || "upload_file");
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileUrl = file.getUrl();
  addWorkLink(ss, {
    title: data.fileName,
    category: data.category || "Scanning & Uploading",
    url: fileUrl,
    clientNotes: data.clientName ? ("Client: " + data.clientName) : "Portal Upload",
    status: "Ready"
  }, actor);

  return { status: "success", fileUrl: fileUrl, fileName: data.fileName };
}

/**
 * ============================================================================
 * ANALYTICS & WEEKLY REPORT ENGINE
 * ============================================================================
 */

function computeLiveWeeklyAnalytics(cashbookRows) {
  const currentWeek = getISOWeekString(new Date());
  const prevWeekDate = new Date();
  prevWeekDate.setDate(prevWeekDate.getDate() - 7);
  const lastWeek = getISOWeekString(prevWeekDate);

  const thisWeekStats = summarizePeriod(cashbookRows, r => r.ISO_Week === currentWeek);
  const lastWeekStats = summarizePeriod(cashbookRows, r => r.ISO_Week === lastWeek);
  const allTimeStats = summarizePeriod(cashbookRows, () => true);

  const insights = [];
  if (thisWeekStats.inflow > lastWeekStats.inflow && lastWeekStats.inflow > 0) {
    const growth = (((thisWeekStats.inflow - lastWeekStats.inflow) / lastWeekStats.inflow) * 100).toFixed(1);
    insights.push(`Revenue grew by +${growth}% compared to last week (${lastWeek}).`);
  } else if (thisWeekStats.inflow < lastWeekStats.inflow && lastWeekStats.inflow > 0) {
    const drop = (((lastWeekStats.inflow - thisWeekStats.inflow) / lastWeekStats.inflow) * 100).toFixed(1);
    insights.push(`Revenue is down ${drop}% vs last week. Highlight your top service: ${thisWeekStats.topService}.`);
  }

  if (thisWeekStats.margin < 40 && thisWeekStats.inflow > 0) {
    insights.push(`Low profit margin alert (${thisWeekStats.margin}%). Review outflow spending in "${thisWeekStats.topExpense}".`);
  } else if (thisWeekStats.margin >= 60) {
    insights.push(`Strong operational efficiency: ${thisWeekStats.margin}% net profit margin this week.`);
  }

  if (allTimeStats.unpaidTotal > 0) {
    insights.push(`Action needed: You have ${CONFIG.CURRENCY}${allTimeStats.unpaidTotal.toLocaleString()} in unpaid/pending client balances.`);
  }

  if (thisWeekStats.topService !== "N/A") {
    insights.push(`Top revenue driver this week: "${thisWeekStats.topService}" (${CONFIG.CURRENCY}${thisWeekStats.topServiceAmount.toLocaleString()}).`);
  }

  if (insights.length === 0) {
    insights.push("Log daily cashbook entries to unlock automated week-over-week growth and expense insights.");
  }

  return {
    currentWeek: currentWeek,
    thisWeek: thisWeekStats,
    lastWeek: lastWeekStats,
    allTime: allTimeStats,
    insights: insights
  };
}

function summarizePeriod(rows, filterFn) {
  let inflow = 0, outflow = 0, unpaidTotal = 0, jobCount = 0;
  const serviceMap = {};
  const expenseMap = {};

  rows.filter(filterFn).forEach(r => {
    const inc = parseFloat(r.Inflow) || 0;
    const exp = parseFloat(r.Outflow) || 0;
    const cat = r.Category || "Typing / Printing";

    inflow += inc;
    outflow += exp;
    if (inc > 0) {
      jobCount++;
      serviceMap[cat] = (serviceMap[cat] || 0) + inc;
    }
    if (exp > 0) {
      expenseMap[cat] = (expenseMap[cat] || 0) + exp;
    }
    if (String(r.Status).toLowerCase() !== "paid" && inc > 0) {
      unpaidTotal += inc;
    }
  });

  const netProfit = inflow - outflow;
  const margin = inflow > 0 ? Number(((netProfit / inflow) * 100).toFixed(1)) : 0;

  let topService = "N/A", topServiceAmount = 0;
  Object.keys(serviceMap).forEach(k => {
    if (serviceMap[k] > topServiceAmount) {
      topService = k;
      topServiceAmount = serviceMap[k];
    }
  });

  let topExpense = "N/A", topExpenseAmount = 0;
  Object.keys(expenseMap).forEach(k => {
    if (expenseMap[k] > topExpenseAmount) {
      topExpense = k;
      topExpenseAmount = expenseMap[k];
    }
  });

  return {
    inflow, outflow, netProfit, margin, jobCount, unpaidTotal,
    topService, topServiceAmount, topExpense, topExpenseAmount,
    serviceBreakdown: serviceMap
  };
}

function generateAndEmailWeeklyReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cashbook = getSheetData(TABS.CASHBOOK);
  const analytics = computeLiveWeeklyAnalytics(cashbook);
  const w = analytics.thisWeek;
  const biz = getBusinessProfile();

  const weeklySheet = ss.getSheetByName(TABS.WEEKLY);
  weeklySheet.appendRow([
    analytics.currentWeek,
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"),
    w.inflow,
    w.outflow,
    w.netProfit,
    w.margin + "%",
    w.topService,
    w.topExpense,
    w.unpaidTotal,
    analytics.insights.join(" | "),
    new Date()
  ]);

  const email = getConfigValue("REPORT_EMAIL") || CONFIG.REPORT_EMAIL;
  if (email) {
    const subject = `[${biz.businessName}] Weekly Business Report - ${analytics.currentWeek}`;
    const body = [
      `${biz.businessName} — WEEKLY SUMMARY (${analytics.currentWeek})`,
      `========================================================`,
      `Inflow (Revenue):  ${biz.currency}${w.inflow.toLocaleString()}`,
      `Outflow (Expense): ${biz.currency}${w.outflow.toLocaleString()}`,
      `Net Profit:        ${biz.currency}${w.netProfit.toLocaleString()} (${w.margin}% Margin)`,
      `Completed Jobs:    ${w.jobCount}`,
      `Top Service:       ${w.topService} (${biz.currency}${w.topServiceAmount.toLocaleString()})`,
      `Top Expense Area:  ${w.topExpense} (${biz.currency}${w.topExpenseAmount.toLocaleString()})`,
      `Unpaid Balances:   ${biz.currency}${w.unpaidTotal.toLocaleString()}`,
      ``,
      `INSIGHTS:`,
      ...analytics.insights.map(i => `• ${i}`)
    ].join("\n");
    MailApp.sendEmail(email, subject, body);
  }
  return analytics;
}

/**
 * ============================================================================
 * HELPERS
 * ============================================================================
 */


function upsertStudentRecord(ss, data) {
  let sheet = ss.getSheetByName(TABS.STUDENTS);
  if (!sheet) {
    sheet = getOrCreateSheet(ss, TABS.STUDENTS, [
      "Admission_ID", "Full_Name", "Course", "Duration_Months", "Phone",
      "Fee_Total", "Fee_Paid", "Balance", "Status", "Enrolled_Date",
      "Expiry_Date", "Passport_URL", "Payments_JSON", "Timestamp"
    ]);
  }
  const admId = String(data.Admission_ID || "").trim();
  if (!admId) return { status: "error", message: "Admission ID is required." };
  const feeTotal = parseFloat(data.Fee_Total) || 0;
  const feePaid = parseFloat(data.Fee_Paid) || 0;
  const balance = Math.max(0, feeTotal - feePaid);
  const rowValues = [
    admId,
    data.Full_Name || "",
    data.Course || "Computer Training",
    parseInt(data.Duration_Months, 10) || 3,
    data.Phone || "",
    feeTotal,
    feePaid,
    balance,
    data.Status || "Active",
    data.Enrolled_Date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"),
    data.Expiry_Date || "2026-12-31",
    data.Passport_URL || "",
    data.Payments_JSON || "[]",
    new Date()
  ];
  const all = sheet.getDataRange().getValues();
  const idIdx = all[0].indexOf("Admission_ID");
  for (let i = 1; i < all.length; i++) {
    if (String(all[i][idIdx]).toLowerCase() === admId.toLowerCase()) {
      sheet.getRange(i + 1, 1, 1, rowValues.length).setValues([rowValues]);
      return { status: "success", admissionId: admId, mode: "updated" };
    }
  }
  sheet.appendRow(rowValues);
  return { status: "success", admissionId: admId, mode: "created" };
}

function getBusinessProfile() {
  return {
    businessName: getConfigValue("BUSINESS_NAME") || CONFIG.BUSINESS_NAME,
    tagline: getConfigValue("TAGLINE") || CONFIG.TAGLINE,
    phone: getConfigValue("PHONE") || CONFIG.PHONE,
    address: getConfigValue("ADDRESS") || CONFIG.ADDRESS,
    currency: getConfigValue("CURRENCY") || CONFIG.CURRENCY
  };
}

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#0f172a").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getSheetData(tabName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tabName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = row[idx]; });
    return obj;
  });
}

function updateRowStatus(ss, tabName, idCol, idVal, targetCol, newVal) {
  const sheet = ss.getSheetByName(tabName);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idIdx = headers.indexOf(idCol);
  const targetIdx = headers.indexOf(targetCol);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(idVal)) {
      sheet.getRange(i + 1, targetIdx + 1).setValue(newVal);
      return { status: "success", updatedId: idVal };
    }
  }
  return { status: "error", message: "Record not found" };
}

function deleteRowById(ss, tabName, idCol, idVal) {
  const sheet = ss.getSheetByName(tabName);
  const data = sheet.getDataRange().getValues();
  const idIdx = data[0].indexOf(idCol);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]) === String(idVal)) {
      sheet.deleteRow(i + 1);
      return { status: "success", deletedId: idVal };
    }
  }
  return { status: "error", message: "Record not found" };
}

function getConfigValue(key) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.CONFIG);
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === key) return data[i][1];
  }
  return null;
}

function getOrCreateDriveFolder(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
}

function getISOWeekString(dateObj) {
  const d = new Date(Date.UTC(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
  return `${d.getUTCFullYear()}-W${String(weekNo).padStart(2, "0")}`;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

