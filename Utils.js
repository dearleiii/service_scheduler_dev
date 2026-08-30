// Shared highlight color for confirmed/acknowledged assignments (light green)
var CONFIRM_COLOR = "#90EE90";

/**
 * Calculates the date range for the next quarter based on a configurable start month.
 *
 * It reads the “Quarter Start Month” from Config!A2 (defaults to January if empty or invalid), 
 * determines which quarter today falls into relative to that start month, then computes the 
 * first day (startDate) and last day (endDate) of the *following* quarter.
 *
 * @return {{startDate: Date, endDate: Date}} 
 *   - startDate: JavaScript Date for the first day of next quarter  
 *   - endDate:   JavaScript Date for the last day of next quarter
 */
function getNextQuarterRange() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = ss.getSpreadsheetTimeZone();
    var today = new Date();
    var currentMonth = today.getMonth() + 1; // 1–12
    var year = today.getFullYear();

    // Read configured Q1 start month from Config!A2
    var raw = ss.getSheetByName("Config").getRange("A2").getValue();
    var q1Start = parseInt(raw, 10);
    if (isNaN(q1Start) || q1Start < 1 || q1Start > 12) {
        q1Start = 1;  // default to January
    }

    // Determine current quarter index (0–3) relative to q1Start
    var offset = (currentMonth - q1Start + 12) % 12;
    var currentQ = Math.floor(offset / 3);
    var nextQ = (currentQ + 1) % 4;

    // Compute start month/year of next quarter
    var startMonthRaw = (q1Start - 1) + nextQ * 3;
    var startYear = year + Math.floor(startMonthRaw / 12);
    var startMonth = (startMonthRaw % 12) + 1;
    var startDate = new Date(startYear, startMonth - 1, 1);

    // Compute end date of next quarter (last day of the third month)
    var endMonthRaw = startMonthRaw + 2;
    var endYear = year + Math.floor(endMonthRaw / 12);
    var endMonth = (endMonthRaw % 12) + 1;
    var endDate = new Date(endYear, endMonth, 0);

    return { startDate: startDate, endDate: endDate };
}


/**
 * Returns an array of all Sundays (as Date objects) in the next quarter.
 * @return {Date[]} Array of Sunday Date objects.
 */
function getSundaysForNextQuarter() {
    var quarterRange = getNextQuarterRange();
    var startDate = quarterRange.startDate;
    var endDate = quarterRange.endDate;

    // Find the first Sunday on or after the start date.
    var firstSunday = new Date(startDate);
    while (firstSunday.getDay() !== 0) { // 0 means Sunday
        firstSunday.setDate(firstSunday.getDate() + 1);
    }

    var sundays = [];
    for (var d = new Date(firstSunday); d <= endDate; d.setDate(d.getDate() + 7)) {
        sundays.push(new Date(d));
    }
    return sundays;
}

/**
 * Inserts a log entry into the "Logs" sheet.
 * The new log entry is inserted as the second row (right after the header).
 * Column A is the current timestamp in "yyyy/MM/dd HH:mm" format (Pacific Timezone),
 * Column B is the provided description,
 * and Column C is set to the logged in user's name extracted from their email.
 *
 * @param {string} description - The description text for the log entry.
 */
function logAction(description) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logSheet = ss.getSheetByName("Logs");

    if (!logSheet) {
        // Create the Logs sheet if it doesn't exist and set the header row.
        logSheet = ss.insertSheet("Logs");
        logSheet.getRange(1, 1, 1, 3).setValues([["Date", "Description", "Person"]]);
    }

    // Insert a new row right before the first date row (row 2).
    logSheet.insertRowBefore(2);

    // Get the current time and format it in the Pacific Timezone.
    var now = new Date();
    var pacificTimeZone = "America/Los_Angeles";
    var formattedTimestamp = Utilities.formatDate(now, pacificTimeZone, "yyyy/MM/dd HH:mm");

    // Get the logged in user's email and extract the name before the "@".
    var email = Session.getActiveUser().getEmail();
    var name = email.split('@')[0];

    // Populate the new row: Column A = timestamp, Column B = description, Column C = name.
    logSheet.getRange(2, 1).setValue(formattedTimestamp);
    logSheet.getRange(2, 2).setValue(description);
    logSheet.getRange(2, 3).setValue(name);
}

/**
 * Reads the “floating roles” from Config!B2 (comma-separated),
 * trims each entry, and returns a clean array.
 *
 * @return {string[]} Array of floating role names.
 */
function getFloatingRoles() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var config = ss.getSheetByName('Config');
    var raw = config.getRange('B2').getDisplayValue();  // e.g. "Role 1,Role 2,Role 3"

    if (!raw) return [];

    return raw
        .split(',')                         // [ "Role 1", "Role 2", "Role 3" ]
        .map(function (item) {               // trim whitespace
            return item.trim();
        })
        .filter(function (item) {            // drop any empty strings
            return item.length > 0;
        });
}

/**
 * Reads "double week roles" from Config column H (one role per cell, H2, H3, H4, …).
 * Stops at the first empty cell. These roles assign the same volunteer for
 * 2 consecutive Sundays before rotating to the next volunteer.
 *
 * @return {string[]} Array of double-week role names.
 */
function getDoubleWeekRoles() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var config = ss.getSheetByName('Config');
    if (!config) return [];
    var lastRow = config.getLastRow();
    if (lastRow < 2) return [];

    var values = config.getRange(2, 8, lastRow - 1, 1).getValues(); // column H
    var roles = [];
    for (var i = 0; i < values.length; i++) {
        var val = (values[i][0] || '').toString().trim();
        if (!val) break;
        roles.push(val);
    }
    return roles;
}

/**
 * Builds a map from volunteer name -> email using the "Roles" sheet.
 * Assumes:
 *   - Column A: Name
 *   - Last column: Email
 *
 * @return {Object<string,string>} e.g. { "Alice": "alice@example.com", ... }
 */
function getVolunteerEmailMap() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rolesSheet = ss.getSheetByName("Roles");
    if (!rolesSheet) return {};

    // Find the email column by header name "SVCA Email"
    var headerRow = rolesSheet.getDataRange().getValues()[0];
    var emailCol = -1;
    for (var c = 0; c < headerRow.length; c++) {
        if (String(headerRow[c]).trim() === 'SVCA Email') {
            emailCol = c + 1;
            break;
        }
    }

    var lastRow = rolesSheet.getLastRow();
    if (lastRow < 2 || emailCol < 2) return {};

    // Grab all data including the last column (email)
    var range = rolesSheet.getRange(2, 1, lastRow - 1, emailCol);
    var data = range.getValues();

    var map = {};
    data.forEach(function (row) {
        var name = (row[0] || "").toString().trim();            // Column A
        var email = (row[emailCol - 1] || "").toString().trim();
        if (name && email) {
            map[name] = email.toLowerCase();
        }
    });

    return map;
}

/**
 * Reads admin emails from Config!C2 (comma-separated) and returns
 * a normalized lowercase array.
 *
 * Example: "admin1@x.com, admin2@x.com"
 *   => ["admin1@x.com", "admin2@x.com"]
 *
 * @return {string[]} admin email list in lowercase.
 */
function getAdminEmails() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var config = ss.getSheetByName('Config');
    if (!config) return [];

    var raw = config.getRange('C2').getDisplayValue();
    if (!raw) return [];

    return raw
        .split(',')
        .map(function (item) {
            return item.trim().toLowerCase();
        })
        .filter(function (item) {
            return item.length > 0;
        });
}

/**
 * Builds a map of role name -> array of lead emails (lowercased),
 * read from the Config sheet (col F = Role, col G = Lead Email).
 * A single Lead Email cell may list several addresses separated by ";" or ",".
 *
 * Used to authorize who may edit each role's column on the Roles sheet:
 * only a role's lead(s) — or an admin (see getAdminEmails) — may change it.
 *
 * @return {Object<string,string[]>}
 *   e.g. { "Leo Teacher": ["lu.chen@svca.cc", "manchun.zheng@svca.cc"], ... }
 */
function getRoleLeadsMap() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var configSheet = ss.getSheetByName("Config");
    if (!configSheet) return {};

    var lastRow = configSheet.getLastRow();
    if (lastRow < 2) return {};

    // Read columns F (Role) and G (Lead Email) starting from row 2.
    var data = configSheet.getRange(2, 6, lastRow - 1, 2).getValues(); // F=6, G=7
    var map = {};

    for (var i = 0; i < data.length; i++) {
        var role = (data[i][0] || "").toString().trim();
        var rawEmails = (data[i][1] || "").toString();
        if (!role) continue;

        map[role] = rawEmails
            .split(/[;,]/)
            .map(function (a) { return a.trim().toLowerCase(); })
            .filter(function (a) { return a.length > 0; });
    }

    return map;
}

/**
 * Returns the first scheduled Sunday strictly after today (excluding today) from the Schedule sheet.
 * If nothing is found, returns null.
 */
function findUpcomingSundayDate_(scheduleSheet) {
    var values = scheduleSheet.getDataRange().getValues();
    if (values.length < 2) {
        return null; // header only or empty
    }

    var today = new Date();
    today.setHours(0, 0, 0, 0);

    var upcoming = null;

    for (var i = 1; i < values.length; i++) {
        var d = values[i][0]; // column A is Date
        if (!(d instanceof Date)) {
            continue;
        }
        var dClean = new Date(d.getTime());
        dClean.setHours(0, 0, 0, 0);

        // Only look at dates strictly after today (excluding today)
        if (dClean > today) {
            if (upcoming === null || dClean < upcoming) {
                upcoming = dClean;
            }
        }
    }

    return upcoming;
}

/**
 * Builds a map of name -> spouse name from the "Couples" sheet.
 *
 * Couples sheet format:
 *   Row 1: Husband | Wife
 *   Rows 2+: pairs of names
 *
 * Example result:
 *   { "John": "Mary", "Mary": "John", ... }
 *
 * @return {Object<string,string>}
 */
function getCouplesMap() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Couples");
    if (!sheet) return {};

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return {};

    // Read columns A (Husband) and B (Wife) starting from row 2.
    var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    var map = {};

    data.forEach(function (row) {
        var husband = (row[0] || "").toString().trim();
        var wife = (row[1] || "").toString().trim();

        if (husband && wife) {
            map[husband] = wife;
            map[wife] = husband;
        }
    });

    return map;
}

/**
 * Builds an audit report of role-lead access control.
 *
 * Output sheet: "Lead Access Audit"
 *
 * Section 1 (role-centric):
 *   - Roles sheet column index/header
 *   - Config row used by authorization
 *   - Raw/parsed lead emails from Config col G
 *   - Match status and notes (missing/duplicate/invalid email)
 *
 * Section 2 (lead-centric):
 *   - Lead email
 *   - Roles columns and role names this lead can edit
 *
 * This reflects exactly how authorization is applied in handleRolesEdit:
 * for duplicate role names in Config, the last matching row wins.
 */
function auditRoleLeadAccessReport() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rolesSheet = ss.getSheetByName("Roles");
    var scheduleSheet = ss.getSheetByName("Schedule");
    var configSheet = ss.getSheetByName("Config");

    if (!rolesSheet || !configSheet) {
        throw new Error('Missing "Roles" or "Config" sheet.');
    }

    // Read active role columns from Roles row 1, same boundary logic as handleRolesEdit.
    var roleHeaderValues = rolesSheet.getRange(1, 1, 1, rolesSheet.getMaxColumns()).getValues()[0];
    var lastDataCol = 1;
    for (var hc = 0; hc < roleHeaderValues.length; hc++) {
        if (roleHeaderValues[hc] !== "") {
            lastDataCol = hc + 1;
        }
    }

    var roleColumns = []; // [{col:2, role:"Leo Teacher"}, ...]
    for (var rc = 2; rc < lastDataCol; rc++) {
        var roleName = (roleHeaderValues[rc - 1] || "").toString().trim();
        if (roleName) {
            roleColumns.push({ col: rc, role: roleName });
        }
    }

    // Read active role columns from Schedule row 1 (editable role columns start at col 2).
    var scheduleRoleColumns = [];
    if (scheduleSheet) {
        var scheduleHeaders = scheduleSheet.getRange(1, 1, 1, scheduleSheet.getLastColumn()).getValues()[0];
        for (var sc = 2; sc <= scheduleHeaders.length; sc++) {
            var scheduleRole = (scheduleHeaders[sc - 1] || "").toString().trim();
            if (scheduleRole) {
                scheduleRoleColumns.push({ col: sc, role: scheduleRole });
            }
        }
    }

    // Read Config role/lead rows (F/G) and keep all rows to detect duplicates.
    var configLastRow = configSheet.getLastRow();
    var cfgData = configLastRow >= 2
        ? configSheet.getRange(2, 6, configLastRow - 1, 2).getValues()
        : [];

    var configByRole = {}; // role -> [{row, raw, parsed[]}]
    for (var i = 0; i < cfgData.length; i++) {
        var cfgRole = (cfgData[i][0] || "").toString().trim();
        var rawLead = (cfgData[i][1] || "").toString().trim();
        if (!cfgRole) continue;

        if (!configByRole[cfgRole]) {
            configByRole[cfgRole] = [];
        }

        configByRole[cfgRole].push({
            row: i + 2,
            raw: rawLead,
            parsed: parseEmailList_(rawLead)
        });
    }

    // Build role-centric rows and lead-centric access map for both sheets.
    var rolesAuditRows = [];
    var scheduleAuditRows = [];
    var leadToAccess = {}; // lead -> [{sheet, col, role}]

    function buildRoleRows_(sheetName, columns, outputRows) {
        var activeRoleLookup = {};
        columns.forEach(function (it) { activeRoleLookup[it.role] = true; });

        for (var r = 0; r < columns.length; r++) {
            var roleItem = columns[r];
            var entries = configByRole[roleItem.role] || [];
            var noteParts = [];

            var usedEntry = null;
            if (entries.length > 0) {
                // Mirrors getRoleLeadsMap() overwrite behavior: last row wins.
                usedEntry = entries[entries.length - 1];
            }

            if (entries.length === 0) {
                noteParts.push("No Config role match");
            }
            if (entries.length > 1) {
                noteParts.push("Duplicate Config role rows (last row wins)");
            }

            var parsed = usedEntry ? usedEntry.parsed : [];
            var invalidEmails = parsed.filter(function (em) { return !isLikelyEmail_(em); });
            if (invalidEmails.length > 0) {
                noteParts.push("Invalid email(s): " + invalidEmails.join(", "));
            }

            for (var p = 0; p < parsed.length; p++) {
                var lead = parsed[p];
                if (!leadToAccess[lead]) {
                    leadToAccess[lead] = [];
                }
                leadToAccess[lead].push({ sheet: sheetName, col: roleItem.col, role: roleItem.role });
            }

            outputRows.push([
                roleItem.col,
                roleItem.role,
                usedEntry ? usedEntry.row : "",
                usedEntry ? usedEntry.raw : "",
                parsed.join(", "),
                entries.length > 0 ? "MATCHED" : "MISSING",
                noteParts.join("; ")
            ]);
        }

        Object.keys(configByRole).forEach(function (cfgRoleName) {
            if (activeRoleLookup[cfgRoleName]) return;
            var cfgEntries = configByRole[cfgRoleName];
            var lastEntry = cfgEntries[cfgEntries.length - 1];
            outputRows.push([
                "",
                cfgRoleName,
                lastEntry.row,
                lastEntry.raw,
                lastEntry.parsed.join(", "),
                "CONFIG_ONLY",
                "Config role not found in active " + sheetName + " columns"
            ]);
        });
    }

    buildRoleRows_("Roles", roleColumns, rolesAuditRows);
    buildRoleRows_("Schedule", scheduleRoleColumns, scheduleAuditRows);

    // Build lead-centric rows split by sheet.
    var leadAuditRows = [];
    Object.keys(leadToAccess).sort().forEach(function (leadEmail) {
        var accesses = leadToAccess[leadEmail].slice();
        var rolesAccess = accesses
            .filter(function (a) { return a.sheet === "Roles"; })
            .sort(function (a, b) { return a.col - b.col; });
        var scheduleAccess = accesses
            .filter(function (a) { return a.sheet === "Schedule"; })
            .sort(function (a, b) { return a.col - b.col; });

        var rolesCols = rolesAccess.map(function (a) { return a.col; }).join(", ");
        var rolesNames = rolesAccess.map(function (a) { return a.role; }).join(" | ");
        var scheduleCols = scheduleAccess.map(function (a) { return a.col; }).join(", ");
        var scheduleNames = scheduleAccess.map(function (a) { return a.role; }).join(" | ");

        leadAuditRows.push([
            leadEmail,
            rolesCols,
            rolesNames,
            scheduleCols,
            scheduleNames
        ]);
    });

    // Write report sheet.
    var reportName = "Lead Access Audit";
    var report = ss.getSheetByName(reportName);
    if (!report) {
        report = ss.insertSheet(reportName);
    } else {
        report.clearContents();
        report.clearFormats();
    }

    var sectionHeader = [[
        "Col #",
        "Role Name",
        "Config Row Used",
        "Config G Raw",
        "Parsed Lead Emails",
        "Match Status",
        "Notes"
    ]];

    report.getRange(1, 1, 1, 1).setValue("Roles Sheet Access");
    report.getRange(2, 1, 1, sectionHeader[0].length).setValues(sectionHeader);
    if (rolesAuditRows.length > 0) {
        report.getRange(3, 1, rolesAuditRows.length, sectionHeader[0].length).setValues(rolesAuditRows);
    }

    var scheduleStartRow = Math.max(6, rolesAuditRows.length + 5);
    report.getRange(scheduleStartRow, 1, 1, 1).setValue("Schedule Sheet Access");
    report.getRange(scheduleStartRow + 1, 1, 1, sectionHeader[0].length).setValues(sectionHeader);
    if (scheduleAuditRows.length > 0) {
        report.getRange(scheduleStartRow + 2, 1, scheduleAuditRows.length, sectionHeader[0].length).setValues(scheduleAuditRows);
    }

    var leadStartRow = Math.max(scheduleStartRow + 4, scheduleStartRow + scheduleAuditRows.length + 4);
    report.getRange(leadStartRow, 1, 1, 1).setValue("Lead-Centric Access View");

    var leadHeader = [[
        "Lead Email",
        "Roles Col #",
        "Roles",
        "Schedule Col #",
        "Schedule Roles"
    ]];
    report.getRange(leadStartRow + 1, 1, 1, leadHeader[0].length).setValues(leadHeader);
    if (leadAuditRows.length > 0) {
        report.getRange(leadStartRow + 2, 1, leadAuditRows.length, leadHeader[0].length).setValues(leadAuditRows);
    }

    // Basic formatting for readability.
    report.setFrozenRows(2);
    report.getRange(1, 1, 1, 1).setFontWeight("bold");
    report.getRange(2, 1, 1, sectionHeader[0].length).setFontWeight("bold");
    report.getRange(scheduleStartRow, 1, 1, 1).setFontWeight("bold");
    report.getRange(scheduleStartRow + 1, 1, 1, sectionHeader[0].length).setFontWeight("bold");
    report.getRange(leadStartRow, 1, 1, 1).setFontWeight("bold");
    report.getRange(leadStartRow + 1, 1, 1, leadHeader[0].length).setFontWeight("bold");
    report.autoResizeColumns(1, 7);

    logAction("Generated lead access audit report in sheet: " + reportName);
}

/**
 * Parses lead-email text that may be separated by comma or semicolon.
 * Returns unique, lowercased addresses in input order.
 */
function parseEmailList_(raw) {
    if (!raw) return [];
    var seen = {};
    var list = [];

    raw.toString()
        .split(/[;,]/)
        .map(function (a) { return a.trim().toLowerCase(); })
        .forEach(function (a) {
            if (!a || seen[a]) return;
            seen[a] = true;
            list.push(a);
        });

    return list;
}

/**
 * Lightweight email format check for audit notes.
 */
function isLikelyEmail_(value) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);
}

/**
 * Finds parent helper names on the Schedule sheet that cannot be found in either
 * the Roles sheet or the Parent Helper sheet.
 *
 * - Roles sheet: searches Column A for names.
 * - Parent Helper sheet: combines Column C (Chinese name) and Column A (English name)
 *   as "<Chinese_name> <English_Name>" or just "<English_name>" if no Chinese name.
 * - Schedule sheet: searches columns whose header contains "Helper".
 *
 * @return {string[]} Array of names that cannot be found in either sheet.
 */
function findUnmatchedParentHelpers() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Build a set of known names from the Roles sheet (Column A)
    var knownNames = {};
    var rolesSheet = ss.getSheetByName("Roles");
    if (rolesSheet && rolesSheet.getLastRow() >= 2) {
        var rolesData = rolesSheet.getRange(2, 1, rolesSheet.getLastRow() - 1, 1).getValues();
        rolesData.forEach(function (row) {
            var name = (row[0] || "").toString().trim();
            if (name) {
                knownNames[name.toLowerCase()] = true;
            }
        });
    }

    // 2. Add names from the Parent Helper sheet (combine Col C + Col A)
    var parentHelperSheet = ss.getSheetByName("Parent Helper");
    if (parentHelperSheet && parentHelperSheet.getLastRow() >= 2) {
        var phData = parentHelperSheet.getRange(2, 1, parentHelperSheet.getLastRow() - 1, 3).getValues();
        phData.forEach(function (row) {
            var englishName = (row[0] || "").toString().trim();  // Col A
            var chineseName = (row[2] || "").toString().trim();  // Col C

            // Construct full name as it appears on Schedule: "<Chinese> <English>" or just "<English>"
            var fullName = chineseName ? (chineseName + " " + englishName) : englishName;
            if (fullName) {
                knownNames[fullName.toLowerCase()] = true;
            }
        });
    }

    // 3. Collect helper names from the Schedule sheet (columns with "Helper" in header)
    var scheduleSheet = ss.getSheetByName("Schedule");
    if (!scheduleSheet || scheduleSheet.getLastRow() < 2) {
        return [];
    }

    var scheduleData = scheduleSheet.getDataRange().getValues();
    var headers = scheduleData[0];

    // Find column indices where header contains "Helper"
    var helperColIndices = [];
    for (var col = 0; col < headers.length; col++) {
        var header = (headers[col] || "").toString();
        if (header.indexOf("Helper") !== -1) {
            helperColIndices.push(col);
        }
    }

    // Collect all unique helper names from those columns
    var scheduleNames = {};
    for (var row = 1; row < scheduleData.length; row++) {
        helperColIndices.forEach(function (colIdx) {
            var name = (scheduleData[row][colIdx] || "").toString().trim();
            if (name) {
                scheduleNames[name] = true;
            }
        });
    }

    // 4. Find names that are NOT in knownNames
    var unmatched = [];
    Object.keys(scheduleNames).forEach(function (name) {
        if (!knownNames[name.toLowerCase()]) {
            unmatched.push(name);
        }
    });

    // Sort alphabetically for easier reading
    unmatched.sort();

    Logger.log("Unmatched parent helpers: " + JSON.stringify(unmatched));
    return unmatched;
}