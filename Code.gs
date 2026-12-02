// ==========================================
// 1. INITIALIZATION & SETUP
// ==========================================
function getSafeSpreadsheet() {
  var ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      PropertiesService.getScriptProperties().setProperty('BOUND_SS_ID', ss.getId());
      return ss;
    }
  } catch(e) {}
  try {
    var id = PropertiesService.getScriptProperties().getProperty('BOUND_SS_ID');
    if (id) return SpreadsheetApp.openById(id);
  } catch(e) {}
  throw new Error("Unable to access the Spreadsheet Database. Please ensure the script is bound to a Google Sheet.");
}
function ensureSettings() {
  var scriptProps = PropertiesService.getScriptProperties();
  var docProps = PropertiesService.getDocumentProperties();
  var settingsStr = scriptProps.getProperty('APP_SETTINGS');
  if (!settingsStr) {
     try {
       settingsStr = docProps.getProperty('APP_SETTINGS');
       if (settingsStr) scriptProps.setProperty('APP_SETTINGS', settingsStr);
     } catch(e) {}
  }
  var currentYear = new Date().getFullYear();
  var settings;
  var defaultMonths = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  if (!settingsStr) {
    settings = {
      years: [currentYear],
      visibleMonths: {},
      sections: ["BRC-URN", "CYI-GDA"],
      oems: ["Medha", "Siemens", "Alstom", "Kyosan"],
      staff: [
        {name: "Dilip", email: "sharmamark29@gmail.com", designation: "SE/Medha", assignedSections: ["All"], oem: "Medha", allowPin: false, pin: ""},
        {name: "Kalpesh", email: "sharmapushparamsuresh@gmail.com", designation: "Service Engineer", assignedSections: ["All"], oem: "Medha", allowPin: false, pin: ""},
        {name: "Amit", email: "avanishsharmaramsuresh@gmail.com", designation: "Service Engineer", assignedSections: ["All"], oem: "Medha", allowPin: false, pin: ""}
      ],
      locations: []
    };
    settings.visibleMonths[currentYear] = defaultMonths;
    var skavach = ["SURAT(ST)", "UTRAN(URN)", "KOSAD(KSE)", "GOTHANGAM(GTX)", "SAYAN(SYN)", "KIM(KIM)", "KOSAMBA JN(KSB)", "PANOLI(PAO)", "PANOLI-ANKLESHWAR", "ANKLESHWAR JN(AKV)", "ANKLESHWAR JN-BHARUCH JN", "BHARUCH JN(BH)", "CHAVAJ (CVJ)", "NABIPUR(NIU)", "VAREDIYA(VRE)", "PALEJ(PLJ)", "LAKODRA(LKD)", "MIYAGAM KARJAN(MYG)", "KASHIPURA SARAR(KSPR)", "ITOLA(ITA)", "VARNAMA(VRM)", "MAKARPURA(MPR)", "VISHVAMITRI(VS)", "VADODARA YARD (BRCY)"];
    skavach.forEach(function(l) { settings.locations.push({name: l + " (SKAVACH)", type: "Stations (SKAVACH)", section: "BRC-URN"}) });
    var riu = ["BRC-RRI", "Hut -42", "Hut-41", "Hut-40", "Hut-39", "MYG-OC-1", "MYG-OC-2", "Hut-37", "Hut-35", "Hut-34", "Hut-33", "Hut-32", "Hut-31", "BH-OC-A", "BH-OC-B", "Hut-23", "Hut-24", "Hut-20", "Hut-19", "Hut-17", "Hut-16", "Hut-13", "Hut-14", "Hut-12", "Hut-9", "Hut-10", "Hut-8", "Hut-7", "Hut-5", "Hut-1"];
    riu.forEach(function(l) { settings.locations.push({name: l + " (RIU)", type: "RIU Locations", section: "BRC-URN"}) });
    scriptProps.setProperty('APP_SETTINGS', JSON.stringify(settings));
    var ss = getSafeSpreadsheet();
    var oldSheet = ss.getSheetByName("Dashboard");
    if (oldSheet) {
      oldSheet.setName("Dashboard_" + currentYear);
    } else {
      buildDashboardSheet(currentYear, settings.locations);
    }
  } else {
    settings = JSON.parse(settingsStr);
    var updated = false;
    if (!settings.visibleMonths || Array.isArray(settings.visibleMonths)) { 
      var newVisibleMonths = {};
      if (settings.years) {
        settings.years.forEach(function(y) {
          newVisibleMonths[y] = Array.isArray(settings.visibleMonths) ? settings.visibleMonths : defaultMonths;
        });
      }
      settings.visibleMonths = newVisibleMonths; 
      updated = true; 
    }
    if (!settings.sections) { settings.sections = ["BRC-URN", "CYI-GDA"]; updated = true; }
    if (!settings.oems) { settings.oems = ["Medha"]; updated = true; }
    if (settings.locations) {
       settings.locations.forEach(function(loc) {
          if (!loc.section) { loc.section = "BRC-URN"; updated = true; }
          if (typeof loc.closedSince === 'undefined') { loc.closedSince = null; updated = true; }
          if (typeof loc.closedReason === 'undefined') { loc.closedReason = ""; updated = true; }
       });
    }
    if (settings.staff) {
       settings.staff.forEach(function(st) {
          if (!st.assignedSections) { st.assignedSections = ["All"]; updated = true; }
          if (!st.oem) { st.oem = "Medha"; updated = true; } 
          if (typeof st.allowPin === 'undefined') { st.allowPin = false; updated = true; }
          if (typeof st.pin === 'undefined') { st.pin = ""; updated = true; }
       });
    }
    if (updated) {
       scriptProps.setProperty('APP_SETTINGS', JSON.stringify(settings));
    }
  }
  return settings;
}
// Acquires a script-wide lock, re-reads the latest persisted settings (not whatever a caller's
// own `ensureSettings()` snapshot might already be holding), lets mutatorFn modify them in
// place, persists the result, then releases the lock. Every settings-mutating endpoint below
// goes through this instead of its own unlocked read-modify-write, because Apps Script web app
// requests can run concurrently (the 10s auto-refresh poll, an admin action, location
// reconciliation, multiple browser tabs...), and without a lock a slower request can finish
// last and silently overwrite a faster one's change to the same APP_SETTINGS property - exactly
// the "a fix shows up, then quietly vanishes again" symptom this closes.
function withSettingsLock(mutatorFn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var settings = ensureSettings();
    var result = mutatorFn(settings);
    PropertiesService.getScriptProperties().setProperty('APP_SETTINGS', JSON.stringify(settings));
    return { settings: settings, result: result };
  } finally {
    lock.releaseLock();
  }
}
// --- LOGGING SYSTEM ---
function writeLog(action, details) {
  try {
    var ss = getSafeSpreadsheet();
    var logSheet = ss.getSheetByName("ActivityLogs");
    if (!logSheet) {
      logSheet = ss.insertSheet("ActivityLogs");
      logSheet.getRange("A1:D1").setValues([["Timestamp", "User Email", "Action", "Details"]]).setFontWeight("bold").setBackground("#f1f5f9");
      logSheet.setFrozenRows(1);
      logSheet.setColumnWidth(1, 150);
      logSheet.setColumnWidth(2, 200);
      logSheet.setColumnWidth(3, 100);
      logSheet.setColumnWidth(4, 400);
    }
    var userEmail = Session.getActiveUser().getEmail() || "Unknown User";
    var timestamp = new Date();
    logSheet.insertRowAfter(1);
    logSheet.getRange("A2:D2").setValues([[
      Utilities.formatDate(timestamp, Session.getScriptTimeZone(), "dd MMM yyyy, hh:mm a"),
      userEmail,
      action,
      details
    ]]);
    var maxLogs = 100;
    var lastRow = logSheet.getLastRow();
    if (lastRow > maxLogs + 1) {
      logSheet.deleteRows(maxLogs + 2, lastRow - (maxLogs + 1));
    }
  } catch(e) {
    Logger.log("Failed to write log: " + e.toString());
  }
}
function getLogsWebApp() {
  try {
    var ss = getSafeSpreadsheet();
    var logSheet = ss.getSheetByName("ActivityLogs");
    if (!logSheet) return { success: true, logs: [] };
    var lastRow = logSheet.getLastRow();
    if (lastRow < 2) return { success: true, logs: [] };
    var data = logSheet.getRange(2, 1, Math.min(100, lastRow - 1), 4).getValues();
    var logs = data.map(function(row) {
      return { timestamp: row[0], user: row[1], action: row[2], details: row[3] };
    });
    return { success: true, logs: logs };
  } catch(e) {
    return { success: false, error: e.toString() };
  }
}
// ==========================================
// 2. WEB APP ENTRY POINT
// ==========================================
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');
  try {
    var settings = ensureSettings();
    var currentYear = new Date().getFullYear();
    if (settings.years.indexOf(currentYear) === -1) currentYear = settings.years[settings.years.length - 1];
    template.initialData = JSON.stringify(getDashboardData(currentYear));
  } catch (err) {
    template.initialData = JSON.stringify({ success: false, error: err.toString() });
  }
  return template.evaluate()
      .setTitle('BRC Division Kavach Site maintenance')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
// ==========================================
// 3. FETCHING DATA
// ==========================================
function getDashboardData(year) {
  try {
    var settings = ensureSettings();
    if (!year) year = new Date().getFullYear();
    var activeUser = Session.getActiveUser().getEmail();
    var effectiveUser = Session.getEffectiveUser().getEmail();
    var isAdmin = (activeUser !== "" && activeUser === effectiveUser);
    var userEmail = activeUser || "User Email Hidden";
    var ss = getSafeSpreadsheet();
    var sheetName = "Dashboard_" + year;
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet && settings.years.indexOf(parseInt(year)) !== -1) {
      buildDashboardSheet(year, settings.locations);
      sheet = ss.getSheetByName(sheetName);
    } else if (!sheet) {
      return { success: false, error: "Data for year " + year + " does not exist." };
    }
    var lastRow = sheet.getLastRow();
    var locationsData = [];
    var stats = { done: 0, review: 0, pending: 0, closed: 0, total: 0 };
    var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    var reconcileCandidates = [];
    if (lastRow >= 6) {
      var dataRange = sheet.getRange(6, 1, lastRow - 5, 13);
      var values = dataRange.getValues();
      var notes = dataRange.getNotes();
      for (var r = 0; r < values.length; r++) {
        var locNameFull = values[r][0].toString();
        var type = "Other";
        var section = "BRC-URN";
        var closedSince = null, closedReason = "";
        var matchedLoc = null;
        for (var i=0; i<settings.locations.length; i++) {
          if (settings.locations[i].name === locNameFull) {
            matchedLoc = settings.locations[i];
            break;
          }
        }
        if (matchedLoc) {
          type = matchedLoc.type;
          section = matchedLoc.section || "BRC-URN";
          closedSince = matchedLoc.closedSince || null;
          closedReason = matchedLoc.closedReason || "";
        } else if (locNameFull) {
          // This row exists in the sheet (e.g. a deleted location that was brought back via
          // Google Sheets' built-in Version History, which only restores the spreadsheet and
          // knows nothing about the app's settings) but has no matching entry in the location
          // directory. Queue it to be re-registered under the settings lock below, so it shows
          // the right type/section again and reappears in Admin Settings -> Locations instead
          // of silently vanishing there.
          if (locNameFull.indexOf("(SKAVACH)") !== -1) type = "Stations (SKAVACH)";
          else if (locNameFull.indexOf("(RIU)") !== -1) type = "RIU Locations";
          reconcileCandidates.push({ name: locNameFull, type: type, section: section });
        }
        var monthData = [];
        for (var c = 1; c < 13; c++) {
          var status = values[r][c];
          var note = notes[r][c] || "";
          var link = "", vswrLink = "", reportDetails = "", comments = "";
          if (note) {
            // Updated to handle both Maintenance Link and VSWR Link
            var mainMatch = note.match(/Maintenance Link:\s*(https?:\/\/[^\s]+)/) || note.match(/Link:\s*(https?:\/\/[^\s]+)/); // Fallback to old format
            if (mainMatch) link = mainMatch[1];
            var vswrMatch = note.match(/VSWR Link:\s*(https?:\/\/[^\s]+)/);
            if (vswrMatch) vswrLink = vswrMatch[1];
            var detailsSplit = note.split("Report Details:\n");
            var commentSplit = note.split("Comments:\n");
            if (detailsSplit.length > 1) {
              var afterDetails = detailsSplit[1];
              var endOfDetails = afterDetails.indexOf("\n\nComments:\n");
              if (endOfDetails !== -1) reportDetails = afterDetails.substring(0, endOfDetails).trim();
              else reportDetails = afterDetails.trim();
            }
            if (commentSplit.length > 1) {
              var extractedComments = commentSplit[1].trim();
              if (detailsSplit.length <= 1 && extractedComments.indexOf("Railway Staff:") !== -1) {
                  reportDetails = extractedComments; comments = "";
              } else comments = extractedComments;
            }
          }
          if (status === "Done") { stats.done++; stats.total++; }
          else if (status === "Review") { stats.review++; stats.total++; }
          else if (status === "Closed") { stats.closed++; }
          else { stats.pending++; stats.total++; }
          monthData.push({ month: months[c-1], colIndex: c + 1, status: status, link: link, vswrLink: vswrLink, reportDetails: reportDetails, comments: comments });
        }
        locationsData.push({ rowIndex: r + 6, name: locNameFull, type: type, section: section, closedSince: closedSince, closedReason: closedReason, months: monthData });
      }
    }
    var finalSettings = settings;
    if (reconcileCandidates.length > 0) {
      try {
        var locked = withSettingsLock(function(freshSettings) {
          reconcileCandidates.forEach(function(cand) {
            var exists = freshSettings.locations.some(function(l) { return l.name === cand.name; });
            if (!exists) {
              freshSettings.locations.push({ name: cand.name, type: cand.type, section: cand.section, closedSince: null, closedReason: "" });
            }
          });
        });
        finalSettings = locked.settings;
        writeLog("RECONCILE_LOCATIONS", "Re-registered location(s) found in the sheet but missing from settings (likely restored via Sheets Version History)");
      } catch (lockErr) {
        // Could not get the lock in time (heavy concurrent traffic) - leave settings as-is
        // for this request; the next poll will retry the reconciliation.
      }
    }
    return {
      success: true,
      locations: locationsData,
      stats: stats,
      userEmail: userEmail,
      isAdmin: isAdmin,
      settings: finalSettings,
      currentYear: parseInt(year)
    };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}
// ==========================================
// 4. ADMIN FUNCTIONS
// ==========================================
function addYearWebApp(year) {
  try {
    year = parseInt(year);
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.years.indexOf(year) !== -1) { error = "Year already exists."; return; }
      settings.years.push(year);
      settings.years.sort();
      if (!settings.visibleMonths) settings.visibleMonths = {};
      settings.visibleMonths[year] = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    });
    if (error) return { success: false, error: error };
    buildDashboardSheet(year, locked.settings.locations);
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function deleteYearWebApp(year) {
  try {
    year = parseInt(year);
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.years.length <= 1) { error = "Cannot delete the last remaining year."; return; }
      settings.years = settings.years.filter(function(y) { return y !== year; });
      if (settings.visibleMonths && settings.visibleMonths[year]) delete settings.visibleMonths[year];
    });
    if (error) return { success: false, error: error };
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function editYearWebApp(oldYear, newYear) {
  try {
    oldYear = parseInt(oldYear);
    newYear = parseInt(newYear);
    if (isNaN(newYear) || newYear < 2000 || newYear > 2100) return { success: false, error: "Invalid year format." };
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.years.indexOf(newYear) !== -1) { error = "Year already exists."; return; }
      var index = settings.years.indexOf(oldYear);
      if (index === -1) { error = "Original year not found."; return; }
      settings.years[index] = newYear;
      settings.years.sort();
      if (settings.visibleMonths) {
         settings.visibleMonths[newYear] = settings.visibleMonths[oldYear] || ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
         delete settings.visibleMonths[oldYear];
      }
    });
    if (error) return { success: false, error: error };
    var ss = getSafeSpreadsheet();
    var sheet = ss.getSheetByName("Dashboard_" + oldYear);
    if (sheet) {
      sheet.setName("Dashboard_" + newYear);
      var a1Val = sheet.getRange("A1").getValue();
      sheet.getRange("A1").setValue(a1Val.replace("(" + oldYear + ")", "(" + newYear + ")"));
    }
    try {
      var rootFolders = DriveApp.getFoldersByName("BRC-URN Maintenance Files");
      if (rootFolders.hasNext()) {
        var yearFolders = rootFolders.next().getFoldersByName(oldYear.toString());
        if (yearFolders.hasNext()) {
          yearFolders.next().setName(newYear.toString());
        }
      }
    } catch (e) {}
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function updateVisibleMonthsWebApp(year, monthsArray) {
  try {
    var locked = withSettingsLock(function(settings) {
      if (!settings.visibleMonths) settings.visibleMonths = {};
      settings.visibleMonths[year] = monthsArray;
    });
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function addSectionWebApp(sectionName) {
  try {
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.sections.indexOf(sectionName) !== -1) { error = "Section already exists."; return; }
      settings.sections.push(sectionName);
    });
    if (error) return { success: false, error: error };
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function deleteSectionWebApp(sectionName) {
  try {
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.sections.length <= 1) { error = "Cannot delete the last remaining section."; return; }
      settings.sections = settings.sections.filter(function(s) { return s !== sectionName; });
    });
    if (error) return { success: false, error: error };
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function editSectionWebApp(oldName, newName) {
  try {
    if (!newName || newName.trim() === "") return { success: false, error: "Section name cannot be empty." };
    newName = newName.trim();
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.sections.indexOf(newName) !== -1) { error = "Section already exists."; return; }
      var index = settings.sections.indexOf(oldName);
      if (index === -1) { error = "Original section not found."; return; }
      settings.sections[index] = newName;
      for (var i = 0; i < settings.locations.length; i++) {
        if (settings.locations[i].section === oldName) settings.locations[i].section = newName;
      }
      if (settings.staff) {
         for (var j = 0; j < settings.staff.length; j++) {
           if (settings.staff[j].assignedSections && settings.staff[j].assignedSections.indexOf(oldName) !== -1) {
             var sIdx = settings.staff[j].assignedSections.indexOf(oldName);
             settings.staff[j].assignedSections[sIdx] = newName;
           }
         }
      }
    });
    if (error) return { success: false, error: error };
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function addOemWebApp(oemName) {
  try {
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.oems.indexOf(oemName) !== -1) { error = "OEM already exists."; return; }
      settings.oems.push(oemName);
    });
    if (error) return { success: false, error: error };
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function deleteOemWebApp(oemName) {
  try {
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.oems.length <= 1) { error = "Cannot delete the last remaining OEM."; return; }
      settings.oems = settings.oems.filter(function(o) { return o !== oemName; });
    });
    if (error) return { success: false, error: error };
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function editOemWebApp(oldName, newName) {
  try {
    if (!newName || newName.trim() === "") return { success: false, error: "OEM name cannot be empty." };
    newName = newName.trim();
    var error = null;
    var locked = withSettingsLock(function(settings) {
      if (settings.oems.indexOf(newName) !== -1) { error = "OEM already exists."; return; }
      var index = settings.oems.indexOf(oldName);
      if (index === -1) { error = "Original OEM not found."; return; }
      settings.oems[index] = newName;
      if (settings.staff) {
         for (var j = 0; j < settings.staff.length; j++) {
           if (settings.staff[j].oem === oldName) settings.staff[j].oem = newName;
         }
      }
    });
    if (error) return { success: false, error: error };
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function addLocationWebApp(locName, locType, locSection) {
  try {
    var error = null;
    var locked = withSettingsLock(function(settings) {
      for (var i=0; i<settings.locations.length; i++) {
        if (settings.locations[i].name === locName) { error = "Location already exists."; return; }
      }
      settings.locations.push({ name: locName, type: locType, section: locSection || "BRC-URN", closedSince: null, closedReason: "" });
    });
    if (error) return { success: false, error: error };
    var settings = locked.settings;
    var ss = getSafeSpreadsheet();
    settings.years.forEach(function(y) {
      var sheet = ss.getSheetByName("Dashboard_" + y);
      if (sheet) {
        var newRow = [locName, "Pending", "Pending", "Pending", "Pending", "Pending", "Pending", "Pending", "Pending", "Pending", "Pending", "Pending", "Pending"];
        sheet.appendRow(newRow);
        var lastRow = sheet.getLastRow();
        var dataRange = sheet.getRange(lastRow, 1, 1, 13);
        dataRange.setHorizontalAlignment("center").setVerticalAlignment("middle").setBorder(true, true, true, true, true, true, "#e2e8f0", SpreadsheetApp.BorderStyle.SOLID);
        sheet.getRange(lastRow, 1).setHorizontalAlignment("left").setBackground("#ffffff").setFontWeight("bold");
        sheet.getRange(lastRow, 2, 1, 12).setBackground("#f1f5f9").setFontColor("#94a3b8");
      }
    });
    return { success: true, settings: settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function deleteLocationWebApp(locName) {
  try {
    var locked = withSettingsLock(function(settings) {
      settings.locations = settings.locations.filter(function(l) { return l.name !== locName; });
    });
    var settings = locked.settings;
    var ss = getSafeSpreadsheet();
    settings.years.forEach(function(y) {
      var sheet = ss.getSheetByName("Dashboard_" + y);
      if (sheet) {
        var values = sheet.getRange(6, 1, Math.max(1, sheet.getLastRow() - 5), 1).getValues();
        for (var i = 0; i < values.length; i++) {
          if (values[i][0] === locName) {
            sheet.deleteRow(i + 6);
            break;
          }
        }
      }
    });
    return { success: true, settings: settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
// Flags a location as "Closed at Site" from a given month/year onward. Upload is disabled for
// that month and every month after it (that cell is no longer actionable and drops out of the
// Pending/stats counts), while anything already uploaded earlier - including a report that was
// already uploaded for the effective month itself before this was flagged - is left untouched.
function closeLocationWebApp(locName, year, monthIndex, reason) {
  try {
    var settings = ensureSettings();
    var loc = null;
    for (var i = 0; i < settings.locations.length; i++) {
      if (settings.locations[i].name === locName) { loc = settings.locations[i]; break; }
    }
    if (!loc) return { success: false, error: "Location not found." };

    year = parseInt(year);
    monthIndex = parseInt(monthIndex);
    if (isNaN(year) || isNaN(monthIndex) || monthIndex < 0 || monthIndex > 11) {
      return { success: false, error: "Invalid effective month/year." };
    }

    var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    var ss = getSafeSpreadsheet();
    var lockedCells = 0, preservedCells = 0;

    settings.years.forEach(function(y) {
      if (y < year) return; // sheets entirely before the cutoff are left alone
      var sheet = ss.getSheetByName("Dashboard_" + y);
      if (!sheet) return;
      var lastRow = sheet.getLastRow();
      if (lastRow < 6) return;

      var names = sheet.getRange(6, 1, lastRow - 5, 1).getValues();
      var rowIdx = -1;
      for (var r = 0; r < names.length; r++) { if (names[r][0] === locName) { rowIdx = r + 6; break; } }
      if (rowIdx === -1) return;

      var startCol = (y === year) ? (monthIndex + 2) : 2; // column 2 = Jan
      for (var c = startCol; c <= 13; c++) {
        var cell = sheet.getRange(rowIdx, c);
        var currentValue = cell.getValue();
        var currentNote = cell.getNote() || "";
        // Preserve a month that already has a maintenance/VSWR report uploaded - never
        // overwrite real data, even for the cutoff month itself.
        if (currentValue === "Done" || currentValue === "Review" || currentNote.indexOf("Maintenance Link:") !== -1) {
          preservedCells++;
          continue;
        }
        cell.setValue("Closed");
        cell.setNote("Location closed at site" + (reason ? ": " + reason : "") + "\nEffective from: " + months[monthIndex] + " " + year);
        cell.setBackground("#e2e8f0").setFontColor("#94a3b8");
        lockedCells++;
      }
    });

    var locked = withSettingsLock(function(freshSettings) {
      var freshLoc = null;
      for (var i = 0; i < freshSettings.locations.length; i++) {
        if (freshSettings.locations[i].name === locName) { freshLoc = freshSettings.locations[i]; break; }
      }
      if (freshLoc) {
        freshLoc.closedSince = { year: year, monthIndex: monthIndex };
        freshLoc.closedReason = reason || "";
      }
    });

    writeLog("CLOSE_LOCATION", "Marked '" + locName + "' as Closed at Site from " + months[monthIndex] + " " + year +
      (reason ? (" — " + reason) : "") + " (" + lockedCells + " month(s) locked, " + preservedCells + " existing upload(s) preserved)");

    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
// Reverses closeLocationWebApp. Only cells still holding the auto-set "Closed" placeholder are
// reverted to Pending - any real uploads are never touched here either.
function reopenLocationWebApp(locName) {
  try {
    var settings = ensureSettings();
    var loc = null;
    for (var i = 0; i < settings.locations.length; i++) {
      if (settings.locations[i].name === locName) { loc = settings.locations[i]; break; }
    }
    if (!loc) return { success: false, error: "Location not found." };
    if (!loc.closedSince) return { success: false, error: "Location is not currently closed." };

    var cutoffYear = loc.closedSince.year;
    var cutoffMonth = loc.closedSince.monthIndex;
    var ss = getSafeSpreadsheet();

    settings.years.forEach(function(y) {
      if (y < cutoffYear) return;
      var sheet = ss.getSheetByName("Dashboard_" + y);
      if (!sheet) return;
      var lastRow = sheet.getLastRow();
      if (lastRow < 6) return;

      var names = sheet.getRange(6, 1, lastRow - 5, 1).getValues();
      var rowIdx = -1;
      for (var r = 0; r < names.length; r++) { if (names[r][0] === locName) { rowIdx = r + 6; break; } }
      if (rowIdx === -1) return;

      var startCol = (y === cutoffYear) ? (cutoffMonth + 2) : 2;
      for (var c = startCol; c <= 13; c++) {
        var cell = sheet.getRange(rowIdx, c);
        if (cell.getValue() === "Closed") {
          cell.clearNote();
          cell.setValue("Pending");
          cell.setBackground("#f1f5f9").setFontColor("#94a3b8");
        }
      }
    });

    var locked = withSettingsLock(function(freshSettings) {
      var freshLoc = null;
      for (var i = 0; i < freshSettings.locations.length; i++) {
        if (freshSettings.locations[i].name === locName) { freshLoc = freshSettings.locations[i]; break; }
      }
      if (freshLoc) {
        freshLoc.closedSince = null;
        freshLoc.closedReason = "";
      }
    });

    writeLog("REOPEN_LOCATION", "Reopened '" + locName + "' for maintenance tracking");
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function updateStaffWebApp(staffArray) {
  try {
    var locked = withSettingsLock(function(settings) {
      settings.staff = staffArray;
    });
    return { success: true, settings: locked.settings };
  } catch (e) { return { success: false, error: e.toString() }; }
}
// ==========================================
// 5. UPLOAD & REPORT MANAGEMENT
// ==========================================
function getOrCreateFolder(parentFolder, folderName) {
  var folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return parentFolder.createFolder(folderName);
}
// Updated to process dual uploads (Maintenance + VSWR)
function processUploadWebApp(mainBase64, mainName, vswrBase64, vswrName, reportDetails, comments, newStatus, row, col, oemEmails, locationName, year, logDetails) {
  try {
    var rootFolderName = "BRC-URN Maintenance Files";
    var rootFolders = DriveApp.getFoldersByName(rootFolderName);
    var rootFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder(rootFolderName);
    var yearFolder = getOrCreateFolder(rootFolder, year.toString());
    var safeLocationName = locationName.replace(/[\\/:*?"<>|]/g, "_"); 
    var locationFolder = getOrCreateFolder(yearFolder, safeLocationName);
    var sheet = getSafeSpreadsheet().getSheetByName("Dashboard_" + year);
    var cell = sheet.getRange(row, col);
    var existingNote = cell.getNote() || "";
    var noteText = "";
    var mainUrl = "";
    var vswrUrl = "";
    // Process Primary Maintenance File
    if (mainBase64 && mainName) {
      var splitBase = mainBase64.split(',');
      var type = splitBase[0].split(';')[0].replace('data:', '');
      var blob = Utilities.newBlob(Utilities.base64Decode(splitBase[1]), type, mainName);
      var file = locationFolder.createFile(blob);
      mainUrl = file.getUrl();
      noteText += "Maintenance File: " + mainName + "\nMaintenance Link: " + mainUrl + "\n";
    }
    // Process VSWR Document (Optional)
    if (vswrBase64 && vswrName) {
      var splitBaseV = vswrBase64.split(',');
      var typeV = splitBaseV[0].split(';')[0].replace('data:', '');
      var blobV = Utilities.newBlob(Utilities.base64Decode(splitBaseV[1]), typeV, vswrName);
      var fileV = locationFolder.createFile(blobV);
      vswrUrl = fileV.getUrl();
      noteText += "VSWR File: " + vswrName + "\nVSWR Link: " + vswrUrl + "\n";
    } else {
      // No new VSWR file in this submission - carry forward one that was already attached earlier
      var existingVswrFileMatch = existingNote.match(/VSWR File:\s*([^\n]+)/);
      var existingVswrLinkMatch = existingNote.match(/VSWR Link:\s*(https?:\/\/[^\s]+)/);
      if (existingVswrFileMatch && existingVswrLinkMatch) {
        vswrUrl = existingVswrLinkMatch[1];
        noteText += "VSWR File: " + existingVswrFileMatch[1].trim() + "\nVSWR Link: " + vswrUrl + "\n";
      }
    }
    if (reportDetails && reportDetails.trim() !== "") noteText += "\nReport Details:\n" + reportDetails;
    if (comments && comments.trim() !== "") noteText += "\n\nComments:\n" + comments;
    cell.setValue(newStatus);
    cell.setNote(noteText);
    writeLog("UPLOAD", logDetails || ("Uploaded file for " + locationName));
    if (oemEmails && oemEmails.length > 0 && locationName) {
      var subject = "Maintenance Report Uploaded: " + locationName;
      var body = "Hello,\n\nThis is a confirmation that the maintenance report for location " + locationName + " has been successfully submitted to the dashboard.\n\n" +
                 "Current Status: " + newStatus + "\n\nThank you.";
      for (var i = 0; i < oemEmails.length; i++) {
        if (oemEmails[i]) {
          try { MailApp.sendEmail(oemEmails[i], subject, body); } catch(e) {}
        }
      }
    }
    return { success: true, newStatus: newStatus, newLink: mainUrl, newVswrLink: vswrUrl, newReportDetails: reportDetails, newComments: comments };
  } catch (e) { return { success: false, error: e.toString() }; }
}
// Attach (or replace) only the VSWR document for a cell, without touching the
// maintenance file, status, report details or comments already stored there.
// Lets a VSWR be added standalone - either before a maintenance report exists
// for that month, or afterwards for a month that is already Done/Review.
function attachVswrWebApp(row, col, vswrBase64, vswrName, locationName, year, logDetails) {
  try {
    if (!vswrBase64 || !vswrName) return { success: false, error: "No VSWR file provided." };

    var rootFolderName = "BRC-URN Maintenance Files";
    var rootFolders = DriveApp.getFoldersByName(rootFolderName);
    var rootFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder(rootFolderName);
    var yearFolder = getOrCreateFolder(rootFolder, year.toString());
    var safeLocationName = locationName.replace(/[\\/:*?"<>|]/g, "_");
    var locationFolder = getOrCreateFolder(yearFolder, safeLocationName);

    var sheet = getSafeSpreadsheet().getSheetByName("Dashboard_" + year);
    var cell = sheet.getRange(row, col);
    var note = cell.getNote() || "";

    // If a VSWR file was already attached, trash it before replacing
    var oldVswrLinkMatch = note.match(/VSWR Link:\s*(https?:\/\/[^\s]+)/);
    if (oldVswrLinkMatch) {
      var idMatch = oldVswrLinkMatch[1].match(/[-\w]{25,}/);
      if (idMatch && idMatch[0]) {
        try { DriveApp.getFileById(idMatch[0]).setTrashed(true); } catch (e) {}
      }
    }
    // Strip any existing VSWR lines from the note before re-inserting
    note = note.replace(/VSWR File:[^\n]*\n?/, "").replace(/VSWR Link:[^\n]*\n?/, "");

    var splitBaseV = vswrBase64.split(',');
    var typeV = splitBaseV[0].split(';')[0].replace('data:', '');
    var blobV = Utilities.newBlob(Utilities.base64Decode(splitBaseV[1]), typeV, vswrName);
    var fileV = locationFolder.createFile(blobV);
    var vswrUrl = fileV.getUrl();
    var vswrLines = "VSWR File: " + vswrName + "\nVSWR Link: " + vswrUrl + "\n";

    if (note.indexOf("Maintenance Link:") !== -1) {
      // Keep VSWR lines grouped right after the Maintenance link
      note = note.replace(/(Maintenance Link:\s*https?:\/\/[^\s]+\n)/, "$1" + vswrLines);
    } else {
      note = vswrLines + note;
    }

    cell.setNote(note);
    writeLog("UPLOAD_VSWR", logDetails || ("Attached VSWR document for " + locationName));

    return { success: true, newVswrLink: vswrUrl };
  } catch (e) { return { success: false, error: e.toString() }; }
}
// Updated to trash ALL links found in the note
function removeReportWebApp(row, col, year, logDetails) {
  try {
    var sheet = getSafeSpreadsheet().getSheetByName("Dashboard_" + year);
    var cell = sheet.getRange(row, col);
    var note = cell.getNote();
    if (note) {
      var urlRegex = /https?:\/\/[^\s]+/g;
      var urls = note.match(urlRegex);
      if (urls) {
        for (var i = 0; i < urls.length; i++) {
          var idMatch = urls[i].match(/[-\w]{25,}/);
          if (idMatch && idMatch[0]) {
            try { DriveApp.getFileById(idMatch[0]).setTrashed(true); } catch (e) { }
          }
        }
      }
    }
    cell.clearNote();
    cell.setValue("Pending");
    writeLog("DELETE", logDetails || "Deleted report");
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function rejectReportWebApp(row, col, locationName, reason, emailsToNotify, year, logDetails) {
  try {
    var sheet = getSafeSpreadsheet().getSheetByName("Dashboard_" + year);
    var cell = sheet.getRange(row, col);
    var note = cell.getNote();
    if (note) {
      var urlRegex = /https?:\/\/[^\s]+/g;
      var urls = note.match(urlRegex);
      if (urls) {
        for (var i = 0; i < urls.length; i++) {
          var idMatch = urls[i].match(/[-\w]{25,}/);
          if (idMatch && idMatch[0]) {
            try { DriveApp.getFileById(idMatch[0]).setTrashed(true); } catch (e) { }
          }
        }
      }
    }
    cell.clearNote();
    cell.setValue("Pending");
    writeLog("REJECT", logDetails || ("Rejected report for " + locationName));
    if (emailsToNotify && emailsToNotify.length > 0) {
      var subject = "Action Required: Maintenance Report Rejected - " + locationName;
      var body = "Hello,\n\nThe maintenance report previously uploaded for location '" + locationName + "' has been REJECTED by the administrator.\n\n" +
                 "Reason for rejection:\n" + reason + "\n\nPlease address the issue and upload the corrected files via the dashboard as soon as possible.\n\nThank you.";
      for (var i = 0; i < emailsToNotify.length; i++) {
        if (emailsToNotify[i] && emailsToNotify[i].trim() !== "") {
          try { MailApp.sendEmail(emailsToNotify[i].trim(), subject, body); } catch(e) { }
        }
      }
    }
    return { success: true };
  } catch (e) { return { success: false, error: e.toString() }; }
}
function acceptReportWebApp(row, col, year, logDetails) {
  try {
    var sheet = getSafeSpreadsheet().getSheetByName("Dashboard_" + year);
    var cell = sheet.getRange(row, col);
    cell.setValue("Done");
    writeLog("ACCEPT", logDetails || "Accepted report");
    return { success: true };
  } catch (e) { 
    return { success: false, error: e.toString() }; 
  }
}
function sendOtpEmailWebApp(email, otp, staffName, locationName) {
  try {
    var subject = "OTP for Maintenance of " + locationName;
    var body = "Hello " + staffName + ",\n\nYour OTP for verifying your presence on the location " + locationName + " is: " + otp + "\n\n" +
               "Please enter this 6-digit code in the prompt to proceed.\n\nThank you.";
    MailApp.sendEmail(email, subject, body);
    return { success: true };
  } catch (e) { throw new Error(e.toString()); }
}
// ==========================================
// 6. UTILITIES (Sheet Builder)
// ==========================================
function buildDashboardSheet(year, locations) {
  var ss = getSafeSpreadsheet();
  var sheet = ss.getSheetByName("Dashboard_" + year);
  if (!sheet) sheet = ss.insertSheet("Dashboard_" + year);
  sheet.clear();
  sheet.setHiddenGridlines(true);
  sheet.getRange(1, 1, Math.max(70, locations.length + 10), 15).setBackground("#f8fafc");
  var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  sheet.getRange("A1").setValue("BRC Division Kavach Site maintenance (" + year + ")").setFontSize(18).setFontWeight("bold").setFontColor("#0f172a");
  sheet.getRange("A2").setValue("Backend Database for Web App").setFontSize(10).setFontColor("#64748b");
  var headerRange = sheet.getRange(5, 1, 1, 13);
  headerRange.setBackground("#1e293b").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  sheet.getRange("A5").setValue("Location Name").setHorizontalAlignment("left");
  for (var i = 0; i < months.length; i++) sheet.getRange(5, i + 2).setValue(months[i]);
  if (locations.length > 0) {
    var locRange = sheet.getRange(6, 1, locations.length, 1);
    var locValues = locations.map(function(loc) { return [loc.name] });
    locRange.setValues(locValues).setBackground("#ffffff").setFontWeight("bold").setBorder(true, true, true, true, true, true, "#e2e8f0", SpreadsheetApp.BorderStyle.SOLID);
    var dataRange = sheet.getRange(6, 2, locations.length, months.length);
    var pendingValues = [];
    for(var r=0; r<locations.length; r++) {
      var row = [];
      var cs = locations[r].closedSince;
      for(var c=0; c<months.length; c++) {
        var isClosedByNow = cs && (year > cs.year || (year === cs.year && c >= cs.monthIndex));
        row.push(isClosedByNow ? "Closed" : "Pending");
      }
      pendingValues.push(row);
    }
    dataRange.setValues(pendingValues).setHorizontalAlignment("center").setVerticalAlignment("middle").setBorder(true, true, true, true, true, true, "#e2e8f0", SpreadsheetApp.BorderStyle.SOLID);
    var rules = [];
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Done").setBackground("#dcfce7").setFontColor("#166534").setRanges([dataRange]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Review").setBackground("#fef3c7").setFontColor("#92400e").setRanges([dataRange]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Pending").setBackground("#f1f5f9").setFontColor("#94a3b8").setRanges([dataRange]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Closed").setBackground("#e2e8f0").setFontColor("#94a3b8").setRanges([dataRange]).build());
    sheet.setConditionalFormatRules(rules);
  }
  sheet.setFrozenRows(5);
  sheet.setFrozenColumns(1);
  sheet.setColumnWidth(1, 280);
  for (var i = 2; i <= 13; i++) sheet.setColumnWidth(i, 80);
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🛠️ Maintenance App')
      .addItem('1. Build Dashboard UI (Database)', 'setupBeautifulDashboard')
      .addItem('2. Launch Web Dashboard', 'launchWebDashboard')
      .addItem('3. Get Web App URL Instructions', 'showWebAppUrl')
      .addToUi();
}
function launchWebDashboard() {
  var scriptUrl = ScriptApp.getService().getUrl();
  if (scriptUrl) {
    var html = HtmlService.createHtmlOutput('<html><script>window.open("' + scriptUrl + '", "_blank"); google.script.host.close();</script><body><p style="font-family: sans-serif; text-align: center; margin-top: 20px;">Launching dashboard...</p></body></html>')
      .setWidth(250)
      .setHeight(80);
    SpreadsheetApp.getUi().showModalDialog(html, 'Opening Dashboard');
  } else {
    SpreadsheetApp.getUi().alert("URL not found.\n\nPlease ensure you have deployed this script as a Web App first.");
  }
}
function showWebAppUrl() {
  SpreadsheetApp.getUi().alert("To get your Modern Dashboard link:\n\n1. Go to 'Deploy' at the top right of Apps Script.\n2. Select 'New Deployment'.\n3. Choose 'Web app'.\n4. Set 'Execute as' to 'Me' and 'Access' to 'Anyone'.\n5. Copy the Web app URL!");
}
function setupBeautifulDashboard() {
  var settings = ensureSettings();
  var currentYear = new Date().getFullYear();
  buildDashboardSheet(currentYear, settings.locations);
}
