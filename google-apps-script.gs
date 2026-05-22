/**
 * POST Request handler for Sibu Hospital Influenza Vaccination Booking 2026.
 * Enforces a strict 110-booking limit per specific date and time slot.
 * Prevents duplicate NRIC bookings.
 * Supports "getSlots" action to return remaining slot statistics.
 */
function doPost(e) {
  // Use LockService to prevent concurrent writes from exceeding limits simultaneously
  var lock = LockService.getScriptLock();
  lock.tryLock(10000); // Wait up to 10 seconds for other write processes to finish

  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    
    // Parse the incoming data from the HTML form
    var data = JSON.parse(e.postData.contents);
    
    // --- ACTION 1: Return slot stats for dashboard ---
    if (data.action === "getSlots") {
      var rows = sheet.getDataRange().getValues();
      var slotCounts = {};
      var totalBookingsCount = 0;
      
      // Loop over data rows (skip Row 1 headers)
      for (var i = 1; i < rows.length; i++) {
        var rowConsent = rows[i][5]; // Column F (Consent)
        var rowDate = rows[i][6];    // Column G (Date)
        var rowTime = rows[i][7];    // Column H (Time)
        
        if (rowConsent === "Agree" && rowDate && rowTime) {
          totalBookingsCount++;
          var key = rowDate + "_" + rowTime;
          slotCounts[key] = (slotCounts[key] || 0) + 1;
        }
      }
      
      return ContentService.createTextOutput(JSON.stringify({
        "status": "success",
        "slotCounts": slotCounts,
        "totalBookings": totalBookingsCount
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // --- ACTION 2: Process a new submission (Original booking process) ---
    var name = data.name;
    var nric = data.nric;
    var position = data.position;
    var dept = data.department;
    var consent = data.consent;
    var date = data.date;
    var time = data.time;
    var timestamp = new Date();

    // --- VALIDATION 1: Check for duplicate NRIC ---
    var rows = sheet.getDataRange().getValues();
    var nricExists = false;
    
    for (var i = 1; i < rows.length; i++) {
      var rowNRIC = rows[i][2]; // Column C (NRIC)
      if (rowNRIC === nric) {
        nricExists = true;
        break;
      }
    }
    
    // Reject if NRIC already exists in database
    if (nricExists) {
      return ContentService.createTextOutput(JSON.stringify({
        "status": "error", 
        "message": "Nombor Kad Pengenalan (NRIC) ini telah mendaftar sebelum ini. Satu NRIC hanya boleh mendaftar sekali. Hubungi admin jika ada pertanyaan."
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // --- VALIDATION 2: Check slot capacity (only if user agreed to vaccinate) ---
    if (consent === "Agree") {
      var currentBookings = 0;
      
      for (var i = 1; i < rows.length; i++) {
        var rowDate = rows[i][6];    // Column G (Date)
        var rowTime = rows[i][7];    // Column H (Time)
        var rowConsent = rows[i][5]; // Column F (Consent)
        
        // Count how many people have already booked this specific date and time
        if (rowDate === date && rowTime === time && rowConsent === "Agree") {
          currentBookings++;
        }
      }
      
      // Enforce the strict limit of 110 bookings per slot
      if (currentBookings >= 110) {
        return ContentService.createTextOutput(JSON.stringify({
          "status": "error", 
          "message": "Maaf, slot masa (" + time + ") pada " + date + " telah penuh. Sila pilih slot masa yang lain."
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }

    // --- SAVE to Google Sheet ---
    sheet.appendRow([timestamp, name, nric, position, dept, consent, date, time]);
    
    // Return success response to frontend HTML app
    return ContentService.createTextOutput(JSON.stringify({
      "status": "success"
    })).setMimeType(ContentService.MimeType.JSON);

  } catch(err) {
    // Handle unexpected system errors gracefully
    return ContentService.createTextOutput(JSON.stringify({
      "status": "error", 
      "message": "System Error: " + err.message
    })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    // Always release the lock so the next request in queue can be processed
    lock.releaseLock();
  }
}
