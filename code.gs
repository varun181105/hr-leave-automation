// HR Leave Request Automation
// Author: Varun Kumar

function processLeaveRequests() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var requestSheet = ss.getSheetByName("Requests");
  var logSheet = ss.getSheetByName("Logs");
  var today = new Date();

  var lastRow = requestSheet.getLastRow();
  if (lastRow < 2) {
    Logger.log("No requests found.");
    return;
  }

  var data = requestSheet.getRange(2, 1, lastRow - 1, 7).getValues();

  for (var i = 0; i < data.length; i++) {
    var empName = data[i][0];
    var empEmail = data[i][1];
    var managerEmail = data[i][2];
    var leaveType = data[i][3];
    var fromDate = data[i][4];
    var toDate = data[i][5];
    var status = data[i][6];

    // Skip empty rows
    if (!empName || !empEmail) continue;

    // Send notification for Pending requests
    if (status === "Pending") {

      // Email to Manager
      var managerSubject = "Leave Request Pending: " + empName;
      var managerBody = "Dear Manager,\n\n" +
        empName + " has submitted a leave request.\n\n" +
        "Leave Type: " + leaveType + "\n" +
        "From: " + fromDate + "\n" +
        "To: " + toDate + "\n" +
        "Status: Pending\n\n" +
        "Please update the status in the HR Leave Tracker sheet.\n\n" +
        "Regards,\nHR Automation System";

      MailApp.sendEmail(managerEmail, managerSubject, managerBody);

      // Email to Employee — confirmation
      var empSubject = "Leave Request Received — " + leaveType;
      var empBody = "Dear " + empName + ",\n\n" +
        "Your leave request has been received and is pending approval.\n\n" +
        "Leave Type: " + leaveType + "\n" +
        "From: " + fromDate + "\n" +
        "To: " + toDate + "\n" +
        "Current Status: Pending\n\n" +
        "You will be notified once your request is reviewed.\n\n" +
        "Regards,\nHR Automation System";

      MailApp.sendEmail(empEmail, empSubject, empBody);

      // Log it
      logSheet.appendRow([today, empName, "Pending notification sent", leaveType + " | " + fromDate + " to " + toDate]);
      Logger.log("Pending notification sent: " + empName);
    }

    // Notify employee when Approved
    if (status === "Approved") {
      var approvedSubject = "Leave Approved — " + leaveType;
      var approvedBody = "Dear " + empName + ",\n\n" +
        "Your leave request has been APPROVED.\n\n" +
        "Leave Type: " + leaveType + "\n" +
        "From: " + fromDate + "\n" +
        "To: " + toDate + "\n\n" +
        "Regards,\nHR Automation System";

      MailApp.sendEmail(empEmail, approvedSubject, approvedBody);
      logSheet.appendRow([today, empName, "Approved — email sent", leaveType]);
      Logger.log("Approval email sent: " + empName);
    }

    // Notify employee when Rejected
    if (status === "Rejected") {
      var rejectedSubject = "Leave Request Rejected — " + leaveType;
      var rejectedBody = "Dear " + empName + ",\n\n" +
        "We regret to inform you that your leave request has been REJECTED.\n\n" +
        "Leave Type: " + leaveType + "\n" +
        "From: " + fromDate + "\n" +
        "To: " + toDate + "\n\n" +
        "Please contact your manager for more details.\n\n" +
        "Regards,\nHR Automation System";

      MailApp.sendEmail(empEmail, rejectedSubject, rejectedBody);
      logSheet.appendRow([today, empName, "Rejected — email sent", leaveType]);
      Logger.log("Rejection email sent: " + empName);
    }
  }

  // Update Dashboard
  updateHRDashboard();
}

function updateHRDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var requestSheet = ss.getSheetByName("Requests");
  var dashSheet = ss.getSheetByName("Dashboard");

  var lastRow = requestSheet.getLastRow();
  var pending = 0, approved = 0, rejected = 0;

  if (lastRow >= 2) {
    var data = requestSheet.getRange(2, 7, lastRow - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] === "Pending") pending++;
      else if (data[i][0] === "Approved") approved++;
      else if (data[i][0] === "Rejected") rejected++;
    }
  }

  dashSheet.clearContents();
  dashSheet.getRange("A1").setValue("HR Leave Tracker — Dashboard");
  dashSheet.getRange("A3").setValue("Last Updated");
  dashSheet.getRange("B3").setValue(new Date());
  dashSheet.getRange("A5").setValue("Status");
  dashSheet.getRange("B5").setValue("Count");
  dashSheet.getRange("A6").setValue("Pending");
  dashSheet.getRange("B6").setValue(pending);
  dashSheet.getRange("A7").setValue("Approved");
  dashSheet.getRange("B7").setValue(approved);
  dashSheet.getRange("A8").setValue("Rejected");
  dashSheet.getRange("B8").setValue(rejected);
  dashSheet.getRange("A9").setValue("Total Requests");
  dashSheet.getRange("B9").setValue(pending + approved + rejected);

  Logger.log("HR Dashboard updated.");
}

function setHRTrigger() {
  ScriptApp.newTrigger("processLeaveRequests")
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();
  Logger.log("HR daily trigger set.");
}
