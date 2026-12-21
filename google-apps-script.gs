/**
 * Google Apps Script for Vanjari Samaj Seva Mandal, Jalna - Membership Form
 *
 * Setup:
 * 1. Open the spreadsheet:
 *    https://docs.google.com/spreadsheets/d/1VxqgVXfwxA-OPkuFU9UBAgyuIdkwFQaB-LB4F6zAPMI/edit
 * 2. Go to Extensions -> Apps Script.
 * 3. Paste this code into Code.gs and click Save.
 * 4. Click Deploy -> New deployment -> Select type: Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Copy the Web app URL and paste it into GOOGLE_SCRIPT_URL in membership-form.html.
 */

const SHEET_NAME = "Membership_Responses";

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = JSON.parse(e.postData.contents);

    const row = [
      new Date(),
      data.regNo || "",
      data.fullName || "",
      data.fatherHusbandName || "",
      data.dob || "",
      data.age || "",
      data.gender || "",
      data.bloodGroup || "",
      data.mobile || "",
      data.whatsapp || "",
      data.email || "",
      data.address || "",
      data.taluka || "",
      data.district || "",
      data.nativeVillage || "",
      data.education || "",
      data.occupation || "",
      data.workplace || "",
      data.familyMembersSummary || "",
      data.totalMembers || "",
      data.workingMembers || "",
      data.govtMembers || "",
      data.higherEduMembers || "",
      data.officerMembers || "",
      data.businessMembers || "",
      data.farmingMembers || "",
      data.profMembers || "",
      data.workedBefore || "",
      data.prevOrgName || "",
      data.contribution || "",
      data.emgName || "",
      data.emgRelation || "",
      data.emgMobile || ""
    ];

    sheet.appendRow(row);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
