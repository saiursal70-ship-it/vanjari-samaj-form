/**
 * Google Apps Script for Vanjari Samaj Seva Mandal, Jalna - Membership Form
 *
 * Setup:
 * 1. Open the spreadsheet:
 *    https://docs.google.com/spreadsheets/d/1VxqgVXfwxA-OPkuFU9UBAgyuIdkwFQaB-LB4F6zAPMI/edit
 * 2. Go to Extensions -> Apps Script.
 * 3. Paste this code into Code.gs and click Save.
 * 4. Click Deploy -> Manage deployments -> Edit -> Version: New version -> Deploy
 *    (or New deployment -> Web app -> Execute as: Me, Who has access: Anyone).
 *    Note: Grant Google Drive permission if prompted so photos can be saved.
 */

const SHEET_NAME = "Membership_Responses";
const PHOTO_FOLDER_NAME = "Vanjari Samaj Membership Photos";

function getOrCreatePhotoFolder() {
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

function savePhotoToDrive(base64Data, mimeType, fileName, applicantName) {
  const bytes = Utilities.base64Decode(base64Data);
  const safeName = (applicantName || "Member").replace(/[^\w\s-]/g, "").trim() || "Member";
  const finalName = safeName + "_" + (fileName || "photo.jpg");
  const blob = Utilities.newBlob(bytes, mimeType || "image/jpeg", finalName);
  const folder = getOrCreatePhotoFolder();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const fileId = file.getId();
  return {
    directUrl: "https://drive.google.com/uc?export=view&id=" + fileId,
    viewUrl: file.getUrl()
  };
}

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = JSON.parse(e.postData.contents);

    let photoFormula = "";
    let photoLink = "";
    if (data.passportPhotoBase64) {
      const saved = savePhotoToDrive(
        data.passportPhotoBase64,
        data.passportPhotoMimeType,
        data.passportPhotoName,
        data.fullName
      );
      photoFormula = '=IMAGE("' + saved.directUrl + '")';
      photoLink = saved.viewUrl;
    }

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
      data.emgMobile || "",
      photoFormula,
      photoLink
    ];

    sheet.appendRow(row);
    if (photoFormula) {
      sheet.setRowHeight(sheet.getLastRow(), 90);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
