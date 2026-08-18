/************************************************************
 * STUDENT PLACE SUBMISSION - BACKEND (Google Apps Script)
 *
 * HOW TO INSTALL:
 * 1. Go to https://sheets.new  and create a Google Sheet
 *    (name it, e.g. "Place Submissions")
 * 2. In the Sheet menu: Extensions > Apps Script
 * 3. Delete any sample code, paste this whole file, and save
 * 4. Change OWNER_EMAIL below to YOUR email address
 * 5. Deploy > New deployment > Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 *    - Click Deploy, then click through the Google warning
 *      (Advanced > Go to project) and allow permissions
 * 6. Copy the web app URL (it ends with /exec) and paste it
 *    into index.html in place of YOUR_WEB_APP_URL
 ************************************************************/

var OWNER_EMAIL = "YOUR_EMAIL@gmail.com";   // <-- CHANGE THIS
var PHOTO_FOLDER_NAME = "Student Place Photos";

function doPost(e) {
  var body = JSON.parse(e.postData.contents);

  var name = String(body.name || "").trim();
  var strand = String(body.strand || "");
  var place = String(body.place || "").trim();
  var photoBase64 = String(body.photoBase64 || "");
  var photoName = String(body.photoName || "photo.jpg");

  // If the student pasted an image link instead of uploading,
  // the link is used directly.
  var photoUrl = String(body.photoLink || "");

  if (photoBase64 !== "") {
    try {
      var bytes = Utilities.base64Decode(photoBase64);
      var imgBlob = Utilities.newBlob(bytes, "image/jpeg", photoName);
      var folder = getOrCreateFolder(PHOTO_FOLDER_NAME);
      var file = folder.createFile(imgBlob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrl = file.getUrl();
    } catch (err) {
      photoUrl = "Photo upload failed: " + err.message;
    }
  }

  // Save to the Google Sheet
  var sheet = SpreadsheetApp.getActiveSpreadsheet();
  var table = sheet.getSheetByName("Submissions");
  if (!table) {
    table = sheet.insertSheet("Submissions");
  }
  if (table.getLastRow() === 0) {
    table.appendRow(["Timestamp", "Student name", "Strand", "Place", "Photo link"]);
  }
  table.appendRow([new Date(), name, strand, place, photoUrl]);

  // Email the owner
  try {
    MailApp.sendEmail({
      to: OWNER_EMAIL,
      subject: "New place submission from " + name,
      body: "Student name: " + name +
            "\nStrand: " + strand +
            "\nPlace: " + place +
            "\nPhoto: " + (photoUrl || "none") +
            "\nSubmitted: " + new Date().toString() +
            "\n\nOpen the sheet to see all submissions."
    });
  } catch (err) {
    // A failed email must not block the submission itself
  }

  return ContentService
    .createTextOutput(JSON.stringify({ result: "success" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateFolder(name) {
  var folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(name);
}
