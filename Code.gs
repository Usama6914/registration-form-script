/**
 * Registration form backend.
 * Serves the form page and stores each submission in the spreadsheet
 * that holds this project.
 */

var SHEET_NAME = 'Registrations';

var HEADERS = ['Timestamp', 'Name', 'Email', 'Phone', 'Course', 'Status'];

/**
 * Serves the registration form page.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Form')
    .setTitle('Registration Form')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Saves one registration and returns a message for the page.
 * @param {Object} data Values sent from the form.
 * @return {string} A message to show the user.
 */
function saveRegistration(data) {
  var name = String((data && data.name) || '').trim();
  var email = String((data && data.email) || '').trim();
  var phone = String((data && data.phone) || '').trim();
  var course = String((data && data.course) || '').trim();

  if (!name || !email) {
    return 'Please fill in your name and email address.';
  }

  var sheet = getSheet_();
  var row = sheet.getLastRow() + 1;

  // Phone numbers keep their leading zero as text.
  sheet.getRange(row, 1, 1, HEADERS.length).setNumberFormat('@');
  sheet.getRange(row, 1, 1, HEADERS.length).setValues([[
    new Date(),
    name,
    email,
    phone,
    course,
    'New'
  ]]);

  return 'Thank you, ' + name + '. Your registration was saved.';
}

/**
 * Returns the registrations sheet, creating it with its headers when missing.
 */
function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}
