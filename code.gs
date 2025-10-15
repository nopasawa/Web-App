
// --- Global Constants ---
const SHEET_ID = "1WoaWxh76wLhQnfSABoeGf_9PWmVj5XkkKToIX7-V8tE";
const FOLDER_ID = "1S6_rBDjvK1Iecfmp-azuoX90AzhO8YCo";
const DATA_SHEET_NAME = "Sheet1";
const USER_SHEET_NAME = "users";
const ANNOUNCEMENT_SHEET_NAME = "Announcements";
const COMMENT_SHEET_NAME = "Comments";
const DOCUMENT_SHEET_NAME = "Documents";
const CALENDAR_ID = "1f1115c7ac3da80fd1a075ef3b82135db128e3f70ae646ec7efabd6629d4fc83@group.calendar.google.com";

// =================================================================
//  WEB APP ENTRY POINT
// =================================================================

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function doGet(e) {
  if (e.parameter.page === 'admin') {
    return HtmlService.createHtmlOutputFromFile('admin').setTitle('Admin Dashboard').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (e.parameter.page === 'user') {
    return HtmlService.createHtmlOutputFromFile('user').setTitle('User Dashboard').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('login').setTitle('Login').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}