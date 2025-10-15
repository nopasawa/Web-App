
// =================================================================
//  ANNOUNCEMENT FUNCTIONS
// =================================================================
function saveOrUpdateAnnouncement(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }

  try {
    const {
      announcementData,
      editRowNumber
    } = payload;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(ANNOUNCEMENT_SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(ANNOUNCEMENT_SHEET_NAME);
      sheet.appendRow(["Timestamp", "Author", "Title", "Content"]);
    }

    if (editRowNumber) {
      sheet.getRange(editRowNumber, 1).setValue(new Date());
      sheet.getRange(editRowNumber, 3).setValue(announcementData.title);
      sheet.getRange(editRowNumber, 4).setValue(announcementData.content);
      return "แก้ไขข่าวประชาสัมพันธ์สำเร็จ!";
    } else {
      sheet.appendRow([new Date(), auth.username, announcementData.title, announcementData.content]);
      sendNewAnnouncementNotification(announcementData, auth.username);
      return "บันทึกข่าวประชาสัมพันธ์สำเร็จ!";
    }
  } catch (error) {
    Logger.log("Save/Update Announcement Error: " + error.toString());
    throw new Error("เกิดข้อผิดพลาดขณะบันทึกข้อมูล: " + error.message);
  }
}

function getAnnouncements(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }
  try {
    const sheetName = "Announcements";
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return [];
    }

    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return [];
    const headers = values.shift();
    const data = values.map((row, index) => {
      let rowObject = {
        rowNumber: index + 2
      };
      headers.forEach((header, i) => {
        let key = header.toString().trim();
        rowObject[key] = (key === 'Timestamp' && row[i] instanceof Date) ? row[i].toISOString() : row[i];
      });
      return rowObject;
    });
    return data;
  } catch (error) {
    Logger.log("GetAnnouncements Error: " + error.toString());
    throw new Error("ไม่สามารถดึงข้อมูลข่าวประชาสัมพันธ์ได้");
  }
}

function deleteAnnouncement(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }
  try {
    const {
      rowNumber
    } = payload;
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName("Announcements");
    sheet.deleteRow(rowNumber);
    return "ลบข้อมูลสำเร็จ!";
  } catch (error) {
    Logger.log("Delete Announcement Error: " + error.toString());
    throw new Error("เกิดข้อผิดพลาดขณะลบข้อมูล");
  }
}

function getAnnouncementsForUser(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }
  try {
    const sheetName = "Announcements";
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return [];
    }

    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return [];

    const headers = values.shift();
    const data = values.map((row, index) => {
      let rowObject = {
        rowNumber: index + 2
      };
      headers.forEach((header, i) => {
        let key = header.toString().trim();
        rowObject[key] = (key === 'Timestamp' && row[i] instanceof Date) ? row[i].toISOString() : row[i];
      });
      return rowObject;
    });
    return data;
  } catch (error) {
    Logger.log("GetAnnouncementsForUser Error: " + error.toString());
    throw new Error("ไม่สามารถดึงข้อมูลข่าวประชาสัมพันธ์ได้");
  }
}

function getLatestAnnouncement(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }
  const allAnnouncements = getAnnouncementsForUser(payload);
  if (allAnnouncements.length === 0) {
    return null;
  }
  allAnnouncements.sort((a, b) => new Date(b.Timestamp) - new Date(a.Timestamp));
  return allAnnouncements[0];
}
