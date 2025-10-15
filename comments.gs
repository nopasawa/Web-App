
// =================================================================
//  COMMENT FUNCTIONS
// =================================================================
function saveComment(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }
  try {
    const {
      announcementRowNumber,
      commentText
    } = payload;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(COMMENT_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(COMMENT_SHEET_NAME);
      sheet.appendRow(["Timestamp", "Author", "AnnouncementRowNumber", "Comment"]);
    }
    
    // --- ✅ บันทึกข้อมูลคอมเมนต์ลงชีต ---
    sheet.appendRow([
      new Date(),
      auth.username,
      announcementRowNumber,
      commentText
    ]);

    // --- ✅ ส่วนที่เพิ่มเข้ามาสำหรับส่งอีเมล ---
    try {
      // 1. ดึงข้อมูลของข่าวที่ถูกคอมเมนต์
      const announcementSheet = ss.getSheetByName(ANNOUNCEMENT_SHEET_NAME);
      const announcementHeaders = announcementSheet.getRange(1, 1, 1, announcementSheet.getLastColumn()).getValues()[0];
      const announcementData = announcementSheet.getRange(parseInt(announcementRowNumber), 1, 1, announcementSheet.getLastColumn()).getValues()[0];
      
      let announcementDetails = {};
      announcementHeaders.forEach((header, i) => {
        announcementDetails[header] = announcementData[i];
      });

      // 2. เตรียมข้อมูลสำหรับส่งอีเมล
      const commentData = {
        author: auth.username,
        commentText: commentText
      };

      // 3. เรียกฟังก์ชันส่งอีเมล
      sendNewCommentNotification(commentData, announcementDetails);

    } catch (e) {
        Logger.log("ไม่สามารถส่งอีเมลแจ้งเตือนคอมเมนต์ได้: " + e.toString());
    }
    // --- ✅ จบส่วนที่เพิ่มเข้ามา ---

    return "แสดงความคิดเห็นสำเร็จ";
  } catch (error) {
    throw new Error("เกิดข้อผิดพลาดขณะบันทึกความคิดเห็น");
  }
}

function getComments(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }
  try {
    const {
      announcementRowNumber
    } = payload;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(COMMENT_SHEET_NAME);
    if (!sheet) {
      return [];
    }
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return [];

    const headers = values.shift();
    const announcementRowIndex = headers.indexOf("AnnouncementRowNumber");

    const filteredRows = values.filter(row => row[announcementRowIndex] == announcementRowNumber);
    const comments = filteredRows.map(row => {
      let rowObject = {};
      headers.forEach((header, i) => {
        let key = header.toString().trim();
        rowObject[key] = (key === 'Timestamp' && row[i] instanceof Date) ? row[i].toISOString() : row[i];
      });
      return rowObject;
    });
    return comments;
  } catch (error) {
    throw new Error("ไม่สามารถดึงความคิดเห็นได้");
  }
}
