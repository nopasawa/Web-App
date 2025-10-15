// =================================================================
//  KNOWLEDGE BASE FUNCTIONS
// =================================================================

const KB_SHEET_NAME = "KnowledgeBase";

/**
 * สร้างบทความใหม่ (สำหรับ Admin)
 */
function createKbArticle(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }

  try {
    const { articleData } = payload;
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(KB_SHEET_NAME);
    const timestamp = new Date();
    const articleId = `KB-${timestamp.getTime()}`;

    sheet.appendRow([
      articleId,
      articleData.title,
      articleData.category,
      articleData.content,
      auth.username,
      timestamp,
      timestamp
    ]);
    return { success: true, message: `สร้างบทความ "${articleData.title}" สำเร็จ!` };
  } catch (e) {
    Logger.log("createKbArticle Error: " + e.toString());
    throw new Error("เกิดข้อผิดพลาดในการสร้างบทความ");
  }
}

/**
 * ดึงบทความทั้งหมด (สำหรับทุกคน)
 */
function getKbArticles(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }
  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(KB_SHEET_NAME);
    if (!sheet) return [];

    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return [];

    const headers = values.shift();
    const articles = values.map((row, index) => {
      let articleObject = { rowNumber: index + 2 };
      headers.forEach((header, i) => {
        let key = header.toString().trim();
        if ((key === 'CreatedAt' || key === 'LastUpdatedAt') && row[i] instanceof Date) {
          articleObject[key] = row[i].toISOString();
        } else {
          articleObject[key] = row[i];
        }
      });
      return articleObject;
    });
    
    return articles.sort((a, b) => new Date(b.CreatedAt) - new Date(a.CreatedAt));
  } catch (e) {
    Logger.log("getKbArticles Error: " + e.toString());
    throw new Error("ไม่สามารถดึงข้อมูลบทความได้");
  }
}

/**
 * ลบบทความ (สำหรับ Admin)
 */
function deleteKbArticle(payload) {
    const auth = checkAuth(payload);
    if (!auth.isAuthenticated || auth.role !== 'admin') {
        throw new Error("Unauthorized Access: Admins only.");
    }
    try {
        const { rowNumber } = payload;
        const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(KB_SHEET_NAME);
        sheet.deleteRow(parseInt(rowNumber));
        return { success: true, message: "ลบบทความสำเร็จ" };
    } catch (e) {
        Logger.log("deleteKbArticle Error: " + e.toString());
        throw new Error("เกิดข้อผิดพลาดขณะลบบทความ");
    }
}