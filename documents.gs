
// =================================================================
//  DOCUMENT FUNCTIONS
// =================================================================

function getDocuments(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(DOCUMENT_SHEET_NAME);
    if (!sheet) return [];
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return [];

    const headers = values.shift();
    return values.map((row, index) => {
      let docObject = {
        rowNumber: index + 2
      };
      headers.forEach((header, i) => {
        let key = header.toString().trim();
        docObject[key] = (key === 'Timestamp' && row[i] instanceof Date) ? row[i].toISOString() : row[i];
      });
      return docObject;
    });
  } catch (error) {
    Logger.log("getDocuments Error: " + error);
    throw new Error("ไม่สามารถดึงข้อมูลเอกสารได้");
  }
}

function uploadDocument(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }
  try {
    const {
      docData
    } = payload;
    const fileUrl = uploadFileToDrive(docData.base64Data, docData.fileName, FOLDER_ID);
    const fileId = fileUrl.split('id=')[1];

    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(DOCUMENT_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(DOCUMENT_SHEET_NAME);
      sheet.appendRow(["Timestamp", "Title", "Category", "FileID", "DownloadURL"]);
    }

    sheet.appendRow([
      new Date(),
      docData.title,
      docData.category,
      fileId,
      `https://drive.google.com/uc?export=download&id=${fileId}`
    ]);
    return `อัปโหลดเอกสาร "${docData.title}" สำเร็จ`;
  } catch (error) {
    Logger.log("uploadDocument Error: " + error);
    throw new Error("เกิดข้อผิดพลาดระหว่างอัปโหลดเอกสาร");
  }
}

function deleteDocument(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }
  try {
    const {
      rowNumber,
      fileID
    } = payload;
    if (fileID && fileID !== 'undefined') {
      DriveApp.getFileById(fileID).setTrashed(true);
    }

    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(DOCUMENT_SHEET_NAME);
    sheet.deleteRow(parseInt(rowNumber));

    return "ลบเอกสารสำเร็จ";
  } catch (error) {
    Logger.log("deleteDocument Error: " + error);
    throw new Error("เกิดข้อผิดพลาดขณะลบเอกสาร");
  }
}
