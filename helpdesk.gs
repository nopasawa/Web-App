
// =================================================================
//  HELPDESK / TICKETING FUNCTIONS
// =================================================================

const TICKET_SHEET_NAME = "Tickets";
const TICKET_LOGS_SHEET_NAME = "TicketLogs";

/**
 * ฟังก์ชันสำหรับ User ในการส่งใบแจ้งซ่อมใหม่
 */
function submitTicket(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }

  try {
    const { ticketData } = payload;
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TICKET_SHEET_NAME);

    let imageUrl = ""; 
    if (ticketData.base64Data && ticketData.fileName) {
      imageUrl = uploadFileToDrive(ticketData.base64Data, ticketData.fileName, FOLDER_ID);
    }

    const timestamp = new Date();
    const ticketId = `TICKET-${timestamp.getTime()}`;

    sheet.appendRow([
      ticketId, timestamp, auth.username, ticketData.title, ticketData.description,
      ticketData.category, "ใหม่", "", "", imageUrl
    ]);

    // Log การสร้าง Ticket ใหม่
    const logSheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TICKET_LOGS_SHEET_NAME);
    logSheet.appendRow([timestamp, ticketId, auth.username, "สร้างใบแจ้งซ่อมใหม่"]);

    return { success: true, message: `สร้างใบแจ้งซ่อมรหัส ${ticketId} สำเร็จ!` };
  } catch (error) {
    Logger.log("Submit Ticket Error: " + error.toString());
    throw new Error("เกิดข้อผิดพลาดในการส่งใบแจ้งซ่อม");
  }
}

/**
 * ดึงรายการแจ้งซ่อมสำหรับ User (แสดงเฉพาะของตัวเอง)
 */
function getTicketsForUser(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TICKET_SHEET_NAME);
    const values = sheet.getDataRange().getValues();
    const headers = values.shift();
    const submittedByIndex = headers.indexOf("SubmittedBy");

    const userTickets = values
      .filter(row => row[submittedByIndex] === auth.username)
      .map(row => {
        let ticketObject = {};
        headers.forEach((header, i) => {
          ticketObject[header] = row[i] instanceof Date ? row[i].toISOString() : row[i];
        });
        return ticketObject;
      });

    return userTickets.reverse(); 
  } catch (error) {
    Logger.log("Get User Tickets Error: " + error.toString());
    throw new Error("ไม่สามารถดึงข้อมูลใบแจ้งซ่อมได้");
  }
}

/**
 * ดึงรายการแจ้งซ่อมทั้งหมดสำหรับ Admin
 */
function getTicketsForAdmin(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TICKET_SHEET_NAME);
    const values = sheet.getDataRange().getValues();
    const headers = values.shift();

    const allTickets = values.map((row, index) => {
      let ticketObject = { rowNumber: index + 2 }; 
      headers.forEach((header, i) => {
        ticketObject[header] = row[i] instanceof Date ? row[i].toISOString() : row[i];
      });
      return ticketObject;
    });

    return allTickets.reverse();
  } catch (error) {
    Logger.log("Get Admin Tickets Error: " + error.toString());
    throw new Error("ไม่สามารถดึงข้อมูลใบแจ้งซ่อมได้");
  }
}

/**
 * ฟังก์ชันสำหรับ Admin ในการอัปเดตสถานะใบแจ้งซ่อม (เวอร์ชันใหม่พร้อมระบบ Log)
 */
function updateTicketStatus(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }

  try {
    const { ticketUpdateData } = payload;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const ticketSheet = ss.getSheetByName(TICKET_SHEET_NAME);
    const logSheet = ss.getSheetByName(TICKET_LOGS_SHEET_NAME);
    const headers = ticketSheet.getRange(1, 1, 1, ticketSheet.getLastColumn()).getValues()[0];
    
    // --- 1. อ่านข้อมูลเก่าจากชีตก่อนทำการอัปเดต ---
    const oldDataRow = ticketSheet.getRange(ticketUpdateData.rowNumber, 1, 1, ticketSheet.getLastColumn()).getValues()[0];
    const oldStatus = oldDataRow[headers.indexOf("Status")];
    const oldAssignedTo = oldDataRow[headers.indexOf("AssignedTo")];

    const timestamp = new Date();
    let logActions = [];

    // --- 2. เปรียบเทียบข้อมูลเก่ากับใหม่ และสร้าง Log ---
    if (oldStatus !== ticketUpdateData.newStatus) {
      logActions.push(`เปลี่ยนสถานะจาก '${oldStatus}' เป็น '${ticketUpdateData.newStatus}'`);
    }
    if (oldAssignedTo !== ticketUpdateData.assignedTo) {
      logActions.push(`มอบหมายให้ '${ticketUpdateData.assignedTo}'`);
    }
    if (ticketUpdateData.notes) {
      logActions.push(`เพิ่มหมายเหตุ: "${ticketUpdateData.notes}"`);
    }

    // ถ้าไม่มีการเปลี่ยนแปลง ไม่ต้องทำอะไร
    if (logActions.length === 0) {
      return { success: true, message: "ไม่มีข้อมูลที่เปลี่ยนแปลง" };
    }

    // --- 3. บันทึก Log ลงในชีต TicketLogs ---
    logActions.forEach(action => {
      logSheet.appendRow([timestamp, ticketUpdateData.ticketId, auth.username, action]);
    });
    
    // --- 4. อัปเดตข้อมูลจริงในชีต Tickets ---
    const statusIndex = headers.indexOf("Status") + 1;
    const assignedToIndex = headers.indexOf("AssignedTo") + 1;
    const notesIndex = headers.indexOf("ResolutionNotes") + 1;

    ticketSheet.getRange(ticketUpdateData.rowNumber, statusIndex).setValue(ticketUpdateData.newStatus);
    ticketSheet.getRange(ticketUpdateData.rowNumber, assignedToIndex).setValue(ticketUpdateData.assignedTo);
    // บันทึกหมายเหตุทับของเก่าไปเลย หรือจะสร้างระบบหมายเหตุแยกก็ได้ ในที่นี้คือทับของเก่า
    ticketSheet.getRange(ticketUpdateData.rowNumber, notesIndex).setValue(ticketUpdateData.notes);

    return { success: true, message: `อัปเดตสถานะ Ticket ID: ${ticketUpdateData.ticketId} สำเร็จ` };
  } catch (error) {
    Logger.log("Update Ticket Error: " + error.toString());
    throw new Error("เกิดข้อผิดพลาดในการอัปเดตสถานะ");
  }
}


/**
 * ฟังก์ชันใหม่สำหรับดึง Timeline ของ Ticket
 */
function getTicketTimeline(payload) {
    const auth = checkAuth(payload);
    if (!auth.isAuthenticated || auth.role !== 'admin') {
        throw new Error("Unauthorized Access.");
    }

    try {
        const { ticketId } = payload;
        const logSheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(TICKET_LOGS_SHEET_NAME);
        const values = logSheet.getDataRange().getValues();
        const headers = values.shift();
        const ticketIdIndex = headers.indexOf("TicketID");

        const timeline = values
            .filter(row => row[ticketIdIndex] === ticketId)
            .map(row => {
                let logObject = {};
                headers.forEach((header, i) => {
                    logObject[header] = row[i] instanceof Date ? row[i].toISOString() : row[i];
                });
                return logObject;
            });
        
        return timeline; // เรียงจากเก่าไปใหม่
    } catch (error) {
        Logger.log("Get Timeline Error: " + error.toString());
        throw new Error("ไม่สามารถดึงข้อมูล Timeline ได้");
    }
}
/**
 * ฟังก์ชันใหม่สำหรับ User ดึง Timeline เฉพาะของ Ticket ตัวเอง
 */
function getTicketTimelineForUser(payload) {
    const auth = checkAuth(payload);
    if (!auth.isAuthenticated) {
        throw new Error("Unauthorized Access.");
    }

    try {
        const { ticketId } = payload;
        const ss = SpreadsheetApp.openById(SHEET_ID);

        // --- Security Check: ตรวจสอบว่า ticket นี้เป็นของผู้ใช้จริงหรือไม่ ---
        const ticketSheet = ss.getSheetByName(TICKET_SHEET_NAME);
        const ticketValues = ticketSheet.getDataRange().getValues();
        const ticketHeaders = ticketValues.shift();
        const ticketIdIndex_ticket = ticketHeaders.indexOf("TicketID");
        const submittedByIndex_ticket = ticketHeaders.indexOf("SubmittedBy");

        const ticketOwnerRow = ticketValues.find(row => row[ticketIdIndex_ticket] === ticketId);

        if (!ticketOwnerRow || ticketOwnerRow[submittedByIndex_ticket] !== auth.username) {
            throw new Error("Permission Denied: You can only view your own tickets.");
        }
        // --- End Security Check ---

        const logSheet = ss.getSheetByName(TICKET_LOGS_SHEET_NAME);
        const logValues = logSheet.getDataRange().getValues();
        const logHeaders = logValues.shift();
        const ticketIdIndex_log = logHeaders.indexOf("TicketID");

        const timeline = logValues
            .filter(row => row[ticketIdIndex_log] === ticketId)
            .map(row => {
                let logObject = {};
                logHeaders.forEach((header, i) => {
                    logObject[header] = row[i] instanceof Date ? row[i].toISOString() : row[i];
                });
                return logObject;
            });

        return timeline;
    } catch (error) {
        Logger.log("Get User Timeline Error: " + error.toString());
        throw new Error("ไม่สามารถดึงข้อมูล Timeline ได้: " + error.message);
    }
}