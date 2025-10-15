
// =================================================================
//  EMAIL NOTIFICATION FUNCTIONS
// =================================================================

/**
 * ฟังก์ชันกลางสำหรับดึงอีเมลของผู้ใช้ทั้งหมด ยกเว้นผู้ดูแลระบบ
 * @returns {string[]} รายชื่ออีเมลของผู้ใช้
 */
function getAllUserEmails() {
  try {
    const userSheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
    const data = userSheet.getDataRange().getValues();
    const headers = data.shift();
    const emailIndex = headers.indexOf("email");
    const roleIndex = headers.indexOf("role");

    if (emailIndex === -1 || roleIndex === -1) {
      Logger.log("ไม่พบคอลัมน์ 'email' หรือ 'role' ในชีต users");
      return [];
    }

    const emails = data
      .filter(row => row[roleIndex] === 'user' && row[emailIndex]) // กรองเฉพาะ role 'user' และมีอีเมล
      .map(row => row[emailIndex]);

    return emails;
  } catch (e) {
    Logger.log("เกิดข้อผิดพลาดในการดึงอีเมลผู้ใช้: " + e.toString());
    return [];
  }
}

/**
 * ส่งอีเมลแจ้งเตือนเมื่อมีข่าวประชาสัมพันธ์ใหม่
 * @param {object} announcementData - ข้อมูลข่าว เช่น title, content
 * @param {string} authorUsername - ชื่อผู้เขียนข่าว
 */
function sendNewAnnouncementNotification(announcementData, authorUsername) {
  const recipients = getAllUserEmails();
  Logger.log("อีเมลผู้รับที่สคริปต์หาเจอ: " + JSON.stringify(recipients));
  if (recipients.length === 0) {
    Logger.log("ไม่มีผู้รับอีเมล, ยกเลิกการส่ง");
    return;
  }

  const subject = `📢 ข่าวประชาสัมพันธ์ใหม่: ${announcementData.title}`;
  const webAppUrl = getWebAppUrl() + "?page=user";

  // ตัดเนื้อหาบางส่วนมาแสดงในอีเมล (ป้องกันอีเมลยาวเกินไป)
  const contentSnippet = announcementData.content.replace(/<[^>]*>?/gm, '').substring(0, 250);

  const htmlBody = `
    <html>
      <body style="font-family: Arial, sans-serif; color: #333;">
        <h2>${announcementData.title}</h2>
        <p><strong>โดย:</strong> ${authorUsername}</p>
        <hr>
        <p>${contentSnippet}...</p>
        <p>
          <a href="${webAppUrl}" style="background-color: #4f46e5; color: white; padding: 10px 15px; text-decoration: none; border-radius: 5px;">
            อ่านข่าวฉบับเต็มและแสดงความคิดเห็น
          </a>
        </p>
        <p style="font-size: 0.8em; color: #777;">
          คุณได้รับอีเมลนี้เนื่องจากมีการประกาศข่าวใหม่ในระบบ
        </p>
      </body>
    </html>
  `;

  try {
    MailApp.sendEmail({
      bcc: recipients.join(','), // ใช้ bcc เพื่อไม่ให้ผู้รับเห็นอีเมลของคนอื่น
      subject: subject,
      htmlBody: htmlBody
    });
    Logger.log(`ส่งอีเมลแจ้งข่าวใหม่สำเร็จไปยังผู้ใช้ ${recipients.length} คน`);
  } catch (e) {
    Logger.log("เกิดข้อผิดพลาดในการส่งอีเมลแจ้งข่าวใหม่: " + e.toString());
  }
}

/**
 * ส่งอีเมลแจ้งเตือนเมื่อมีความคิดเห็นใหม่
 * @param {object} commentData - ข้อมูลความคิดเห็น
 * @param {object} announcementDetails - ข้อมูลของข่าวที่ถูกคอมเมนต์
 */
function sendNewCommentNotification(commentData, announcementDetails) {
  // หากผู้คอมเมนต์คือคนเดียวกับคนเขียนข่าว ไม่ต้องส่งแจ้งเตือน
  if (commentData.author === announcementDetails.Author) {
    return;
  }

  // ดึงอีเมลของผู้เขียนข่าว
  const userSheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
  const data = userSheet.getDataRange().getValues();
  const headers = data.shift();
  const usernameIndex = headers.indexOf("username");
  const emailIndex = headers.indexOf("email");

  const authorRow = data.find(row => row[usernameIndex] === announcementDetails.Author);
  if (!authorRow || !authorRow[emailIndex]) {
    Logger.log(`ไม่พบอีเมลสำหรับผู้เขียนข่าว: ${announcementDetails.Author}`);
    return;
  }

  const recipientEmail = authorRow[emailIndex];
  const subject = `💬 มีความคิดเห็นใหม่ในข่าวของคุณ: "${announcementDetails.Title}"`;
  const webAppUrl = getWebAppUrl() + "?page=user";

  const htmlBody = `
    <html>
      <body style="font-family: Arial, sans-serif; color: #333;">
        <h2>มีผู้แสดงความคิดเห็นในข่าวประชาสัมพันธ์ของคุณ</h2>
        <p><strong>ข่าวเรื่อง:</strong> ${announcementDetails.Title}</p>
        <hr>
        <div style="background-color: #f1f5f9; padding: 15px; border-radius: 5px;">
          <p><strong>${commentData.author}</strong> แสดงความคิดเห็นว่า:</p>
          <p><em>"${commentData.commentText}"</em></p>
        </div>
        <p>
          <a href="${webAppUrl}" style="background-color: #4f46e5; color: white; padding: 10px 15px; text-decoration: none; border-radius: 5px;">
            คลิกเพื่อดูความคิดเห็นทั้งหมด
          </a>
        </p>
      </body>
    </html>
  `;

  try {
    MailApp.sendEmail({
      to: recipientEmail,
      subject: subject,
      htmlBody: htmlBody
    });
    Logger.log(`ส่งอีเมลแจ้งเตือนความคิดเห็นใหม่ไปยัง ${recipientEmail} สำเร็จ`);
  } catch (e) {
    Logger.log("เกิดข้อผิดพลาดในการส่งอีเมลแจ้งเตือนความคิดเห็น: " + e.toString());
  }
}