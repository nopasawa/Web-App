
// =================================================================
//  CALENDAR FUNCTIONS
// =================================================================

function createCalendarEvent(payload) {
  const auth = checkAuth(payload);

  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }
  try {
    const {
      eventData
    } = payload;
    if (CALENDAR_ID === "YOUR_CALENDAR_ID_GOES_HERE" || !CALENDAR_ID) {
      throw new Error("ยังไม่ได้ตั้งค่า Calendar ID ในไฟล์ code.gs");
    }

    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    calendar.createEvent(
      eventData.title,
      new Date(eventData.startTime),
      new Date(eventData.endTime), {
        location: eventData.location,
        description: eventData.description
      }
    );
    return `สร้างกิจกรรม "${eventData.title}" สำเร็จ`;
  } catch (error) {
    Logger.log("createCalendarEvent Error: " + error);
    throw new Error("เกิดข้อผิดพลาดขณะสร้างกิจกรรม: " + error.message);
  }
}

function getCalendarEmbedUrl() {
  const calendarId = CALENDAR_ID;
  const encodedCalendarId = encodeURIComponent(calendarId);
  return `https://calendar.google.com/calendar/embed?src=${encodedCalendarId}&ctz=Asia%2FBangkok`;
}
