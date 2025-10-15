// =================================================================
//  DASHBOARD SUMMARY FUNCTIONS
// =================================================================

function getDashboardSummary(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated || auth.role !== 'admin') {
    throw new Error("Unauthorized Access: Admins only.");
  }

  try {
    // --- Get Latest Announcement ---
    const allAnnouncements = getAnnouncementsForUser(payload);
    allAnnouncements.sort((a, b) => new Date(b.Timestamp) - new Date(a.Timestamp));
    const latestAnnouncement = allAnnouncements.length > 0 ? allAnnouncements[0] : null;

    // --- Get Document Count ---
    const documents = getDocuments(payload);
    const documentCount = documents.length;

    // --- Get Upcoming Event ---
    let upcomingEvent = null;
    if (CALENDAR_ID !== "YOUR_CALENDAR_ID_GOES_HERE" && CALENDAR_ID) {
      const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
      if (calendar) {
        const events = calendar.getEvents(new Date(), new Date(Date.now() + 90 * 24 * 60 * 60 * 1000));
        if (events.length > 0) {
          const nextEvent = events[0];
          upcomingEvent = {
            title: nextEvent.getTitle(),
            startTime: nextEvent.getStartTime().toISOString(),
            location: nextEvent.getLocation()
          };
        }
      }
    }

    // --- Get Latest Helpdesk Ticket (from all tickets) ---
    const allTickets = getTicketsForAdmin(payload);
    allTickets.sort((a, b) => new Date(b.Timestamp) - new Date(a.Timestamp));
    const latestTicket = allTickets.length > 0 ? allTickets[0] : null;

    // --- Get Latest Knowledge Base Article ---
    const kbArticles = getKbArticles(payload);
    kbArticles.sort((a, b) => new Date(b.LastUpdatedAt) - new Date(a.LastUpdatedAt));
    const latestKbArticle = kbArticles.length > 0 ? kbArticles[0] : null;

    return {
      latestAnnouncement: latestAnnouncement,
      documentCount: documentCount,
      upcomingEvent: upcomingEvent,
      latestTicket: latestTicket,
      latestKbArticle: latestKbArticle
    };
  } catch (error) {
    Logger.log("getDashboardSummary Error: " + error.toString());
    throw new Error("ไม่สามารถดึงข้อมูลสรุปได้");
  }
}


function getUserDashboardSummary(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }

  try {
    // --- Get Latest Announcement ---
    const allAnnouncements = getAnnouncementsForUser(payload);
    allAnnouncements.sort((a, b) => new Date(b.Timestamp) - new Date(a.Timestamp));
    const latestAnnouncement = allAnnouncements.length > 0 ? allAnnouncements[0] : null;
    
    // --- Get Latest Document ---
    const documents = getDocuments(payload);
    documents.sort((a, b) => new Date(b.Timestamp) - new Date(a.Timestamp));
    const latestDocument = documents.length > 0 ? documents[0] : null;

    // --- Get Upcoming Event ---
    let upcomingEvent = null;
    if (CALENDAR_ID !== "YOUR_CALENDAR_ID_GOES_HERE" && CALENDAR_ID) {
      const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
      if (calendar) {
        const events = calendar.getEvents(new Date(), new Date(Date.now() + 90 * 24 * 60 * 60 * 1000));
        if (events.length > 0) {
          const nextEvent = events[0];
          upcomingEvent = {
            title: nextEvent.getTitle(),
            startTime: nextEvent.getStartTime().toISOString(),
            location: nextEvent.getLocation()
          };
        }
      }
    }

    // --- Get Latest Helpdesk Ticket Update for the user ---
    const userTickets = getTicketsForUser(payload);
    userTickets.sort((a, b) => new Date(b.Timestamp) - new Date(a.Timestamp));
    const latestTicket = userTickets.length > 0 ? userTickets[0] : null;

    // --- Get Latest Knowledge Base Article ---
    const kbArticles = getKbArticles(payload);
    kbArticles.sort((a, b) => new Date(b.LastUpdatedAt) - new Date(a.LastUpdatedAt));
    const latestKbArticle = kbArticles.length > 0 ? kbArticles[0] : null;

    return {
      latestAnnouncement: latestAnnouncement,
      latestDocument: latestDocument,
      upcomingEvent: upcomingEvent,
      latestTicket: latestTicket,
      latestKbArticle: latestKbArticle
    };
  } catch (error) {
    Logger.log("getUserDashboardSummary Error: " + error.toString());
    throw new Error("ไม่สามารถดึงข้อมูลสรุปได้");
  }
}