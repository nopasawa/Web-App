
// =================================================================
//  AUTHENTICATION FUNCTIONS
// =================================================================

/**
 * ตรวจสอบว่ามีผู้ใช้ที่มี role 'admin' อยู่ในระบบแล้วหรือไม่
 * @returns {boolean} true ถ้ามี admin แล้ว, false ถ้ายังไม่มี
 */
function checkForAdmin() {
  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
    const roles = sheet.getRange("D2:D").getValues().flat();
    return roles.includes('admin');
  } catch (e) {
    return false;
  }
}

/**
 * ลงทะเบียนผู้ใช้ใหม่
 * @param {object} userInfo - ข้อมูลผู้ใช้ { username, password, role }
 * @returns {string} ข้อความยืนยันการลงทะเบียนสำเร็จ
 */
function registerUser(userInfo) {
  try {
    // ป้องกันการสร้าง Admin ซ้ำ
    if (userInfo.role === 'admin' && checkForAdmin()) {
      throw new Error("มี Admin ในระบบแล้ว");
    }
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
    const userExists = sheet.getRange("A2:A").getValues().flat().some(user => user.toLowerCase() === userInfo.username.toLowerCase());

    if (userExists) {
      throw new Error("Username นี้มีผู้ใช้งานแล้ว");
    }

    const salt = Utilities.getUuid();
    const hashedPassword = hashPassword(userInfo.password, salt);
    // เพิ่มข้อมูลผู้ใช้ใหม่ลงในชีต 'users'
    sheet.appendRow([userInfo.username, hashedPassword, salt, userInfo.role, new Date(), '', '', '', '']);

    return "ลงทะเบียนสำเร็จ!";
  } catch (error) {
    Logger.log("Register Error: " + error.toString());
    throw new Error(error.message);
  }
}

/**
 * ตรวจสอบข้อมูลเพื่อเข้าสู่ระบบ
 * @param {object} credentials - ข้อมูลสำหรับล็อกอิน { username, password }
 * @returns {object} Object ที่มี token, role, และ URL ของ Web App
 */
function loginUser(credentials) {
  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();
    const usernameIndex = headers.indexOf("username");
    const passwordIndex = headers.indexOf("hashed_password");
    const saltIndex = headers.indexOf("salt");
    const roleIndex = headers.indexOf("role");

    const userRow = data.find(row => row[usernameIndex].toLowerCase() === credentials.username.toLowerCase());

    if (!userRow) {
      throw new Error("Username หรือ Password ไม่ถูกต้อง");
    }

    const storedHash = userRow[passwordIndex];
    const salt = userRow[saltIndex];
    const role = userRow[roleIndex];
    const inputHash = hashPassword(credentials.password, salt);

    if (inputHash !== storedHash) {
      throw new Error("Username หรือ Password ไม่ถูกต้อง");
    }

    // สร้าง Token และบันทึก Session
    const token = Utilities.getUuid();
    const userProperties = PropertiesService.getUserProperties();
    userProperties.setProperty(token, JSON.stringify({
      username: userRow[usernameIndex],
      role: role,
      expiry: Date.now() + (3600 * 1000) // Session หมดอายุใน 1 ชั่วโมง
    }));

    const webAppUrl = ScriptApp.getService().getUrl();
    return {
      token: token,
      role: role,
      url: webAppUrl
    };
  } catch (error) {
    Logger.log("Login Error: " + error.toString());
    throw new Error(error.message);
  }
}

/**
 * ตรวจสอบสิทธิ์การเข้าถึงจาก Token (แก้ไขแล้ว)
 * @param {object} payload - Object ที่มี token
 * @returns {object} สถานะการยืนยันตัวตน { isAuthenticated, username, role }
 */
function checkAuth(payload) {
  const token = payload.token;
  Logger.log("Checking auth with token: " + token);
  if (!token) {
    return { isAuthenticated: false };
  }
  const userProperties = PropertiesService.getUserProperties();
  const sessionData = userProperties.getProperty(token);
  Logger.log("Found session data: " + sessionData);
  if (!sessionData) {
    return { isAuthenticated: false };
  }

  const session = JSON.parse(sessionData);
  if (!session || typeof session !== 'object') {
    userProperties.deleteProperty(token);
    return { isAuthenticated: false };
  }

  // ตรวจสอบว่า Session หมดอายุหรือไม่
  if (Date.now() > session.expiry) {
    userProperties.deleteProperty(token);
    return { isAuthenticated: false };
  }

  return {
    isAuthenticated: true,
    username: session.username,
    role: session.role
  };
}

/**
 * ออกจากระบบและล้าง Session
 * @param {object} payload - Object ที่มี token
 * @returns {object} { success: true }
 */
function logoutUser(payload) {
  const token = payload.token;
  const userProperties = PropertiesService.getUserProperties();
  if (token) {
    // ล้าง Cache ของโปรไฟล์ที่อาจมีอยู่
    const sessionData = userProperties.getProperty(token);
    if (sessionData) {
      const session = JSON.parse(sessionData);
      const cache = CacheService.getUserCache();
      const cacheKey = 'profile_' + session.username;
      cache.remove(cacheKey);
    }
    // ลบ Session
    userProperties.deleteProperty(token);
  }

  return { success: true };
}

/**
 * เข้ารหัสรหัสผ่านด้วย SHA-256
 * @param {string} password - รหัสผ่าน
 * @param {string} salt - ค่า Salt
 * @returns {string} รหัสผ่านที่ถูกเข้ารหัสในรูปแบบ Base64
 */
function hashPassword(password, salt) {
  const saltedPassword = password + salt;
  const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, saltedPassword);
  return Utilities.base64Encode(hash);
}