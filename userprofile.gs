// =================================================================
//  USER PROFILE FUNCTIONS
// =================================================================
function getUserProfile(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) throw new Error("Unauthorized Access");

  const cache = CacheService.getUserCache();
  const cacheKey = 'profile_' + auth.username;
  const cachedProfile = cache.get(cacheKey);

  if (cachedProfile) {
    return JSON.parse(cachedProfile);
  }

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();
    const usernameIndex = headers.indexOf("username");
    const userRow = data.find(row => row[usernameIndex] === auth.username);

    if (!userRow) throw new Error("User not found.");

    const userProfile = {
      username: userRow[headers.indexOf("username")],
      fullName: userRow[headers.indexOf("fullName")],
      email: userRow[headers.indexOf("email")],
      phoneNumber: userRow[headers.indexOf("phoneNumber")],
      imageUrl: userRow[headers.indexOf("imageUrl")]
    };

    cache.put(cacheKey, JSON.stringify(userProfile), 21600); // Cache for 6 hours
    return userProfile;
  } catch (error) {
    Logger.log("GetUserProfile Error: " + error.toString());
    throw new Error("Could not retrieve user profile.");
  }
}

function updateUserProfile(payload) {
  const auth = checkAuth(payload); // แก้ไขจาก payload.token เป็น payload
  if (!auth.isAuthenticated) throw new Error("Unauthorized Access");

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
    const dataValues = sheet.getDataRange().getValues();
    const headers = dataValues.shift();
    const usernameIndex = headers.indexOf("username");
    const rowIndex = dataValues.findIndex(row => row[usernameIndex] === auth.username);

    if (rowIndex === -1) throw new Error("User not found.");

    const physicalRow = rowIndex + 2;
    const profileData = payload.profileData;

    let imageUrl = profileData.currentImageUrl;
    if (profileData.base64Data) {
      imageUrl = uploadFileToDrive(profileData.base64Data, profileData.fileName, FOLDER_ID);
    }

    const fullNameIndex = headers.indexOf("fullName");
    const emailIndex = headers.indexOf("email");
    const phoneIndex = headers.indexOf("phoneNumber");
    const imageUrlIndex = headers.indexOf("imageUrl");

    if (fullNameIndex > -1) sheet.getRange(physicalRow, fullNameIndex + 1).setValue(profileData.fullName);
    if (emailIndex > -1) sheet.getRange(physicalRow, emailIndex + 1).setValue(profileData.email);
    if (phoneIndex > -1) sheet.getRange(physicalRow, phoneIndex + 1).setValue(profileData.phoneNumber);
    if (imageUrlIndex > -1) sheet.getRange(physicalRow, imageUrlIndex + 1).setValue(imageUrl);

    const updatedProfileData = {
      fullName: profileData.fullName,
      email: profileData.email,
      phoneNumber: profileData.phoneNumber,
      imageUrl: imageUrl
    };

    const cache = CacheService.getUserCache();
    const cacheKey = 'profile_' + auth.username;
    cache.put(cacheKey, JSON.stringify(updatedProfileData), 21600); // Update cache

    return {
      message: "อัปเดตข้อมูลส่วนตัวสำเร็จ!",
      updatedProfile: updatedProfileData
    };
  } catch (error) {
    Logger.log("UpdateUserProfile Error: " + error.toString());
    throw new Error("Failed to update profile.");
  }
}
/**
 * ดึงข้อมูลโปรไฟล์ของผู้ใช้ทั้งหมดสำหรับทำเนียบบุคลากร
 */
function getAllUserProfiles(payload) {
  const auth = checkAuth(payload);
  if (!auth.isAuthenticated) {
    throw new Error("Unauthorized Access.");
  }

  try {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(USER_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();

    // ค้นหา Index ของคอลัมน์ที่ต้องการ (ป้องกันกรณีสลับคอลัมน์)
    const fullNameIndex = headers.indexOf("fullName");
    const emailIndex = headers.indexOf("email");
    const phoneIndex = headers.indexOf("phoneNumber");
    const imageUrlIndex = headers.indexOf("imageUrl");
    const positionIndex = headers.indexOf("position");
    const departmentIndex = headers.indexOf("department");

    const profiles = data.map(row => {
      // สร้าง Object ที่มีเฉพาะข้อมูลที่ต้องการเปิดเผยเท่านั้น
      return {
        fullName: row[fullNameIndex] || 'N/A',
        email: row[emailIndex] || '',
        phoneNumber: row[phoneIndex] || '',
        imageUrl: row[imageUrlIndex] || '',
        position: row[positionIndex] || '',
        department: row[departmentIndex] || ''
      };
    }).filter(profile => profile.fullName !== 'N/A'); // กรองคนท่ี่ยังไม่มีชื่อออก

    return profiles;
  } catch (error) {
    Logger.log("getAllUserProfiles Error: " + error.toString());
    throw new Error("ไม่สามารถดึงข้อมูลทำเนียบบุคลากรได้");
  }
}