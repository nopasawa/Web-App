
// =================================================================
//  UTILITY FUNCTIONS
// =================================================================

function uploadFileToDrive(base64Data, fileName, folderId) {
  try {
    const splitData = base64Data.split(',');
    if (splitData.length < 2) throw new Error("Invalid Base64 data format");
    const contentType = splitData[0].split(';')[0].replace('data:', '');
    const bytes = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(bytes, contentType, fileName);
    const folder = DriveApp.getFolderById(folderId);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return `https://drive.google.com/thumbnail?id=${file.getId()}`;
  } catch (error) {
    Logger.log("Upload Error: " + error.toString());
    return null;
  }
}

function uploadImage(payload) {
  const {
    base64Data,
    fileName
  } = payload;
  const imageUrl = uploadFileToDrive(base64Data, fileName, FOLDER_ID);
  if (!imageUrl) {
    throw new Error('ไม่สามารถอัปโหลดไฟล์ได้');
  }
  return {
    url: imageUrl
  };
}