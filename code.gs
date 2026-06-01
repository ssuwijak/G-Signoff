/**
 * Universal Approval System - Backend (Code.gs)
 * Architecture: High-Portability & Dynamic Storage Location
 */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Universal Approval System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * ดึงข้อมูลหรือสร้างโฟลเดอร์สำหรับเก็บไฟล์อัปโหลด (Artifacts)
 * โดยจะสร้างให้อยู่ใน Folder ระดับเดียวกันกับไฟล์ Google Sheets ตัวแม่ทันที
 */
function getOrCreateArtifactsFolder() {
  try {
    var ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
    var ssFile = DriveApp.getFileById(ssId);
    var parentFolders = ssFile.getParents();
    
    var rootFolder;
    if (parentFolders.hasNext()) {
      rootFolder = parentFolders.next();
    } else {
      rootFolder = DriveApp.getRootFolder();
    }
    
    var folderName = "Artifacts_Uploads";
    var subFolders = rootFolder.getFoldersByName(folderName);
    
    if (subFolders.hasNext()) {
      return subFolders.next().getId();
    } else {
      var newFolder = rootFolder.createFolder(folderName);
      return newFolder.getId();
    }
  } catch (e) {
    throw new Error("Failed to resolve Artifacts Folder: " + e.message);
  }
}

/**
 * อัปโหลดเอกสารเข้าโฟลเดอร์แบบจำกัดสิทธิ์ (Anti-Download Preview)
 */
function uploadArtifact(fileData, fileName) {
  try {
    var folderId = getOrCreateArtifactsFolder();
    var folder = DriveApp.getFolderById(folderId);
    
    var decoded = Utilities.base64Decode(fileData.split(",")[1]);
    var blob = Utilities.newBlob(decoded, "application/pdf", fileName);
    var file = folder.createFile(blob);
    
    // ความปลอดภัย: ปิดสิทธิ์การดาวน์โหลด/พิมพ์/ก๊อปปี้ สำหรับ Viewer
    file.setViewerHasCopyAccess(false);
    
    return {
      success: true,
      fileId: file.getId(),
      fileUrl: file.getUrl()
    };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

/**
 * ดึงข้อมูล KPI แบบง่ายเพื่อแสดงบน Dashboard
 */
function getKPIData() {
  // จำลองข้อมูลระบบ หรือผูกสูตรดึงจากตารางอนุมัติจริง
  return {
    pendingForYou: 4,
    myRequests: 12,
    avgHours: 2.5
  };
}

/**
 * ดึงรายชื่อแผนกที่มีสิทธิ์ในระบบอนุมัติ
 */
function getDepartments() {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Workflow_Settings");
    if (!sheet) return ["IT", "HR", "Procurement", "Finance"];
    
    var data = sheet.getDataRange().getValues();
    var depts = [];
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] && depts.indexOf(data[i][0]) === -1) {
        depts.push(data[i][0]);
      }
    }
    return depts.length > 0 ? depts : ["General"];
  } catch(e) {
    return ["General"];
  }
}