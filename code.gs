// ฟังก์ชันหลักในการเปิดหน้าเว็บแอป
function doGet(e) {
    var template = HtmlService.createTemplateFromFile('Index');
    // ดึงอีเมลของผู้ใช้งานปัจจุบันที่เปิดเว็บมาใส่ในตัวแปรหน้าบ้าน
    template.userEmail = Session.getActiveUser().getEmail();

    return template.evaluate()
    .setTitle('ISO 9001 Universal Approval Workflow')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ฟังก์ชันดึงรายชื่อ Workflow ทั้งหมดเพื่อทำระบบ Live Search & Category Filter
function getWorkflowList() {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Workflow_Config");
    var data = sheet.getDataRange().getValues();
    var workflows = {};

    // กรองให้เหลือเฉพาะรายการที่ไม่ซ้ำ
    for (var i = 1; i < data.length; i++) {
        var id = data[i][0];
        var name = data[i][1];
        if (!workflows[id]) {
            workflows[id] = name;
        }
    }
    return workflows;
}

// ฟังก์ชันสร้างคำขอใหม่ (Submit Request)
function submitNewRequest(workflowId, fileBase64, fileName) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var txSheet = ss.getSheetByName("Approval_Transactions");
    var cfgSheet = ss.getSheetByName("Workflow_Config");
    var userEmail = Session.getActiveUser().getEmail();

    // 1. ตรวจสอบสิทธิ์องค์กรเบื้องต้น (เช่น ต้องลงท้ายด้วยโดเมนบริษัทของคุณ)
    // if (!userEmail.endsWith("@yourcompany.com")) return "Unauthorized Domain";

    // 2. จำลองการอัปโหลดไฟล์ไปที่ Google Drive (ในระบบจริงควรเก็บชั่วคราวและตั้งสิทธิ์แบบ Strict)
    var contentType = fileBase64.substring(5, fileBase64.indexOf(';'));
    var bytes = Utilities.base64Decode(fileBase64.substr(fileBase64.indexOf('base64,') + 7));
    var blob = Utilities.newBlob(bytes, contentType, fileName);
    var file = DriveApp.createFile(blob);
    var fileId = file.getId();

    // 3. ค้นหา Step แรกของ Workflow นี้จากตาราง Config
    var cfgData = cfgSheet.getDataRange().getValues();
    var firstGroup = "";
    for (var i = 1; i < cfgData.length; i++) {
        if (cfgData[i][0] == workflowId && cfgData[i][2] == 1) {
            firstGroup = cfgData[i][3];
            break;
        }
    }

    // 4. บันทึกลงตารางธุรกรรม
    var requestId = "REQ-" + Utilities.formatDate(new Date(), "GMT+7", "yyyyMMdd-HHmmss");
    txSheet.appendRow([requestId, userEmail, workflowId, 1, firstGroup, "Pending", fileId]);

    // 5. บันทึกประวัติลง System Log ตามมาตรฐาน ISO 9001 (แก้ไขไม่ได้)
    logToSystem(requestId, "SUBMIT_REQUEST", userEmail, "ส่งคำขออนุมัติเอกสารใหม่: " + fileName);

    return "Success! รหัสคำขอของคุณคือ: " + requestId;
}

// ฟังก์ชันประมวลผลการกดอนุมัติ (Approve Logic)
function processApproval(requestId, action, comments) {
    var lock = LockService.getScriptLock();
    try {
        lock.waitLock(10000); // จัดคิว Concurrency ล็อกตาราง Sheets 10 วินาทีป้องกันข้อมูลชนกัน

        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var txSheet = ss.getSheetByName("Approval_Transactions");
        var cfgSheet = ss.getSheetByName("Workflow_Config");
        var groupSheet = ss.getSheetByName("User_Groups");
        var userEmail = Session.getActiveUser().getEmail();

        var txData = txSheet.getDataRange().getValues();
        var rowIndex = -1;
        var currentTx = {};

        // ค้นหาคำขอในตาราง
        for (var i = 1; i < txData.length; i++) {
            if (txData[i][0] == requestId) {
                rowIndex = i + 1;
                currentTx = {
                    workflowId: txData[i][2],
                    currentStep: parseInt(txData[i][3]),
                    activeGroup: txData[i][4],
                    status: txData[i][5]
                };
                break;
            }
        }

        if (rowIndex == -1 || currentTx.status !== "Pending") return "คำขอนี้ไม่ได้อยู่ในสถานะรออนุมัติ";

        // ตรวจสอบว่าผู้ใช้งานปัจจุบัน อยู่ใน User Group ที่มีสิทธิ์อนุมัติหรือไม่
        var grpData = groupSheet.getDataRange().getValues();
        var isUserInGroup = false;
        for (var j = 1; j < grpData.length; j++) {
            if (grpData[j][0] == currentTx.activeGroup && grpData[j][2].toLowerCase() == userEmail.toLowerCase()) {
                isUserInGroup = true;
                break;
            }
        }

        if (!isUserInGroup) return "คุณไม่มีสิทธิ์อนุมัติเอกสารในขั้นตอนนี้";

        if (action === "REJECT") {
            txSheet.getRange(rowIndex, 6).setValue("Rejected");
            logToSystem(requestId, "REJECT_DOCUMENT", userEmail, comments);
            return "ปฏิเสธคำขอเรียบร้อยแล้ว";
        }

        // ถ้ากด APPROVE -> ค้นหา Step ถัดไปของ Workflow นี้
        var nextStep = currentTx.currentStep + 1;
        var cfgData = cfgSheet.getDataRange().getValues();
        var nextGroup = "";

        for (var k = 1; k < cfgData.length; k++) {
            if (cfgData[k][0] == currentTx.workflowId && cfgData[k][2] == nextStep) {
                nextGroup = cfgData[k][3];
                break;
            }
        }

        if (nextGroup !== "") {
            // มีสเต็ปถัดไป -> ปรับปรุงข้อมูลส่งต่อไปกลุ่มถัดไป
            txSheet.getRange(rowIndex, 4).setValue(nextStep);
            txSheet.getRange(rowIndex, 5).setValue(nextGroup);
            logToSystem(requestId, "APPROVE_STEP_" + currentTx.currentStep, userEmail, comments);
            return "อนุมัติขั้นที่ " + currentTx.currentStep + " เรียบร้อย ส่งต่อให้กลุ่ม " + nextGroup;
        } else {
            // ไม่มีสเต็ปถัดไปแล้ว -> จบกระบวนการ อนุมัติสมบูรณ์
            txSheet.getRange(rowIndex, 6).setValue("Approved");
            logToSystem(requestId, "FINAL_APPROVED", userEmail, comments + " (อนุมัติเสร็จสิ้นทุกขั้นตอน)");
            return "เอกสารผ่านการอนุมัติสมบูรณ์ครบทุกขั้นตอน!";
        }

    } finally {
        lock.releaseLock(); // คลายล็อกให้คิวถัดไปเข้ามาทำงานต่อ
    }
}

// ฟังก์ชันเก็บบันทึกประวัติ (Append-Only System Logs) เพื่อความโปร่งใสตามมาตรฐาน ISO
function logToSystem(requestId, action, performer, notes) {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("System_Logs");
    sheet.appendRow([new Date(), requestId, action, performer, notes]);
}
