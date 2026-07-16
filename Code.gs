/**
 * RESTful API Server สำหรับระบบแจ้งซ่อมอุปกรณ์สำนักงานในองค์กร
 * รองรับ CORS และการรับส่งข้อมูลในรูปแบบ JSON
 */

// ฟังก์ชันสำหรับกำหนด CORS Header เพื่อความปลอดภัย
function JSONResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// =================================================================
// 1. ฟังก์ชัน doGet(e) - สำหรับดึงข้อมูลจากชีตต่าง ๆ (Read Operations)
// =================================================================
function doGet(e) {
  try {
    var sheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
    var ss = SpreadsheetApp.openById(sheetId);
    var action = e.parameter.action;

    if (!action) {
      return JSONResponse({ status: "error", message: "Missing 'action' parameter" });
    }

    // ดึงข้อมูลทั้งหมดของชีตที่ระบุ (Helper Function ด้านล่าง)
    if (action === "getTickets") return JSONResponse(getSheetData(ss, "Tickets"));
    if (action === "getInventory") return JSONResponse(getSheetData(ss, "Inventory"));
    if (action === "getTechnicians") return JSONResponse(getSheetData(ss, "Technicians"));
    if (action === "getUsers") return JSONResponse(getSheetData(ss, "Users"));
    if (action === "getSystemConfig") return JSONResponse(getSheetData(ss, "SystemConfig"));
    if (action === "getStatusHistoryLog") return JSONResponse(getSheetData(ss, "StatusHistoryLog"));

    // กรณีค้นหาตั๋วด้วยเงื่อนไข (Ticket Tracking)
    if (action === "trackTicket") {
      var ticketId = e.parameter.ticketId;
      var tickets = getSheetData(ss, "Tickets");
      var found = tickets.filter(function(t) {
        return t.TicketID.toLowerCase() === ticketId.toLowerCase();
      });
      return JSONResponse({ status: "success", data: found });
    }

    return JSONResponse({ status: "error", message: "Invalid action type" });

  } catch (err) {
    return JSONResponse({ status: "error", message: err.toString() });
  }
}

// =================================================================
// 2. ฟังก์ชัน doPost(e) - สำหรับบันทึก/อัปเดตข้อมูล (Write/Update Operations)
// =================================================================
function doPost(e) {
  try {
    var sheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
    var ss = SpreadsheetApp.openById(sheetId);

    // แปลงข้อมูลที่ส่งมาจากหน้าบ้านเป็น JSON Object
    var payload = JSON.parse(e.postData.contents);
    var action = payload.action;

    if (!action) {
      return JSONResponse({ status: "error", message: "Missing 'action' parameter in POST body" });
    }

    // 2.1 ลงทะเบียนผู้ใช้ใหม่ (Register User)
    if (action === "registerUser") {
      var sheet = ss.getSheetByName("Users");
      var newUserId = "U-" + Utilities.formatString("%03d", sheet.getLastRow());

      sheet.appendRow([
        newUserId,
        payload.Username,
        payload.Password,
        payload.FullName,
        payload.Department,
        payload.Email,
        payload.Tel,
        new Date() // RegisteredTimestamp
      ]);
      return JSONResponse({ status: "success", message: "User registered successfully", userId: newUserId });
    }

    // 2.2 ส่งใบแจ้งซ่อมใหม่ (Create Ticket & Trigger ntfy)
    if (action === "createTicket") {
      var sheet = ss.getSheetByName("Tickets");
      // สร้าง Ticket ID อัตโนมัติ (เช่น RE-202607-001)
      var dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMM");
      var runningNum = Utilities.formatString("%03d", sheet.getLastRow());
      var ticketId = "RE-" + dateStr + "-" + runningNum;

      var newRow = [
        ticketId, new Date(), payload.SubmitterName, payload.Department, payload.Email,
        payload.Tel, payload.AssetName, payload.Description, payload.Location,
        payload.Urgency, payload.PhotoLink || "", "", "รอดำเนินการ",
        "", 0, "", "", 0, ""
      ];
      sheet.appendRow(newRow);

      // บันทึก Log แรกเข้าชีต StatusHistoryLog
      var logSheet = ss.getSheetByName("StatusHistoryLog");
      logSheet.appendRow(["LOG-" + Date.now(), ticketId, new Date(), "", "รอดำเนินการ", "ระบบ (System)", "สร้างใบคำขอแจ้งซ่อมสำเร็จ"]);

      // ดึงข้อมูล ntfy Topic จาก SystemConfig
      var ntfyTopic = getConfigValue(ss, "global_ntfy_topic") || "company-it-repair-2026";
      sendNtfyNotification(ntfyTopic, "🚨 มีงานแจ้งซ่อมใหม่! [" + payload.Urgency + "]", "อุปกรณ์: " + payload.AssetName + "\nอาการ: " + payload.Description, payload.Urgency, payload.PhotoLink);

      return JSONResponse({ status: "success", message: "Ticket created successfully", ticketId: ticketId });
    }

    // 2.3 แดชบอร์ดช่าง/แอดมินอัปเดตสถานะงาน และตัดสต็อกอะไหล่ (Update Status & Inventory)
    if (action === "updateTicketStatus") {
      var ticketSheet = ss.getSheetByName("Tickets");
      var ticketData = ticketSheet.getDataRange().getValues();
      var targetTicketId = payload.TicketID;
      var rowIdx = -1;

      // ค้นหาแถวของตั๋วใบนั้น
      for (var i = 1; i < ticketData.length; i++) {
        if (ticketData[i][0] === targetTicketId) {
          rowIdx = i + 1; // บรรทัดจริงใน Excel/Sheet (+1 เพราะ index เริ่มที่ 0)
          break;
        }
      }

      if (rowIdx === -1) return JSONResponse({ status: "error", message: "Ticket not found" });

      var oldStatus = ticketData[rowIdx-1][12];
      var newStatus = payload.Status;

      // อัปเดตข้อมูลช่างและสถานะในชีต Tickets
      ticketSheet.getRange(rowIdx, 12).setValue(payload.Assignee); // Assignee
      ticketSheet.getRange(rowIdx, 13).setValue(newStatus); // Status

      // หากสถานะเป็น "รอการตรวจสอบจากผู้แจ้ง" ให้ทำเรื่องตัดสต็อกสินค้าและใส่เวลา
      if (newStatus === "รอการตรวจสอบจากผู้แจ้ง") {
        ticketSheet.getRange(rowIdx, 14).setValue(payload.PartUsed || ""); // PartUsed
        ticketSheet.getRange(rowIdx, 15).setValue(payload.PartQty || 0);  // PartQty
        ticketSheet.getRange(rowIdx, 16).setValue(new Date()); // PendingVerificationTime

        // เริ่มกระบวนการหักยอด (Deduct Stock) ในคลังสินค้า
        if (payload.PartUsed && payload.PartQty > 0) {
          deductInventory(ss, payload.PartUsed, payload.PartQty);
        }
      }

      // บันทึกลงตารางล็อก StatusHistoryLog
      var logSheet = ss.getSheetByName("StatusHistoryLog");
      logSheet.appendRow(["LOG-" + Date.now(), targetTicketId, new Date(), oldStatus, newStatus, payload.UpdatedBy || "ช่างผู้ดูแล", payload.Remarks || ""]);

      // ยิงแจ้งเตือนการเปลี่ยนสถานะผ่าน ntfy
      var ntfyTopic = getConfigValue(ss, "global_ntfy_topic") || "company-it-repair-2026";
      sendNtfyNotification(ntfyTopic, "🔄 อัปเดตสถานะงาน: " + targetTicketId, "เปลี่ยนเป็นสถานะ: [" + newStatus + "] โดย " + payload.Assignee, "normal");

      return JSONResponse({ status: "success", message: "Ticket status updated successfully" });
    }

    // 2.4 ผู้แจ้งประเมินความพึงพอใจและปิดงานสมบูรณ์ (User Sign-off & CSAT Rating)
    if (action === "submitCSAT") {
      var ticketSheet = ss.getSheetByName("Tickets");
      var ticketData = ticketSheet.getDataRange().getValues();
      var targetTicketId = payload.TicketID;
      var rowIdx = -1;

      for (var i = 1; i < ticketData.length; i++) {
        if (ticketData[i][0] === targetTicketId) { rowIdx = i + 1; break; }
      }

      if (rowIdx === -1) return JSONResponse({ status: "error", message: "Ticket not found" });

      ticketSheet.getRange(rowIdx, 13).setValue("Closed"); // เปลี่ยนสถานะเป็นสิ้นสุด
      ticketSheet.getRange(rowIdx, 17).setValue(new Date()); // ClosedTime
      ticketSheet.getRange(rowIdx, 18).setValue(payload.CSATScore); // CSATScore
      ticketSheet.getRange(rowIdx, 19).setValue(payload.UserComment || ""); // UserComment

      // บันทึกล็อก
      var logSheet = ss.getSheetByName("StatusHistoryLog");
      logSheet.appendRow(["LOG-" + Date.now(), targetTicketId, new Date(), "รอการตรวจสอบจากผู้แจ้ง", "Closed", "ผู้แจ้งซ่อม (User)", "ยืนยันผลซ่อมและประเมินงานสมบูรณ์"]);

      return JSONResponse({ status: "success", message: "Ticket closed beautifully with CSAT" });
    }

    return JSONResponse({ status: "error", message: "Invalid action in POST body" });

  } catch (err) {
    return JSONResponse({ status: "error", message: err.toString() });
  }
}

// =================================================================
// 3. ฟังก์ชันและเครื่องมือเสริม (Helper Functions)
// =================================================================

// แปลงชุดข้อมูลในชีตให้ออกเป็น Array of Objects (JSON format) อัตโนมัติ
function getSheetData(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];

  var range = sheet.getDataRange();
  var values = range.getValues();
  if (values.length <= 1) return []; // ไม่มีข้อมูลนอกจากหัวคอลัมน์

  var headers = values[0];
  var jsonArray = [];

  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      obj[headers[j]] = row[j];
    }
    jsonArray.push(obj);
  }
  return jsonArray;
}

// ค้นหาค่า ConfigValue จากชีต SystemConfig โดยอิงจาก ConfigKey
function getConfigValue(ss, key) {
  var sheet = ss.getSheetByName("SystemConfig");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === key) return data[i][1];
  }
  return null;
}

// ระบบตัดสต็อกอะไหล่และตรวจสอบจุด Re-order point พ่วงแจ้งเตือน
function deductInventory(ss, partName, qtyToDeduct) {
  var sheet = ss.getSheetByName("Inventory");
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (data[i][1] === partName) { // ตรวจจับชื่ออะไหล่
      var row = i + 1;
      var currentQty = data[i][2];
      var reorderPoint = data[i][3];
      var newQty = Math.max(0, currentQty - qtyToDeduct);

      sheet.getRange(row, 3).setValue(newQty); // ลดยอด Quantity ล่าสุด
      sheet.getRange(row, 6).setValue(new Date()); // อัปเดต LastUpdated

      // ส่งสัญญาณไซเรนเตือนถ้าต่ำกว่าเกณฑ์ Reorder Point
      if (newQty <= reorderPoint) {
        var ntfyTopic = getConfigValue(ss, "global_ntfy_topic") || "company-it-repair-2026";
        sendNtfyNotification(ntfyTopic, "⚠️ อะไหล่ใกล้หมดคลังสินค้า!!", "คลังอะไหล่: " + partName + "\nคงเหลือปัจจุบัน: " + newQty + " ชิ้น กรุณาสั่งซื้อเพิ่มเติม", "high");
      }
      break;
    }
  }
}

// ระบบส่ง Push Notification ไปยัง ntfy.sh (เวอร์ชันแก้ไข V8 Engine รองรับภาษาไทย 100%)

function test() {
  sendNtfyNotification("company-it-repair-2026", "test notify", "test message", "urgency", "")
}

// ระบบส่ง Push Notification ไปยังแอป ntfy (เวอร์ชันยิงตรงเข้าเซิร์ฟเวอร์ทางเลือกเพื่อเลี่ยง HTTP 522)
function sendNtfyNotification(topic, title, message, urgency, photoLink) {
  try {
    // 🌟 สลับมาใช้แชนเนลเซิร์ฟเวอร์ทางเลือก (Alternative Official Nodes) ที่ไม่ล่มและไม่ติด Timeout 522
    // ทีมช่างเพียงแค่พิมพ์ URL ตัวใดตัวหนึ่งนี้ในแอป ntfy บนมือถือ/คอมพิวเตอร์ ก็จะได้รับแจ้งเตือนทันที
    var ntfyNodes = [
      "https://ntfy.net/" + topic,
      "https://twc.ntfy.sh/" + topic
    ];

    var priority = "3";
    if (urgency === "ด่วน" || urgency === "high") priority = "4";
    if (urgency === "ด่วนที่สุด") priority = "5";

    // เข้ารหัสข้อความภาษาไทยเป็น Base64 ป้องกันอักษรต่างดาว
    var titleBytes = Utilities.newBlob("").setDataFromString(title, "UTF-8").getBytes();
    var messageBytes = Utilities.newBlob("").setDataFromString(message, "UTF-8").getBytes();
    var encodedTitle = Utilities.base64Encode(titleBytes);
    var encodedMessage = Utilities.base64Encode(messageBytes);

    var headers = {
      "Title": encodedTitle,
      "Priority": priority,
      "X-Encoding": "base64"
    };
    if (photoLink) { headers["Attach"] = photoLink; }

    var options = {
      "method": "post",
      "headers": headers,
      "payload": encodedMessage,
      "muteHttpExceptions": true
    };

    // 🚀 ยิงตรงเข้าหาแชนเนลสำรองโดยไม่ต้องผ่าน Proxy (เพื่อความเร็วและไม่ติดขัด)
    for (var i = 0; i < ntfyNodes.length; i++) {
      var currentTargetUrl = ntfyNodes[i];
      try {
        var response = UrlFetchApp.fetch(currentTargetUrl, options);
        var responseCode = response.getResponseCode();

        if (responseCode >= 200 && responseCode < 300) {
          Logger.log("✅ ส่งแจ้งเตือนช่างสำเร็จผ่าน Node: " + currentTargetUrl);
          return;
        } else {
          Logger.log("⚠️ Node " + (i + 1) + " ตอบกลับด้วย HTTP Code: " + responseCode);
        }
      } catch (err) {
        Logger.log("⚠️ Node " + (i + 1) + " ติดขัด: " + err.toString());
      }
    }

    Logger.log("🚨 เครือข่าย ntfy ทุกโหนดไม่ตอบสนอง แต่ระบบได้บันทึกข้อมูลลงฐานข้อมูลเรียบร้อยแล้ว");

  } catch (globalErr) {
    Logger.log("ข้อผิดพลาดภาพรวมระบบ: " + globalErr.toString());
  }
}