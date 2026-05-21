const DASHBOARD_VIEWERS = [
  // ใส่อีเมลคนที่ดู Dashboard ได้ภายหลัง เช่น "name@company.com"
  // หรือเพิ่ม/ลบผ่านหน้า ?page=permissions
];
const DASHBOARD_PERMISSION_KEY = 'dashboardViewers';
const ADMIN_PASSWORD = 'Winer@5905576';

function doGet(e) {
  const page = e && e.parameter && e.parameter.page;

  if (page === 'dashboard') {
    if (!canViewDashboard_()) {
      return HtmlService.createHtmlOutput('<h2>ไม่มีสิทธิ์เข้าดูหน้านี้</h2>')
        .setTitle('Access denied');
    }

    return HtmlService.createHtmlOutputFromFile('Dashboard')
      .setTitle('แผนขาย & การตลาด')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (page === 'permissions') {
    return HtmlService.createHtmlOutputFromFile('Permissions')
      .setTitle('จัดการสิทธิ์ Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sales Tracking System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function canViewDashboard_() {
  const viewers = getDashboardViewers_();
  if (viewers.length === 0) return true;

  const email = Session.getActiveUser().getEmail();
  return viewers.includes(normalizeEmail_(email));
}

function getDashboardViewers_(includeStatic) {
  const storedRaw = PropertiesService.getScriptProperties().getProperty(DASHBOARD_PERMISSION_KEY);
  const stored = storedRaw ? JSON.parse(storedRaw) : [];
  const viewers = includeStatic === false ? stored : DASHBOARD_VIEWERS.concat(stored);
  return [...new Set(viewers.map(normalizeEmail_).filter(Boolean))].sort();
}

function saveDashboardViewers_(viewers) {
  const cleaned = [...new Set(viewers.map(normalizeEmail_).filter(Boolean))].sort();
  PropertiesService.getScriptProperties().setProperty(DASHBOARD_PERMISSION_KEY, JSON.stringify(cleaned));
  return cleaned;
}

function normalizeEmail_(email) {
  return toSafeStr(email).trim().toLowerCase();
}

function verifyAdminPassword_(password) {
  if (password !== ADMIN_PASSWORD) throw new Error('รหัสผู้บริหารไม่ถูกต้อง');
}

function getDashboardPermissionData(password) {
  verifyAdminPassword_(password);
  return {
    staticViewers: getDashboardViewers_(true).filter(email => DASHBOARD_VIEWERS.map(normalizeEmail_).includes(email)),
    editableViewers: getDashboardViewers_(false),
    currentUserEmail: normalizeEmail_(Session.getActiveUser().getEmail())
  };
}

function addDashboardViewer(password, email) {
  verifyAdminPassword_(password);
  const normalized = normalizeEmail_(email);
  if (!normalized || !normalized.includes('@')) return { success: false, message: 'กรุณากรอกอีเมลให้ถูกต้อง' };

  const viewers = getDashboardViewers_(false);
  viewers.push(normalized);
  return { success: true, message: 'เพิ่มสิทธิ์สำเร็จ', viewers: saveDashboardViewers_(viewers) };
}

function removeDashboardViewer(password, email) {
  verifyAdminPassword_(password);
  const normalized = normalizeEmail_(email);
  const viewers = getDashboardViewers_(false).filter(viewer => viewer !== normalized);
  return { success: true, message: 'ลบสิทธิ์สำเร็จ', viewers: saveDashboardViewers_(viewers) };
}

// ============= Helper Functions =============
function toSafeStr(val) { return (val === "" || val === null || val === undefined) ? "" : String(val); }

function sheetsTimeToSafeStr(timeVal) {
  try {
    if (!timeVal) return "-";
    if (timeVal instanceof Date) return `${timeVal.getHours().toString().padStart(2, '0')}.${timeVal.getMinutes().toString().padStart(2, '0')}`;
    return toSafeStr(timeVal).replace(':', '.');
  } catch (e) { return "-"; }
}

function sheetsDateToIsoStr(dateVal) {
  try {
    if (dateVal instanceof Date && !isNaN(dateVal.getTime()) && dateVal.getFullYear() > 1900) return dateVal.toISOString();
    return "";
  } catch (e) { return ""; }
}

// ============= ฝั่งเซลล์ & การตลาด =============
function saveNewLead(data) {
  try {
    if (!data.phone && !data.line && !data.email) return { success: false, message: "กรุณากรอกข้อมูลติดต่อ" };
    const leadId = "L" + new Date().getTime();
    const now = new Date();
    
    // 1. บันทึกลง Active_Leads
    const activeSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Active_Leads");
    activeSheet.appendRow([
      "=ROW()-1", leadId, now, data.name, data.source, data.project, data.phone, data.line, data.email, data.salesName, 
      "", "", "", "", "", "", "", "", "", "", "", "New", data.leadBudget || "", data.leadHouse || "", data.leadRemark || "", "" 
    ]);

    // 2. บันทึกลง Master_Leads
    const masterSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Leads");
    let detailsStr = "";
    if (data.line) detailsStr += `📱 Line ID: ${data.line}\n`;
    if (data.email) detailsStr += `📧 Email: ${data.email}\n`;
    if (data.leadRemark) detailsStr += `📝 หมายเหตุ: ${data.leadRemark}\n`;

    masterSheet.appendRow([
      leadId, data.project, data.leadHouse || "", "", data.salesName, now, "", data.name, data.phone, "",
      detailsStr, data.source, "", "", "", "", "", "", "", "", "", "", data.leadBudget || "", "", "", "", "", "", "",
      "", "", "", "", "", "", "", "", "", "", "", "New"
    ]);

    return { success: true, message: "บันทึก Lead สำเร็จ!" };
  } catch (e) { return { success: false, message: e.message }; }
}

function saveWalkIn(data) {
  try {
    const walkInSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Walk_in");
    const walkInId = data.originalLeadId ? data.originalLeadId : "W" + new Date().getTime(); 
    const visitDate = new Date(); 
    let nextDate = new Date(); nextDate.setDate(visitDate.getDate() + 3);

    let walkInRow = [
      walkInId, data.project, data.house, data.grade, data.saleName, visitDate, data.visitTime, data.custName, data.phone, data.age,
      data.details, data.source, data.noBook, data.car, data.homeDist, data.workDist, data.road, data.occ, data.occType, data.company,
      data.pInc, data.fInc, data.budget, data.vCount, data.rCount, data.decisionTime, data.buyR, "", data.contactBack,
      "", "", "", "", "", "", "", "", "", "", nextDate, "New"
    ];

    walkInSheet.appendRow(walkInRow);

    if (data.originalLeadId) {
      const activeSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Active_Leads");
      let aData = activeSheet.getDataRange().getValues();
      for (let i = 1; i < aData.length; i++) {
        if (aData[i][1] === data.originalLeadId) {
          activeSheet.getRange(i + 1, 22).setValue("ย้ายไป Walk-in แล้ว"); 
          break;
        }
      }
      
      const masterSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Leads");
      let mData = masterSheet.getDataRange().getValues();
      for (let i = 1; i < mData.length; i++) {
        if (mData[i][0] === data.originalLeadId) {
          let updatedRow = [...walkInRow];
          for(let k=29; k<=38; k++) updatedRow[k] = mData[i][k]; 
          masterSheet.getRange(i+1, 1, 1, updatedRow.length).setValues([updatedRow]);
          break;
        }
      }
    } else {
      SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Leads").appendRow(walkInRow);
    }
    return { success: true, message: "บันทึก Walk-in สำเร็จ!" };
  } catch(e) { return { success: false, message: e.message }; }
}

function updateFollowUp(taskId, note, type, apptDate) {
  try {
    const sheetName = (type === "WalkIn") ? "Walk_in" : "Active_Leads";
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    const data = sheet.getDataRange().getValues();
    const currentTime = new Date();
    let nextFollowDate = new Date();
    
    let addDays = (type === "WalkIn") ? 3 : 5; 
    nextFollowDate.setDate(currentTime.getDate() + addDays);

    let idIdx = (type === "WalkIn") ? 0 : 1; 
    let noteIdx = (type === "WalkIn") ? 29 : 10;     
    let nextDateIdx = (type === "WalkIn") ? 39 : 20; 
    let statusIdx = (type === "WalkIn") ? 40 : 21;   

    let successUpdate = false;

    for (let i = 1; i < data.length; i++) {
      if (data[i][idIdx] === taskId) {
        let rowIndex = i + 1;
        if (type === "Lead" && apptDate) sheet.getRange(rowIndex, 26).setValue(new Date(apptDate));
        
        for (let j = 0; j < 5; j++) {
          if (data[i][noteIdx + (j*2)] === "") { 
            sheet.getRange(rowIndex, noteIdx + (j*2) + 1).setValue(note);
            sheet.getRange(rowIndex, noteIdx + (j*2) + 2).setValue(currentTime);
            if (j === 4) { 
              sheet.getRange(rowIndex, nextDateIdx + 1).setValue("");
              sheet.getRange(rowIndex, statusIdx + 1).setValue("Completed");
            } else { 
              sheet.getRange(rowIndex, nextDateIdx + 1).setValue(nextFollowDate);
              sheet.getRange(rowIndex, statusIdx + 1).setValue(`Following (${j+1})`);
            }
            successUpdate = true;
            break;
          }
        }
        break;
      }
    }

    if (successUpdate) {
      const masterSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Leads");
      if (masterSheet) {
        let mData = masterSheet.getDataRange().getValues();
        for (let i = 1; i < mData.length; i++) {
          if (mData[i][0] === taskId) {
            if (type === "Lead" && apptDate) masterSheet.getRange(i+1, 29).setValue(new Date(apptDate)); 
            for (let j = 0; j < 5; j++) {
              if (mData[i][29 + (j*2)] === "") {
                masterSheet.getRange(i+1, 29 + (j*2) + 1).setValue(note);
                masterSheet.getRange(i+1, 29 + (j*2) + 2).setValue(currentTime);
                if (j === 4) { masterSheet.getRange(i+1, 40).setValue(""); masterSheet.getRange(i+1, 41).setValue("Completed"); } 
                else { masterSheet.getRange(i+1, 40).setValue(nextFollowDate); masterSheet.getRange(i+1, 41).setValue(`Following (${j+1})`); }
                break;
              }
            }
            break;
          }
        }
      }
      return { success: true, message: "บันทึกการติดตามสำเร็จ!" };
    }
    return { success: false, message: "ไม่พบข้อมูล หรือ Follow up ครบ 5 ครั้งแล้ว" };
  } catch(e) { return { success: false, message: e.message }; }
}

function getSalesData(salesName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const leadsSheet = ss.getSheetByName("Active_Leads");
  const walkInSheet = ss.getSheetByName("Walk_in");
  
  const today = new Date(); today.setHours(0,0,0,0);
  let todayTasks = [], allTasks = [];

  if (leadsSheet) {
    const data = leadsSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (toSafeStr(data[i][9]) !== salesName) continue; 
      let status = toSafeStr(data[i][21]); 
      let history = [];
      for(let j=0; j<5; j++) if(data[i][10+(j*2)] !== "") history.push({ note: toSafeStr(data[i][10+(j*2)]), time: sheetsDateToIsoStr(data[i][11+(j*2)]) });
      
      let leadDetailsStr = "";
      let extraInfo = "";
      if (toSafeStr(data[i][7])) extraInfo += `- 📱 Line ID: ${toSafeStr(data[i][7])}\n`;
      if (toSafeStr(data[i][8])) extraInfo += `- 📧 Email: ${toSafeStr(data[i][8])}\n`;
      if (toSafeStr(data[i][5]) === "3.เวอร์โซ่ วัลเลย์ พระราม 2" && (toSafeStr(data[i][22]) || toSafeStr(data[i][23]))) {
        if (toSafeStr(data[i][22])) extraInfo += `- 💰 งบประมาณ: ${toSafeStr(data[i][22])}\n`;
        if (toSafeStr(data[i][23])) extraInfo += `- 🏡 แบบบ้านที่สนใจ: ${toSafeStr(data[i][23])}\n`;
      }
      if (toSafeStr(data[i][24])) extraInfo += `- 📝 หมายเหตุ: ${toSafeStr(data[i][24])}\n`;
      if (data[i][25] && data[i][25] !== "") {
        let d = new Date(data[i][25]);
        if(!isNaN(d.getTime())) extraInfo += `- 📅 นัดเข้าชม: ${d.toLocaleString('th-TH', {day:'2-digit', month:'2-digit', year:'2-digit', hour:'2-digit', minute:'2-digit'})} น.\n`;
      }
      if (extraInfo !== "") leadDetailsStr = "📌 ข้อมูลจากฝ่ายการตลาด:\n" + extraInfo;

      let info = { 
        id: toSafeStr(data[i][1]), type: "Lead", name: toSafeStr(data[i][3]), 
        source: toSafeStr(data[i][4]), project: toSafeStr(data[i][5]), phone: toSafeStr(data[i][6]), 
        status: status, nextDate: sheetsDateToIsoStr(data[i][20]), history: history, details: leadDetailsStr 
      };
      
      if (status !== "Completed" && status !== "รออนุมัติลบ" && status !== "ย้ายไป Walk-in แล้ว" && status !== "ลบแล้ว") {
        allTasks.push(info);
        let isDue = (status === "New");
        if (data[i][20] !== "") { 
          let nD = new Date(data[i][20]); nD.setHours(0,0,0,0); 
          if (!isNaN(nD.getTime()) && nD.getTime() <= today.getTime()) isDue = true; 
        }
        if (isDue) todayTasks.push(info);
      }
    }
  }

  if (walkInSheet) {
    const wData = walkInSheet.getDataRange().getValues();
    for (let i = 1; i < wData.length; i++) {
      if (toSafeStr(wData[i][4]) !== salesName) continue; 
      let status = toSafeStr(wData[i][40]); 
      let history = [];
      for(let j=0; j<5; j++) if(wData[i][29+(j*2)] !== "") history.push({ note: toSafeStr(wData[i][29+(j*2)]), time: sheetsDateToIsoStr(wData[i][30+(j*2)]) });
      
      let cbDateStr = "-";
      if (wData[i][28]) { 
        let d = new Date(wData[i][28]);
        if (!isNaN(d.getTime())) cbDateStr = d.toLocaleString('th-TH', {day:'2-digit', month:'2-digit', year:'2-digit', hour:'2-digit', minute:'2-digit'}) + " น.";
      }
      let vDateStr = wData[i][5] instanceof Date ? wData[i][5].toLocaleDateString('th-TH') : wData[i][5]; 
      
      let detailsStr = `📅 วันเข้าชม: ${vDateStr} เวลา ${sheetsTimeToSafeStr(wData[i][6])} น.\n📞 สะดวกติดต่อกลับ: ${cbDateStr}\n💬 รายละเอียด: ${wData[i][10] || '-'}\n(เกรด: ${wData[i][3] || '-'} | รายได้: ${wData[i][20] || '-'} | งบ: ${wData[i][22] || '-'} | บ้าน: ${wData[i][2] || '-'} | ไม่จอง: ${wData[i][12] || '-'})`;

      let info = { 
        id: toSafeStr(wData[i][0]), type: "WalkIn", name: toSafeStr(wData[i][7]), 
        source: toSafeStr(wData[i][11]) || "Walk-in", project: toSafeStr(wData[i][1]), phone: toSafeStr(wData[i][8]), 
        status: status, nextDate: sheetsDateToIsoStr(wData[i][39]), history: history, details: detailsStr
      };
      
      if (status !== "Completed" && status !== "รออนุมัติลบ" && status !== "ลบแล้ว") {
        allTasks.push(info);
        let isDue = false; 
        if (wData[i][39] !== "") { 
          let nD = new Date(wData[i][39]); nD.setHours(0,0,0,0); 
          if (!isNaN(nD.getTime()) && nD.getTime() <= today.getTime()) isDue = true; 
        }
        if (isDue) todayTasks.push(info);
      }
    }
  }
  return { todayTasks: todayTasks, allTasks: allTasks };
}

function getMarketingData(mktName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // 📌 เปลี่ยนมาดึงจาก Active_Leads และ Walk_in เพื่อให้การตลาดเห็นหน้าจอเดียวกับเซลล์เลยครับ
    const leadsSheet = ss.getSheetByName("Active_Leads");
    const walkInSheet = ss.getSheetByName("Walk_in");
    let allTasks = [];

    let allowedProjects = ["1.เวียสเต้ พระราม 2", "2.เวอร์โซ่ แสมดำ-บางขุนเทียน", "3.เวอร์โซ่ วัลเลย์ พระราม 2"];

    if (leadsSheet) {
      let data = leadsSheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        let proj = toSafeStr(data[i][5]); 
        let status = toSafeStr(data[i][21]);
        
        if (!allowedProjects.includes(proj)) continue; 
        // 📌 ซ่อนข้อมูลที่ย้ายไป Walk-in หรือลบไปแล้ว เพื่อให้เห็นแค่ของที่เซลล์กำลังตามออนไลน์
        if (status === "ย้ายไป Walk-in แล้ว" || status === "ลบแล้ว") continue;

        let history = [];
        for(let j=0; j<5; j++) if(data[i][10+(j*2)] !== "") history.push({ note: toSafeStr(data[i][10+(j*2)]), time: sheetsDateToIsoStr(data[i][11+(j*2)]) });
        
        let lLine = toSafeStr(data[i][7]);    
        let lEmail = toSafeStr(data[i][8]);   
        let vBudget = toSafeStr(data[i][22]); 
        let vHouse = toSafeStr(data[i][23]);  
        let lRemark = toSafeStr(data[i][24]); 
        let lAppt = data[i][25];              

        let leadDetailsStr = "";
        let extraInfo = "";
        let hasExtra = false;
        
        if (lLine) { extraInfo += `- 📱 Line ID: ${lLine}\n`; hasExtra = true; }
        if (lEmail) { extraInfo += `- 📧 Email: ${lEmail}\n`; hasExtra = true; }

        if (toSafeStr(data[i][5]) === "3.เวอร์โซ่ วัลเลย์ พระราม 2" && (vBudget || vHouse)) {
          if (vBudget) extraInfo += `- 💰 งบประมาณ: ${vBudget}\n`;
          if (vHouse) extraInfo += `- 🏡 แบบบ้านที่สนใจ: ${vHouse}\n`;
          hasExtra = true;
        }
        if (lRemark) {
          extraInfo += `- 📝 หมายเหตุ: ${lRemark}\n`;
          hasExtra = true;
        }
        if (lAppt && lAppt !== "") {
          let d = new Date(lAppt);
          if(!isNaN(d.getTime())) {
            extraInfo += `- 📅 ลูกค้านัดเข้าชม: ${d.toLocaleString('th-TH', {day:'2-digit', month:'2-digit', year:'2-digit', hour:'2-digit', minute:'2-digit'})} น.\n`;
            hasExtra = true;
          }
        }
        
        if(hasExtra) leadDetailsStr = extraInfo;

        allTasks.push({
          id: toSafeStr(data[i][1]), type: "Lead", sales: toSafeStr(data[i][9]), name: toSafeStr(data[i][3]), source: toSafeStr(data[i][4]), 
          project: proj, phone: toSafeStr(data[i][6]), status: status, nextDate: sheetsDateToIsoStr(data[i][20]), history: history, details: leadDetailsStr,
          dateAdded: sheetsDateToIsoStr(data[i][2]) 
        });
      }
    }
    
    if (walkInSheet) {
      let wData = walkInSheet.getDataRange().getValues();
      for (let i = 1; i < wData.length; i++) {
        let proj = toSafeStr(wData[i][1]); 
        let status = toSafeStr(wData[i][40]);
        
        if (!allowedProjects.includes(proj)) continue;
        if (status === "ลบแล้ว") continue;

        let history = [];
        for(let j=0; j<5; j++) if(wData[i][29+(j*2)] !== "") history.push({ note: toSafeStr(wData[i][29+(j*2)]), time: sheetsDateToIsoStr(wData[i][30+(j*2)]) });
        
        let cbDateStr = "-";
        if (wData[i][28]) { 
          let d = new Date(wData[i][28]);
          if (!isNaN(d.getTime())) cbDateStr = d.toLocaleString('th-TH', {day:'2-digit', month:'2-digit', year:'2-digit', hour:'2-digit', minute:'2-digit'}) + " น.";
          else cbDateStr = toSafeStr(wData[i][28]).replace('T', ' ');
        }

        let vDateStr = wData[i][5] instanceof Date ? wData[i][5].toLocaleDateString('th-TH') : wData[i][5];
        
        let detailsStr = `📅 วันเข้าชม: ${vDateStr} เวลา ${sheetsTimeToSafeStr(wData[i][6])} น.\n📞 สะดวกติดต่อกลับ: ${cbDateStr}\n💬 รายละเอียด: ${wData[i][10] || '-'}\n(เกรด: ${wData[i][3] || '-'} | รายได้ส่วนตัว: ${wData[i][20] || '-'} | รายได้ครอบครัว: ${wData[i][21] || '-'} | งบ: ${wData[i][22] || '-'} | แบบบ้าน: ${wData[i][2] || '-'} | ไม่จอง: ${wData[i][12] || '-'})`;
        detailsStr += `\n🚗 รถ: ${wData[i][13] || '-'} | 📍 บ้าน: ${wData[i][14] || '-'} | 📍 ที่ทำงาน: ${wData[i][15] || '-'} | 🛣️ ถนน: ${wData[i][16] || '-'}`;
        detailsStr += `\n🏢 ประเภทอาชีพ: ${wData[i][18] || '-'} | 💼 บริษัท: ${wData[i][19] || '-'}`;

        allTasks.push({
          id: toSafeStr(wData[i][0]), type: "WalkIn", sales: toSafeStr(wData[i][4]), name: toSafeStr(wData[i][7]), source: toSafeStr(wData[i][11]) || "Walk-in", 
          project: proj, phone: toSafeStr(wData[i][8]), status: status, nextDate: sheetsDateToIsoStr(wData[i][39]), history: history, details: detailsStr,
          dateAdded: sheetsDateToIsoStr(wData[i][5]) 
        });
      }
    }
    return allTasks;
  } catch (e) { return [{ error: true, message: e.message }]; }
}

function updateNextFollowDate(taskId, type, newDateStr) {
  try {
    let newDate = new Date(newDateStr);
    if (isNaN(newDate.getTime())) return {success:false, message:"วันที่ระบุไม่ถูกต้อง"};
    
    let isSuccess = false;
    let sheetsToUpdate = ["Active_Leads", "Walk_in", "Master_Leads"];
    
    sheetsToUpdate.forEach(sName => {
      let sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sName);
      if(sheet) {
        let data = sheet.getDataRange().getValues();
        let idIdx = (sName === "Active_Leads") ? 1 : 0;
        let nextDateIdx = (sName === "Active_Leads") ? 20 : 39;
        for(let i=1; i<data.length; i++){
          if(data[i][idIdx] === taskId){
            sheet.getRange(i+1, nextDateIdx+1).setValue(newDate);
            isSuccess = true;
            break;
          }
        }
      }
    });

    return isSuccess ? {success:true, message:"แก้ไขวันติดตามใหม่สำเร็จ!"} : {success:false, message:"ไม่พบข้อมูล"};
  } catch(e) { return {success:false, message: e.message}; }
}

function changeLeadStatus(taskId, type, newStatus) {
  try {
    let isSuccess = false;

    if (newStatus === "ลบแล้ว") {
      const delSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Delete");
      ["Active_Leads", "Walk_in"].forEach(sName => {
        let sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sName);
        if(sheet) {
          let data = sheet.getDataRange().getValues();
          let idIdx = (sName === "Active_Leads") ? 1 : 0;
          for(let i=1; i<data.length; i++){
            if(data[i][idIdx] === taskId){
              let rowToCopy = data[i];
              if (sName === "Active_Leads") { 
                rowToCopy = [data[i][1], data[i][5], data[i][23]||"", "", data[i][9], data[i][2], "", data[i][3], data[i][6], "", "Line: "+data[i][7]+" / Email: "+data[i][8], data[i][4], "", "", "", "", "", "", "", "", "", "", data[i][22]||"", "", "", "", "", "", "", data[i][10], data[i][11], data[i][12], data[i][13], data[i][14], data[i][15], data[i][16], data[i][17], data[i][18], data[i][19], data[i][20], "ลบแล้ว"];
              }
              delSheet.appendRow(rowToCopy);
              sheet.deleteRow(i+1);
              isSuccess = true;
              break;
            }
          }
        }
      });

      let mSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Leads");
      if (mSheet) {
        let mData = mSheet.getDataRange().getValues();
        for(let i=1; i<mData.length; i++){
          if(mData[i][0] === taskId) { mSheet.getRange(i+1, 41).setValue("ลบแล้ว"); break; }
        }
      }

    } else {
      ["Active_Leads", "Walk_in", "Master_Leads"].forEach(sName => {
        let sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sName);
        if(sheet) {
          let data = sheet.getDataRange().getValues();
          let idIdx = (sName === "Active_Leads") ? 1 : 0;
          let statusIdx = (sName === "Active_Leads") ? 21 : 40;
          for(let i=1; i<data.length; i++){
            if(data[i][idIdx] === taskId){
              sheet.getRange(i+1, statusIdx+1).setValue(newStatus);
              isSuccess = true;
              break;
            }
          }
        }
      });
    }

    return isSuccess ? { success: true, message: "ดำเนินการสำเร็จ!" } : { success: false, message: "ไม่พบข้อมูล" };
  } catch (e) { return {success:false, message: e.message}; }
}

function getAdminData() {
  try {
    let curr = new Date();
    let first = curr.getDate() - curr.getDay() + (curr.getDay() === 0 ? -6 : 1);
    let last = first + 6;
    let firstDay = new Date(curr.setDate(first)); firstDay.setHours(0,0,0,0);
    let lastDay = new Date(curr.setDate(last)); lastDay.setHours(23,59,59,999);
    
    const thaiMonths = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."];
    let dateRangeStr = `📅 วันจันทร์ที่ ${firstDay.getDate()} ถึง วันอาทิตย์ที่ ${lastDay.getDate()} ${thaiMonths[lastDay.getMonth()]} ${lastDay.getFullYear() + 543}`;
    
    let pendingDeletes = [];
    let report = { dateRange: dateRangeStr, projects: {}, sales: {} };

    const masterSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Leads");

    function processData(row) {
      let status = toSafeStr(row[40]);
      if (status === "รออนุมัติลบ") pendingDeletes.push({ id: row[0], type: "Lead", name: row[7], sales: row[4], project: row[1] });

      let dateAdded = row[5];
      if (dateAdded instanceof Date && !isNaN(dateAdded.getTime()) && dateAdded >= firstDay && dateAdded <= lastDay) {
        let proj = row[1] || "ไม่ระบุ";
        let sales = row[4] || "ไม่ระบุ";
        if (!report.projects[proj]) report.projects[proj] = 0; report.projects[proj]++;
        if (!report.sales[sales]) report.sales[sales] = 0; report.sales[sales]++;
      }
    }

    if(masterSheet) { let mData = masterSheet.getDataRange().getValues(); for(let i=1; i<mData.length; i++) processData(mData[i]); }

    return { pendingDeletes: pendingDeletes, report: report };
  } catch (e) { return { error: true, message: e.message }; }
}
