function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('ระบบการเงินบัญชี Smart Finance')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function uploadDataToSheet(sheetName, dataMatrix) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sheet) return "Error: ไม่พบ Sheet ที่ชื่อ " + sheetName;
    
    if (dataMatrix.length > 0) {
      let maxCols = Math.max(...dataMatrix.map(row => row.length));
      dataMatrix = dataMatrix.map(row => { while(row.length < maxCols) row.push(""); return row; });
      sheet.getRange(sheet.getLastRow() + 1, 1, dataMatrix.length, maxCols).setValues(dataMatrix);
    }
    return "Success";
  } catch (error) { return "Error: " + error.toString(); }
}

function getDashboardData(month, year, sysId = 'palliative') {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let sheetPrefix = {
    'palliative': { c: 'Center_Income', w: 'Ward_Income', e: 'Expenses' },
    // ศูนย์ละลม มีแค่ตารางรายรับ Center 
    'lalom':      { c: 'Lalom_Center',  w: '',  e: 'Lalom_Expenses' },
    'pao':        { c: 'Pao_Center',    w: 'Pao_Ward',    e: 'Pao_Expenses' },
    'rehab':      { c: 'Rehab_Center',  w: 'Rehab_Ward',  e: 'Rehab_Expenses' },
    'health':     { c: 'Health_Center', w: 'Health_Ward', e: 'Health_Expenses' }
  };
  
  let map = sheetPrefix[sysId] || sheetPrefix['palliative'];
  const sheets = [map.c, map.w, map.e]; // จะมีอันว่าง ('') เข้าไปด้วยแต่วนลูปจะข้ามเอง
  
  let dashboardData = { 
    centerIncome: 0, centerCountAll: 0, centerTotalAdjRW: 0, centerCountAdjRW: 0, centerHomeCost: 0, centerHomeProfit: 0,  
    wardIncome: 0, wardCountAll: 0, wardTotalAdjRW: 0, wardCountAdjRW: 0, wardUnitCost: 0, wardProfit: 0,         
    // รวมกราฟวงกลม ใช้เป็น Object สถิติกลาง แล้วให้ if statement แยกเทของใส่แทน
    rightsBreakdown: { cgd: 0, sss: 0, uc: 0 },
    rightsCountBreakdown: { cgd: 0, sss: 0, uc: 0 }, 
    expenses: 0
  };
  
  sheets.forEach(name => {
    if(!name) return; // ถ้าชื่อ Sheet ไม่มี (อย่างเช่นกรณีหอผู้ป่วยของละลม ให้หยุดทันที)
    
    let sheet = ss.getSheetByName(name);
    if(!sheet) return;
    let data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      let amount = 0;
      
      // ================= 🔵 ฝั่งรับ (คอลัมน์ A เป็น ลำดับ และ B เป็น วันที่) =================
      if (name === map.c || name === map.w) {
        let dateVal = data[i][1]; let dMonth = -1; let dYear = -1;
        if (dateVal instanceof Date) { dMonth = dateVal.getMonth() + 1; dYear = dateVal.getFullYear();
        } else if (typeof dateVal === 'string' && dateVal.includes('/')) {
           let parts = dateVal.split('/');
           if(parts.length >= 2) dMonth = parseInt(parts[1], 10);
           if(parts.length >= 3) dYear = parseInt(parts[2].substring(0,4), 10);
        }

        if (month !== "All" && dMonth !== -1 && dMonth != month) continue;
        if (year !== "All" && dYear !== -1 && dYear != year && (dYear - 543) != year) continue;
        
        let rawIncomeString = String(data[i][26] || '0').replace(/,/g, '').trim();  // ยอดชดเชยที่ คอลัมน์ AA (Index 26)
        amount = parseFloat(rawIncomeString) || 0; 

        // ----- ส่วน Center (ตรวจนอก/ศูนย์หลัก) -----
        if (name === map.c) {
          dashboardData.centerIncome += amount;
          dashboardData.centerCountAll += 1; 

          // ค่าสำหรับ ประคับประคอง ที่ใช้ adjRW ของ home ward 
          if(sysId === 'palliative') {
             let rawAdjRW_Center = String(data[i][12] || '0').replace(/,/g, '').trim();
             let adjValue_Center = parseFloat(rawAdjRW_Center) || 0;
             if (adjValue_Center > 0) { 
               dashboardData.centerTotalAdjRW += adjValue_Center; dashboardData.centerCountAdjRW += 1; 
               let rawCostStringCenter = String(data[i][7] || '0').replace(/,/g, '').trim();
               let costValCenter = parseFloat(rawCostStringCenter) || 0;
               dashboardData.centerHomeCost += costValCenter;
               dashboardData.centerHomeProfit += (amount - costValCenter);
             }
          }
          
          // 🔥 ค่าสำหรับ ละลม ให้จับ แยกสิทธิ์การรักษา (J) และโยนลงข้อมูลตรงนี้แทนที่ หอผู้ป่วย !
          if(sysId === 'lalom') {
            let rightCodeStr = String(data[i][9] || '').trim();
            let rightCode = parseInt(rightCodeStr, 10);
            if (!isNaN(rightCode)) {
              if (rightCode >= 20 && rightCode <= 29) { dashboardData.rightsBreakdown.cgd += amount; dashboardData.rightsCountBreakdown.cgd += 1; }
              else if (rightCode === 90) { dashboardData.rightsBreakdown.sss += amount; dashboardData.rightsCountBreakdown.sss += 1; }
              else { dashboardData.rightsBreakdown.uc += amount; dashboardData.rightsCountBreakdown.uc += 1; }
            } else { dashboardData.rightsBreakdown.uc += amount; dashboardData.rightsCountBreakdown.uc += 1; }
          }
        }
        
        // ----- ส่วน หอผู้ป่วย (จะข้ามไม่ถูกอ่านเลยในกรณีศูนย์ละลม) -----
        if (name === map.w) {
          let rawPaymentString = String(data[i][8] || '0').replace(/,/g, '').trim();
          amount += parseFloat(rawPaymentString) || 0; 

          dashboardData.wardIncome += amount;
          dashboardData.wardCountAll += 1; 
          
          let rawCostStringWard = String(data[i][7] || '0').replace(/,/g, '').trim();
          dashboardData.wardUnitCost += (parseFloat(rawCostStringWard) || 0);

          let rawAdjRW_Ward = String(data[i][12] || '0').replace(/,/g, '').trim();
          let adjValue_Ward = parseFloat(rawAdjRW_Ward) || 0;
          if (adjValue_Ward > 0) { 
            dashboardData.wardTotalAdjRW += adjValue_Ward; dashboardData.wardCountAdjRW += 1;
          }
          
          // 🔥 ของประคับประคอง เราจะจับสิทธิ์ จากหอผู้ป่วย 
          if(sysId === 'palliative') {
             let rightCodeStr = String(data[i][9] || '').trim();
             let rightCode = parseInt(rightCodeStr, 10);
             if (!isNaN(rightCode)) {
               if (rightCode >= 20 && rightCode <= 29) { dashboardData.rightsBreakdown.cgd += amount; dashboardData.rightsCountBreakdown.cgd += 1; }
               else if (rightCode === 90) { dashboardData.rightsBreakdown.sss += amount; dashboardData.rightsCountBreakdown.sss += 1; }
               else { dashboardData.rightsBreakdown.uc += amount; dashboardData.rightsCountBreakdown.uc += 1; }
             } else { dashboardData.rightsBreakdown.uc += amount; dashboardData.rightsCountBreakdown.uc += 1; }
          }
        }

      // ================= 🔴 ฝั่งจ่าย =================
      } else if (name === map.e) {
        let dateVal = data[i][0]; let dMonth = -1; let dYear = -1;
        if (dateVal instanceof Date) { dMonth = dateVal.getMonth() + 1; dYear = dateVal.getFullYear();
        } else if (typeof dateVal === 'string' && dateVal.includes('/')) {
           let parts = dateVal.split('/');
           if(parts.length >= 2) dMonth = parseInt(parts[1], 10);
           if(parts.length >= 3) dYear = parseInt(parts[2].substring(0,4), 10);
        }

        if (month !== "All" && dMonth !== -1 && dMonth != month) continue;
        if (year !== "All" && dYear !== -1 && dYear != year && (dYear - 543) != year) continue;
        
        let rawExpenseString = String(data[i][4] || '0').replace(/,/g, '').trim();
        dashboardData.expenses += (parseFloat(rawExpenseString) || 0); 
      }
    }
  });
  
  dashboardData.wardProfit = dashboardData.wardIncome - dashboardData.wardUnitCost;
  dashboardData.wardAvgAdjRW = dashboardData.wardCountAdjRW > 0 ? (dashboardData.wardTotalAdjRW / dashboardData.wardCountAdjRW) : 0;
  dashboardData.centerAvgAdjRW = dashboardData.centerCountAdjRW > 0 ? (dashboardData.centerTotalAdjRW / dashboardData.centerCountAdjRW) : 0;

  return dashboardData;
}
