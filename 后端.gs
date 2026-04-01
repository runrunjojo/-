/**
 * ------------------------------------------------------------------
 * 黄埔运作人员管理平台 - 后端逻辑 (Google Apps Script)
 * 版本: V16.0 (里程碑: 仅返回标准15列数据，全量读取，逻辑稳定)
 * ------------------------------------------------------------------
 */

const CONFIG = {
  PERSONNEL_SHEET_NAME: "人员信息匹配", 
  MASTER_DATA_SHEET_NAME: "Master Data", 
  ADMIN_EMAIL: "josephine_zou@colpal.com", 
  TEMPLATE_PREFIX: "模板_",
  DATA_ENTRY_PREFIX: "录入数据-"
};

// 标准15列定义
const STANDARD_HEADERS = [
  "日期", "班组", "班别", "类别", "线号", 
  "CP1", "CP2", "CP3", "CP4", "CP5", 
  "外包人数(数字)", 
  "加班人员1", "加班人员2", "加班人员3", "加班人员4"
];

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('前端')
      .setTitle('黄埔运作人员管理平台 V16.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getPersonnelList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.PERSONNEL_SHEET_NAME);
  
  if (!sheet) {
    return { "张三": "A", "李四": "B", "王五": "C", "系统测试员": "D" };
  }
  
  const data = sheet.getDataRange().getValues();
  const personnelMap = {};
  
  for (let i = 1; i < data.length; i++) {
    const name = data[i][0]; 
    const team = data[i][2]; 
    
    if (name && name.toString().trim() !== "") {
      personnelMap[name.toString().trim()] = team ? team.toString().trim() : "";
    }
  }
  
  return personnelMap;
}

function getPrefillDataByArea(areaName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let result = [];
  
  const templateSheetName = CONFIG.TEMPLATE_PREFIX + areaName;
  let sheet = ss.getSheetByName(templateSheetName);
  
  if (!sheet) {
    sheet = ss.getSheetByName(CONFIG.MASTER_DATA_SHEET_NAME);
  }

  if (sheet) {
    const range = sheet.getDataRange();
    const values = range.getValues();
    const backgrounds = range.getBackgrounds();
    const fontWeights = range.getFontWeights();
    
    if (values.length > 1) {
      const headers = values[0].map(String);
      const headerMap = {};
      headers.forEach((h, i) => headerMap[h] = i);
      const areaColIdx = headerMap["区域名称"];
      let currentScanningArea = ""; 

      for (let r = 1; r < values.length; r++) {
        const row = values[r];
        if (areaColIdx !== undefined) {
          let rowArea = String(row[areaColIdx]).trim();
          if (rowArea !== "") {
            currentScanningArea = rowArea;
          } 
          if (currentScanningArea !== areaName) {
            continue;
          }
        }

        const orderedCells = STANDARD_HEADERS.map(key => {
          const colIdx = headerMap[key];
          if (colIdx !== undefined) {
            return {
              value: row[colIdx] instanceof Date ? formatDate(row[colIdx]) : row[colIdx],
              color: backgrounds[r][colIdx] || '#ffffff',
              fontWeight: fontWeights[r][colIdx] || 'normal'
            };
          } else {
            return { value: '', color: '#ffffff', fontWeight: 'normal' };
          }
        });
        result.push({ cells: orderedCells });
      }
    }
  } 
  
  if (result.length === 0) {
    const rowsToGenerate = 5;
    for (let i = 0; i < rowsToGenerate; i++) {
      let rowCells = STANDARD_HEADERS.map((h) => {
        let color = '#ffffff';
        if (h === "班组") color = '#fcf4db';
        return { value: '', color: color, fontWeight: 'normal' };
      });
      result.push({ cells: rowCells });
    }
  }
  
  return result;
}

function submitData(payload) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) { return "服务器繁忙，请稍后重试。"; }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const area = payload.area;
    const inputHeaders = payload.headers;
    const inputData = payload.data;
    const inputColors = payload.colors;
    
    if (!inputData || inputData.length === 0) return "没有有效数据被提交。";

    const targetSheetName = CONFIG.DATA_ENTRY_PREFIX + area;
    let sheet = ss.getSheetByName(targetSheetName);
    
    if (!sheet) {
      sheet = ss.insertSheet(targetSheetName);
      sheet.getRange(1, 1, 1, inputHeaders.length).setValues([inputHeaders])
           .setBackground('#002060').setFontColor('white').setFontWeight('bold');
    }
    
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    let sheetHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
    if (sheet.getLastColumn() === 0) sheetHeaders = [];

    const colMapping = []; 
    const newHeadersToAdd = [];
    
    inputHeaders.forEach((h, i) => {
      const sheetColIndex = sheetHeaders.indexOf(h);
      if (sheetColIndex > -1) {
        colMapping[i] = sheetColIndex;
      } else {
        colMapping[i] = sheetHeaders.length + newHeadersToAdd.length;
        newHeadersToAdd.push(h);
      }
    });
    
    if (newHeadersToAdd.length > 0) {
      const startCol = sheetHeaders.length > 0 ? sheetHeaders.length + 1 : 1;
      sheet.getRange(1, startCol, 1, newHeadersToAdd.length)
           .setValues([newHeadersToAdd])
           .setBackground('#002060').setFontColor('white').setFontWeight('bold');
    }
    
    const totalWidth = Math.max(sheet.getLastColumn(), (newHeadersToAdd.length > 0 ? sheetHeaders.length + newHeadersToAdd.length : sheetHeaders.length));
    
    const outputData = inputData.map(row => {
      const newRow = new Array(totalWidth).fill("");
      row.forEach((val, idx) => {
        const targetColIdx = colMapping[idx];
        newRow[targetColIdx] = val;
      });
      return newRow;
    });
    
    const outputColors = inputColors ? inputColors.map(row => {
      const newRow = new Array(totalWidth).fill("#ffffff"); 
      row.forEach((val, idx) => {
        const targetColIdx = colMapping[idx];
        newRow[targetColIdx] = val;
      });
      return newRow;
    }) : null;

    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, outputData.length, totalWidth).setValues(outputData);
    if (outputColors) sheet.getRange(startRow, 1, outputColors.length, totalWidth).setBackgrounds(outputColors);
    
    let timeColIdx = sheetHeaders.indexOf("提交时间");
    if (timeColIdx === -1 && newHeadersToAdd.indexOf("提交时间") === -1) {
        timeColIdx = totalWidth; 
        sheet.getRange(1, timeColIdx + 1).setValue("提交时间").setBackground('#002060').setFontColor('white').setFontWeight('bold');
    } else if (timeColIdx === -1) {
        timeColIdx = sheetHeaders.length + newHeadersToAdd.indexOf("提交时间");
    }
    
    const timestamp = new Date();
    const timeData = outputData.map(() => [timestamp]);
    sheet.getRange(startRow, timeColIdx + 1, outputData.length, 1).setValues(timeData);

    return "成功！数据已保存到 Sheet: " + targetSheetName;
  } catch (e) {
    Logger.log(e);
    return "错误: " + e.message;
  } finally {
    lock.releaseLock();
  }
}

function getHistoricalData(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheetName = CONFIG.DATA_ENTRY_PREFIX + payload.area;
  const sheet = ss.getSheetByName(targetSheetName);
  
  if (!sheet) return { headers: [], data: [], colors: [] };
  
  // 使用 getDataRange 确保全量读取
  const range = sheet.getDataRange();
  const lastRow = range.getLastRow();
  
  if (lastRow < 2) return { headers: [], data: [], colors: [] };
  
  const allData = range.getValues();
  const allColors = range.getBackgrounds(); 
  
  const headers = allData[0].map(String);
  
  const dataRows = allData.slice(1);
  const colorRows = allColors.slice(1);
  
  const dateIdx = headers.indexOf("日期");
  const teamIdx = headers.indexOf("班组");
  const shiftIdx = headers.indexOf("班别");
  
  if (dateIdx === -1 || teamIdx === -1 || shiftIdx === -1) return { headers: [], data: [], colors: [] };

  const targetDateStr = payload.date;
  const targetTeam = payload.team;
  const targetShift = payload.shift;
  
  const filtered = [];
  for (let i = 0; i < dataRows.length; i++) {
    const row = dataRows[i];
    const colorRow = colorRows[i];
    
    let rowDateStr = row[dateIdx] instanceof Date ? formatDate(row[dateIdx]) : String(row[dateIdx]);
    
    if (!row[dateIdx]) rowDateStr = "";

    const dateMatch = rowDateStr === targetDateStr;
    const teamMatch = !targetTeam || String(row[teamIdx]) === targetTeam;
    const shiftMatch = !targetShift || String(row[shiftIdx]) === targetShift;
    
    if (dateMatch && teamMatch && shiftMatch) {
      filtered.push({ row: row, colors: colorRow });
    }
  }
  
  // V16.0 核心修改: 严格只返回 STANDARD_HEADERS (15列)，不再附加任何统计列
  const displayHeaders = [...STANDARD_HEADERS];
  
  const finalData = [];
  const finalColors = [];
  
  filtered.forEach(item => {
    const rowData = [];
    const rowColors = [];
    
    displayHeaders.forEach(key => {
      const colIdx = headers.indexOf(key);
      let val = (colIdx > -1) ? item.row[colIdx] : "";
      let colColor = (colIdx > -1) ? item.colors[colIdx] : "#ffffff";
      
      if (key === "日期" && val instanceof Date) val = formatDate(val);
      
      rowData.push(val);
      rowColors.push(colColor);
    });
    
    finalData.push(rowData);
    finalColors.push(rowColors);
  });

  return { headers: displayHeaders, data: finalData, colors: finalColors };
}

function sendEditRequestEmail(payload) {
  try {
    const subject = `[修改申请] ${payload.area} - ${payload.date}`;
    const body = `收到数据修改申请：\n区域: ${payload.area}\n日期: ${payload.date}\n班组: ${payload.team}\n班别: ${payload.shift}\n请管理员核实。`;
    MailApp.sendEmail({to: CONFIG.ADMIN_EMAIL, subject: subject, body: body});
    return "修改申请邮件已发送给管理员。";
  } catch (e) {
    throw new Error("邮件发送失败: " + e.message);
  }
}

function formatDate(date) {
  if (!date) return "";
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}
