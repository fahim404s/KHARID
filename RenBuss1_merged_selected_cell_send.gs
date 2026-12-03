function autoSyncBusNumbers() {
  const docId = "1eA7NYw3kQz-XLi_ymVFZlZOfhhK9JxjB7mudqKv4JLU";
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sheet37");
  if (!sheet) throw new Error('Sheet37 not found');
  const docContent = DocumentApp.openById(docId).getBody().getText();
  const uniqueNumbers = [...new Set(docContent.match(/\b55\d{2}\b/g) || [])];
  sheet.getRange("B2:B62").clearContent();
  if (uniqueNumbers.length) sheet.getRange(2, 2, Math.min(uniqueNumbers.length, 61), 1).setValues(uniqueNumbers.slice(0,61).map(n => [n]));
  console.log(`Updated ${uniqueNumbers.length} bus numbers`);
}

function createTrigger() {
  // Avoid creating duplicate hourly triggers for the same function.
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoSyncBusNumbers').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoSyncBusNumbers').timeBased().everyHours(1).create();
}


function transferWithColor() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName('Sheet37');
  const targetSheet = ss.getSheetByName('Sheet36');
  if (!sourceSheet || !targetSheet) throw new Error('Sheet37 or Sheet36 not found');
  const sourceRange = sourceSheet.getRange('B2:B62');
  const values = sourceRange.getValues().slice(0, 60);
  const backgrounds = sourceRange.getBackgrounds().slice(0, 60);
  const fontColors = sourceRange.getFontColors().slice(0, 60);
  [['D5:D24',0],['H5:H24',20],['L5:L24',40]].forEach(([a1,offset]) => {
    const r = targetSheet.getRange(a1);
    r.setValues(values.slice(offset, offset+20));
    r.setBackgrounds(backgrounds.slice(offset, offset+20));
    r.setFontColors(fontColors.slice(offset, offset+20));
  });
}

function toggleRange1() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (sheet.isColumnHiddenByUser(10)) sheet.showColumns(10, 4); else sheet.hideColumns(10, 4);
}
function toggleRange2() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (sheet.isColumnHiddenByUser(14)) sheet.showColumns(14, 2); else sheet.hideColumns(14, 2);
}


function transferBusNumbers() {
  const sourceSpreadsheetId = "1meuW5h4CZPupc10IJmy_ufGm_4CMH7U6dAZwOx3Wvpk";
  const destinationSpreadsheetId = "1ySvgoYGqOaxywtHOA501gZH8tB_fa21OEYCRXLUR_RI";
  const destinationSheetName = "Oversikt dash";
  const destinationStartCell = "AW8";
  try {
    const sourceSheet = SpreadsheetApp.openById(sourceSpreadsheetId).getSheetByName("Sheet37");
    if (!sourceSheet) throw new Error('Source Sheet37 not found');
    const destinationSheet = SpreadsheetApp.openById(destinationSpreadsheetId).getSheetByName(destinationSheetName);
    if (!destinationSheet) throw new Error(`Destination sheet "${destinationSheetName}" not found`);
    const data = sourceSheet.getRange("B2:B62").getValues().filter(row => row[0] !== "");
    if (!data.length) return;
    const destRange = destinationSheet.getRange(destinationStartCell).offset(0,0,data.length,1);
    if (destRange.getValues().some(row => row[0] !== "")) {
      Logger.log("Destination already contains values; no overwrite performed.");
    } else {
      destRange.setValues(data);
      Logger.log("Bus numbers transferred.");
    }
  } catch (err) { Logger.log(`Transfer error: ${err.message}`); }
}


// One unified onEdit: formatting only. Sending is manual via sendSelectedBus().
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== "Sheet36") return;
  applyFormat(sheet, "C", "D");
  applyFormat(sheet, "G", "H");
  applyFormat(sheet, "K", "L");
}


function checkBusesArrival() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sheet36");
  if (!sheet) throw new Error("Sheet36 not found");
  const TARGET_LAT = 59.389722, TARGET_LNG = 5.334889, RADIUS = 150;
  const blocks = [{busCol:"D",linkCol:"E"},{busCol:"H",linkCol:"I"},{busCol:"L",linkCol:"M"}];
  blocks.forEach(b => {
    for (let r=5;r<=24;r++) {
      const link = sheet.getRange(`${b.linkCol}${r}`).getValue();
      if (!link) continue;
      const match = String(link).match(/c=([\d.]+),([\d.]+)/);
      if (!match) continue;
      const lat = parseFloat(match[1]), lng = parseFloat(match[2]);
      if (haversine(TARGET_LAT,TARGET_LNG,lat,lng) <= RADIUS) sheet.getRange(`${b.busCol}${r}`).setBackground("black").setFontColor("white");
    }
  });
}
function haversine(lat1,lon1,lat2,lon2) {
  const R=6371000, dLat=(lat2-lat1)*Math.PI/180, dLon=(lon2-lon1)*Math.PI/180;
  const a=Math.sin(dLat/2)**2+Math.cos(lat1*Math.PI/180)*Math.cos(lat2*Math.PI/180)*Math.sin(dLon/2)**2;
  return R*2*Math.atan2(Math.sqrt(a),Math.sqrt(1-a));
}
function applyFormat(sheet,checkColLetter,targetColLetter) {
  const startRow=5,numRows=20;
  const checkCol=sheet.getRange(checkColLetter+"1").getColumn(), targetCol=sheet.getRange(targetColLetter+"1").getColumn();
  const checks=sheet.getRange(startRow,checkCol,numRows,1).getValues();
  const weights=[],styles=[],lines=[];
  for(let i=0;i<numRows;i++) {
    if(checks[i][0]===true){weights.push(["bold"]);styles.push(["italic"]);lines.push(["line-through"]);}
    else {weights.push(["normal"]);styles.push(["normal"]);lines.push(["none"]);}
  }
  const target=sheet.getRange(startRow,targetCol,numRows,1);
  target.setFontWeights(weights);target.setFontStyles(styles);target.setFontLines(lines);
}
function resetAllCheckboxes() {
  const sheet=SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sheet36");
  if(!sheet) throw new Error("Sheet36 not found");
  ["C5:C24","G5:G24","K5:K24"].forEach(a1=>sheet.getRange(a1).setValue(false));
  applyFormat(sheet,"C","D");applyFormat(sheet,"G","H");applyFormat(sheet,"K","L");
}

function linkBusNumbers_Sheet36() {
  const sheet=SpreadsheetApp.getActive().getSheetByName("Sheet36");
  if(!sheet) return;
  ["D5:D24","H5:H24","L5:L24","O32:O32"].forEach(a1=>{
    const range=sheet.getRange(a1), values=range.getValues();
    const rich=values.map(row=>{
      const v=row[0];
      if(!v||!/^\d+$/.test(String(v))) return [SpreadsheetApp.newRichTextValue().setText(v?String(v):"").build()];
      const url="https://kart.kolumbus.no/?c=59.414491,5.266850,16&p="+v;
      return [SpreadsheetApp.newRichTextValue().setText(String(v)).setLinkUrl(url).build()];
    });
    range.setRichTextValues(rich);
  });
}


// Send the bus number from the currently selected cell (D, H, or L; rows 5-24).
// Does not use checkboxes, colors, or change the selected cell's formatting.
function sendSelectedBus() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    SpreadsheetApp.getUi().alert("ارسال دیگری در حال انجام است. دوباره تلاش کن.");
    return;
  }
  try {
    const source = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Sheet36");
    if (!source) throw new Error("Sheet36 پیدا نشد.");

    const activeRange = source.getActiveRange();
    if (!activeRange || activeRange.getNumRows() !== 1 || activeRange.getNumColumns() !== 1) {
      SpreadsheetApp.getUi().alert("ابتدا روی یک سلول شماره اتوبوس کلیک کن.");
      return;
    }
    const row = activeRange.getRow();
    const col = activeRange.getColumn();
    const validBusColumn = [4, 8, 12].includes(col); // D, H, L
    if (row < 5 || row > 24 || !validBusColumn) {
      SpreadsheetApp.getUi().alert("ابتدا روی شماره اتوبوس در ستون D، H یا L (ردیف 5 تا 24) کلیک کن.");
      return;
    }
    const busNumber = activeRange.getValue();
    if (busNumber === "" || busNumber === null) {
      SpreadsheetApp.getUi().alert("سلول انتخاب‌شده شماره اتوبوس ندارد.");
      return;
    }

    const dateTime = source.getRange("B1").getValue();
    const personnel = source.getRange("H2").getValue();
    const tasks = source.getRange("B3").getDisplayValue();

    const targetId = "1cfTy6GW8ClOqQ2mAZIAywqB7THfk5dL7zqBT_ocKtbk";
    const targetSheet = SpreadsheetApp.openById(targetId).getSheetByName("Sheet1");
    if (!targetSheet) throw new Error("Sheet1 در فایل مقصد پیدا نشد.");

    const nextRow = Math.max(2, targetSheet.getLastRow() + 1);
    targetSheet.getRange(nextRow, 1, 1, 4).setValues([[dateTime, busNumber, personnel, tasks]]);
    SpreadsheetApp.getUi().alert("اتوبوس " + busNumber + " با موفقیت ارسال شد.");
  } catch (err) {
    SpreadsheetApp.getUi().alert("ارسال ناموفق: " + err.message);
  } finally {
    lock.releaseLock();
  }
}

function sendSelectedCellsContentOnly() {
  const sheet=SpreadsheetApp.getActiveSpreadsheet().getActiveSheet(), rangeList=sheet.getActiveRangeList();
  if(!rangeList){SpreadsheetApp.getUi().alert("اول چند تا سلول انتخاب کن.");return;}
  const allowedA1=["D5:D24","H5:H24","L5:L24","O22:O22"];
  const allowedRects=allowedA1.map(a1=>{const r=sheet.getRange(a1);return {row:r.getRow(),col:r.getColumn(),numRows:r.getNumRows(),numCols:r.getNumColumns()};});
  const valuesToSend=[];
  rangeList.getRanges().forEach(r=>{
    const rRow=r.getRow(),rCol=r.getColumn(),rRows=r.getNumRows(),rCols=r.getNumColumns();
    allowedRects.forEach(a=>{
      const startRow=Math.max(rRow,a.row),endRow=Math.min(rRow+rRows-1,a.row+a.numRows-1),startCol=Math.max(rCol,a.col),endCol=Math.min(rCol+rCols-1,a.col+a.numCols-1);
      if(startRow<=endRow&&startCol<=endCol) for(let i=startRow;i<=endRow;i++) for(let j=startCol;j<=endCol;j++){const v=sheet.getRange(i,j).getValue();if(v!==""&&v!==null&&v!==undefined)valuesToSend.push(String(v));}
    });
  });
  if(!valuesToSend.length){SpreadsheetApp.getUi().alert("از محدوده‌های مجاز چیزی انتخاب نشده.");return;}
  MailApp.sendEmail("fahim404@gmail.com","ارسال محتویات سلول‌های انتخاب‌شده",valuesToSend.join("\n"));
  SpreadsheetApp.getUi().alert("ایمیل ارسال شد.");
}
function onOpen() {
  const ui=SpreadsheetApp.getUi();
  ui.createMenu("ارسال ایمیل").addItem("ارسال سلول‌های انتخاب‌شده","sendSelectedCellsContentOnly").addToUi();
  ui.createMenu("Bus Send").addItem("Send selected bus","sendSelectedBus").addToUi();
}
