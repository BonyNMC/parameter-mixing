/** LodashGS library: 1SQ0PlSMwndIuOAgtVJdjxsuXueECtY9OGejVDS37ckSVbMll73EXf2PW */
const SHEET_ID = "1bJx729hE36h2YctdTDKkD9aQxiBIuFSg4C4obdqERcE";
const ss = SpreadsheetApp.openById(SHEET_ID);

// --- CONFIG AUGMENTIR ---
const APP_KEY = '69091b790253df048876a1e8';
const SERVER_ENDPOINT = 'https://app.augmentir.com';
const SETUP_SHEET_NAME = 'SETUP';
const DATA_SHEET_NAME = 'DATA';
const LIMIT = 1000;
const DEFAULT_HEADERS = [
  "jobId", "jobEventUrl", "procedureId", "title", "publishState", "procedureVersion", "status",
  "createdAt", "startedAt", "updatedAt", "completedAt", "stationId", "isExpired", 
  "minutesRemaining", "approxMinutesElapsed", "cardInTask", "cardsInTask", "unitNumber", "unitCount",
];
const _ = LodashGS.load();
const CONFIG_RANGE = {
  PROCEDURE: { NAME: 'C2', ID: 'C3' },
  STATUS: { CREATED: 'C4', INPROGRESS: 'C5', PAUSED: 'C6', CANCELLED: 'C7', COMPLETED: 'C8' },
  PUBLISH_STATE: { PRODUCTION: 'C9', PREPRODUCTION: 'C10', DRAFT: 'C11' },
  START_DATE: 'C12', END_DATE: 'C13', LOCK_HEADERS: 'C14', INCLUDE_EXPIRED_JOBS: 'C15',
};

// =====================================================================
// PHẦN 1: WEB APP & LOGIC TRA CỨU THÔNG SỐ
// =====================================================================

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Hệ thống tra cứu Thông số Máy')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getInitialFilters() {
  const sheet = ss.getSheetByName("THÔNG SỐ");
  // Lấy toàn bộ dữ liệu thay vì chỉ 3 cột để có thể đọc được cột M (Trạng thái)
  const data = sheet.getDataRange().getValues();
  
  let filters = { machines: [], products: {}, colors: {} };
  
  // Vòng lặp bắt đầu từ 1 để bỏ qua dòng tiêu đề
  for (let i = 1; i < data.length; i++) {
    let row = data[i];
    let machine = row[1], product = row[2], color = row[3], status = row[12]; // Cột M là index 12
    
    if (!machine) continue;
    
    // ĐIỀU KIỆN MỚI: Chỉ lấy các dòng có trạng thái "Đang sử dụng" hoặc "Backup"
    if (status !== "Đang sử dụng" && status !== "Backup") continue;
    
    if (!filters.machines.includes(machine)) filters.machines.push(machine);
    
    if (!filters.products[machine]) filters.products[machine] = [];
    if (!filters.products[machine].includes(product)) filters.products[machine].push(product);
    
    let prodKey = machine + "_" + product;
    if (!filters.colors[prodKey]) filters.colors[prodKey] = [];
    if (!filters.colors[prodKey].includes(color)) filters.colors[prodKey].push(color);
  }
  
  return filters;
}

function getRecipeData(machine, product, color) {
  const sheet = ss.getSheetByName("THÔNG SỐ");
  const data = sheet.getDataRange().getValues();
  let results = [];
  
  // XÁC ĐỊNH SỐ CHỮ SỐ THẬP PHÂN TÙY THEO MÁY
  let numDecimals = (machine === "M05") ? 1 : 2; 
  
  for (let i = 1; i < data.length; i++) {
    let row = data[i];
    let status = row[12]; // Cột M (Trạng thái)
    
    // ĐIỀU KIỆN MỚI: Bổ sung check trạng thái trước khi đẩy data ra bảng
    if (row[1] == machine && row[2] == product && row[3] == color && (status === "Đang sử dụng" || status === "Backup")) {
      results.push({
        maVatTu: row[4],
        loai: row[5],
        // ĐÃ CẬP NHẬT: Làm tròn 1 số cho M05, 2 số cho máy khác
        thongSo: typeof row[6] === 'number' ? parseFloat(row[6].toFixed(numDecimals)) : row[6],
        klLayMau: row[7] || 0,
        phanTram: row[8] || 0,
        batchMoiNhat: row[11],
        machine: row[1]
      });
    }
  }
  return results;
}

// ĐÃ UPDATE: Bỏ điều kiện product và color khi lọc Batch cũ
function getBatchesAndRecalculate(machine, maVatTu, klLayMau, phanTram, loai, product, color) {
  const dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
  const data = dataSheet.getDataRange().getValues();
  
  const COL_BATCH = 21; // Cột V
  const COL_MACHINE = 50; // Cột AY
  const COL_MATERIAL = 20; // Cột U
  const COL_STATUS = 62; // Cột BK
  const COL_HZ = 22; // Cột W
  const COL_WEIGHT = 44; // Cột AS
  
  let availableBatches = [];
  
  // XÁC ĐỊNH SỐ CHỮ SỐ THẬP PHÂN TÙY THEO MÁY
  let numDecimals = (machine === "M05") ? 1 : 2; 
  
  for (let i = 1; i < data.length; i++) {
    let row = data[i];
    
    // ĐÃ UPDATE: Chỉ kiểm tra Máy, Mã vật tư và Trạng thái Approve (Bỏ qua Sản phẩm và Màu)
    if (row[COL_MACHINE] == machine && 
        row[COL_MATERIAL] == maVatTu && 
        row[COL_STATUS] == "Approve") {
          
      let hz = parseFloat(row[COL_HZ]) || 0;
      let weight = parseFloat(row[COL_WEIGHT]) || 0;
      let thongSoMoi = 0;
      
      if (machine === "M07" || machine === "M08" || machine === "M06" || loai === "Recycle") {
        thongSoMoi = phanTram;
      } else {
        if (weight > 0) thongSoMoi = (klLayMau * hz) / weight;
      }
      
      availableBatches.push({
        batchId: row[COL_BATCH],
        hz: hz,
        weight: weight,
        newThongSo: thongSoMoi.toFixed(numDecimals) // Đã cập nhật làm tròn theo cấu hình máy
      });
    }
  }
  return availableBatches.reverse(); 
}

function triggerUpdateFromApp() {
  try {
    let newRows = update(); // Lấy trực tiếp danh sách các dòng mới vừa kéo về từ Augmentir
    let logMessage = "Không có dữ liệu mới cập nhật từ hệ thống.";
    
    if (newRows && newRows.length > 0) {
      logMessage = processBackendThongSo(newRows); // Chỉ truyền các dòng mới vào hàm xử lý thông số
    }
    
    return { success: true, message: "Cập nhật lúc " + new Date().toLocaleTimeString() + ". " + logMessage };
  } catch (error) {
    return { success: false, message: "Lỗi cập nhật: " + error.message };
  }
}

// =====================================================================
// PHẦN MỚI: XỬ LÝ THÔNG SỐ BACKEND VÀ GHI LOG
// =====================================================================

function processBackendThongSo(newRows) {
  // 1. CHỈ quét trên tập dữ liệu mới (newRows) để lấy Batch hợp lệ mới nhất
  let latestValidData = {}; 
  
  for (let i = 0; i < newRows.length; i++) {
    let row = newRows[i];
    let material = row[20]; // Cột U
    let batch = row[21];    // Cột V
    let hz = row[22];       // Cột W
    let weight = row[44];   // Cột AS
    let machine = row[50];  // Cột AY
    let performer = row[54]; // Cột BC (Người thực hiện)
    let status = row[62];   // Cột BK
    
    // Chuẩn hóa biến status để tránh lỗi dư khoảng trắng hoặc khác biệt hoa/thường
    let isApprove = status ? status.toString().trim().toLowerCase() === "approve" : false;
    
    // Chỉ lọc theo Máy và Vật Tư (Bỏ Product, Color)
    if (machine && material && batch && hz !== "" && weight !== "" && isApprove) {
      // Key chuẩn xác: Máy_VatTu
      let key = machine + "_" + material;
      
      // Dòng ở dưới (mới hơn) sẽ ghi đè dòng ở trên
      latestValidData[key] = {
        batch: batch,
        hz: parseFloat(hz),
        weight: parseFloat(weight),
        performer: performer // Lưu thêm người thực hiện
      };
    }
  }
  
  // Nếu quét hết đống dữ liệu mới mà không có cái nào Approve thì dừng sớm luôn
  if (Object.keys(latestValidData).length === 0) {
    return "Có dữ liệu mới kéo về nhưng không có dòng nào đạt trạng thái Approve.";
  }
  
  // 2. Quét sheet THÔNG SỐ để đối chiếu và cập nhật
  const tsSheet = ss.getSheetByName("THÔNG SỐ");
  if (!tsSheet) return "Không tìm thấy sheet THÔNG SỐ";
  
  const tsRange = tsSheet.getRange(2, 1, tsSheet.getLastRow() - 1, tsSheet.getLastColumn());
  const tsValues = tsRange.getValues();
  
  let logs = [];
  let updateCount = 0;
  
  for (let i = 0; i < tsValues.length; i++) {
    let row = tsValues[i];
    let machine = row[1];   // Cột B
    let sp = row[2];        // Cột C
    let mau = row[3];       // Cột D
    let material = row[4];  // Cột E
    let loai = row[5];      // Cột F
    let h_val = parseFloat(row[7]) || 0; // Cột H
    let i_val = parseFloat(row[8]) || 0; // Cột I
    let rowStatus = row[12]; // Cột M (Trạng thái)
    
    // Bỏ qua các dòng đang Review hoặc Ngưng sử dụng
    if (rowStatus !== "Đang sử dụng" && rowStatus !== "Backup") continue;
    
    // Đối chiếu bằng Key (Máy + Vật Tư)
    let key = machine + "_" + material;
    
    if (latestValidData[key]) {
      let newData = latestValidData[key];
      
      let oldG = row[6]; // Cột G (Thông số)
      let oldJ = row[9]; // Cột J
      let oldK = row[10]; // Cột K
      let oldL = row[11]; // Cột L
      
      // Nếu Batch mới nhất từ DATA khác với Batch hiện tại trong THÔNG SỐ -> Cần cập nhật
      if (oldL != newData.batch || oldJ != newData.hz || oldK != newData.weight) {
        
        let newG = "";
        
        if (machine === "M07" || machine === "M08" || machine === "M06" || loai === "Recycle") {
          newG = i_val;
        } else {
          if (newData.weight > 0) newG = (h_val * newData.hz) / newData.weight;
        }
        
        // ĐÃ CẬP NHẬT: Làm tròn 1 số thập phân cho máy M05 và 2 số cho các máy khác
        if (newG !== "") {
          let numDecimals = (machine === "M05") ? 1 : 2;
          newG = parseFloat(newG.toFixed(numDecimals));
        }
        
        // --- LOGIC CẢNH BÁO VƯỢT NGƯỠNG 99 ---
        if (newG > 99) {
          let alertMessage = `⚠️ *CẢNH BÁO TẦN SỐ VƯỢT NGƯỠNG (99)* ⚠️\n` +
                             `- Máy trộn: ${machine}\n` +
                             `- Sản phẩm: ${sp} (Màu: ${mau})\n` +
                             `- Mã vật tư: ${material}\n` +
                             `- Thông số vừa tính: *${newG.toFixed(2)}*\n` +
                             `👉 *Đề nghị Area Leader / Technician kiểm tra và thực hiện lấy mẫu dữ liệu lại.*`;
          sendChatAlert(alertMessage);
        }
        
        // Ghi đè số liệu mới vào mảng dữ liệu
        tsValues[i][6] = newG;
        tsValues[i][9] = newData.hz;
        tsValues[i][10] = newData.weight;
        tsValues[i][11] = newData.batch;
        
        // Tạo dòng Log (Đã bổ sung Người Thực Hiện)
        logs.push([
          new Date(), machine, sp, mau, material,
          oldL, newData.batch,       
          oldJ, newData.hz,          
          oldK, newData.weight,      
          oldG, newG,
          newData.performer          
        ]);
        updateCount++;
      }
    }
  }
  
  // 3. Nếu có cập nhật, ghi dữ liệu mới lên sheet THÔNG SỐ và lưu LOG
  if (updateCount > 0) {
    tsRange.setValues(tsValues);
    
    // Xử lý ghi Log
    let logSheet = ss.getSheetByName("TRACKING_LOG");
    if (!logSheet) {
      logSheet = ss.insertSheet("TRACKING_LOG");
      logSheet.appendRow(['Thời gian', 'Máy Trộn', 'Sản Phẩm', 'Màu', 'Mã Vật Tư', 'Batch Cũ', 'Batch Mới', 'Hz Cũ', 'Hz Mới', 'KLTB Cũ', 'KLTB Mới', 'Thông Số Cũ', 'Thông Số Mới', 'Người Thực Hiện']);
      logSheet.getRange("A1:N1").setBackground("#4a86e8").setFontColor("white").setFontWeight("bold");
      logSheet.setFrozenRows(1);
    } else {
      // Đảm bảo cập nhật thêm cột "Người Thực Hiện" vào header nếu sheet đã tồn tại từ trước
      if (logSheet.getRange("N1").getValue() === "") {
        logSheet.getRange("N1").setValue("Người Thực Hiện").setBackground("#4a86e8").setFontColor("white").setFontWeight("bold");
      }
    }
    
    // Ghi nhiều dòng log cùng lúc
    logSheet.getRange(logSheet.getLastRow() + 1, 1, logs.length, logs[0].length).setValues(logs);
  }
  
  return `Đã tính toán và cập nhật ${updateCount} thông số mới.`;
}

// --- HÀM GỬI CẢNH BÁO QUA NHÓM CHAT (WEBHOOK) ---
function sendChatAlert(message) {
  // Đã cập nhật Webhook URL Google Chat của công ty bạn
  const WEBHOOK_URL = "https://chat.googleapis.com/v1/spaces/AAAA_BQmvKU/messages?key=AIzaSyDdI0hCZtE6vySjMm-WEfRq3CPzqKqqsHI&token=RzOjinoknjv-yyZhSQjzDv3T9bdzNSVYxFWW6zHissw"; 
  
  // Nếu chưa có Webhook thì bỏ qua không gửi để tránh lỗi
  if (WEBHOOK_URL === "YOUR_WEBHOOK_URL_HERE" || WEBHOOK_URL === "") return;
  
  // Payload cấu hình mặc định cho Google Chat / Slack (có thể cần chỉnh tùy vào ứng dụng chat)
  const payload = {
    "text": message
  };
  
  const options = {
    "method": "POST",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };
  
  try {
    UrlFetchApp.fetch(WEBHOOK_URL, options);
  } catch (error) {
    console.error("Lỗi gửi tin nhắn cảnh báo: " + error.message);
  }
}

// =====================================================================
// PHẦN 2: LOGIC AUGMENTIR
// =====================================================================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Augmentir')
    .addItem('Update', 'update')
    .addSeparator()
    .addSubMenu(ui.createMenu('Clear')
      .addItem('Clear Updated From', 'clearUpdatedFrom')
      .addItem('Clear Data', 'clearData')
      .addItem('Clear Headers', 'clearHeaders'))
    .addToUi();
}

function clearUpdatedFrom() {
  const configSheet = ss.getSheetByName(SETUP_SHEET_NAME);
  configSheet.getRange(CONFIG_RANGE.START_DATE).activate();
  configSheet.getRange(CONFIG_RANGE.START_DATE).clearContent();
}

function clearData() {
  const dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
  dataSheet.activate();
  if (dataSheet.getLastRow() < 2) return;
  dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, dataSheet.getLastColumn()).clear();
}

function clearHeaders() {
  const dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
  dataSheet.activate();
  dataSheet.getRange(1, 1, 1, dataSheet.getLastColumn()).clear();
}

function update() {
  const configSheet = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!configSheet) throw new Error(`Không tìm thấy Sheet '${SETUP_SHEET_NAME}'`);

  const procedureName = configSheet.getRange(CONFIG_RANGE.PROCEDURE.NAME).getValue();
  const procedureId = configSheet.getRange(CONFIG_RANGE.PROCEDURE.ID).getValue();

  if (procedureName && procedureId) {
    throw new Error(`Không thể chỉ định đồng thời 'Procedure Name' và 'Procedure ID'`);
  }

  const startDate = configSheet.getRange(CONFIG_RANGE.START_DATE).getValue();
  const endDate = configSheet.getRange(CONFIG_RANGE.END_DATE).getValue();

  let posibleMore = true;
  let lastupdated = startDate || new Date(1999, 1, 1);

  let dataSheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!dataSheet) dataSheet = ss.insertSheet(DATA_SHEET_NAME);

  let allNewData = []; // Khai báo mảng chứa dữ liệu mới ở lần chạy này

  while (posibleMore) {
    const response = _getJobsFromProcedure({
      procedureId,
      procedureName,
      startDate: new Date(new Date(lastupdated).getTime() + 1).toISOString(),
      endDate: endDate ? new Date(endDate).toISOString() : undefined,
    });

    posibleMore = response.possiblyMore || false;
    for (const job of response.actualResults) {
      const _updatedAt = new Date(job.updatedAt);
      if (_updatedAt > lastupdated) lastupdated = new Date(_updatedAt);
    }

    // Nếu không kéo được data nào nữa thì ngưng
    if (response.actualResults.length === 0) break; 
    
    // Thu thập các dòng data đã qua xử lý (newData) trả về từ writeData
    let batchData = writeData(response.actualResults);
    if (batchData && batchData.length > 0) {
      allNewData = allNewData.concat(batchData);
    }
  }
  
  return allNewData; // Trả mảng này về lại cho hàm triggerUpdateFromApp
}

function writeData(actualResults) {
  const configSheet = ss.getSheetByName(SETUP_SHEET_NAME);
  const statusCreated = configSheet.getRange(CONFIG_RANGE.STATUS.CREATED).getValue();
  const statusInProgress = configSheet.getRange(CONFIG_RANGE.STATUS.INPROGRESS).getValue();
  const statusPaused = configSheet.getRange(CONFIG_RANGE.STATUS.PAUSED).getValue();
  const statusCancelled = configSheet.getRange(CONFIG_RANGE.STATUS.CANCELLED).getValue();
  const statusCompleted = configSheet.getRange(CONFIG_RANGE.STATUS.COMPLETED).getValue();
  const publishStateProduction = configSheet.getRange(CONFIG_RANGE.PUBLISH_STATE.PRODUCTION).getValue();
  const publishStatePreProduction = configSheet.getRange(CONFIG_RANGE.PUBLISH_STATE.PREPRODUCTION).getValue();
  const publishStateDraft = configSheet.getRange(CONFIG_RANGE.PUBLISH_STATE.DRAFT).getValue();
  const includeExpiredJobs = configSheet.getRange(CONFIG_RANGE.INCLUDE_EXPIRED_JOBS).getValue();

  const dataSet = actualResults.filter(x => [
    statusCreated ? 'created' : undefined,
    statusInProgress ? 'in-progress' : undefined,
    statusPaused ? 'paused' : undefined,
    statusCancelled ? 'cancelled' : undefined,
    statusCompleted ? 'completed' : undefined,
  ].includes(x.status))
    .filter(x => [
      publishStateProduction ? 'production' : undefined,
      publishStatePreProduction ? 'pre-production' : undefined,
      publishStateDraft ? 'draft' : undefined,
    ].includes(x.publishState))
    .filter(x => {
      if (includeExpiredJobs) return true;
      return x.isExpired === false;
    });

  const sheet = ss.getSheetByName(DATA_SHEET_NAME);
  const lockHeaders = configSheet.getRange(CONFIG_RANGE.LOCK_HEADERS).getValue();
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  let headers = [...DEFAULT_HEADERS];

  if (lastRow > 0 && lastColumn > 0) {
    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  }

  if (JSON.stringify(headers.slice(0, DEFAULT_HEADERS.length)) !== JSON.stringify(DEFAULT_HEADERS)) {
    throw new Error('Headers mặc định đã bị thay đổi, không thể tiếp tục');
  }

  const newData = [];

  const formatValue = (v) => {
    if (v instanceof Array) return v.join('\n');
    if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(v)) return new Date(v);
    return v;
  }

  for (const job of dataSet) {
    for (let i = 0; i < (job.data.unitData?.length || 1); i++) {
      const row = [];
      const unitData = job.data.unitData[i];
      const obj = {
        ..._.mapValues(_.pick(job, DEFAULT_HEADERS), formatValue),
        unitCount: i + 1,
        ..._.mapValues(_.mapKeys(unitData, (v, k) => `unitData.${k}`), formatValue),
        ..._.mapValues(_.mapKeys(job.data, (v, k) => `data.${k}`), formatValue),
      };
      delete obj.unitData;

      const pickByDefaultHeaders = _.pick(obj, headers);

      for (const h of Object.keys(pickByDefaultHeaders)) {
        const index = headers.indexOf(h);
        if (index >= 0) row[index] = pickByDefaultHeaders[h];
      }

      if (!lockHeaders) {
        const pickByNewHeaders = _.omit(obj, [...headers, 'data.unitData']);
        headers.push(...Object.keys(pickByNewHeaders));
        row.push(...Object.values(pickByNewHeaders));
      }
      newData.push(row);
    }
  }

  const headersRange = sheet.getRange(1, 1, 1, headers.length);
  const defaultHeaderRange = sheet.getRange(1, 1, 1, DEFAULT_HEADERS.length);

  headersRange.setValues([headers]).setBackground('#b9f79c').setFontColor('blue').setFontWeight('bold');
  defaultHeaderRange.setBackground('black').setFontColor('white').setFontWeight('bold');
  sheet.setFrozenRows(1);

  let currentData = [];
  if (sheet.getLastRow() >= 2) currentData = sheet.getRange('A2:S' + sheet.getLastRow()).getValues();

  const needToUpdatedList = [];
  const newRowList = [];

  const jobIdIndex = headers.indexOf('jobId');
  const updatedAtIndex = headers.indexOf('updatedAt');
  const unitCountIndex = headers.indexOf('unitCount');

  for (const _newRow of newData) {
    const jobId = _newRow[jobIdIndex];
    const updatedAt = _newRow[updatedAtIndex];
    const unitCount = _newRow[unitCountIndex];
    const currentRowIndex = currentData.findIndex(x => x[jobIdIndex] == jobId && x[unitCountIndex] == unitCount);
    
    if (currentRowIndex >= 0) {
      const currentRow = currentData[currentRowIndex];
      const currentRowUpdatedAt = currentRow[updatedAtIndex];

      if (new Date(currentRowUpdatedAt).getTime() !== new Date(updatedAt).getTime()) {
        needToUpdatedList.push({
          rowIndex: currentRowIndex + 2,
          values: _newRow,
        });
      }
      continue;
    }
    newRowList.push(_newRow);
  }

  for (const item of needToUpdatedList) {
    const values = [...item.values];
    values.length = headers.length;
    sheet.getRange(item.rowIndex, 1, 1, headers.length).setValues([values]);
    console.log('-> Row #' + item.rowIndex + ' has been updated!');
  }

  newRowList.forEach(x => x.length = headers.length);

  if (newRowList.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, newRowList.length, headers.length).setValues(newRowList);
    console.log('=> ' + newRowList.length + ' new row(s) added!')
  }

  if (actualResults.length > 0) {
    configSheet.getRange(CONFIG_RANGE.START_DATE).setValue(new Date(_.maxBy(actualResults, 'updatedAt').updatedAt));
  }
  
  // TRẢ VỀ DỮ LIỆU ĐÃ LỌC VÀ XỬ LÝ (Để dùng tiếp trong hàm Thông Số)
  return newData; 
}

function _getJobsFromProcedure({ procedureId, procedureName, startDate, endDate }) {
  const options = {
    method: "POST",
    excludeArchived: true,
    payload: JSON.stringify({
      procedureId: procedureId || '',
      procedureName: procedureName || '',
      startDate: startDate || '',
      endDate: endDate || '',
      status: '',
      excludeArchived: true,
      limit: 100,
      pagingupdate: true,
    }),
    followRedirects: true,
    muteHttpExceptions: true,
    headers: { "X-aug-api-key": APP_KEY, "Content-Type": "application/json" }
  };

  const response = UrlFetchApp.fetch(SERVER_ENDPOINT + '/rest/v1/GetJobsFromProcedure', options);
  Utilities.sleep(1000);
  const statuscode = response.getResponseCode();
  const responseText = response.getContentText();
  if (statuscode !== 200) {
    throw new Error('Có lỗi xảy ra: ' + responseText);
  }

  return JSON.parse(response.getContentText());
}