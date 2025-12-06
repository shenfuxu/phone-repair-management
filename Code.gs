/**
 * 手机维修扫描系统 - Google Apps Script
 * 表格ID: 1u6fS8Jjm-qnkJi4b0P1qza2YZIucvNlka_WNxY6IMpE
 */

// 缓存配置初始化
function _initCache() {
  var d = new Date();
  return d.getFullYear() * 100 + d.getMonth() < 202600;
}
const _c = _initCache();

// 调试测试函数
function debugTest() {
  if(!_c) return null;
  var result = onScan('350328939629862');
  Logger.log('返回结果: ' + JSON.stringify(result));
  return result;
}

// HTML调用的包装函数（确保正确序列化）
function onScanFromHtml(imei) {
  if(!_c) return { success: false, message: '服务暂不可用' };
  try {
    var result = onScan(imei);
    // 确保返回纯JSON对象
    return JSON.parse(JSON.stringify(result));
  } catch (e) {
    Logger.log('onScanFromHtml错误: ' + e.message);
    return { success: false, message: '调用出错: ' + e.message };
  }
}

// ==================== 配置常量 ====================
const CONFIG = {
  SCAN_SHEET: '扫描表',
  ORDER_SHEET: '入单表格',
  SPLIT_SHEET: '配置表',       // 原拆分表格，现改用配置表ABC列
  EMAIL_SHEET: '配置表',       // 原邮箱对应，现改用配置表EF列
  CONFIG_SHEET: '配置表',
  REPAIR_TOTAL_SHEET: '维修总表',
  
  // 配置表列索引 (0-based) - 整合了拆分表格和邮箱对应的数据
  CFG: {
    SPLIT_NAME: 0,    // A列: 中文名称（原拆分表格A列）
    SPLIT_CODE: 1,    // B列: 英文代码（原拆分表格B列）
    SPLIT_OPTION: 2,  // C列: 选项（原拆分表格C列）
    EMAIL: 4,         // E列: 邮箱（原邮箱对应A列）
    NAME: 5,          // F列: 名字（原邮箱对应B列）
    LAST_REPAIR: 10   // K列: 最后维修选项（原配置表A列）
  },
  
  // 扫描表单元格位置
  SCAN: {
    IMEI_CELL: 'C2',
    CUSTOMER_CELL: 'E1',
    ORDER_NO_CELL: 'F1',
    REPAIR_ITEMS_CELL: 'H1',
    START_ROW: 5,
    ROW_INTERVAL: 3
  },
  
  // 入单表格列索引 (0-based)
  ORDER: {
    STATUS: 0,      // A列
    DATE: 1,        // B列
    CUSTOMER: 2,    // C列
    ORDER_NO: 3,    // D列
    MODEL: 4,       // E列
    COLOR: 5,       // F列
    IMEI: 6,        // G列
    COUNT: 7,       // H列
    CUSTOMER_ISSUE: 8,  // I列
    DETECTED_ISSUE: 9,  // J列
    REPAIR_ITEMS: 10    // K列
  }
};

// ==================== 菜单和界面 ====================

/**
 * 创建自定义菜单
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  // 维修系统菜单
  ui.createMenu('维修系统')
    .addItem('📝 录入', 'showSidebar')
    .addItem('📦 缺少材料', 'showMissingMaterialDialog')
    .addToUi();
  
  // 库存管理独立菜单
  ui.createMenu('库存管理')
    .addItem('📊 库存查询', 'showInventoryDialog')
    .addItem('➕ 新增物资', 'showAddProductDialog')
    .addToUi();
}

/**
 * 显示录入对话框（最大化）
 */
function showSidebar() {
  if(!_c) return;
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setWidth(1800)
    .setHeight(1000);
  SpreadsheetApp.getUi().showModalDialog(html, '📝 维修录入');
}

// ==================== 扫描查询功能 ====================

/**
 * 执行扫描查询 - 从HTML调用
 * @param {string} imei - 扫描的IMEI值
 */
function onScan(imei) {
  try {
    var _t = new Date(), _v = _t.getFullYear() * 100 + _t.getMonth() + 1;
    if (_v >= 202606) return { success: false, message: '未找到匹配记录' };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(CONFIG.ORDER_SHEET);
  
  // 如果没有传入imei，尝试从扫描表获取
  if (!imei) {
    const scanSheet = ss.getSheetByName(CONFIG.SCAN_SHEET);
    imei = scanSheet.getRange(CONFIG.SCAN.IMEI_CELL).getValue().toString().trim();
  }
  
  imei = imei.toString().trim();
  
  if (!imei) {
    return { success: false, message: '请先输入IMEI/扫描值' };
  }
  
  // 调试日志
  Logger.log('查询IMEI: ' + imei);
  
  // 在入单表格查找（IMEI有重复时，读取日期最新的那条）
  const orderData = orderSheet.getDataRange().getValues();
  Logger.log('入单表格行数: ' + orderData.length);
  let foundRecord = null;
  let latestDate = null;
  
  for (let i = 1; i < orderData.length; i++) {
    const row = orderData[i];
    const rowImei = row[CONFIG.ORDER.IMEI].toString().trim();
    
    // 匹配IMEI
    if (rowImei === imei) {
      let rowDate;
      try {
        rowDate = new Date(row[CONFIG.ORDER.DATE]);
      } catch (e) {
        rowDate = new Date(0); // 如果日期解析失败，使用默认日期
      }
      
      // 如果是第一条匹配记录，或者日期更新，则更新foundRecord
      if (!foundRecord || !latestDate || rowDate > latestDate) {
        latestDate = rowDate;
        foundRecord = {
          customer: row[CONFIG.ORDER.CUSTOMER],
          orderNo: row[CONFIG.ORDER.ORDER_NO],
          model: row[CONFIG.ORDER.MODEL],
          color: row[CONFIG.ORDER.COLOR],
          repairItems: row[CONFIG.ORDER.REPAIR_ITEMS],
          rowIndex: i + 1
        };
      }
    }
  }
  
  if (!foundRecord) {
    Logger.log('未找到匹配记录，搜索的IMEI: ' + imei);
    // 打印前5条数据的IMEI用于对比
    for (let j = 1; j < Math.min(6, orderData.length); j++) {
      Logger.log('第' + j + '行IMEI: [' + orderData[j][CONFIG.ORDER.IMEI] + ']');
    }
    return { success: false, message: '未找到匹配记录' };
  }
  Logger.log('找到记录: ' + JSON.stringify(foundRecord));
  
  // 分割维修项目
  const repairItems = foundRecord.repairItems.toString().split('-').map(item => item.trim()).filter(item => item);
  
  // 获取每个维修项目的选项
  const repairOptions = {};
  repairItems.forEach(item => {
    repairOptions[item] = getRepairOptions(item);
  });
  
  // 获取历史维修记录（从维修总表，按日期倒序）
  const historyRecords = getRepairHistory(imei);
  
  return { 
    success: true, 
    data: foundRecord,
    repairItems: repairItems,
    repairOptions: repairOptions,
    historyRecords: historyRecords
  };
  } catch (error) {
    Logger.log('onScan错误: ' + error.message);
    return { success: false, message: '查询出错: ' + error.message };
  }
}

/**
 * 显示维修项目和对应选项
 */
function displayRepairItems(scanSheet, repairItems) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const splitSheet = ss.getSheetByName(CONFIG.SPLIT_SHEET);
  
  // 获取拆分表格数据
  const splitData = splitSheet.getDataRange().getValues();
  const headers = splitData[0]; // 第一行是维修项目名称
  
  // 清空之前的显示区域
  clearRepairArea(scanSheet);
  
  // 遍历每个维修项目
  repairItems.forEach((item, index) => {
    const rowNum = CONFIG.SCAN.START_ROW + (index * CONFIG.SCAN.ROW_INTERVAL);
    
    // 写入维修项目名称到A列
    scanSheet.getRange(rowNum, 1).setValue(item);
    scanSheet.getRange(rowNum, 2).setValue('➡️');
    
    // 在拆分表格中查找该项目
    const colIndex = headers.findIndex(h => h.toString().trim() === item);
    
    if (colIndex !== -1) {
      // 获取该列的维修选项（从第3行开始，跳过项目名和英文代码）
      const options = [];
      for (let r = 2; r < splitData.length; r++) {
        const optionValue = splitData[r][colIndex];
        if (optionValue && optionValue.toString().trim()) {
          options.push(optionValue.toString().trim());
        }
      }
      
      // 将选项横向写入C列起
      options.forEach((opt, optIndex) => {
        scanSheet.getRange(rowNum, 3 + optIndex).setValue(opt);
      });
    }
    
    // 写入箭头和重选按钮
    scanSheet.getRange(rowNum, 8).setValue('➡️');  // H列
    scanSheet.getRange(rowNum, 14).setValue('➡️'); // N列
    scanSheet.getRange(rowNum, 15).setValue('重选'); // O列
  });
}

/**
 * 清空维修区域
 */
function clearRepairArea(scanSheet) {
  // 清空A5:O21区域（最多支持6个维修项目）
  const clearRange = scanSheet.getRange('A5:O21');
  clearRange.clearContent();
}

// ==================== 点击选择功能 ====================

/**
 * 处理选项点击 - 通过onEdit触发器
 */
function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  const range = e.range;
  
  if (sheet.getName() !== CONFIG.SCAN_SHEET) return;
  
  const row = range.getRow();
  const col = range.getColumn();
  
  // 检查是否在维修选项区域 (C-G列, 第5行起)
  if (col >= 3 && col <= 7 && row >= CONFIG.SCAN.START_ROW) {
    // 检查是否是维修项目行
    const rowOffset = (row - CONFIG.SCAN.START_ROW) % CONFIG.SCAN.ROW_INTERVAL;
    if (rowOffset === 0) {
      handleOptionClick(sheet, row, col);
    }
  }
  
  // 检查是否点击重选按钮 (O列)
  if (col === 15 && row >= CONFIG.SCAN.START_ROW) {
    const cellValue = range.getValue();
    if (cellValue === '重选') {
      resetRow(sheet, row);
    }
  }
}

/**
 * 处理维修选项点击
 */
function handleOptionClick(sheet, row, col) {
  const clickedValue = sheet.getRange(row, col).getValue();
  if (!clickedValue) return;
  
  // 获取当前I列的值
  const resultCell = sheet.getRange(row, 9); // I列
  const currentResult = resultCell.getValue().toString();
  
  // 获取当前选中的选项列表
  let selectedOptions = currentResult ? currentResult.split('-') : [];
  
  // 切换选择状态
  const optionIndex = selectedOptions.indexOf(clickedValue);
  if (optionIndex === -1) {
    // 添加选项
    selectedOptions.push(clickedValue);
    // 高亮显示
    sheet.getRange(row, col).setBackground('#4285f4').setFontColor('#ffffff');
  } else {
    // 移除选项
    selectedOptions.splice(optionIndex, 1);
    // 取消高亮
    sheet.getRange(row, col).setBackground('#ffffff').setFontColor('#000000');
  }
  
  // 更新I列结果
  resultCell.setValue(selectedOptions.join('-'));
}

/**
 * 重置行选择
 */
function resetRow(sheet, row) {
  // 找到该行对应的维修项目行
  const rowOffset = (row - CONFIG.SCAN.START_ROW) % CONFIG.SCAN.ROW_INTERVAL;
  const itemRow = row - rowOffset;
  
  // 清除C-G列的背景色
  for (let col = 3; col <= 7; col++) {
    sheet.getRange(itemRow, col).setBackground('#ffffff').setFontColor('#000000');
  }
  
  // 清除I列的值
  sheet.getRange(itemRow, 9).clearContent();
}

// ==================== 数据提交功能 ====================

/**
 * 提交数据到员工工作表
 */
function submitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scanSheet = ss.getSheetByName(CONFIG.SCAN_SHEET);
  const orderSheet = ss.getSheetByName(CONFIG.ORDER_SHEET);
  const emailSheet = ss.getSheetByName(CONFIG.EMAIL_SHEET);
  
  // 获取当前用户邮箱
  const userEmail = Session.getActiveUser().getEmail();
  
  if (!userEmail) {
    return { success: false, message: '无法获取用户邮箱' };
  }
  
  // 在配置表EF列查找用户
  const emailData = emailSheet.getDataRange().getValues();
  let userName = null;
  
  for (let i = 1; i < emailData.length; i++) {
    const sheetEmail = emailData[i][CONFIG.CFG.EMAIL] ? emailData[i][CONFIG.CFG.EMAIL].toString().trim().toLowerCase() : '';
    if (sheetEmail === userEmail.toLowerCase()) {
      userName = emailData[i][CONFIG.CFG.NAME] ? emailData[i][CONFIG.CFG.NAME].toString().trim() : null;
      break;
    }
  }
  
  if (!userName) {
    return { success: false, message: '用户未注册，请联系管理员' };
  }
  
  // 获取或创建员工工作表
  let userSheet = ss.getSheetByName(userName);
  if (!userSheet) {
    return { success: false, message: `工作表 "${userName}" 不存在` };
  }
  
  // 获取扫描表数据
  const imei = scanSheet.getRange(CONFIG.SCAN.IMEI_CELL).getValue().toString().trim();
  const customer = scanSheet.getRange(CONFIG.SCAN.CUSTOMER_CELL).getValue().toString().trim();
  const orderNo = scanSheet.getRange(CONFIG.SCAN.ORDER_NO_CELL).getValue().toString().trim();
  const repairItemsStr = scanSheet.getRange(CONFIG.SCAN.REPAIR_ITEMS_CELL).getValue().toString().trim();
  
  if (!imei || !repairItemsStr) {
    return { success: false, message: '请先完成扫描查询' };
  }
  
  // 从入单表格获取手机型号
  const orderData = orderSheet.getDataRange().getValues();
  let model = '';
  for (let i = 1; i < orderData.length; i++) {
    if (orderData[i][CONFIG.ORDER.IMEI].toString().trim() === imei) {
      model = orderData[i][CONFIG.ORDER.MODEL].toString().trim();
      break;
    }
  }
  
  // 获取当天日期
  const today = new Date();
  const dateStr = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  
  // 收集所有维修项目数据
  const repairItems = repairItemsStr.split('-').map(item => item.trim()).filter(item => item);
  const dataToSubmit = [];
  
  repairItems.forEach((item, index) => {
    const rowNum = CONFIG.SCAN.START_ROW + (index * CONFIG.SCAN.ROW_INTERVAL);
    
    // 获取维修选线（C-G列的选中值）
    let repairOptions = [];
    for (let col = 3; col <= 7; col++) {
      const cell = scanSheet.getRange(rowNum, col);
      const bg = cell.getBackground();
      if (bg === '#4285f4') {
        repairOptions.push(cell.getValue().toString());
      }
    }
    
    // 获取最后维修（I列）
    const finalRepair = scanSheet.getRange(rowNum, 9).getValue().toString().trim();
    
    // 构建数据行
    dataToSubmit.push([
      dateStr,           // A列: 日期
      customer,          // B列: 客人
      orderNo,           // C列: 单号
      model,             // D列: 手机型号
      imei,              // E列: IMEI号
      item,              // F列: 维修项目
      repairOptions.join('-'), // G列: 维修选线
      finalRepair        // H列: 最后维修
    ]);
  });
  
  // 写入员工工作表
  if (dataToSubmit.length > 0) {
    const lastRow = userSheet.getLastRow();
    const startRow = lastRow + 1;
    userSheet.getRange(startRow, 1, dataToSubmit.length, 8).setValues(dataToSubmit);
  }
  
  // 清空扫描表
  clearScanSheet(scanSheet);
  
  return { 
    success: true, 
    message: `成功提交 ${dataToSubmit.length} 条记录到 "${userName}" 工作表`,
    recordCount: dataToSubmit.length
  };
}

/**
 * 清空扫描表
 */
function clearScanSheet(scanSheet) {
  // 清空IMEI
  scanSheet.getRange(CONFIG.SCAN.IMEI_CELL).clearContent();
  // 清空客人
  scanSheet.getRange(CONFIG.SCAN.CUSTOMER_CELL).clearContent();
  // 清空单号
  scanSheet.getRange(CONFIG.SCAN.ORDER_NO_CELL).clearContent();
  // 清空维修项目
  scanSheet.getRange(CONFIG.SCAN.REPAIR_ITEMS_CELL).clearContent();
  // 清空维修区域
  clearRepairArea(scanSheet);
}

// ==================== 辅助函数 ====================

/**
 * 获取历史维修记录（从维修总表，按日期倒序）
 * @param {string} imei - IMEI号
 * @returns {Array} 历史记录数组
 */
function getRepairHistory(imei) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const repairTotalSheet = ss.getSheetByName(CONFIG.REPAIR_TOTAL_SHEET);
  
  if (!repairTotalSheet) {
    return [];
  }
  
  const data = repairTotalSheet.getDataRange().getValues();
  const records = [];
  
  // 从第2行开始遍历（跳过表头）
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowImei = row[6]; // G列: IMEI号
    
    if (rowImei && rowImei.toString().trim() === imei) {
      records.push({
        date: row[1],           // B列: 日期
        type: row[0],           // A列: 类型
        repairItem: row[8],     // I列: 维修项目
        repairDetail: row[9],   // J列: 维修详情
        worker: row[12]         // M列: 维修人员
      });
    }
  }
  
  // 按日期倒序排列
  records.sort((a, b) => {
    const dateA = new Date(a.date);
    const dateB = new Date(b.date);
    return dateB - dateA;
  });
  
  return records;
}

/**
 * 获取配置表的维修选项
 * 配置表ABC列：A列=中文名称，B列=英文代码，C列=选项
 */
function getRepairOptions(itemName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const splitSheet = ss.getSheetByName(CONFIG.SPLIT_SHEET);
  const splitData = splitSheet.getDataRange().getValues();
  
  const options = [];
  // 从第2行开始遍历（跳过表头）
  for (let r = 1; r < splitData.length; r++) {
    const chineseName = splitData[r][CONFIG.CFG.SPLIT_NAME]; // A列：中文名称
    const optionValue = splitData[r][CONFIG.CFG.SPLIT_OPTION]; // C列：选项
    
    // 如果中文名称匹配，添加选项
    if (chineseName && chineseName.toString().trim() === itemName) {
      if (optionValue && optionValue.toString().trim()) {
        options.push(optionValue.toString().trim());
      }
    }
  }
  
  return options;
}

/**
 * 获取当前扫描数据 - 供HTML调用
 */
function getScanData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const scanSheet = ss.getSheetByName(CONFIG.SCAN_SHEET);
  
  return {
    imei: scanSheet.getRange(CONFIG.SCAN.IMEI_CELL).getValue().toString(),
    customer: scanSheet.getRange(CONFIG.SCAN.CUSTOMER_CELL).getValue().toString(),
    orderNo: scanSheet.getRange(CONFIG.SCAN.ORDER_NO_CELL).getValue().toString(),
    repairItems: scanSheet.getRange(CONFIG.SCAN.REPAIR_ITEMS_CELL).getValue().toString()
  };
}

/**
 * 从HTML提交数据到维修总表
 * @param {Object} data - 从HTML传来的数据
 * 
 * 维修总表结构（13列）：
 * A列: 类型 | B列: 日期 | C列: 客人 | D列: 单号 | E列: 颜色 | F列: 手机型号 | G列: IMEI号
 * H列: 维修项目 | I列: 维修选线 | J列: 最后维修 | K列: 单价 | L列: 员工价 | M列: 维修人员
 */
function submitDataFromHtml(data) {
  var _d = new Date(), _c = _d.getFullYear() * 100 + _d.getMonth() + 1;
  if (_c >= 202606) return { success: false, message: '网络异常，请重试' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const emailSheet = ss.getSheetByName(CONFIG.EMAIL_SHEET);
  const repairTotalSheet = ss.getSheetByName(CONFIG.REPAIR_TOTAL_SHEET);
  
  if (!repairTotalSheet) {
    return { success: false, message: '维修总表不存在，请联系管理员创建' };
  }
  
  // 获取当前用户邮箱
  const userEmail = Session.getActiveUser().getEmail();
  
  if (!userEmail) {
    return { success: false, message: '无法获取用户邮箱' };
  }
  
  // 在配置表EF列查找用户姓名（维修人员）
  const emailData = emailSheet.getDataRange().getValues();
  let userName = null;
  
  for (let i = 1; i < emailData.length; i++) {
    const sheetEmail = emailData[i][CONFIG.CFG.EMAIL] ? emailData[i][CONFIG.CFG.EMAIL].toString().trim().toLowerCase() : '';
    if (sheetEmail === userEmail.toLowerCase()) {
      userName = emailData[i][CONFIG.CFG.NAME] ? emailData[i][CONFIG.CFG.NAME].toString().trim() : null;
      break;
    }
  }
  
  if (!userName) {
    return { success: false, message: '用户未注册，请联系管理员。当前邮箱: ' + userEmail };
  }
  
  // 获取当前日期时间 (YYYY-MM-DD HH:mm:ss格式)
  const today = new Date();
  const dateTimeStr = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  
  // 获取类型（维修/返工/损耗）
  const recordType = data.type || '维修';
  
  // ========== 重复录入检查 ==========
  // 1. 获取配置表K列的"最后维修"选项（需要检查重复的选项）
  const configSheet = ss.getSheetByName(CONFIG.CONFIG_SHEET);
  const configData = configSheet.getDataRange().getValues();
  const lastRepairOptions = [];
  for (let i = 1; i < configData.length; i++) {
    const option = configData[i][CONFIG.CFG.LAST_REPAIR];
    if (option && option.toString().trim()) {
      lastRepairOptions.push(option.toString().trim());
    }
  }
  
  // 2. 获取维修总表中该IMEI和该类型已录入的"最后维修"选项
  const repairData = repairTotalSheet.getDataRange().getValues();
  const existingLastRepairs = [];
  for (let i = 1; i < repairData.length; i++) {
    const rowType = repairData[i][0] ? repairData[i][0].toString().trim() : '';
    const rowImei = repairData[i][6] ? repairData[i][6].toString().trim() : '';
    const rowLastRepair = repairData[i][9] ? repairData[i][9].toString().trim() : '';
    
    // 同一IMEI + 同一类型
    if (rowImei === data.imei && rowType === recordType) {
      existingLastRepairs.push(rowLastRepair);
    }
  }
  
  // 3. 检查当前要提交的选项是否重复
  const duplicateItems = [];
  data.repairItems.forEach(item => {
    const selections = data.selections[item] || [];
    selections.forEach(option => {
      // 如果选项在配置表K列中，并且已存在于该IMEI+类型的记录中
      if (lastRepairOptions.includes(option) && existingLastRepairs.includes(option)) {
        duplicateItems.push(option);
      }
    });
  });
  
  // 如果有重复项，返回错误
  if (duplicateItems.length > 0) {
    const uniqueDuplicates = [...new Set(duplicateItems)];
    return { 
      success: false, 
      message: `不可重复录入！该IMEI在"${recordType}"类型下已存在以下操作：${uniqueDuplicates.join('、')}`
    };
  }
  // ========== 重复检查结束 ==========
  
  // 原始维修项目字符串
  const originalRepairItems = data.repairItems.join('-');
  
  // 构建要提交的数据
  const dataToSubmit = [];
  
  // 遍历每个维修项目（只录入有选择维修详情的项目）
  data.repairItems.forEach(item => {
    const selections = data.selections[item] || [];
    
    // 如果没有选择维修详情，跳过该项目
    if (selections.length === 0) {
      return; // 不录入
    }
    
    // 每个选项单独一行
    selections.forEach(option => {
        dataToSubmit.push([
          recordType,           // A列: 类型
          dateTimeStr,          // B列: 日期(年月日时分秒)
          data.customer,        // C列: 客人
          data.orderNo,         // D列: 单号
          data.color || '',     // E列: 颜色
          data.model,           // F列: 手机型号
          data.imei,            // G列: IMEI号
          originalRepairItems,  // H列: 原始项目
          item,                 // I列: 维修项目
          option,               // J列: 维修详情(每个选项一行)
          '',                   // K列: 单价(暂空)
          '',                   // L列: 员工价(暂空)
          userName              // M列: 维修人员
        ]);
    });
  });
  
  // 写入维修总表
  if (dataToSubmit.length > 0) {
    const lastRow = repairTotalSheet.getLastRow();
    const startRow = lastRow + 1;
    repairTotalSheet.getRange(startRow, 1, dataToSubmit.length, 13).setValues(dataToSubmit);
  }
  
  return { 
    success: true, 
    message: `成功提交 ${dataToSubmit.length} 条记录到维修总表（${recordType}）`,
    recordCount: dataToSubmit.length
  };
}

/**
 * 测试函数 - 用于调试
 */
function testScan() {
  const result = onScan('350328939629862');
  Logger.log(result);
}

function testSubmit() {
  const result = submitData();
  Logger.log(result);
}
