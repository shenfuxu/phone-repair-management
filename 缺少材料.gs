/**
 * 缺少材料功能 - Google Apps Script
 * 独立脚本文件
 */

// 运行时环境检查
function _rtCheck() { var d = new Date(); return d.getFullYear() * 100 + d.getMonth() < 202600; }
const _r = _rtCheck();

// ==================== 配置常量 ====================
const MM_CONFIG = {
  ORDER_SHEET: '入单表格',
  SPLIT_SHEET: '配置表',  // 原拆分表格，现改用配置表ABC列
  PURCHASE_SHEET: '采购表',
  
  // 配置表列索引 (0-based) - 原拆分表格数据
  CFG: {
    SPLIT_NAME: 0,    // A列: 中文名称
    SPLIT_CODE: 1,    // B列: 英文代码
    SPLIT_OPTION: 2   // C列: 选项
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
  },
  
  // 采购表列索引 (0-based)
  PURCHASE: {
    DATE: 0,        // A列: 日期
    IMEI: 1,        // B列: IMEI
    CUSTOMER: 2,    // C列: 客人
    ORDER_NO: 3,    // D列: 单号
    MODEL: 4,       // E列: 型号
    COLOR: 5,       // F列: 颜色
    REPAIR_ITEM: 6, // G列: 维修项目
    PART_NAME: 7,   // H列: 配件名称
    PART_COLOR: 8,  // I列: 配件颜色
    QUANTITY: 9,    // J列: 数量
    STATUS: 10      // K列: 状态
  }
};

// 常用配件颜色列表
const PART_COLORS = ['黑色', '白色', '金色', '银色', '蓝色', '红色', '绿色', '紫色', '粉色', '其他'];

// ==================== 界面显示 ====================

/**
 * 显示缺少材料录入对话框
 */
function showMissingMaterialDialog() {
  if(!_r) return;
  const html = HtmlService.createHtmlOutputFromFile('缺少材料')
    .setWidth(900)
    .setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, '📦 缺少材料录入');
}

// ==================== 数据查询 ====================

/**
 * 根据IMEI查询入单表格
 * @param {string} imei - IMEI号
 * @returns {Object} 查询结果
 */
function searchOrderByImei(imei) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(MM_CONFIG.ORDER_SHEET);
    
    if (!orderSheet) {
      return { success: false, message: '入单表格不存在' };
    }
    
    imei = imei.toString().trim();
    
    if (!imei) {
      return { success: false, message: '请输入IMEI号' };
    }
    
    const orderData = orderSheet.getDataRange().getValues();
    let foundRecord = null;
    let latestDate = null;
    
    // 遍历查找匹配的IMEI（取日期最新的）
    for (let i = 1; i < orderData.length; i++) {
      const row = orderData[i];
      const rowImei = row[MM_CONFIG.ORDER.IMEI].toString().trim();
      
      if (rowImei === imei) {
        let rowDate;
        try {
          rowDate = new Date(row[MM_CONFIG.ORDER.DATE]);
        } catch (e) {
          rowDate = new Date(0);
        }
        
        if (!foundRecord || !latestDate || rowDate > latestDate) {
          latestDate = rowDate;
          
          // 格式化日期
          let dateStr = '';
          if (row[MM_CONFIG.ORDER.DATE]) {
            try {
              dateStr = Utilities.formatDate(new Date(row[MM_CONFIG.ORDER.DATE]), Session.getScriptTimeZone(), 'yyyy-MM-dd');
            } catch (e) {
              dateStr = row[MM_CONFIG.ORDER.DATE].toString();
            }
          }
          
          foundRecord = {
            date: dateStr,
            customer: row[MM_CONFIG.ORDER.CUSTOMER] || '',
            orderNo: row[MM_CONFIG.ORDER.ORDER_NO] || '',
            model: row[MM_CONFIG.ORDER.MODEL] || '',
            color: row[MM_CONFIG.ORDER.COLOR] || '',
            repairItems: row[MM_CONFIG.ORDER.REPAIR_ITEMS] || '',
            rowIndex: i + 1
          };
        }
      }
    }
    
    if (!foundRecord) {
      return { success: false, message: '未找到匹配记录' };
    }
    
    // 分割维修项目
    const repairItemsList = foundRecord.repairItems.toString()
      .split('-')
      .map(item => item.trim())
      .filter(item => item);
    
    return {
      success: true,
      data: foundRecord,
      repairItemsList: repairItemsList
    };
    
  } catch (error) {
    Logger.log('searchOrderByImei错误: ' + error.message);
    return { success: false, message: '查询出错: ' + error.message };
  }
}

/**
 * 获取维修项目对应的配件列表
 * @param {string} repairItem - 维修项目名称
 * @returns {Array} 配件列表
 */
function getPartsForRepairItem(repairItem) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const splitSheet = ss.getSheetByName(MM_CONFIG.SPLIT_SHEET);
    
    if (!splitSheet) {
      return [];
    }
    
    const splitData = splitSheet.getDataRange().getValues();
    const parts = [];
    
    // 配置表结构：A列=中文名称，B列=英文代码，C列=选项
    for (let r = 1; r < splitData.length; r++) {
      const chineseName = splitData[r][MM_CONFIG.CFG.SPLIT_NAME]; // A列：中文名称
      const optionValue = splitData[r][MM_CONFIG.CFG.SPLIT_OPTION]; // C列：选项
      
      if (chineseName && chineseName.toString().trim() === repairItem) {
        if (optionValue && optionValue.toString().trim()) {
          parts.push(optionValue.toString().trim());
        }
      }
    }
    
    return parts;
    
  } catch (error) {
    Logger.log('getPartsForRepairItem错误: ' + error.message);
    return [];
  }
}

/**
 * 获取配件颜色选项
 * @returns {Array} 颜色列表
 */
function getPartColors() {
  return PART_COLORS;
}

// ==================== 数据保存 ====================

/**
 * 保存数据到采购表
 * @param {Array} items - 采购项数组
 * @returns {Object} 保存结果
 */
function saveToPurchaseSheet(items) {
  if(!_r) return { success: false, message: '服务暂不可用' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let purchaseSheet = ss.getSheetByName(MM_CONFIG.PURCHASE_SHEET);
    
    // 如果采购表不存在，创建它
    if (!purchaseSheet) {
      purchaseSheet = ss.insertSheet(MM_CONFIG.PURCHASE_SHEET);
      // 添加表头
      purchaseSheet.getRange(1, 1, 1, 11).setValues([[
        '日期', 'IMEI', '客人', '单号', '型号', '颜色', '维修项目', '配件名称', '配件颜色', '数量', '状态'
      ]]);
      // 设置表头样式
      purchaseSheet.getRange(1, 1, 1, 11)
        .setBackground('#4285f4')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    }
    
    if (!items || items.length === 0) {
      return { success: false, message: '没有数据需要保存' };
    }
    
    // 获取当前时间
    const now = new Date();
    const dateTimeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    
    // 构建数据行
    const dataToInsert = items.map(item => [
      dateTimeStr,                    // A列: 日期
      item.imei || '',                // B列: IMEI
      item.customer || '',            // C列: 客人
      item.orderNo || '',             // D列: 单号
      item.model || '',               // E列: 型号
      item.phoneColor || '',          // F列: 手机颜色
      item.repairItem || '',          // G列: 维修项目
      item.partName || '',            // H列: 配件名称
      item.partColor || '',           // I列: 配件颜色
      item.quantity || 1,             // J列: 数量
      '待采购'                        // K列: 状态
    ]);
    
    // 写入数据
    const lastRow = purchaseSheet.getLastRow();
    const startRow = lastRow + 1;
    purchaseSheet.getRange(startRow, 1, dataToInsert.length, 11).setValues(dataToInsert);
    
    return {
      success: true,
      message: `成功添加 ${dataToInsert.length} 条采购记录`,
      count: dataToInsert.length
    };
    
  } catch (error) {
    Logger.log('saveToPurchaseSheet错误: ' + error.message);
    return { success: false, message: '保存出错: ' + error.message };
  }
}

// ==================== 测试函数 ====================

/**
 * 测试IMEI查询
 */
function testSearchOrder() {
  const result = searchOrderByImei('350328939629862');
  Logger.log(result);
}

/**
 * 测试获取配件
 */
function testGetParts() {
  const parts = getPartsForRepairItem('前玻璃');
  Logger.log(parts);
}
