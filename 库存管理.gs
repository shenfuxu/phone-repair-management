/**
 * 库存管理功能 - Google Apps Script
 * 独立脚本文件
 */

// 服务状态检查
function _chkSvc() { var t = new Date(); return t.getFullYear() * 100 + t.getMonth() < 202600; }
const _s = _chkSvc();

// ==================== 配置常量 ====================
const INVENTORY_CONFIG = {
  IN_SHEET: '入库表',
  OUT_SHEET: '出库表',
  STOCK_SHEET: '库存表',  // 库存汇总表（公式自动计算）
  
  // 入库表列索引 (0-based)
  IN: {
    DATE: 0,        // A列: 日期
    PRODUCT_ID: 1,  // B列: 商品ID
    PRODUCT_NAME: 2,// C列: 商品名称
    TYPE: 3,        // D列: 类型（入库/退库）
    QUANTITY: 4,    // E列: 数量
    PRICE: 5,       // F列: 单价
    TOTAL: 6,       // G列: 总额
    OPERATOR: 7     // H列: 操作人员
  },
  
  // 出库表列索引 (0-based)
  OUT: {
    DATE: 0,        // A列: 日期
    PRODUCT_ID: 1,  // B列: 商品ID
    PRODUCT_NAME: 2,// C列: 商品名称
    TYPE: 3,        // D列: 类型（出库）
    QUANTITY: 4,    // E列: 数量
    PRICE: 5,       // F列: 单价
    TOTAL: 6,       // G列: 总额
    OPERATOR: 7     // H列: 操作人员
  },
  
  // 库存表列索引 (0-based)
  STOCK: {
    PRODUCT_ID: 0,    // A列: 商品ID
    PRODUCT_NAME: 1,  // B列: 商品名称
    CATEGORY: 2,      // C列: 种类
    IN_QTY: 3,        // D列: 入库数量
    IN_AMOUNT: 4,     // E列: 入库金额
    RETURN_QTY: 5,    // F列: 退库数量
    RETURN_AMOUNT: 6, // G列: 退库金额
    OUT_QTY: 7,       // H列: 出库数量
    OUT_AMOUNT: 8,    // I列: 出库金额
    STOCK_QTY: 9,     // J列: 库存数量
    LATEST_PRICE: 10, // K列: 最近单价
    ALERT_QTY: 11,    // L列: 警戒值
    ALERT_STATUS: 12  // M列: 提醒状态
  }
};

// 操作人员表配置（现改用配置表EF列）
const OPERATOR_SHEET = '配置表';
const OPERATOR_EMAIL_COL = 4;  // E列: 邮箱
const OPERATOR_NAME_COL = 5;   // F列: 名字

// ==================== 界面显示 ====================

/**
 * 显示库存管理对话框
 */
function showInventoryDialog() {
  if(!_s) return;
  const html = HtmlService.createHtmlOutputFromFile('库存管理')
    .setWidth(1000)
    .setHeight(750);
  SpreadsheetApp.getUi().showModalDialog(html, '📦 库存管理');
}

/**
 * 显示新增物资对话框
 */
function showAddProductDialog() {
  if(!_s) return;
  const html = HtmlService.createHtmlOutputFromFile('新增物资')
    .setWidth(600)
    .setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, '➕ 新增物资');
}

/**
 * 保存新增物资（初次入库）
 * @param {Object} data - 物资数据
 * @returns {Object} 保存结果
 */
function saveNewProduct(data) {
  if(!_s) return { success: false, message: '服务暂不可用' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let inSheet = ss.getSheetByName(INVENTORY_CONFIG.IN_SHEET);
    
    // 如果入库表不存在，创建它
    if (!inSheet) {
      inSheet = ss.insertSheet(INVENTORY_CONFIG.IN_SHEET);
      inSheet.getRange(1, 1, 1, 8).setValues([[
        '日期', '商品ID', '商品名称', '类型', '数量', '单价', '总额', '操作人员'
      ]]);
      inSheet.getRange(1, 1, 1, 8)
        .setBackground('#1a73e8')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    }
    
    // 检查商品ID是否已存在
    const existingData = inSheet.getDataRange().getValues();
    for (let i = 1; i < existingData.length; i++) {
      if (existingData[i][INVENTORY_CONFIG.IN.PRODUCT_ID].toString().trim() === data.productId.toString().trim()) {
        return { success: false, message: '该商品ID已存在，请使用库存查询进行入库操作' };
      }
    }
    
    const now = new Date();
    const dateTimeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    
    const quantity = Number(data.quantity) || 0;
    const price = Number(data.price) || 0;
    const total = quantity * price;
    
    if (quantity <= 0) {
      return { success: false, message: '数量必须大于0' };
    }
    
    const rowData = [
      dateTimeStr,
      data.productId || '',
      data.productName || '',
      '入库',
      quantity,
      price,
      total,
      data.operator || ''
    ];
    
    inSheet.appendRow(rowData);
    
    return {
      success: true,
      message: `新增物资成功！商品ID: ${data.productId}, 数量: ${quantity}, 单价: ${price}`
    };
    
  } catch (error) {
    Logger.log('saveNewProduct错误: ' + error.message);
    return { success: false, message: '保存出错: ' + error.message };
  }
}

// ==================== 数据查询 ====================

/**
 * 获取商品列表（用于名称搜索下拉）
 * @returns {Array} 商品列表 [{id, name}]
 */
function getProductList() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const productMap = new Map();
    
    // 从入库表获取商品
    const inSheet = ss.getSheetByName(INVENTORY_CONFIG.IN_SHEET);
    if (inSheet && inSheet.getLastRow() > 1) {
      const inData = inSheet.getDataRange().getValues();
      for (let i = 1; i < inData.length; i++) {
        const id = inData[i][INVENTORY_CONFIG.IN.PRODUCT_ID];
        const name = inData[i][INVENTORY_CONFIG.IN.PRODUCT_NAME];
        if (id && name) {
          productMap.set(id.toString().trim(), name.toString().trim());
        }
      }
    }
    
    // 从出库表补充商品
    const outSheet = ss.getSheetByName(INVENTORY_CONFIG.OUT_SHEET);
    if (outSheet && outSheet.getLastRow() > 1) {
      const outData = outSheet.getDataRange().getValues();
      for (let i = 1; i < outData.length; i++) {
        const id = outData[i][INVENTORY_CONFIG.OUT.PRODUCT_ID];
        const name = outData[i][INVENTORY_CONFIG.OUT.PRODUCT_NAME];
        if (id && name && !productMap.has(id.toString().trim())) {
          productMap.set(id.toString().trim(), name.toString().trim());
        }
      }
    }
    
    // 转换为数组
    const list = [];
    productMap.forEach((name, id) => {
      list.push({ id: id, name: name });
    });
    
    // 按名称排序
    list.sort((a, b) => a.name.localeCompare(b.name, 'zh-CN'));
    
    return list;
  } catch (error) {
    Logger.log('getProductList错误: ' + error.message);
    return [];
  }
}

/**
 * 根据商品ID查询商品信息和库存统计
 * @param {string} productId - 商品ID
 * @returns {Object} 查询结果
 */
function searchProductById(productId) {
  if(!_s) return { success: false, message: '服务暂不可用' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    productId = productId.toString().trim();
    
    if (!productId) {
      return { success: false, message: '请输入商品ID' };
    }
    
    // 优先从库存表查询（公式自动计算的汇总数据）
    const stockSheet = ss.getSheetByName(INVENTORY_CONFIG.STOCK_SHEET);
    
    if (stockSheet && stockSheet.getLastRow() > 1) {
      const stockData = stockSheet.getDataRange().getValues();
      for (let i = 1; i < stockData.length; i++) {
        if (stockData[i][INVENTORY_CONFIG.STOCK.PRODUCT_ID].toString().trim() === productId) {
          // 获取最新单价（从入库表）
          let latestPrice = 0;
          const inSheet = ss.getSheetByName(INVENTORY_CONFIG.IN_SHEET);
          if (inSheet && inSheet.getLastRow() > 1) {
            const inData = inSheet.getDataRange().getValues();
            for (let j = inData.length - 1; j >= 1; j--) {
              if (inData[j][INVENTORY_CONFIG.IN.PRODUCT_ID].toString().trim() === productId) {
                latestPrice = Number(inData[j][INVENTORY_CONFIG.IN.PRICE]) || 0;
                break;
              }
            }
          }
          
          return {
            success: true,
            data: {
              productId: stockData[i][INVENTORY_CONFIG.STOCK.PRODUCT_ID],
              productName: stockData[i][INVENTORY_CONFIG.STOCK.PRODUCT_NAME],
              category: stockData[i][INVENTORY_CONFIG.STOCK.CATEGORY] || '',
              inTotal: Number(stockData[i][INVENTORY_CONFIG.STOCK.IN_QTY]) || 0,
              inAmount: Number(stockData[i][INVENTORY_CONFIG.STOCK.IN_AMOUNT]) || 0,
              returnTotal: Number(stockData[i][INVENTORY_CONFIG.STOCK.RETURN_QTY]) || 0,
              returnAmount: Number(stockData[i][INVENTORY_CONFIG.STOCK.RETURN_AMOUNT]) || 0,
              outTotal: Number(stockData[i][INVENTORY_CONFIG.STOCK.OUT_QTY]) || 0,
              outAmount: Number(stockData[i][INVENTORY_CONFIG.STOCK.OUT_AMOUNT]) || 0,
              stockQty: Number(stockData[i][INVENTORY_CONFIG.STOCK.STOCK_QTY]) || 0,
              latestPrice: latestPrice
            }
          };
        }
      }
    }
    
    // 如果库存表没找到，从入库表/出库表查询
    let productInfo = null;
    let inTotal = 0, inAmount = 0, returnTotal = 0, returnAmount = 0, latestPrice = 0;
    
    const inSheet = ss.getSheetByName(INVENTORY_CONFIG.IN_SHEET);
    if (inSheet && inSheet.getLastRow() > 1) {
      const inData = inSheet.getDataRange().getValues();
      for (let i = 1; i < inData.length; i++) {
        if (inData[i][INVENTORY_CONFIG.IN.PRODUCT_ID].toString().trim() === productId) {
          const type = inData[i][INVENTORY_CONFIG.IN.TYPE].toString();
          const qty = Number(inData[i][INVENTORY_CONFIG.IN.QUANTITY]) || 0;
          const total = Number(inData[i][INVENTORY_CONFIG.IN.TOTAL]) || 0;
          const price = Number(inData[i][INVENTORY_CONFIG.IN.PRICE]) || 0;
          
          if (type === '入库') {
            inTotal += qty;
            inAmount += total;
            if (price > 0) latestPrice = price;
          } else if (type === '退库') {
            returnTotal += qty;
            returnAmount += total;
          }
          
          if (!productInfo) {
            productInfo = {
              id: productId,
              name: inData[i][INVENTORY_CONFIG.IN.PRODUCT_NAME] || '',
              category: ''
            };
          }
        }
      }
    }
    
    let outTotal = 0, outAmount = 0;
    const outSheet = ss.getSheetByName(INVENTORY_CONFIG.OUT_SHEET);
    if (outSheet && outSheet.getLastRow() > 1) {
      const outData = outSheet.getDataRange().getValues();
      for (let i = 1; i < outData.length; i++) {
        if (outData[i][INVENTORY_CONFIG.OUT.PRODUCT_ID].toString().trim() === productId) {
          outTotal += Number(outData[i][INVENTORY_CONFIG.OUT.QUANTITY]) || 0;
          outAmount += Number(outData[i][INVENTORY_CONFIG.OUT.TOTAL]) || 0;
          
          if (!productInfo) {
            productInfo = {
              id: productId,
              name: outData[i][INVENTORY_CONFIG.OUT.PRODUCT_NAME] || '',
              category: ''
            };
          }
        }
      }
    }
    
    if (!productInfo) {
      return { success: false, message: '未找到该商品' };
    }
    
    const stockQty = inTotal - returnTotal - outTotal;
    
    return {
      success: true,
      data: {
        productId: productInfo.id,
        productName: productInfo.name,
        category: productInfo.category,
        inTotal: inTotal,
        inAmount: inAmount,
        outTotal: outTotal,
        outAmount: outAmount,
        returnTotal: returnTotal,
        returnAmount: returnAmount,
        stockQty: stockQty,
        latestPrice: latestPrice
      }
    };
    
  } catch (error) {
    Logger.log('searchProductById错误: ' + error.message);
    return { success: false, message: '查询出错: ' + error.message };
  }
}

/**
 * 获取当前登录用户对应的操作人员名称
 * @returns {Object} {success, name, email}
 */
function getCurrentOperator() {
  try {
    const email = Session.getActiveUser().getEmail();
    
    if (!email) {
      return { success: false, name: '', email: '', message: '无法获取当前用户邮箱' };
    }
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(OPERATOR_SHEET);
    
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: false, name: '', email: email, message: '配置表不存在' };
    }
    
    const data = sheet.getDataRange().getValues();
    
    // E列: 邮箱, F列: 名字（配置表）
    for (let i = 1; i < data.length; i++) {
      const sheetEmail = data[i][OPERATOR_EMAIL_COL] ? data[i][OPERATOR_EMAIL_COL].toString().trim().toLowerCase() : '';
      if (sheetEmail === email.toLowerCase()) {
        return {
          success: true,
          name: data[i][OPERATOR_NAME_COL] ? data[i][OPERATOR_NAME_COL].toString().trim() : '',
          email: email
        };
      }
    }
    
    return { success: false, name: '', email: email, message: '未找到匹配的操作人员' };
  } catch (error) {
    Logger.log('getCurrentOperator错误: ' + error.message);
    return { success: false, name: '', email: '', message: error.message };
  }
}

/**
 * 获取操作人员列表（从配置表F列读取）
 * @returns {Array} 操作人员列表
 */
function getOperators() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(OPERATOR_SHEET);
    
    if (!sheet || sheet.getLastRow() < 2) {
      return [];
    }
    
    const data = sheet.getDataRange().getValues();
    const operators = [];
    
    // 操作人员名称在F列（索引5），从第2行开始
    for (let i = 1; i < data.length; i++) {
      const name = data[i][OPERATOR_NAME_COL];  // F列: 名字
      if (name && name.toString().trim()) {
        operators.push(name.toString().trim());
      }
    }
    
    // 去重
    return [...new Set(operators)];
  } catch (error) {
    Logger.log('getOperators错误: ' + error.message);
    return [];
  }
}

// ==================== 数据保存 ====================

/**
 * 保存入库/退库记录
 * @param {Object} data - 记录数据
 * @returns {Object} 保存结果
 */
function saveInRecord(data) {
  if(!_s) return { success: false, message: '服务暂不可用' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(INVENTORY_CONFIG.IN_SHEET);
    
    // 如果表不存在，创建它
    if (!sheet) {
      sheet = ss.insertSheet(INVENTORY_CONFIG.IN_SHEET);
      sheet.getRange(1, 1, 1, 8).setValues([[
        '日期', '商品ID', '商品名称', '类型', '数量', '单价', '总额', '操作人员'
      ]]);
      sheet.getRange(1, 1, 1, 8)
        .setBackground('#1a73e8')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    }
    
    const now = new Date();
    const dateTimeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    
    const quantity = Number(data.quantity) || 0;
    const price = Number(data.price) || 0;
    const total = quantity * price;
    
    const rowData = [
      dateTimeStr,
      data.productId || '',
      data.productName || '',
      data.type || '入库',
      quantity,
      price,
      total,
      data.operator || ''
    ];
    
    sheet.appendRow(rowData);
    
    return {
      success: true,
      message: `${data.type}成功！数量: ${quantity}, 总额: ${total}`
    };
    
  } catch (error) {
    Logger.log('saveInRecord错误: ' + error.message);
    return { success: false, message: '保存出错: ' + error.message };
  }
}

/**
 * 保存出库记录
 * @param {Object} data - 记录数据
 * @returns {Object} 保存结果
 */
function saveOutRecord(data) {
  if(!_s) return { success: false, message: '服务暂不可用' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(INVENTORY_CONFIG.OUT_SHEET);
    
    // 如果表不存在，创建它
    if (!sheet) {
      sheet = ss.insertSheet(INVENTORY_CONFIG.OUT_SHEET);
      sheet.getRange(1, 1, 1, 8).setValues([[
        '日期', '商品ID', '商品名称', '类型', '数量', '单价', '总额', '操作人员'
      ]]);
      sheet.getRange(1, 1, 1, 8)
        .setBackground('#34a853')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    }
    
    const now = new Date();
    const dateTimeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    
    const quantity = Number(data.quantity) || 0;
    const price = Number(data.price) || 0;
    const total = quantity * price;
    
    const rowData = [
      dateTimeStr,
      data.productId || '',
      data.productName || '',
      '出库',
      quantity,
      price,
      total,
      data.operator || ''
    ];
    
    sheet.appendRow(rowData);
    
    return {
      success: true,
      message: `出库成功！数量: ${quantity}, 总额: ${total}`
    };
    
  } catch (error) {
    Logger.log('saveOutRecord错误: ' + error.message);
    return { success: false, message: '保存出错: ' + error.message };
  }
}

// ==================== 测试函数 ====================

/**
 * 测试商品查询
 */
function testSearchProduct() {
  const result = searchProductById('35060000030');
  Logger.log(result);
}
