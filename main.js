// 初始化变量
let excelFiles = [];
let currentFileIndex = -1;
let currentSheetIndex = -1;
const STORAGE_KEY = 'excelViewerData';
let fileWatchers = {}; // 存储文件监听器

// 页面加载完成后初始化Luckysheet和加载持久化数据
$(function() {
  // 初始化Luckysheet - 设置为只读模式
  luckysheet.create({
    container: 'luckysheet',
    showinfobar: false,
    showsheetbar: true,
    showstatisticBar: true,
    allowUpdate: false, // 禁止更新
    data: [{ name: '空白', celldata: [] }],
    cellRightClickConfig: {copy: true, paste: false}, // 允许复制，禁止粘贴
    editMode: false, // 禁用编辑模式
    enableAddRow: false, // 禁止添加行
    enableAddCol: false, // 禁止添加列
    enableAddBackTop: false, // 禁止回到顶部
    rowHeaderWidth: 46, // 固定行标题宽度
    columnHeaderHeight: 20, // 固定列标题高度
    enablePage: false, // 禁用分页
    userInfo: false, // 禁用用户信息
    allowEdit: false, // 禁止编辑
    allowCopy: true, // 允许复制
    hook: {
      cellEditBefore: function() { 
        // 阻止单元格编辑
        showNotification('Excel处于只读模式，不允许修改内容', 'warning');
        return false; 
      }
    }
  });
  
  // 尝试加载上次的数据
  loadSavedData();
  
  // 添加清除数据按钮事件
  document.getElementById('clearData').addEventListener('click', clearAllData);
  
  // 添加全局事件监听器，禁止编辑
  document.addEventListener('keydown', preventEditingShortcuts);
  document.addEventListener('paste', preventPaste);
});

/**
 * 阻止编辑快捷键
 * @param {KeyboardEvent} e - 键盘事件
 */
function preventEditingShortcuts(e) {
  // 如果是在Luckysheet内部
  if (isEventInLuckysheet(e)) {
    // 阻止常见的编辑快捷键
    if (
      // Ctrl+X (剪切)
      (e.ctrlKey && e.key === 'x') ||
      // Ctrl+V (粘贴)
      (e.ctrlKey && e.key === 'v') ||
      // Delete 和 Backspace (删除)
      e.key === 'Delete' || 
      e.key === 'Backspace' ||
      // Enter (编辑单元格)
      e.key === 'Enter' ||
      // F2 (编辑单元格)
      e.key === 'F2' ||
      // Tab (移动单元格)
      e.key === 'Tab' && !e.shiftKey ||
      // 方向键+Shift (选择区域)
      ((e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'ArrowLeft' || e.key === 'ArrowRight') && e.shiftKey && e.altKey)
    ) {
      e.preventDefault();
      e.stopPropagation();
      showNotification('Excel查看器处于只读模式，不允许编辑', 'warning');
    }
    
    // 允许复制操作
    if (e.ctrlKey && e.key === 'c') {
      // 不阻止复制操作
      return;
    }
  }
}

/**
 * 阻止粘贴操作
 * @param {ClipboardEvent} e - 剪贴板事件
 */
function preventPaste(e) {
  if (isEventInLuckysheet(e)) {
    e.preventDefault();
    e.stopPropagation();
    showNotification('Excel查看器处于只读模式，不允许粘贴', 'warning');
  }
}

/**
 * 检查事件是否发生在Luckysheet内部
 * @param {Event} e - 事件对象
 * @returns {boolean} - 是否在Luckysheet内
 */
function isEventInLuckysheet(e) {
  const luckysheetElement = document.getElementById('luckysheet');
  return luckysheetElement && (luckysheetElement.contains(e.target) || e.target.closest('#luckysheet'));
}

// 监听文件选择事件
document.getElementById('excelFiles').addEventListener('change', async (e) => {
  const files = e.target.files;
  if (files.length > 0) {
    // 检查是否按住了Shift键，如果是则替换现有文件，否则追加
    const append = !e.shiftKey;
    await loadExcelFiles(files, append);
    
    if (append && excelFiles.length > files.length) {
      showNotification('已添加文件，按住Shift选择可替换所有文件');
    }
  }
});

// 拖放功能实现
document.addEventListener('DOMContentLoaded', function() {
  const dropArea = document.getElementById('dropArea');
  
  // 阻止默认行为（防止浏览器直接打开文件）
  ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
    dropArea.addEventListener(eventName, preventDefaults, false);
    document.body.addEventListener(eventName, preventDefaults, false);
  });
  
  // 高亮显示拖放区域
  ['dragenter', 'dragover'].forEach(eventName => {
    dropArea.addEventListener(eventName, highlight, false);
  });
  
  ['dragleave', 'drop'].forEach(eventName => {
    dropArea.addEventListener(eventName, unhighlight, false);
  });
  
  // 处理拖放的文件
  dropArea.addEventListener('drop', handleDrop, false);
  
  // 点击拖放区域也可以触发文件选择
  dropArea.addEventListener('click', function() {
    document.getElementById('excelFiles').click();
  });
  
  function preventDefaults(e) {
    e.preventDefault();
    e.stopPropagation();
  }
  
  function highlight() {
    dropArea.classList.add('active');
  }
  
  function unhighlight() {
    dropArea.classList.remove('active');
  }
  
  function handleDrop(e) {
    const dt = e.dataTransfer;
    const files = dt.files;
    
    // 过滤出Excel文件
    const excelFiles = Array.from(files).filter(file => {
      return file.name.endsWith('.xlsx') || file.name.endsWith('.xls');
    });
    
    if (excelFiles.length > 0) {
      // 默认追加模式，按住Shift键时替换现有文件
      const append = !e.shiftKey;
      loadExcelFiles(excelFiles, append);
      
      if (append) {
        showNotification('已添加文件，按住Shift拖放可替换所有文件');
      } else {
        showNotification('已替换所有文件');
      }
    } else {
      alert('请选择Excel文件（.xlsx或.xls格式）');
    }
  }
});

/**
 * 加载Excel文件
 * @param {FileList} files - 用户选择的文件列表
 * @param {boolean} append - 是否追加到现有文件列表，默认为false
 */
async function loadExcelFiles(files, append = false) {
  // 如果不是追加模式，则清空现有文件列表和文件监听器
  if (!append) {
    // 清除所有文件监听器
    Object.values(fileWatchers).forEach(watcher => {
      if (watcher && typeof watcher.unwatch === 'function') {
        watcher.unwatch();
      }
    });
    fileWatchers = {};
    excelFiles = [];
  }
  
  // 记录添加前的文件数量
  const previousCount = excelFiles.length;
  
  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    try {
      const data = await readExcelFile(file);
      const fileId = generateFileId(file);
      
      // 检查是否已经存在同名文件
      const existingIndex = excelFiles.findIndex(f => f.fileName === file.name);
      if (existingIndex >= 0) {
        // 如果存在同名文件，替换它
        excelFiles[existingIndex] = {
          fileName: file.name,
          fileId: fileId,
          sheets: data,
          lastModified: file.lastModified,
          size: file.size,
          type: file.type,
          status: 'active' // 文件状态：active=正常, deleted=已删除
        };
      } else {
        // 如果不存在，添加到列表
        excelFiles.push({
          fileName: file.name,
          fileId: fileId,
          sheets: data,
          lastModified: file.lastModified,
          size: file.size,
          type: file.type,
          status: 'active'
        });
      }
      
      // 设置文件监听
      setupFileWatcher(file, fileId);
    } catch (error) {
      console.error(`读取文件 ${file.name} 时出错:`, error);
    }
  }
  
  renderFileList();
  
  // 保存到本地存储
  saveDataToLocalStorage();
  
  // 如果有文件，默认显示第一个新添加的文件的第一个sheet
  if (excelFiles.length > 0) {
    const indexToShow = append && previousCount > 0 ? previousCount : 0;
    if (indexToShow < excelFiles.length) {
      showSheet(indexToShow, 0);
      
      // 自动点击对应的文件
      const fileItems = document.querySelectorAll('.file-item');
      if (fileItems && fileItems[indexToShow]) {
        fileItems[indexToShow].click();
      }
    }
  }
  
  // 更新持久化状态提示
  updatePersistenceStatus();
}

/**
 * 为文件生成唯一ID
 * @param {File} file - 文件对象
 * @returns {string} - 文件唯一ID
 */
function generateFileId(file) {
  return `${file.name}_${file.lastModified}_${file.size}`;
}

/**
 * 设置文件监听
 * @param {File} file - 文件对象
 * @param {string} fileId - 文件唯一ID
 */
function setupFileWatcher(file, fileId) {
  // 在浏览器环境中，我们无法直接监听本地文件系统的变化
  // 但我们可以在用户下次选择相同名称的文件时检测变化
  
  // 存储文件的引用和元数据，以便后续比较
  fileWatchers[fileId] = {
    file: file,
    lastModified: file.lastModified,
    size: file.size,
    
    // 检查文件是否已更改
    checkForChanges: function(newFile) {
      if (newFile.lastModified !== this.lastModified || newFile.size !== this.size) {
        // 文件已更改，更新引用和元数据
        this.file = newFile;
        this.lastModified = newFile.lastModified;
        this.size = newFile.size;
        return true;
      }
      return false;
    },
    
    // 标记文件为已删除状态
    markAsDeleted: function() {
      const index = excelFiles.findIndex(f => f.fileId === fileId);
      if (index >= 0) {
        excelFiles[index].status = 'deleted';
        renderFileList();
        saveDataToLocalStorage();
        showNotification(`文件 "${excelFiles[index].fileName}" 已被删除或移动，但数据仍保留在查看器中`, 'warning');
      }
    },
    
    // 清除监听
    unwatch: function() {
      delete fileWatchers[fileId];
    }
  };
}

/**
 * 读取Excel文件内容
 * @param {File} file - Excel文件对象
 * @returns {Promise} - 包含sheet数据的Promise
 */
function readExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    
    reader.onload = function(e) {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        const sheets = [];
        
        workbook.SheetNames.forEach(sheetName => {
          const worksheet = workbook.Sheets[sheetName];
          const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
          
          sheets.push({
            name: sheetName,
            data: jsonData
          });
        });
        
        resolve(sheets);
      } catch (error) {
        reject(error);
      }
    };
    
    reader.onerror = function(error) {
      reject(error);
    };
    
    reader.readAsArrayBuffer(file);
  });
}

/**
 * 渲染文件列表和对应的sheet列表
 */
function renderFileList() {
  const fileListEl = document.getElementById('fileList');
  fileListEl.innerHTML = '';
  
  excelFiles.forEach((file, fileIndex) => {
    // 创建文件项
    const fileItem = document.createElement('div');
    fileItem.className = file.status === 'active' ? 'file-item' : 'file-item deleted';
    
    // 创建文件名容器
    const fileNameSpan = document.createElement('span');
    fileNameSpan.textContent = file.fileName;
    fileItem.appendChild(fileNameSpan);
    
    // 如果文件已删除，添加删除标记
    if (file.status === 'deleted') {
      const deletedMark = document.createElement('span');
      deletedMark.className = 'deleted-mark';
      deletedMark.textContent = '(已删除)';
      fileItem.appendChild(deletedMark);
      
      // 添加刷新按钮
      const refreshBtn = document.createElement('button');
      refreshBtn.className = 'refresh-btn';
      refreshBtn.textContent = '重新选择';
      refreshBtn.title = '重新选择此文件';
      refreshBtn.addEventListener('click', (e) => {
        e.stopPropagation(); // 阻止事件冒泡
        
        // 创建一个临时的文件输入元素
        const tempFileInput = document.createElement('input');
        tempFileInput.type = 'file';
        tempFileInput.accept = '.xlsx,.xls';
        tempFileInput.style.display = 'none';
        document.body.appendChild(tempFileInput);
        
        // 监听文件选择
        tempFileInput.addEventListener('change', async (e) => {
          if (e.target.files.length > 0) {
            const newFile = e.target.files[0];
            
            // 检查文件名是否匹配
            if (newFile.name === file.fileName) {
              try {
                const data = await readExcelFile(newFile);
                const fileId = generateFileId(newFile);
                
                // 更新文件数据
                excelFiles[fileIndex] = {
                  fileName: newFile.name,
                  fileId: fileId,
                  sheets: data,
                  lastModified: newFile.lastModified,
                  size: newFile.size,
                  type: newFile.type,
                  status: 'active'
                };
                
                // 设置文件监听
                setupFileWatcher(newFile, fileId);
                
                // 更新UI
                renderFileList();
                saveDataToLocalStorage();
                showSheet(fileIndex, 0);
                
                // 自动点击该文件
                setTimeout(() => {
                  const updatedFileItems = document.querySelectorAll('.file-item');
                  if (updatedFileItems && updatedFileItems[fileIndex]) {
                    updatedFileItems[fileIndex].click();
                  }
                }, 100);
                
                showNotification(`文件 "${newFile.name}" 已重新加载`, 'success');
              } catch (error) {
                console.error(`重新加载文件 ${newFile.name} 时出错:`, error);
                showNotification(`重新加载文件失败: ${error.message}`, 'error');
              }
            } else {
              showNotification(`文件名不匹配，请选择名为 "${file.fileName}" 的文件`, 'error');
            }
          }
          
          // 移除临时输入元素
          document.body.removeChild(tempFileInput);
        });
        
        // 触发文件选择
        tempFileInput.click();
      });
      fileItem.appendChild(refreshBtn);
    }
    
    fileItem.addEventListener('click', () => {
      // 移除所有文件项的active类
      document.querySelectorAll('.file-item').forEach(el => el.classList.remove('active'));
      fileItem.classList.add('active');
      
      // 切换sheet列表的显示状态
      const allSheetLists = document.querySelectorAll('[id^="sheets-"]');
      allSheetLists.forEach(list => {
        list.style.display = 'none';
      });
      
      const sheetList = document.getElementById(`sheets-${fileIndex}`);
      sheetList.style.display = 'block';
      
      // 如果当前文件索引不同，则显示第一个sheet
      if (currentFileIndex !== fileIndex) {
        currentFileIndex = fileIndex;
        showSheet(fileIndex, 0);
        
        // 自动点击第一个sheet
        const firstSheetItem = sheetList.querySelector('.sheet-item');
        if (firstSheetItem) {
          firstSheetItem.click();
        }
      }
    });
    
    fileListEl.appendChild(fileItem);
    
    // 创建sheet列表容器
    const sheetList = document.createElement('div');
    sheetList.id = `sheets-${fileIndex}`;
    sheetList.style.display = 'none';
    
    // 添加每个sheet项
    file.sheets.forEach((sheet, sheetIndex) => {
      const sheetItem = document.createElement('div');
      sheetItem.className = 'sheet-item';
      sheetItem.textContent = sheet.name;
      sheetItem.addEventListener('click', () => {
        document.querySelectorAll('.sheet-item').forEach(el => el.classList.remove('active'));
        sheetItem.classList.add('active');
        showSheet(fileIndex, sheetIndex);
      });
      sheetList.appendChild(sheetItem);
    });
    
    fileListEl.appendChild(sheetList);
  });
}

/**
 * 显示指定的Excel文件和sheet
 * @param {number} fileIndex - 文件索引
 * @param {number} sheetIndex - sheet索引
 */
function showSheet(fileIndex, sheetIndex) {
  currentFileIndex = fileIndex;
  currentSheetIndex = sheetIndex;
  
  const file = excelFiles[fileIndex];
  const sheet = file.sheets[sheetIndex];
  
  // 转换数据为Luckysheet格式
  const luckysheetData = [];
  
  // 添加所有sheet
  file.sheets.forEach((sheet, idx) => {
    const sheetData = {
      name: sheet.name,
      index: idx,
      status: idx === sheetIndex ? 1 : 0,
      order: idx,
      celldata: []
    };
    
    // 转换单元格数据
    sheet.data.forEach((row, r) => {
      row.forEach((cell, c) => {
        if (cell !== null && cell !== undefined) {
          sheetData.celldata.push({
            r: r,
            c: c,
            v: { v: cell, m: cell }
          });
        }
      });
    });
    
    luckysheetData.push(sheetData);
  });
  
  // 重新加载Luckysheet - 设置为只读模式
  luckysheet.destroy();
  luckysheet.create({
    container: 'luckysheet',
    data: luckysheetData,
    title: file.fileName,
    showinfobar: false,
    showsheetbar: true,
    showstatisticBar: true,
    allowUpdate: false, // 禁止更新
    cellRightClickConfig: {copy: true, paste: false}, // 允许复制，禁止粘贴
    editMode: false, // 禁用编辑模式
    forceCalculation: false, // 禁止公式重新计算
    enableAddRow: false, // 禁止添加行
    enableAddCol: false, // 禁止添加列
    enableAddBackTop: false, // 禁止回到顶部
    rowHeaderWidth: 46, // 固定行标题宽度
    columnHeaderHeight: 20, // 固定列标题高度
    enablePage: false, // 禁用分页
    userInfo: false, // 禁用用户信息
    allowEdit: false, // 禁止编辑
    allowCopy: true, // 允许复制
    hook: {
      cellEditBefore: function() { 
        // 阻止单元格编辑
        showNotification('Excel处于只读模式，不允许修改内容', 'warning');
        return false; 
      }
    }
  });
  
  // 保存当前状态
  saveDataToLocalStorage();
}

/**
 * 将数据保存到本地存储
 */
function saveDataToLocalStorage() {
  try {
    // 创建一个简化版的数据结构来保存
    const dataToSave = excelFiles.map(file => ({
      fileName: file.fileName,
      fileId: file.fileId,
      sheets: file.sheets,
      lastModified: file.lastModified,
      size: file.size,
      type: file.type,
      status: file.status || 'active'
    }));
    
    // 保存当前状态
    const state = {
      files: dataToSave,
      currentFileIndex,
      currentSheetIndex,
      timestamp: new Date().toLocaleString()
    };
    
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    updatePersistenceStatus();
  } catch (error) {
    console.error('保存数据到本地存储时出错:', error);
    
    // 如果是存储空间不足错误，尝试清理并提示用户
    if (error.name === 'QuotaExceededError') {
      showNotification('本地存储空间不足，无法保存所有数据', 'error');
    }
  }
}

/**
 * 从本地存储加载数据
 */
function loadSavedData() {
  try {
    const savedData = localStorage.getItem(STORAGE_KEY);
    if (savedData) {
      const state = JSON.parse(savedData);
      
      if (state.files && Array.isArray(state.files) && state.files.length > 0) {
        // 确保每个文件对象都有status属性
        excelFiles = state.files.map(file => {
          // 如果没有status属性，添加默认值'active'
          if (!file.hasOwnProperty('status')) {
            file.status = 'active';
          }
          // 如果没有fileId属性，生成一个
          if (!file.hasOwnProperty('fileId')) {
            file.fileId = `${file.fileName}_${Date.now()}_${Math.random().toString(36).substr(2, 9)}`;
          }
          return file;
        });
        
        renderFileList();
        
        // 检查文件是否存在
        checkFilesExistence();
        
        // 恢复上次查看的文件和sheet
        const fileIndex = typeof state.currentFileIndex === 'number' ? state.currentFileIndex : 0;
        const sheetIndex = typeof state.currentSheetIndex === 'number' ? state.currentSheetIndex : 0;
        
        if (fileIndex < excelFiles.length) {
          showSheet(fileIndex, sheetIndex);
          
          // 模拟点击相应的文件和sheet
          setTimeout(() => {
            const fileItems = document.querySelectorAll('.file-item');
            if (fileItems && fileItems[fileIndex]) {
              fileItems[fileIndex].click();
              
              setTimeout(() => {
                const sheetList = document.getElementById(`sheets-${fileIndex}`);
                if (sheetList) {
                  const sheetItems = sheetList.querySelectorAll('.sheet-item');
                  if (sheetItems && sheetItems[sheetIndex]) {
                    sheetItems[sheetIndex].click();
                  }
                }
              }, 100);
            }
          }, 100);
        }
        
        updatePersistenceStatus(state.timestamp);
        return true;
      }
    }
  } catch (error) {
    console.error('从本地存储加载数据时出错:', error);
  }
  
  updatePersistenceStatus(null);
  return false;
}

/**
 * 检查文件是否存在
 * 由于浏览器安全限制，无法直接检查文件是否存在
 * 这个函数主要是为了在UI上显示文件状态
 */
function checkFilesExistence() {
  // 在实际浏览器环境中，无法直接检查本地文件是否存在
  // 我们只能在用户重新选择文件时进行比较
  
  // 但我们可以提示用户可能需要重新选择文件
  if (excelFiles.some(file => file.status === 'active')) {
    showNotification('已加载保存的Excel文件数据。如果原文件已被修改，请重新选择文件更新数据。', 'info');
  }
}

/**
 * 清除所有数据
 */
function clearAllData() {
  if (excelFiles.length === 0) {
    showNotification('没有数据需要清除');
    return;
  }
  
  if (confirm('确定要清除所有Excel文件数据吗？此操作不可撤销。')) {
    excelFiles = [];
    currentFileIndex = -1;
    currentSheetIndex = -1;
    
    // 清除本地存储
    localStorage.removeItem(STORAGE_KEY);
    
    // 重新加载空白表格
    luckysheet.destroy();
    luckysheet.create({
      container: 'luckysheet',
      showinfobar: false,
      showsheetbar: true,
      showstatisticBar: true,
      allowUpdate: false, // 禁止更新
      cellRightClickConfig: {copy: true, paste: false}, // 允许复制，禁止粘贴
      editMode: false, // 禁用编辑模式
      enableAddRow: false, // 禁止添加行
      enableAddCol: false, // 禁止添加列
      enableAddBackTop: false, // 禁止回到顶部
      rowHeaderWidth: 46, // 固定行标题宽度
      columnHeaderHeight: 20, // 固定列标题高度
      enablePage: false, // 禁用分页
      userInfo: false, // 禁用用户信息
      allowEdit: false, // 禁止编辑
      allowCopy: true, // 允许复制
      data: [{ name: '空白', celldata: [] }],
      hook: {
        cellEditBefore: function() { 
          // 阻止单元格编辑
          showNotification('Excel处于只读模式，不允许修改内容', 'warning');
          return false; 
        }
      }
    });
    
    // 清空文件列表
    renderFileList();
    
    showNotification('已清除所有数据');
    updatePersistenceStatus(null);
  }
}

/**
 * 更新持久化状态提示
 */
function updatePersistenceStatus(timestamp = null) {
  const statusEl = document.getElementById('persistenceStatus');
  
  if (!timestamp && excelFiles.length === 0) {
    statusEl.textContent = '无已保存的数据';
    return;
  }
  
  if (!timestamp) {
    timestamp = new Date().toLocaleString();
  }
  
  const fileCount = excelFiles.length;
  statusEl.textContent = `已保存 ${fileCount} 个文件 (上次更新: ${timestamp})`;
}

/**
 * 显示通知消息
 * @param {string} message - 通知消息
 * @param {string} type - 通知类型 (info, success, error, warning)
 */
function showNotification(message, type = 'info') {
  // 检查是否已存在通知元素
  let notificationEl = document.querySelector('.notification');
  
  if (!notificationEl) {
    // 创建通知元素
    notificationEl = document.createElement('div');
    notificationEl.className = 'notification';
    document.body.appendChild(notificationEl);
    
    // 添加样式
    const style = document.createElement('style');
    style.textContent = `
      .notification {
        position: fixed;
        bottom: 20px;
        right: 20px;
        padding: 10px 20px;
        border-radius: 4px;
        color: white;
        font-size: 14px;
        z-index: 9999;
        transition: opacity 0.3s, transform 0.3s;
        opacity: 0;
        transform: translateY(20px);
      }
      .notification.show {
        opacity: 1;
        transform: translateY(0);
      }
      .notification.info { background-color: #2196F3; }
      .notification.success { background-color: #4CAF50; }
      .notification.error { background-color: #F44336; }
      .notification.warning { background-color: #FF9800; }
    `;
    document.head.appendChild(style);
  }
  
  // 设置通知类型和消息
  notificationEl.className = `notification ${type}`;
  notificationEl.textContent = message;
  
  // 显示通知
  setTimeout(() => {
    notificationEl.classList.add('show');
    
    // 3秒后隐藏
    setTimeout(() => {
      notificationEl.classList.remove('show');
    }, 3000);
  }, 10);
}