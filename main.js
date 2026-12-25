// Import Electron modules for creating windows, dialogs, and IPC handlers
const { app, BrowserWindow, dialog, ipcMain } = require('electron');
// Import Node.js path and file system helpers
const path = require('path');
const fs = require('fs');
// Import ExcelJS to generate properly formatted .xlsx Excel workbooks
const ExcelJS = require('exceljs');

// Prevent Windows GPU compositing from hiding the mouse cursor over input boxes
app.disableHardwareAcceleration();

// Keep a reference to the main application window
let mainWindow = null;

// Store a file path if the user launched the app by double-clicking a .challan file in Windows Explorer
let pendingOpenFilePath = null;

// Month names used to build readable month folders and filenames like "Challans December 2026.challan"
const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'
];

// Find a .challan (or .json) file path passed in command-line arguments
function extractChallanPathFromArgv(argv) {
  if (!Array.isArray(argv)) {
    return null;
  }
  for (let i = 1; i < argv.length; i++) {
    const arg = argv[i];
    if (arg && !arg.startsWith('-') && /\.(challan|json)$/i.test(arg) && fs.existsSync(arg)) {
      return arg;
    }
  }
  return null;
}

// Enforce a single app window so double-clicking a .challan file opens it in the existing window
const gotSingleInstanceLock = app.requestSingleInstanceLock();
if (!gotSingleInstanceLock) {
  app.quit();
} else {
  pendingOpenFilePath = extractChallanPathFromArgv(process.argv);
  app.on('second-instance', function (event, commandLine) {
    const filePath = extractChallanPathFromArgv(commandLine);
    if (mainWindow) {
      if (mainWindow.isMinimized()) {
        mainWindow.restore();
      }
      mainWindow.focus();
      if (filePath) {
        const opened = readExternalChallanFile(filePath);
        if (opened && !opened.error) {
          mainWindow.webContents.send('open-external-challan', opened);
        }
      }
    }
  });
}

// Path to settings.json in Windows AppData where the chosen save folder is remembered
function getSettingsPath() {
  return path.join(app.getPath('userData'), 'settings.json');
}

// Read saved settings (such as the default save folder on C: or D: drive)
function readSettings() {
  try {
    const raw = fs.readFileSync(getSettingsPath(), 'utf8');
    return JSON.parse(raw);
  } catch (error) {
    return {};
  }
}

// Save settings back to disk
function writeSettings(settings) {
  fs.writeFileSync(getSettingsPath(), JSON.stringify(settings, null, 2), 'utf8');
}

// Get current local month in YYYY-MM format
function getCurrentMonthKey() {
  const now = new Date();
  now.setMinutes(now.getMinutes() - now.getTimezoneOffset());
  return now.toISOString().slice(0, 7);
}

// Convert YYYY-MM (e.g. "2026-12") into "December 2026" for the subfolder name
function getMonthFolderName(monthKey) {
  const parts = String(monthKey || '').split('-');
  const year = parts[0];
  const monthIndex = parseInt(parts[1], 10) - 1;
  const monthName = MONTH_NAMES[monthIndex];
  if (!year || !monthName) {
    return monthKey;
  }
  return monthName + ' ' + year;
}

// Convert YYYY-MM (e.g. "2026-12") into "Challans December 2026.challan"
function getMonthlyChallanFileName(monthKey) {
  return 'Challans ' + getMonthFolderName(monthKey) + '.challan';
}

// Parse "January 2027" folder name back into "2027-01" (returns null if not a month folder)
function parseMonthKeyFromFolderName(folderName) {
  const match = folderName.match(/^([A-Za-z]+) (\d{4})$/);
  if (!match) {
    return null;
  }
  const monthIndex = MONTH_NAMES.findIndex(function (m) {
    return m.toLowerCase() === match[1].toLowerCase();
  });
  if (monthIndex === -1) {
    return null;
  }
  return match[2] + '-' + String(monthIndex + 1).padStart(2, '0');
}

// Parse "Challans December 2026.challan" (or .json) into "2026-12"
function parseMonthKeyFromFileName(fileName) {
  const match = fileName.match(/^Challans ([A-Za-z]+) (\d{4})\.(challan|json)$/i);
  if (!match) {
    return null;
  }
  return parseMonthKeyFromFolderName(match[1] + ' ' + match[2]);
}

// Strictly read a monthly .challan file; throw if it exists but cannot be parsed
function readMonthlyFileStrict(filePath, monthKey) {
  if (!fs.existsSync(filePath)) {
    return { month: monthKey, challans: [] };
  }
  const raw = fs.readFileSync(filePath, 'utf8');
  const parsed = JSON.parse(raw);
  if (!parsed || !Array.isArray(parsed.challans)) {
    throw new Error('Invalid monthly file format in ' + path.basename(filePath));
  }
  return parsed;
}

// Write a monthly file atomically inside <folder>/<Month Year>/Challans <Month Year>.challan
function writeMonthlyFileSafely(folder, monthKey, monthData) {
  const monthDir = path.join(folder, getMonthFolderName(monthKey));
  fs.mkdirSync(monthDir, { recursive: true });

  const fileName = getMonthlyChallanFileName(monthKey);
  const targetPath = path.join(monthDir, fileName);

  // Write to a temporary file first, then rename so partial writes never corrupt the file
  const tempPath = targetPath + '.tmp';
  fs.writeFileSync(tempPath, JSON.stringify(monthData, null, 2), 'utf8');
  fs.renameSync(tempPath, targetPath);

  return {
    filePath: targetPath,
    displayPath: getMonthFolderName(monthKey) + '\\' + fileName
  };
}

// Read an external file double-clicked in Windows Explorer (supports monthly .challan or single challan)
function readExternalChallanFile(filePath) {
  try {
    const raw = fs.readFileSync(filePath, 'utf8');
    const parsed = JSON.parse(raw);
    if (parsed && Array.isArray(parsed.challans)) {
      const mKey = parsed.month || parseMonthKeyFromFileName(path.basename(filePath)) || getCurrentMonthKey();
      return { type: 'monthly', monthKey: mKey, challans: parsed.challans, filePath: filePath };
    }
    if (parsed && parsed.no && Array.isArray(parsed.items)) {
      return { type: 'single', challan: parsed, filePath: filePath };
    }
    return { error: 'Not a valid challan file: ' + path.basename(filePath) };
  } catch (error) {
    return { error: 'Could not read ' + path.basename(filePath) + ': ' + error.message };
  }
}

// Scan all month subfolders for "Challans <Month Year>.challan", auto-merging any legacy single files
function scanFolderMetadata(folder) {
  const monthsSet = new Set([getCurrentMonthKey()]);
  const usedNumbersByMonth = {};
  const challansByMonth = {};

  if (!folder || !fs.existsSync(folder)) {
    return {
      months: Array.from(monthsSet).sort().reverse(),
      usedNumbersByMonth: usedNumbersByMonth,
      challansByMonth: challansByMonth
    };
  }

  function addChallanToIndex(monthKey, challan) {
    if (!challan || !challan.no) {
      return;
    }
    const id = challan.id || challan.no;
    challan.id = id;
    if (!usedNumbersByMonth[monthKey]) {
      usedNumbersByMonth[monthKey] = {};
    }
    usedNumbersByMonth[monthKey][challan.no] = id;
    if (!challansByMonth[monthKey]) {
      challansByMonth[monthKey] = [];
    }
    const idx = challansByMonth[monthKey].findIndex(function (c) { return c.id === id; });
    if (idx >= 0) {
      challansByMonth[monthKey][idx] = challan;
    } else {
      challansByMonth[monthKey].push(challan);
    }
  }

  const entries = fs.readdirSync(folder, { withFileTypes: true });
  entries.forEach(function (entry) {
    if (!entry.isDirectory()) {
      return;
    }
    const subDir = path.join(folder, entry.name);
    const folderMonthKey = parseMonthKeyFromFolderName(entry.name);
    if (folderMonthKey) {
      monthsSet.add(folderMonthKey);
    }

    const subFiles = fs.readdirSync(subDir);
    const legacySingleFiles = [];

    // First read monthly files (Challans <Month Year>.challan or .json)
    subFiles.forEach(function (subName) {
      const fullPath = path.join(subDir, subName);
      const parsedMonth = parseMonthKeyFromFileName(subName);
      if (parsedMonth) {
        monthsSet.add(parsedMonth);
        try {
          const data = readMonthlyFileStrict(fullPath, parsedMonth);
          data.challans.forEach(function (c) {
            const mKey = (c.date && String(c.date).slice(0, 7)) || parsedMonth;
            monthsSet.add(mKey);
            addChallanToIndex(mKey, c);
          });
        } catch (e) {
          // Leave corrupt file untouched
        }
      } else if (/^Challan .+\.challan$/i.test(subName)) {
        legacySingleFiles.push(fullPath);
      }
    });

    // Auto-merge and remove any old individual "Challan <no>.challan" files
    if (legacySingleFiles.length > 0 && folderMonthKey) {
      let mergedAny = false;
      legacySingleFiles.forEach(function (singlePath) {
        try {
          const parsed = JSON.parse(fs.readFileSync(singlePath, 'utf8'));
          if (parsed && parsed.no && Array.isArray(parsed.items)) {
            const mKey = (parsed.date && String(parsed.date).slice(0, 7)) || folderMonthKey;
            monthsSet.add(mKey);
            addChallanToIndex(mKey, parsed);
            mergedAny = true;
            fs.unlinkSync(singlePath);
          }
        } catch (e) {
          // Ignore unreadable legacy file
        }
      });
      if (mergedAny) {
        Object.keys(challansByMonth).forEach(function (mKey) {
          writeMonthlyFileSafely(folder, mKey, { month: mKey, challans: challansByMonth[mKey] });
        });
      }
    }
  });

  // Sort each month's challans by D.C. No.
  Object.keys(challansByMonth).forEach(function (mKey) {
    challansByMonth[mKey].sort(function (a, b) {
      return String(a.no).localeCompare(String(b.no), undefined, { numeric: true });
    });
  });

  return {
    months: Array.from(monthsSet).sort().reverse(),
    usedNumbersByMonth: usedNumbersByMonth,
    challansByMonth: challansByMonth
  };
}

// Create the main desktop window
function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1140,
    height: 860,
    title: 'Manjeera Challan Maker',
    icon: path.join(__dirname, 'logo.ico'),
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  mainWindow.setMenuBarVisibility(false);
  mainWindow.loadFile(path.join(__dirname, 'index.html'));

  // Warn the user with a native Windows dialog if they try to close with unsaved changes
  mainWindow.webContents.on('will-prevent-unload', function (event) {
    const choice = dialog.showMessageBoxSync(mainWindow, {
      type: 'question',
      buttons: ['Cancel', 'Discard & Close'],
      defaultId: 0,
      cancelId: 0,
      title: 'Unsaved Changes',
      message: 'You have unsaved changes.',
      detail: 'If you close now, your unsaved changes will be lost.'
    });
    if (choice === 1) {
      event.preventDefault();
    }
  });
}

// Ask the user to choose a save folder on C:, D:, or any drive and remember it
async function promptAndSaveFolder() {
  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Choose folder to save Delivery Challans',
    properties: ['openDirectory', 'createDirectory']
  });

  if (result.canceled || result.filePaths.length === 0) {
    return null;
  }

  const chosenFolder = result.filePaths[0];
  const settings = readSettings();
  settings.saveFolder = chosenFolder;
  writeSettings(settings);
  return chosenFolder;
}

// --- Handle requests from index.html (via preload.js) ---

// Return any .challan file that was double-clicked to launch the app
ipcMain.handle('get-pending-open-file', function () {
  if (!pendingOpenFilePath) {
    return null;
  }
  const filePath = pendingOpenFilePath;
  pendingOpenFilePath = null;
  return readExternalChallanFile(filePath);
});

// Return the currently remembered default save folder
ipcMain.handle('get-save-folder', function () {
  const settings = readSettings();
  return settings.saveFolder || '';
});

// Let the user pick or change the default save folder
ipcMain.handle('choose-save-folder', async function () {
  return await promptAndSaveFolder();
});

// List challans for a given monthKey ("2026-12"), or "ALL" across all months
ipcMain.handle('list-month-challans', function (event, monthKey) {
  const settings = readSettings();
  const folder = settings.saveFolder || '';
  const targetMonth = monthKey || getCurrentMonthKey();
  const meta = scanFolderMetadata(folder);

  if (!folder || !fs.existsSync(folder)) {
    return {
      folder: folder,
      months: meta.months,
      challans: [],
      usedNumbersByMonth: meta.usedNumbersByMonth
    };
  }

  if (targetMonth === 'ALL') {
    let allChallans = [];
    meta.months.forEach(function (mKey) {
      if (meta.challansByMonth[mKey]) {
        allChallans = allChallans.concat(meta.challansByMonth[mKey]);
      }
    });
    return {
      folder: folder,
      months: meta.months,
      challans: allChallans,
      usedNumbersByMonth: meta.usedNumbersByMonth
    };
  }

  return {
    folder: folder,
    months: meta.months,
    challans: meta.challansByMonth[targetMonth] || [],
    usedNumbersByMonth: meta.usedNumbersByMonth
  };
});

// Save or update a challan inside <saveFolder>/<Month Year>/Challans <Month Year>.challan
ipcMain.handle('save-challan-monthly', async function (event, payload) {
  const settings = readSettings();
  let folder = settings.saveFolder;

  if (!folder || !fs.existsSync(folder)) {
    folder = await promptAndSaveFolder();
    if (!folder) {
      return { canceled: true };
    }
  }

  const challan = { ...payload.challan };
  const previousMonthKey = payload.previousMonthKey;
  const newMonthKey = String(challan.date || '').slice(0, 7) || getCurrentMonthKey();

  const meta = scanFolderMetadata(folder);
  const monthUsed = meta.usedNumbersByMonth[newMonthKey] || {};
  if (monthUsed[challan.no] && monthUsed[challan.no] !== challan.id) {
    return { error: 'D.C. No. ' + challan.no + ' is already used in ' + getMonthFolderName(newMonthKey) + '.' };
  }

  const newFilePath = path.join(folder, getMonthFolderName(newMonthKey), getMonthlyChallanFileName(newMonthKey));
  let newMonthData;
  try {
    newMonthData = readMonthlyFileStrict(newFilePath, newMonthKey);
  } catch (error) {
    return { error: 'Refused to overwrite unreadable file ' + getMonthlyChallanFileName(newMonthKey) + '.' };
  }

  // If the challan moved to a different month, remove it from the old month's file first
  if (previousMonthKey && previousMonthKey !== newMonthKey) {
    const oldFilePath = path.join(folder, getMonthFolderName(previousMonthKey), getMonthlyChallanFileName(previousMonthKey));
    if (fs.existsSync(oldFilePath)) {
      let oldMonthData;
      try {
        oldMonthData = readMonthlyFileStrict(oldFilePath, previousMonthKey);
      } catch (error) {
        return { error: 'Refused to overwrite unreadable file ' + getMonthlyChallanFileName(previousMonthKey) + '.' };
      }
      oldMonthData.challans = oldMonthData.challans.filter(function (c) {
        return c.id !== challan.id;
      });
      writeMonthlyFileSafely(folder, previousMonthKey, oldMonthData);
    }
  }

  // Update existing challan in place or add to the monthly file
  const existingIdx = newMonthData.challans.findIndex(function (c) {
    return c.id === challan.id;
  });
  if (existingIdx >= 0) {
    newMonthData.challans[existingIdx] = challan;
  } else {
    newMonthData.challans.push(challan);
  }

  const writeResult = writeMonthlyFileSafely(folder, newMonthKey, newMonthData);
  const updatedMeta = scanFolderMetadata(folder);

  return {
    canceled: false,
    folder: folder,
    monthKey: newMonthKey,
    filePath: writeResult.filePath,
    fileName: writeResult.displayPath,
    months: updatedMeta.months,
    usedNumbersByMonth: updatedMeta.usedNumbersByMonth
  };
});

// Import one or more old .json or .challan files into their matching monthly .challan files
ipcMain.handle('import-old-challans', async function () {
  const settings = readSettings();
  let folder = settings.saveFolder;

  if (!folder || !fs.existsSync(folder)) {
    folder = await promptAndSaveFolder();
    if (!folder) {
      return { canceled: true };
    }
  }

  const result = await dialog.showOpenDialog(mainWindow, {
    title: 'Select old challan files to import',
    filters: [{ name: 'Challan Files', extensions: ['json', 'challan'] }],
    properties: ['openFile', 'multiSelections']
  });

  if (result.canceled || result.filePaths.length === 0) {
    return { canceled: true };
  }

  const meta = scanFolderMetadata(folder);
  const usedNumbersByMonth = meta.usedNumbersByMonth;
  const monthCache = {};
  let importedCount = 0;
  let skippedCount = 0;

  function importOneChallan(d, idx) {
    if (!d || !d.no || !Array.isArray(d.items)) {
      skippedCount++;
      return;
    }
    const challanId = d.id || String(Date.now() + idx);
    const monthKey = (d.date && String(d.date).slice(0, 7)) || getCurrentMonthKey();
    if (!usedNumbersByMonth[monthKey]) {
      usedNumbersByMonth[monthKey] = {};
    }
    if (usedNumbersByMonth[monthKey][d.no] && usedNumbersByMonth[monthKey][d.no] !== challanId) {
      skippedCount++;
      return;
    }
    if (!monthCache[monthKey]) {
      const mPath = path.join(folder, getMonthFolderName(monthKey), getMonthlyChallanFileName(monthKey));
      monthCache[monthKey] = readMonthlyFileStrict(mPath, monthKey);
    }
    const challanObj = { ...d, id: challanId };
    const list = monthCache[monthKey].challans;
    const existingIdx = list.findIndex(function (c) { return c.id === challanId; });
    if (existingIdx >= 0) {
      list[existingIdx] = challanObj;
    } else {
      list.push(challanObj);
    }
    usedNumbersByMonth[monthKey][d.no] = challanId;
    importedCount++;
  }

  result.filePaths.forEach(function (filePath, idx) {
    const res = readExternalChallanFile(filePath);
    if (res.error) {
      skippedCount++;
      return;
    }
    if (res.type === 'monthly') {
      res.challans.forEach(function (c, subIdx) {
        importOneChallan(c, idx * 1000 + subIdx);
      });
    } else if (res.type === 'single') {
      importOneChallan(res.challan, idx);
    }
  });

  Object.keys(monthCache).forEach(function (monthKey) {
    writeMonthlyFileSafely(folder, monthKey, monthCache[monthKey]);
  });

  const updatedMeta = scanFolderMetadata(folder);
  return {
    canceled: false,
    folder: folder,
    importedCount: importedCount,
    skippedCount: skippedCount,
    months: updatedMeta.months,
    usedNumbersByMonth: updatedMeta.usedNumbersByMonth
  };
});

// Export the rendered A4 challan as a PDF file (defaults inside the challan's month subfolder)
ipcMain.handle('save-pdf', async function (event, payload) {
  const settings = readSettings();
  let defaultPath = payload.suggestedName;
  if (settings.saveFolder && fs.existsSync(settings.saveFolder)) {
    const monthKey = payload.monthKey || getCurrentMonthKey();
    const monthDir = path.join(settings.saveFolder, getMonthFolderName(monthKey));
    fs.mkdirSync(monthDir, { recursive: true });
    defaultPath = path.join(monthDir, payload.suggestedName);
  }

  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Save Delivery Challan as PDF',
    defaultPath: defaultPath,
    filters: [{ name: 'PDF Files', extensions: ['pdf'] }]
  });

  if (result.canceled || !result.filePath) {
    return { canceled: true };
  }

  const pdfBuffer = await mainWindow.webContents.printToPDF({
    pageSize: 'A4',
    printBackground: true,
    preferCSSPageSize: true
  });

  fs.writeFileSync(result.filePath, pdfBuffer);
  return {
    canceled: false,
    filePath: result.filePath,
    fileName: path.basename(result.filePath)
  };
});

// Delete a single challan entry from its monthly .challan file after confirmation
ipcMain.handle('delete-challan', async function (event, payload) {
  const settings = readSettings();
  const folder = settings.saveFolder;
  const monthKey = payload && payload.monthKey;
  const id = payload && payload.id;

  if (!folder || !monthKey || !id) {
    return { canceled: true, error: 'Missing challan details.' };
  }

  const filePath = path.join(folder, getMonthFolderName(monthKey), getMonthlyChallanFileName(monthKey));
  if (!fs.existsSync(filePath)) {
    return { canceled: true, error: 'Monthly challan file not found on disk.' };
  }

  const choice = dialog.showMessageBoxSync(mainWindow, {
    type: 'warning',
    buttons: ['Cancel', 'Delete'],
    defaultId: 0,
    cancelId: 0,
    title: 'Delete Challan',
    message: 'Delete Challan ' + (payload.no || '') + '?',
    detail: 'This will remove it from ' + getMonthlyChallanFileName(monthKey) + '.'
  });

  if (choice !== 1) {
    return { canceled: true };
  }

  let monthData;
  try {
    monthData = readMonthlyFileStrict(filePath, monthKey);
  } catch (error) {
    return { canceled: true, error: 'Could not read ' + getMonthlyChallanFileName(monthKey) + '.' };
  }

  monthData.challans = monthData.challans.filter(function (c) {
    return c.id !== id;
  });
  writeMonthlyFileSafely(folder, monthKey, monthData);

  const updatedMeta = scanFolderMetadata(folder);
  return {
    canceled: false,
    months: updatedMeta.months,
    usedNumbersByMonth: updatedMeta.usedNumbersByMonth
  };
});

// Export the filtered challan list to a formatted .xlsx Excel workbook
ipcMain.handle('export-excel', async function (event, payload) {
  const settings = readSettings();
  const defaultPath = settings.saveFolder && fs.existsSync(settings.saveFolder)
    ? path.join(settings.saveFolder, payload.suggestedName)
    : payload.suggestedName;

  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Export Challans to Excel',
    defaultPath: defaultPath,
    filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
  });

  if (result.canceled || !result.filePath) {
    return { canceled: true };
  }

  const workbook = new ExcelJS.Workbook();
  const safeSheetName = String(payload.sheetName || 'Challans').replace(/[\\/*?:[\]]/g, '').slice(0, 31) || 'Challans';
  const sheet = workbook.addWorksheet(safeSheetName, {
    views: [{ state: 'frozen', ySplit: 1 }]
  });

  sheet.columns = [
    { header: 'D.C. No.', key: 'no', width: 12 },
    { header: 'Date', key: 'date', width: 14 },
    { header: 'Company', key: 'to', width: 26 },
    { header: 'Address', key: 'toaddr', width: 30 },
    { header: 'GSTIN', key: 'togst', width: 19 },
    { header: 'P.O. No.', key: 'po', width: 15 },
    { header: 'P.O. Date', key: 'podate', width: 14 },
    { header: 'Vehicle No.', key: 'vehicle', width: 16 },
    { header: 'Purpose', key: 'purpose', width: 34 },
    { header: 'Total Qty', key: 'total', width: 13 },
    { header: 'Items', key: 'items', width: 42 }
  ];

  const headerRow = sheet.getRow(1);
  headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
  headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1B5E7A' } };
  headerRow.alignment = { vertical: 'middle', horizontal: 'left' };
  headerRow.height = 24;

  (payload.rows || []).forEach(function (r) {
    const row = sheet.addRow(r);
    row.alignment = { vertical: 'top', wrapText: true };
    row.eachCell(function (cell) {
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFD9E2EC' } },
        left: { style: 'thin', color: { argb: 'FFD9E2EC' } },
        bottom: { style: 'thin', color: { argb: 'FFD9E2EC' } },
        right: { style: 'thin', color: { argb: 'FFD9E2EC' } }
      };
    });
  });

  await workbook.xlsx.writeFile(result.filePath);
  return {
    canceled: false,
    filePath: result.filePath,
    fileName: path.basename(result.filePath)
  };
});

// Start the app when Electron is ready
app.whenReady().then(function () {
  if (!gotSingleInstanceLock) {
    return;
  }
  createWindow();

  app.on('activate', function () {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

// Close the app when all windows are closed
app.on('window-all-closed', function () {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
