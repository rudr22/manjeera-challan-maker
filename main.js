// Import Electron modules for creating windows, dialogs, and IPC handlers
const { app, BrowserWindow, dialog, ipcMain } = require('electron');
// Import Node.js path and file system helpers
const path = require('path');
const fs = require('fs');

// Keep a reference to the main application window
let mainWindow = null;

// Month names used to build readable filenames like "Challans December 2026.json"
const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'
];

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

// Convert YYYY-MM (e.g. "2026-12") into "Challans December 2026.json"
function getMonthFileName(monthKey) {
  return 'Challans ' + getMonthFolderName(monthKey) + '.json';
}

// Get the full file path for a month's JSON inside its month subfolder (e.g. <folder>/December 2026/Challans December 2026.json)
function getMonthFilePath(folder, monthKey) {
  return path.join(folder, getMonthFolderName(monthKey), getMonthFileName(monthKey));
}

// Extract YYYY-MM from a filename like "Challans December 2026.json" (returns null if not a match)
function parseMonthKeyFromFileName(fileName) {
  const match = fileName.match(/^Challans ([A-Za-z]+) (\d{4})\.json$/i);
  if (!match) {
    return null;
  }
  const monthIndex = MONTH_NAMES.findIndex(function (m) {
    return m.toLowerCase() === match[1].toLowerCase();
  });
  if (monthIndex === -1) {
    return null;
  }
  const monthNum = String(monthIndex + 1).padStart(2, '0');
  return match[2] + '-' + monthNum;
}

// Strictly read a monthly file; throw an error if the file exists but cannot be parsed
function readMonthFileStrict(filePath, monthKey) {
  if (!fs.existsSync(filePath)) {
    return { exists: false, data: { month: monthKey, challans: [] } };
  }
  const raw = fs.readFileSync(filePath, 'utf8');
  const parsed = JSON.parse(raw);
  if (!parsed || !Array.isArray(parsed.challans)) {
    throw new Error('Invalid monthly file format in ' + path.basename(filePath));
  }
  return { exists: true, data: parsed };
}

// Create a backup copy before modifying an existing monthly file, then write atomically
function writeMonthFileSafely(folder, monthKey, monthData) {
  const monthDir = path.join(folder, getMonthFolderName(monthKey));
  fs.mkdirSync(monthDir, { recursive: true });

  const fileName = getMonthFileName(monthKey);
  const filePath = path.join(monthDir, fileName);

  // Back up the existing file before overwriting it
  if (fs.existsSync(filePath)) {
    const backupDir = path.join(monthDir, 'backups');
    fs.mkdirSync(backupDir, { recursive: true });
    const backupName = fileName.replace(/\.json$/i, '.backup.json');
    fs.copyFileSync(filePath, path.join(backupDir, backupName));
  }

  // Write to a temporary file first, then rename so partial writes never corrupt the file
  const tempPath = filePath + '.tmp';
  fs.writeFileSync(tempPath, JSON.stringify(monthData, null, 2), 'utf8');
  fs.renameSync(tempPath, filePath);
  return getMonthFolderName(monthKey) + '/' + fileName;
}

// Find the existing monthly file path (prefers <folder>/<Month Year>/..., falls back to legacy flat path)
function resolveExistingMonthFilePath(folder, monthKey) {
  const nestedPath = getMonthFilePath(folder, monthKey);
  if (fs.existsSync(nestedPath)) {
    return nestedPath;
  }
  const flatPath = path.join(folder, getMonthFileName(monthKey));
  if (fs.existsSync(flatPath)) {
    return flatPath;
  }
  return nestedPath;
}

// Scan all monthly subfolders (and any legacy flat files) to list months, challans, and used D.C. numbers
function scanFolderMetadata(folder) {
  const monthsSet = new Set([getCurrentMonthKey()]);
  const usedNumbers = {};
  const monthFiles = {};

  if (!folder || !fs.existsSync(folder)) {
    return {
      months: Array.from(monthsSet).sort().reverse(),
      usedNumbers: usedNumbers,
      monthFiles: monthFiles
    };
  }

  function inspectFile(filePath, monthKey) {
    monthsSet.add(monthKey);
    try {
      const result = readMonthFileStrict(filePath, monthKey);
      monthFiles[monthKey] = result.data.challans;
      result.data.challans.forEach(function (challan) {
        if (challan && challan.no) {
          usedNumbers[challan.no] = challan.id;
        }
      });
    } catch (error) {
      // Leave corrupt files untouched
    }
  }

  const entries = fs.readdirSync(folder, { withFileTypes: true });
  entries.forEach(function (entry) {
    if (entry.isDirectory()) {
      const subDir = path.join(folder, entry.name);
      const subFiles = fs.readdirSync(subDir);
      subFiles.forEach(function (subName) {
        const monthKey = parseMonthKeyFromFileName(subName);
        if (monthKey) {
          inspectFile(path.join(subDir, subName), monthKey);
        }
      });
    } else {
      const monthKey = parseMonthKeyFromFileName(entry.name);
      if (monthKey && !monthFiles[monthKey]) {
        inspectFile(path.join(folder, entry.name), monthKey);
      }
    }
  });

  const sortedMonths = Array.from(monthsSet).sort().reverse();
  return { months: sortedMonths, usedNumbers: usedNumbers, monthFiles: monthFiles };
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

  // Hide the default menu bar so the app looks clean for daily use
  mainWindow.setMenuBarVisibility(false);

  // Load our Delivery Challan Maker HTML file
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
    title: 'Choose folder to save monthly Delivery Challans',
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

// Return the currently remembered default save folder
ipcMain.handle('get-save-folder', function () {
  const settings = readSettings();
  return settings.saveFolder || '';
});

// Let the user pick or change the default save folder
ipcMain.handle('choose-save-folder', async function () {
  return await promptAndSaveFolder();
});

// List challans for a given monthKey ("2026-12"), or "ALL" to return challans across all months for year/date-range filtering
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
      usedNumbers: meta.usedNumbers
    };
  }

  if (targetMonth === 'ALL') {
    let allChallans = [];
    meta.months.forEach(function (mKey) {
      if (meta.monthFiles[mKey]) {
        allChallans = allChallans.concat(meta.monthFiles[mKey]);
      }
    });
    return {
      folder: folder,
      months: meta.months,
      challans: allChallans,
      usedNumbers: meta.usedNumbers
    };
  }

  const filePath = resolveExistingMonthFilePath(folder, targetMonth);
  try {
    const result = readMonthFileStrict(filePath, targetMonth);
    return {
      folder: folder,
      months: meta.months,
      challans: result.data.challans,
      usedNumbers: meta.usedNumbers
    };
  } catch (error) {
    return {
      folder: folder,
      months: meta.months,
      challans: [],
      usedNumbers: meta.usedNumbers,
      error: 'Could not read ' + getMonthFileName(targetMonth) + ': ' + error.message
    };
  }
});

// Save or update a challan in its date's monthly file (moving months if the date changed)
ipcMain.handle('save-challan-monthly', async function (event, payload) {
  const settings = readSettings();
  let folder = settings.saveFolder;

  // Ask for a save folder the first time if none is remembered yet
  if (!folder || !fs.existsSync(folder)) {
    folder = await promptAndSaveFolder();
    if (!folder) {
      return { canceled: true };
    }
  }

  const challan = payload.challan;
  const previousMonthKey = payload.previousMonthKey;
  const newMonthKey = String(challan.date || '').slice(0, 7) || getCurrentMonthKey();

  // Check across ALL monthly files that D.C. No. is not already used by another challan
  const meta = scanFolderMetadata(folder);
  if (meta.usedNumbers[challan.no] && meta.usedNumbers[challan.no] !== challan.id) {
    return { error: 'D.C. No. ' + challan.no + ' is already used.' };
  }

  const newFilePath = resolveExistingMonthFilePath(folder, newMonthKey);
  let newMonthData;
  try {
    newMonthData = readMonthFileStrict(newFilePath, newMonthKey).data;
  } catch (error) {
    return { error: 'Refused to overwrite unreadable file ' + getMonthFileName(newMonthKey) + '.' };
  }

  // If the challan's date moved to a different month, remove it from the old month's file first
  if (previousMonthKey && previousMonthKey !== newMonthKey) {
    const oldFilePath = resolveExistingMonthFilePath(folder, previousMonthKey);
    if (fs.existsSync(oldFilePath)) {
      let oldMonthData;
      try {
        oldMonthData = readMonthFileStrict(oldFilePath, previousMonthKey).data;
      } catch (error) {
        return { error: 'Refused to overwrite unreadable file ' + getMonthFileName(previousMonthKey) + '.' };
      }
      oldMonthData.challans = oldMonthData.challans.filter(function (c) {
        return c.id !== challan.id;
      });
      writeMonthFileSafely(folder, previousMonthKey, oldMonthData);
    }
  }

  // Update existing challan in place or add as new
  const existingIndex = newMonthData.challans.findIndex(function (c) {
    return c.id === challan.id;
  });
  if (existingIndex >= 0) {
    newMonthData.challans[existingIndex] = challan;
  } else {
    newMonthData.challans.push(challan);
  }

  const savedFileName = writeMonthFileSafely(folder, newMonthKey, newMonthData);
  const updatedMeta = scanFolderMetadata(folder);

  return {
    canceled: false,
    folder: folder,
    monthKey: newMonthKey,
    fileName: savedFileName,
    months: updatedMeta.months,
    usedNumbers: updatedMeta.usedNumbers
  };
});

// Import one or more old single-challan .json files into their matching monthly files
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
    title: 'Select old single-challan .json files to import',
    filters: [{ name: 'Challan Files', extensions: ['json'] }],
    properties: ['openFile', 'multiSelections']
  });

  if (result.canceled || result.filePaths.length === 0) {
    return { canceled: true };
  }

  const meta = scanFolderMetadata(folder);
  const usedNumbers = meta.usedNumbers;
  const monthCache = {};
  let importedCount = 0;
  let skippedCount = 0;

  result.filePaths.forEach(function (filePath, idx) {
    try {
      const raw = fs.readFileSync(filePath, 'utf8');
      const d = JSON.parse(raw);
      if (!d || !d.no || !Array.isArray(d.items)) {
        skippedCount++;
        return;
      }

      const challanId = d.id || String(Date.now() + idx);
      if (usedNumbers[d.no] && usedNumbers[d.no] !== challanId) {
        skippedCount++;
        return;
      }

      const monthKey = (d.date && String(d.date).slice(0, 7)) || getCurrentMonthKey();
      if (!monthCache[monthKey]) {
        const mPath = resolveExistingMonthFilePath(folder, monthKey);
        monthCache[monthKey] = readMonthFileStrict(mPath, monthKey).data;
      }

      const challanObj = { ...d, id: challanId };
      const list = monthCache[monthKey].challans;
      const existingIdx = list.findIndex(function (c) { return c.id === challanId; });
      if (existingIdx >= 0) {
        list[existingIdx] = challanObj;
      } else {
        list.push(challanObj);
      }
      usedNumbers[d.no] = challanId;
      importedCount++;
    } catch (error) {
      skippedCount++;
    }
  });

  // Save all modified monthly files safely with backups
  Object.keys(monthCache).forEach(function (monthKey) {
    writeMonthFileSafely(folder, monthKey, monthCache[monthKey]);
  });

  const updatedMeta = scanFolderMetadata(folder);
  return {
    canceled: false,
    folder: folder,
    importedCount: importedCount,
    skippedCount: skippedCount,
    months: updatedMeta.months,
    usedNumbers: updatedMeta.usedNumbers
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

// Start the app when Electron is ready
app.whenReady().then(function () {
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
