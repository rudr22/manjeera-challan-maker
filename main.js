// Import Electron modules for creating windows, menus, and native file dialogs
const { app, BrowserWindow, dialog, ipcMain } = require('electron');
// Import Node.js path and file system helpers
const path = require('path');
const fs = require('fs');

// Keep a reference to the main application window
let mainWindow = null;

// Path to a small settings file inside Windows AppData where the chosen save folder is remembered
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

// Create the main desktop window
function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1100,
    height: 820,
    title: 'Manjeera Challan Maker',
    icon: path.join(__dirname, 'logo.ico'),
    webPreferences: {
      // Load preload.js safely before the web page runs
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  // Hide the default developer menu bar so the app looks clean for daily use
  mainWindow.setMenuBarVisibility(false);

  // Load our single-page Delivery Challan Maker HTML file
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
      // Allow the window to close
      event.preventDefault();
    }
  });
}

// --- Handle requests from index.html (via preload.js) ---

// Return the currently remembered default save folder (or empty string if not set yet)
ipcMain.handle('get-save-folder', function () {
  const settings = readSettings();
  return settings.saveFolder || '';
});

// Let the user pick any folder on C:, D:, or any drive as their default save folder
ipcMain.handle('choose-save-folder', async function () {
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
});

// Save a challan JSON file to disk
ipcMain.handle('save-challan', async function (event, payload) {
  let targetPath = payload.filePath;

  // If this challan has not been saved yet:
  if (!targetPath) {
    const settings = readSettings();
    const defaultFolder = settings.saveFolder;

    if (defaultFolder && fs.existsSync(defaultFolder)) {
      // Save straight into the chosen default folder without showing a Save As popup
      targetPath = path.join(defaultFolder, payload.suggestedName);
    } else {
      // No default folder chosen yet: open the normal Windows Save As dialog
      const result = await dialog.showSaveDialog(mainWindow, {
        title: 'Save Delivery Challan',
        defaultPath: payload.suggestedName,
        filters: [{ name: 'Challan Files', extensions: ['json'] }]
      });

      if (result.canceled || !result.filePath) {
        return { canceled: true };
      }

      targetPath = result.filePath;

      // Remember the chosen folder for all future saves
      settings.saveFolder = path.dirname(targetPath);
      writeSettings(settings);
    }
  }

  // Write the JSON content to disk (later saves overwrite the same targetPath)
  fs.writeFileSync(targetPath, payload.content, 'utf8');
  return {
    canceled: false,
    filePath: targetPath,
    fileName: path.basename(targetPath),
    folder: path.dirname(targetPath)
  };
});

// Open an existing challan JSON file from disk
ipcMain.handle('open-challan', async function () {
  const settings = readSettings();
  const dialogOptions = {
    title: 'Open Delivery Challan',
    filters: [{ name: 'Challan Files', extensions: ['json'] }],
    properties: ['openFile']
  };

  // Start the Open dialog inside the remembered save folder if it exists
  if (settings.saveFolder && fs.existsSync(settings.saveFolder)) {
    dialogOptions.defaultPath = settings.saveFolder;
  }

  const result = await dialog.showOpenDialog(mainWindow, dialogOptions);
  if (result.canceled || result.filePaths.length === 0) {
    return { canceled: true };
  }

  const chosenPath = result.filePaths[0];
  const content = fs.readFileSync(chosenPath, 'utf8');
  return {
    canceled: false,
    filePath: chosenPath,
    fileName: path.basename(chosenPath),
    content: content
  };
});

// Export the rendered A4 challan as a PDF file
ipcMain.handle('save-pdf', async function (event, payload) {
  const settings = readSettings();
  const defaultPath = settings.saveFolder && fs.existsSync(settings.saveFolder)
    ? path.join(settings.saveFolder, payload.suggestedName)
    : payload.suggestedName;

  const result = await dialog.showSaveDialog(mainWindow, {
    title: 'Save Delivery Challan as PDF',
    defaultPath: defaultPath,
    filters: [{ name: 'PDF Files', extensions: ['pdf'] }]
  });

  if (result.canceled || !result.filePath) {
    return { canceled: true };
  }

  // Generate an A4 PDF using the page's @media print styles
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
