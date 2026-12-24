// Import Electron's safe bridge tools
const { contextBridge, ipcRenderer } = require('electron');

// Expose a clean "desktopAPI" object to index.html so it can save/open files on Windows drives
contextBridge.exposeInMainWorld('desktopAPI', {
  // Get the remembered default save folder (C:\..., D:\..., etc.)
  getSaveFolder: function () {
    return ipcRenderer.invoke('get-save-folder');
  },

  // Open a Windows folder picker to change the default save folder
  chooseSaveFolder: function () {
    return ipcRenderer.invoke('choose-save-folder');
  },

  // Save a challan to disk (overwrites existing filePath or saves into default folder / Save As)
  saveChallan: function (payload) {
    return ipcRenderer.invoke('save-challan', payload);
  },

  // Open a saved challan file from disk
  openChallan: function () {
    return ipcRenderer.invoke('open-challan');
  },

  // Export the current challan as an A4 PDF file
  savePDF: function (payload) {
    return ipcRenderer.invoke('save-pdf', payload);
  }
});
