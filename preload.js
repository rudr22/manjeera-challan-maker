// Import Electron's safe bridge tools
const { contextBridge, ipcRenderer } = require('electron');

// Expose a clean "desktopAPI" object to index.html so it can save/open monthly files safely
contextBridge.exposeInMainWorld('desktopAPI', {
  // Get the remembered default save folder (C:\..., D:\..., etc.)
  getSaveFolder: function () {
    return ipcRenderer.invoke('get-save-folder');
  },

  // Open a Windows folder picker to change the default save folder
  chooseSaveFolder: function () {
    return ipcRenderer.invoke('choose-save-folder');
  },

  // Load challans for a given YYYY-MM month, plus available months and used D.C. numbers
  listMonthChallans: function (monthKey) {
    return ipcRenderer.invoke('list-month-challans', monthKey);
  },

  // Save or update a challan inside its date's monthly file
  saveChallanMonthly: function (payload) {
    return ipcRenderer.invoke('save-challan-monthly', payload);
  },

  // Import old single-challan .json files into their matching monthly files
  importOldChallans: function () {
    return ipcRenderer.invoke('import-old-challans');
  },

  // Export the current challan as an A4 PDF file
  savePDF: function (payload) {
    return ipcRenderer.invoke('save-pdf', payload);
  },

  // Delete a challan file (with native confirmation and backup)
  deleteChallan: function (payload) {
    return ipcRenderer.invoke('delete-challan', payload);
  },

  // Export filtered challans to a formatted .xlsx Excel file
  exportExcel: function (payload) {
    return ipcRenderer.invoke('export-excel', payload);
  },

  // Check if the app was launched by double-clicking a .challan file
  getPendingOpenFile: function () {
    return ipcRenderer.invoke('get-pending-open-file');
  },

  // Listen for .challan files double-clicked while the app is already open
  onOpenExternalChallan: function (callback) {
    ipcRenderer.on('open-external-challan', function (event, data) {
      callback(data);
    });
  }
});
