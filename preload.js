const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('storeApi', {
  listLoginUsernames: () => ipcRenderer.invoke('auth:listUsernames'),
  login: (payload) => ipcRenderer.invoke('auth:login', payload),
  logout: () => ipcRenderer.invoke('auth:logout'),
  changePassword: (payload) => ipcRenderer.invoke('auth:changePassword', payload),
  recoverPassword: (payload) => ipcRenderer.invoke('auth:recoverPassword', payload),

  getSenderConfig: () => ipcRenderer.invoke('settings:getSenderConfig'),
  saveSenderConfig: (payload) => ipcRenderer.invoke('settings:saveSenderConfig', payload),
  saveRecoveryCode: (code) => ipcRenderer.invoke('settings:saveRecoveryCode', code),
  saveLocalAutoBackupConfig: (freq) => ipcRenderer.invoke('backup:saveLocalAutoConfig', freq),
  openAutoBackupFolder: () => ipcRenderer.invoke('backup:openAutoFolder'),

  connectGoogleDriveAccount: () => ipcRenderer.invoke('gdrive:connectAccount'),
  disconnectGoogleDriveAccount: () => ipcRenderer.invoke('gdrive:disconnectAccount'),
  saveGoogleDriveSchedule: (freq) => ipcRenderer.invoke('gdrive:saveSchedule', freq),
  uploadBackupToGoogleDrive: () => ipcRenderer.invoke('gdrive:uploadNow'),
  saveGoogleDriveFolder: (folderName) => ipcRenderer.invoke('gdrive:saveFolder', folderName),
  restoreLatestBackupFromGoogleDrive: () => ipcRenderer.invoke('gdrive:restoreLatest'),

  getAnalyticsDashboard: (period = 'daily') => ipcRenderer.invoke('analytics:getDashboard', period),

  getUsers: () => ipcRenderer.invoke('users:list'),
  createUser: (payload) => ipcRenderer.invoke('users:create', payload),
  deleteUser: (userId) => ipcRenderer.invoke('users:delete', userId),

  getCustomers: () => ipcRenderer.invoke('customers:list'),
  findCustomerByMobile: (mobile) => ipcRenderer.invoke('customers:findByMobile', mobile),
  createOrUpdateCustomer: (payload) => ipcRenderer.invoke('customers:createOrUpdate', payload),
  deleteCustomersMany: (ids) => ipcRenderer.invoke('customers:deleteMany', ids),
  exportCustomersExcel: () => ipcRenderer.invoke('customers:exportExcel'),

  getVendors: () => ipcRenderer.invoke('vendors:list'),
  createVendor: (payload) => ipcRenderer.invoke('vendors:create', payload),
  updateVendor: (payload) => ipcRenderer.invoke('vendors:update', payload),
  deleteVendorsMany: (ids) => ipcRenderer.invoke('vendors:deleteMany', ids),

  getCategories: () => ipcRenderer.invoke('categories:list'),
  createCategory: (name) => ipcRenderer.invoke('categories:create', name),

  getItems: () => ipcRenderer.invoke('items:list'),
  createMasterItem: (item) => ipcRenderer.invoke('items:createMaster', item),
  updateCatalogItem: (payload) => ipcRenderer.invoke('items:updateCatalogItem', payload),
  addStockByName: (payload) => ipcRenderer.invoke('items:addStockByName', payload),
  setStockQty: (payload) => ipcRenderer.invoke('items:setStockQty', payload),
  getRestockHistory: (itemId) => ipcRenderer.invoke('items:restockHistory', itemId),
  updatePricing: (payload) => ipcRenderer.invoke('items:updatePricing', payload),
  deleteItemsMany: (ids) => ipcRenderer.invoke('items:deleteMany', ids),
  exportStockExcel: () => ipcRenderer.invoke('items:exportStockExcel'),
  exportCatalogExcel: () => ipcRenderer.invoke('items:exportCatalogExcel'),
  downloadStockTemplate: (mode) => ipcRenderer.invoke('items:downloadTemplate', mode),
  previewImport: (payload) => ipcRenderer.invoke('items:previewImport', payload),
  commitImport: (payload) => ipcRenderer.invoke('items:commitImport', payload),
  getDroppedFilePath: (file) => webUtils.getPathForFile(file),

  getBills: () => ipcRenderer.invoke('bills:list'),
  getBillDetails: (billId) => ipcRenderer.invoke('bills:getDetails', billId),
  createBill: (payload) => ipcRenderer.invoke('bills:create', payload),
  deleteBillsMany: (billIds) => ipcRenderer.invoke('bills:deleteMany', billIds),
  exportBillsCsv: () => ipcRenderer.invoke('bills:exportCsv'),
  shareWhatsappWithPdf: (billId) => ipcRenderer.invoke('bills:shareWhatsappWithPdf', billId),
  sendWhatsappOneClick: (billId) => ipcRenderer.invoke('bills:sendWhatsappOneClick', billId),
  getWaStatus: () => ipcRenderer.invoke('wa:getStatus'),
  startWaQr: () => ipcRenderer.invoke('wa:startQr'),
  changeWaLogin: () => ipcRenderer.invoke('wa:changeLogin'),
  sendEmailPdfDirect: (billId) => ipcRenderer.invoke('bills:sendEmailPdfDirect', billId),
  onWaStatus: (callback) => {
    const listener = (_event, payload) => callback(payload);
    ipcRenderer.on('wa:status', listener);
    return () => ipcRenderer.removeListener('wa:status', listener);
  },
  onUpdateStatus: (callback) => {
    ipcRenderer.on('update:status', (_event, data) => callback(data));
  },
  installUpdateNow: () => {
    ipcRenderer.send('update:install-now');
  },
  getAppVersion: () => ipcRenderer.invoke('app:getVersion'),

  backupDatabase: () => ipcRenderer.invoke('db:backup'),
  restoreDatabase: () => ipcRenderer.invoke('db:restore')
});