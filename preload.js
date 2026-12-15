// Pont sécurisé entre la page (index.html) et Electron.
const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('desktop', {
    // Transforme un document HTML complet en PDF et propose de l'enregistrer.
    // Renvoie { ok: true, path } ou { ok: false, canceled?: true, error? }.
    savePdf: (html, defaultName) => ipcRenderer.invoke('save-pdf', { html, defaultName }),
    // Copie de secours des données dans Documents\Affectations Prof\sauvegardes
    backupSave: (json) => ipcRenderer.invoke('backup-save', json),
    openBackupFolder: () => ipcRenderer.invoke('backup-open-folder')
});
