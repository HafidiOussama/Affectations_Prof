// Point d'entrée Electron : ouvre index.html dans une fenêtre Windows.
const { app, BrowserWindow, Menu, shell, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

let mainWindow = null;

function createWindow() {
    mainWindow = new BrowserWindow({
        width: 1300,
        height: 850,
        minWidth: 900,
        minHeight: 600,
        title: 'نظام توزيع الأساتذة',
        backgroundColor: '#ffffff',
        show: false,
        webPreferences: {
            contextIsolation: true,
            nodeIntegration: false,
            sandbox: true,
            preload: path.join(__dirname, 'preload.js')
        }
    });

    mainWindow.loadFile(path.join(__dirname, 'index.html'));
    mainWindow.once('ready-to-show', () => mainWindow.show());

    // Les liens externes s'ouvrent dans le navigateur, pas dans l'app
    mainWindow.webContents.setWindowOpenHandler(({ url }) => {
        if (/^https?:/.test(url)) shell.openExternal(url);
        return { action: 'deny' };
    });

    mainWindow.on('closed', () => { mainWindow = null; });
}

// ---------- Génération de PDF (convocations) ----------
// La page envoie un document HTML complet ; on l'affiche dans une fenêtre
// invisible, on l'imprime en PDF (A4) puis on propose où l'enregistrer.
ipcMain.handle('save-pdf', async (event, { html, defaultName }) => {
    const parent = BrowserWindow.fromWebContents(event.sender);
    const { canceled, filePath } = await dialog.showSaveDialog(parent, {
        title: 'حفظ ملف PDF',
        defaultPath: path.join(app.getPath('documents'), defaultName || 'convocations.pdf'),
        filters: [{ name: 'PDF', extensions: ['pdf'] }]
    });
    if (canceled || !filePath) return { ok: false, canceled: true };

    // Fichier temporaire : il peut charger la police et le style de l'app via <base href>
    const tmp = path.join(os.tmpdir(), `convocation-${Date.now()}.html`);
    const win = new BrowserWindow({
        show: false,
        webPreferences: { sandbox: true, contextIsolation: true, javascript: true }
    });
    try {
        fs.writeFileSync(tmp, html, 'utf8');
        await win.loadFile(tmp);
        await win.webContents.executeJavaScript('document.fonts.ready.then(() => true)');
        const pdf = await win.webContents.printToPDF({
            pageSize: 'A4',
            printBackground: true,
            preferCSSPageSize: true,
            margins: { marginType: 'none' }
        });
        fs.writeFileSync(filePath, pdf);
        shell.openPath(filePath); // ouvrir le PDF dans le lecteur par défaut
        return { ok: true, path: filePath };
    } catch (err) {
        return { ok: false, error: err.message };
    } finally {
        win.destroy();
        fs.rm(tmp, { force: true }, () => {});
    }
});

// ---------- Sauvegarde automatique de secours ----------
// Documents\Affectations Prof\sauvegardes\
//   derniere_sauvegarde.json        (remplacée à chaque modification)
//   sauvegarde_AAAA-MM-JJ.json      (une par jour, on garde les 30 dernières)
const dossierSauvegardes = () => path.join(app.getPath('documents'), 'Affectations Prof', 'sauvegardes');

ipcMain.handle('backup-save', async (event, json) => {
    try {
        const dir = dossierSauvegardes();
        fs.mkdirSync(dir, { recursive: true });
        const d = new Date();
        const jour = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
        // Écrire d'abord dans un fichier temporaire, puis renommer : pas de fichier à moitié écrit
        const ecrire = (nom) => {
            const cible = path.join(dir, nom);
            fs.writeFileSync(cible + '.tmp', json, 'utf8');
            fs.renameSync(cible + '.tmp', cible);
        };
        ecrire('derniere_sauvegarde.json');
        ecrire(`sauvegarde_${jour}.json`);

        const journaliers = fs.readdirSync(dir).filter(f => /^sauvegarde_\d{4}-\d{2}-\d{2}\.json$/.test(f)).sort();
        journaliers.slice(0, Math.max(0, journaliers.length - 30))
            .forEach(f => fs.rmSync(path.join(dir, f), { force: true }));
        return { ok: true, dir, date: d.toISOString() };
    } catch (err) {
        return { ok: false, error: err.message };
    }
});

ipcMain.handle('backup-open-folder', async () => {
    const dir = dossierSauvegardes();
    fs.mkdirSync(dir, { recursive: true });
    await shell.openPath(dir);
    return { ok: true, dir };
});

// Une seule fenêtre de l'app à la fois (évite deux copies des données)
if (!app.requestSingleInstanceLock()) {
    app.quit();
} else {
    app.on('second-instance', () => {
        if (mainWindow) {
            if (mainWindow.isMinimized()) mainWindow.restore();
            mainWindow.focus();
        }
    });

    app.whenReady().then(() => {
        Menu.setApplicationMenu(null); // pas de barre de menu
        createWindow();
    });

    app.on('window-all-closed', () => app.quit());
}
