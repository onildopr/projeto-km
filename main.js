const { app, BrowserWindow, dialog } = require('electron');
const { autoUpdater } = require('electron-updater');
const path = require('path');
const { fork } = require('child_process');

let mainWindow;
let serverProcess;

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  mainWindow.loadFile('index.html');
}

function setupAutoUpdater() {
  autoUpdater.autoDownload = true;
  autoUpdater.autoInstallOnAppQuit = true;

  autoUpdater.on('checking-for-update', () => {
    console.log('Verificando atualização...');
  });

  autoUpdater.on('update-available', (info) => {
    console.log('Atualização disponível:', info?.version);
  });

  autoUpdater.on('update-not-available', (info) => {
    console.log('Nenhuma atualização disponível. Versão atual:', info?.version || app.getVersion());
  });

  autoUpdater.on('error', (err) => {
    console.error('Erro no auto update:', err);
  });

  autoUpdater.on('download-progress', (progress) => {
    console.log(`Baixando atualização: ${Math.round(progress.percent || 0)}%`);
  });

  autoUpdater.on('update-downloaded', async (info) => {
    const result = await dialog.showMessageBox({
      type: 'info',
      buttons: ['Atualizar agora', 'Depois'],
      defaultId: 0,
      cancelId: 1,
      title: 'Atualização disponível',
      message: `A versão ${info.version} foi baixada.`,
      detail: 'O aplicativo será reiniciado para concluir a atualização.'
    });

    if (result.response === 0) {
      autoUpdater.quitAndInstall();
    }
  });
}

app.whenReady().then(() => {
  const userDataPath = app.getPath('userData');

  serverProcess = fork(path.join(__dirname, 'server.js'), [], {
    env: {
      ...process.env,
      APP_USER_DATA: userDataPath
    }
  });

  createWindow();
  setupAutoUpdater();

  autoUpdater.checkForUpdatesAndNotify().catch((err) => {
    console.error('Falha ao verificar atualizações:', err);
  });
});

app.on('before-quit', () => {
  if (serverProcess) {
    serverProcess.kill();
  }
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});