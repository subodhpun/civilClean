const { app, BrowserWindow, session } = require('electron');
const path = require('path');
const { spawn } = require('child_process');
const http = require('http');

const PORT = 3000;
const HOST = '127.0.0.1';
let serverProc = null;
let mainWindow = null;

function waitForServer(retries = 30) {
  return new Promise((resolve, reject) => {
    const attempt = (left) => {
      const req = http.get(`http://${HOST}:${PORT}/api/health`, (res) => {
        res.resume();
        if (res.statusCode === 200) resolve();
        else if (left > 0) setTimeout(() => attempt(left - 1), 300);
        else reject(new Error('Local server returned non-200 health status'));
      });
      req.on('error', () => {
        if (left > 0) setTimeout(() => attempt(left - 1), 300);
        else reject(new Error('Local offline server failed to start'));
      });
    };
    attempt(retries);
  });
}

function startLocalServer() {
  const rootDir = path.resolve(__dirname, '..');
  const isWindows = process.platform === 'win32';
  const npmCmd = isWindows ? 'npm.cmd' : 'npm';

  serverProc = spawn(npmCmd, ['start'], {
    cwd: rootDir,
    env: {
      ...process.env,
      HOST,
      NODE_ENV: 'production',
      PORT: String(PORT),
    },
    shell: isWindows,
    windowsHide: true,
    stdio: 'inherit',
  });

  serverProc.on('error', (err) => {
    console.error('Failed to start local server:', err);
  });
}

async function createWindow() {
  // Enforce strict offline isolation: block any non-loopback network requests
  session.defaultSession.webRequest.onBeforeRequest((details, callback) => {
    const u = details.url;
    const allowed =
      u.startsWith(`http://${HOST}:${PORT}`) ||
      u.startsWith(`http://localhost:${PORT}`) ||
      u.startsWith('data:') ||
      u.startsWith('blob:') ||
      u.startsWith('devtools:');
    callback({ cancel: !allowed });
  });

  const iconFile =
    process.platform === 'win32'
      ? path.resolve(__dirname, '../public/desktop-icon.ico')
      : path.resolve(__dirname, '../public/pwa-512x512.png');

  mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 1080,
    minHeight: 720,
    title: 'Ministry of Home Affairs — CivicRedact Offline Workstation',
    icon: iconFile,
    autoHideMenuBar: true,
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  await waitForServer();
  await mainWindow.loadURL(`http://${HOST}:${PORT}`);
}

app.whenReady().then(async () => {
  if (process.platform === 'win32') {
    app.setAppUserModelId('gov.moha.civicredact');
  }
  startLocalServer();
  await createWindow();
});

app.on('window-all-closed', () => {
  if (serverProc && !serverProc.killed) {
    serverProc.kill();
  }
  if (process.platform !== 'darwin') {
    app.quit();
  }
});
