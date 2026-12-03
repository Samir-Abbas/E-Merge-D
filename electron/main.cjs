const { app, BrowserWindow, dialog, shell } = require("electron");
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");

const APP_PORT = 4280;
const APP_ORIGIN = `http://localhost:${APP_PORT}`;
let localServer;

const MIME_TYPES = {
  ".css": "text/css; charset=utf-8",
  ".html": "text/html; charset=utf-8",
  ".ico": "image/x-icon",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".js": "text/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".webp": "image/webp",
};

function serveApplication() {
  const distDirectory = path.join(app.getAppPath(), "dist");

  return new Promise((resolve, reject) => {
    localServer = http.createServer((request, response) => {
      let requestPath;
      try {
        requestPath = decodeURIComponent(new URL(request.url, APP_ORIGIN).pathname);
      } catch {
        response.writeHead(400).end("Bad request");
        return;
      }

      const relativePath = requestPath === "/" ? "index.html" : requestPath.replace(/^\/+/, "");
      let filePath = path.resolve(distDirectory, relativePath);

      if (!filePath.startsWith(`${path.resolve(distDirectory)}${path.sep}`)) {
        response.writeHead(403).end("Forbidden");
        return;
      }

      if (!fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
        filePath = path.join(distDirectory, "index.html");
      }

      fs.readFile(filePath, (error, contents) => {
        if (error) {
          response.writeHead(500).end("Unable to load E-merge-D");
          return;
        }

        response.writeHead(200, {
          "Content-Type": MIME_TYPES[path.extname(filePath).toLowerCase()] || "application/octet-stream",
          "Cache-Control": "no-store",
          "X-Content-Type-Options": "nosniff",
          "Referrer-Policy": "no-referrer",
        });
        response.end(contents);
      });
    });

    localServer.once("error", reject);
    localServer.listen(APP_PORT, "127.0.0.1", resolve);
  });
}

function createWindow() {
  const window = new BrowserWindow({
    width: 1440,
    height: 920,
    minWidth: 1000,
    minHeight: 700,
    show: false,
    autoHideMenuBar: true,
    backgroundColor: "#f5f5f5",
    title: "E-merge-D",
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: true,
    },
  });

  window.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: "deny" };
  });

  window.once("ready-to-show", () => window.show());
  window.loadURL(APP_ORIGIN);
}

const hasLock = app.requestSingleInstanceLock();
if (!hasLock) {
  app.quit();
} else {
  app.on("second-instance", () => {
    const [window] = BrowserWindow.getAllWindows();
    if (window) {
      if (window.isMinimized()) window.restore();
      window.focus();
    }
  });

  app.whenReady().then(async () => {
    try {
      await serveApplication();
      createWindow();
    } catch (error) {
      dialog.showErrorBox(
        "E-merge-D could not start",
        `The local application service could not start.\n\n${error.message}`
      );
      app.quit();
    }
  });
}

app.on("window-all-closed", () => {
  if (localServer) localServer.close();
  if (process.platform !== "darwin") app.quit();
});

app.on("activate", () => {
  if (BrowserWindow.getAllWindows().length === 0) createWindow();
});
