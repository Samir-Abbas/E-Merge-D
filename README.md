# E-merge-D — Windows Desktop Application

**Team T160 | P979 E-merge-D | QUT Technology for Teaching | IFB399 2026**

E-merge-D is a mail merge application that generates personalised Microsoft Outlook drafts from recipient spreadsheets and email templates. Emails are saved as drafts and are never sent automatically.

The **live website is the primary application** and is recommended for marking: https://ifb398.vercel.app.

This Electron-based desktop version is an alternative implementation within the same E-merge-D project, allowing users to run the application directly on Windows.

## 1. Download and Installation

Download **E-merge-D-Setup-1.0.0.exe** (approximately 88 MB) from the [downloadable app page](https://canvas.qut.edu.au/groups/223107/pages/downloadable-app).

1. Download and run the installer.
2. If Windows SmartScreen displays a warning, select **More info → Run anyway**, provided the installer came from the official link.
3. Complete the installation.
4. Launch E-merge-D from the desktop shortcut or Windows Start menu.

**Requirements:** Windows 10/11 (64-bit), internet connection and a personal Microsoft account.

## 2. Microsoft Sign-In

1. Launch E-merge-D and select **Sign in with Microsoft**.
2. Sign in using a personal Microsoft account (outlook.com, hotmail.com or live.com).
3. Complete authentication through the browser.
4. Return to the application and begin creating Outlook drafts.

**Note:** QUT Microsoft accounts are currently unsupported because IT administrator approval is required.

## 3. Building from Source

The Electron desktop application source code is included in this GitHub repository.

**Requirements:** Node.js 20 or later and npm.

To build the Windows installer, run `BUILD_WINDOWS_INSTALLER.bat` from the desktop project directory.

Alternatively, open a terminal in the project directory and run:

```bash
npm install
npm run build:windows
```

The generated installer will be available in the `release` folder.

## 4. Technical Information

- **Frontend:** React and Vite
- **Desktop framework:** Electron
- **Installer:** electron-builder (NSIS)
- **Authentication:** Microsoft Entra ID (MSAL)
- **Outlook integration:** Microsoft Graph API
- **Local application address:** http://localhost:4280

Microsoft authentication requires `http://localhost:4280` to be registered as an authorised redirect URI in the Microsoft Entra app registration.

## 5. Troubleshooting

- **Installer won't open:** Try running it as administrator.
- **SmartScreen warning:** Select **More info → Run anyway** if downloaded from the official link.
- **App won't launch:** Restart the computer or reinstall the application.
- **Sign-in fails:** Ensure you're using a personal Microsoft account rather than a QUT account.
- **Authentication doesn't complete:** Keep the application open and retry sign-in.
- **Drafts not appearing:** Check the Outlook Drafts folder of the account used to sign in.
- **Build fails:** Ensure Node.js and npm are installed, then rerun `npm install`.

## 6. Project Links

- **Live application:** https://ifb398.vercel.app
- **GitHub repository:** https://github.com/1502Ayush/ifb398
- **Windows installer:** https://canvas.qut.edu.au/groups/223107/pages/downloadable-app

The desktop application is part of the E-merge-D project and provides an alternative to the primary web version.