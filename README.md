
# E-merge-D — Windows Desktop Application

**Team T160 | P979 E-merge-D | QUT Technology for Teaching | IFB399 2026**

## Overview

E-merge-D is a mail merge application designed to streamline the creation of personalised Microsoft Outlook emails using recipient spreadsheets and email templates.

The application generates personalised emails and saves them directly to the user's Outlook Drafts folder, allowing users to review and edit their emails before sending. Emails are never sent automatically.

E-merge-D is available as both a web application and an Electron-based Windows desktop application.

**Live Web Application:** https://ifb398.vercel.app

## Key Features

- Personalised email draft generation
- Microsoft Outlook integration
- Microsoft account authentication
- Spreadsheet importing and recipient data validation
- Dynamic recipient filtering
- Email template management
- Report generation and exporting
- Windows desktop application

## 1. Download and Installation

The Windows desktop application can be built and installed directly from the source code provided in this repository.

### System Requirements

- Windows 10 or Windows 11 (64-bit)
- Node.js 20 or later
- npm
- Active internet connection
- Personal Microsoft account

### Installation Instructions

1. Clone this repository or download it as a ZIP file by selecting **Code → Download ZIP**.
2. Extract the ZIP file if applicable.
3. Open the project directory.
4. Double-click `BUILD_WINDOWS_INSTALLER.bat` to build the Windows installer.
5. Wait for the build process to complete.
6. Open the generated `release` folder.
7. Run `E-merge-D-Setup-1.0.0.exe`.
8. Follow the installation instructions.
9. Launch E-merge-D from the desktop shortcut or Windows Start menu.

The installed desktop application provides an alternative to the web version, allowing users to access E-merge-D directly from Windows.

### Alternative Build Method

Alternatively, open a terminal in the project directory and run:

```bash
npm install
npm run build:windows
```

The generated Windows installer will be available in the `release` directory.

### Web Version

Users who prefer not to install the desktop application can access E-merge-D directly through their browser:

https://ifb398.vercel.app

## 2. Microsoft Sign-In

1. Launch the E-merge-D desktop application.
2. Select **Sign in with Microsoft**.
3. Sign in using a personal Microsoft account (outlook.com, hotmail.com or live.com).
4. Complete authentication through the browser.
5. Return to the desktop application.
6. Begin creating personalised Outlook email drafts.

**Note:** QUT Microsoft accounts are currently unsupported because IT administrator approval is required.

## 3. Technologies Used

| Technology | Purpose |
|---|---|
| React | Frontend development |
| JavaScript | Application logic |
| Vite | Development and build tooling |
| Electron | Windows desktop application |
| electron-builder | Application packaging |
| NSIS | Windows installer generation |
| Microsoft Entra ID (MSAL) | Microsoft account authentication |
| Microsoft Graph API | Microsoft Outlook integration |
| Vercel | Web application deployment |
| Git and GitHub | Version control and collaboration |

## 4. Repository Structure

```text
E-merge-D/
├── electron/
├── public/
├── src/
├── workflows/
├── .gitignore
├── BUILD_WINDOWS_INSTALLER.bat
├── DESKTOP_SETUP.md
├── README.md
├── eslint.config.js
├── index.html
├── package-lock.json
├── package.json
└── vite.config.js
```

- `electron/` — Electron desktop application files.
- `public/` — Public application assets.
- `src/` — Application source code.
- `workflows/` — Project workflow files.
- `BUILD_WINDOWS_INSTALLER.bat` — Automated Windows installer build script.
- `DESKTOP_SETUP.md` — Additional desktop application setup documentation.
- `package.json` — Project dependencies and build scripts.
- `vite.config.js` — Vite configuration.

## 5. Authentication Configuration

The desktop application uses the following local application address:

```text
http://localhost:4280
```

This address must be registered as an authorised redirect URI within the Microsoft Entra application registration for Microsoft authentication to function correctly.

## 6. Troubleshooting

| Issue | Suggested Solution |
|---|---|
| Build script fails | Ensure Node.js and npm are installed correctly. |
| Dependencies fail to install | Open a terminal in the project directory and rerun `npm install`. |
| Installer cannot be located | Check the generated `release` directory after the build completes. |
| Windows SmartScreen warning | Verify the authenticity of the installer before proceeding. |
| Application does not launch | Restart the computer or reinstall the application. |
| Microsoft sign-in fails | Ensure you are using a supported personal Microsoft account. |
| Authentication does not complete | Keep the application open and retry authentication. |
| Email drafts do not appear | Check the Outlook Drafts folder of the authenticated Microsoft account. |

## 7. My Contributions

My individual contributions to the E-merge-D project included:

- Developing recipient data validation functionality.
- Implementing dynamic recipient filtering.
- Developing report generation and export functionality.
- Integrating features developed by other team members.
- Resolving Git merge conflicts and application compatibility issues.
- Investigating and resolving software bugs.
- Testing integrated application functionality.
- Deploying application updates through Vercel.

Through this project, I gained practical experience in collaborative software development, API integration, version control, debugging, testing and application deployment.

The project also strengthened my ability to take ownership of technical problems, collaborate with other developers and deliver functional software within project deadlines.

## 8. Project Background

E-merge-D was developed as part of the Queensland University of Technology Computer Science capstone project in 2026.

The project focuses on simplifying personalised email creation through spreadsheet processing, recipient data validation, automated draft generation and Microsoft Outlook integration.

The primary web application is hosted on Vercel, while the Electron-based Windows desktop application provides an alternative way for users to access the software.

## 9. Project Links

- [Live Web Application](https://ifb398.vercel.app)
- [Original Project Repository](https://github.com/1502Ayush/ifb398)
- [Desktop Setup Documentation](./DESKTOP_SETUP.md)
- [Windows Installer Build Script](./BUILD_WINDOWS_INSTALLER.bat)

## Acknowledgements

Developed collaboratively by Team T160 as part of QUT's IFB398 and IFB399 Computer Science capstone units for QUT Technology for Teaching in 2026.
