
# E-merge-D — Windows Desktop Application

**Team T160 | P979 E-merge-D | QUT Technology for Teaching | IFB399 2026**

## Overview

E-merge-D is a mail merge application designed to streamline the creation of personalised Microsoft Outlook emails using recipient spreadsheets and email templates.

The application generates personalised emails and saves them directly to the user's Outlook Drafts folder, allowing users to review and edit their emails before sending. Emails are never sent automatically.

E-merge-D is available as both a web application and an Electron-based Windows desktop application.

**Live application:** https://ifb398.vercel.app

## Key Features

- Personalised email draft generation
- Microsoft Outlook integration
- Microsoft account authentication
- Spreadsheet importing and recipient data validation
- Dynamic recipient filtering
- Email template management
- Report generation
- Windows desktop support

## 1. Download and Installation

The Windows desktop application can be downloaded directly from the E-merge-D website.

1. Visit https://ifb398.vercel.app.
2. Click the **Windows Installer** button.
3. Download the Windows installer.
4. Run the downloaded `E-merge-D-Setup-1.0.0.exe` file.
5. Follow the installation instructions.
6. Once installed, launch E-merge-D from the desktop shortcut or Windows Start menu.

The installed desktop application allows users to access E-merge-D directly without manually opening the website in a browser.

### System Requirements

- Windows 10 or Windows 11 (64-bit)
- Active internet connection
- Personal Microsoft account

## 2. Microsoft Sign-In

1. Launch the E-merge-D desktop application.
2. Select **Sign in with Microsoft**.
3. Sign in using a personal Microsoft account.
4. Complete authentication through the browser.
5. Return to the desktop application.
6. Begin creating personalised Outlook email drafts.

**Note:** QUT Microsoft accounts are currently unsupported because administrator approval is required.

## 3. Building from Source

The Electron desktop application source code is included in this repository.

### Prerequisites

- Node.js 20 or later
- npm

To build the Windows installer, run `BUILD_WINDOWS_INSTALLER.bat` from the desktop project directory.

Alternatively, open a terminal in the project directory and execute:

```bash
npm install
npm run build:windows
```

The generated Windows installer will be available in the `release` directory.

## 4. Technologies Used

| Technology | Purpose |
|---|---|
| React | Frontend development |
| Vite | Development and build tooling |
| Electron | Windows desktop application |
| electron-builder | Application packaging and installer generation |
| NSIS | Windows installer |
| Microsoft Entra ID (MSAL) | Microsoft authentication |
| Microsoft Graph API | Outlook integration |
| Vercel | Web application deployment |
| Git and GitHub | Version control and collaboration |

### Authentication Configuration

The desktop application uses the following local address:

`http://localhost:4280`

This address must be registered as an authorised redirect URI within the Microsoft Entra application registration for authentication to function correctly.

## 5. Troubleshooting

| Issue | Suggested Solution |
|---|---|
| Installer does not open | Verify the download source and Windows security settings. |
| Windows SmartScreen warning | Verify that the installer is authentic before proceeding. |
| Application does not launch | Restart the computer or reinstall the application. |
| Microsoft sign-in fails | Ensure you are using a supported personal Microsoft account. |
| Authentication does not complete | Keep the application open and retry authentication. |
| Email drafts do not appear | Check the Outlook Drafts folder of the authenticated account. |
| Build fails | Verify Node.js and npm are installed, then rerun `npm install`. |

## 6. Project Links

- [Live Web Application](https://ifb398.vercel.app)
- [Download Windows Application](https://ifb398.vercel.app)
- [Original Project Repository](https://github.com/1502Ayush/ifb398)

## 7. Project Background

E-merge-D was developed as part of the Queensland University of Technology Computer Science capstone project in 2026.

The project focuses on simplifying personalised email creation through spreadsheet processing, automated draft generation and Microsoft Outlook integration.

The Windows desktop application provides an alternative to the primary web application, offering users a dedicated desktop experience.

## Acknowledgements

Developed collaboratively by Team T160 as part of QUT's IFB398 and IFB399 capstone units for QUT Technology for Teaching.
