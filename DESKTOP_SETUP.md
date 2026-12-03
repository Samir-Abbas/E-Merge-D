# E-merge-D desktop application

The desktop version runs the compiled E-merge-D interface from a private local service inside the application. The client does not need Node.js, a command prompt, a development server, or a browser extension after the installer has been created.

## Create the Windows installer

### Simplest local method

1. Install the current Node.js LTS release from https://nodejs.org/
2. Double-click `BUILD_WINDOWS_INSTALLER.bat`.
3. Wait for the build to finish.
4. Open the `release` folder.
5. Give the client `E-merge-D-Setup-1.0.0.exe`.

### GitHub method

The included `Build Windows installer` GitHub Actions workflow runs automatically after a push to `main`. It can also be started manually from the repository's **Actions** tab. When it finishes, download the `E-merge-D-Windows-Installer` artifact.

## Client installation

The client only needs to:

1. Double-click `E-merge-D-Setup-1.0.0.exe`.
2. Accept the Windows prompt if the unsigned prototype displays an unknown-publisher warning.
3. Open E-merge-D from the desktop or Start menu.

## Microsoft authentication configuration

The desktop application opens locally at `http://localhost:4280`. Add this exact address as a **Single-page application** redirect URI in the existing Microsoft Entra app registration. The delegated Microsoft Graph permissions must continue to include `User.Read` and `Mail.ReadWrite`.

Packaging the application does not bypass QUT tenant policy. QUT accounts will still require approval from the relevant Microsoft 365 administrator.

## Privacy boundary

Spreadsheet parsing, template processing, validation, filtering and attachment matching occur inside the locally installed application. Microsoft sign-in and draft creation still communicate with Microsoft services. Any future AI feature must clearly document which information is transmitted to its model provider.

## Unsigned installer warning

The generated university prototype is not digitally signed, so Windows SmartScreen may display an unknown-publisher warning. Removing that warning requires a trusted code-signing certificate or deployment through QUT's managed software system.
