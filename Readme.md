# Outlook Web Add-in POC

This project is an Outlook add-in proof of concept created with the [Yeoman Generator for Office Add-ins](https://learn.microsoft.com/office/dev/add-ins/develop/yeoman-generator-overview). It demonstrates Outlook task panes, add-in commands, Microsoft Entra ID authentication, Microsoft Graph, Exchange Web Services (EWS), dialogs, multi-selection, message composition, and microphone access.

## Features

### Task pane

The task pane is available while reading or composing a message.

- **Microsoft Entra ID authentication:** opening the task pane starts authentication through an Office dialog using MSAL.js. The add-in first attempts silent authentication and falls back to an interactive popup.
- **Token caching:** the Microsoft Graph access token is cached in browser local storage and reused until its JWT expiration time.
- **Microsoft Graph user profile:** **Get User Info from MS Graph** calls `GET https://graph.microsoft.com/v1.0/me` with the `User.Read` scope and displays the user's name, email address, job title, office location, mobile phone, and ID.
- **EWS department lookup:** **Get my Department (EWS ResolveNames)** uses `makeEwsRequestAsync` and the EWS `ResolveNames` operation to retrieve the current user's department.
- **Selected message subjects:** **Display email info** displays only the subject of the current message, or the subjects of all selected messages. Messages without a subject are shown as `(No subject)`.
- **Compose-mode text insertion:** **Insert Sample Text** inserts predefined plain text at the current cursor position in the message body and displays an Outlook notification with the result.

### Read-mode ribbon commands

- **Show Task Pane:** opens the task pane for the current message and supports selecting multiple messages.
- **Open Popup:** opens an Office dialog and sends it information about the current message. The dialog displays the subject and sender, can open an external browser page, and can be closed from inside the dialog.
- **Perform an action:** displays a persistent informational notification on the current Outlook item.
- **Record Audio:** requests microphone access and toggles audio recording. Stopping the recording downloads it as a timestamped `.webm` file.

### Compose-mode ribbon commands

- **Show Task Pane:** opens the task pane while composing a message.
- **Write in email:** inserts predefined plain text at the cursor position and reports success or failure through an Outlook notification.

## Requirements

- Node.js and npm.
- Outlook with support for Mailbox requirement set 1.15 for the command surfaces and multi-select behavior.
- An Outlook account on Exchange Online or a compatible Exchange environment.
- Microphone permission in the Outlook webview for audio recording.
- A Microsoft Entra ID application registration configured for the authentication values in `src/auth/auth.js`:
	- client ID;
	- tenant-specific authority;
	- `https://localhost:3000/auth.html` as a redirect URI;
	- delegated Microsoft Graph permission `User.Read`.

The manifest requests `ReadWriteMailbox` permission. EWS access and some Office APIs can also depend on the Outlook client, mailbox type, and administrator policy.

## Install and run

Install the dependencies after cloning the repository:

```powershell
npm install
```

Start the development server and sideload the add-in in Outlook Desktop:

```powershell
npm start
```

Stop debugging and remove the sideloaded add-in:

```powershell
npm stop
```

## Development commands

| Command | Purpose |
| --- | --- |
| `npm run dev-server` | Start the Webpack development server without sideloading Outlook. |
| `npm run build:dev` | Create a development build. |
| `npm run build` | Create a production build. |
| `npm run watch` | Rebuild development assets when source files change. |
| `npm run lint` | Check the source with the Office add-in lint configuration. |
| `npm run lint:fix` | Fix supported lint issues automatically. |
| `npm run validate` | Validate `manifest.xml`. |
| `npm run signin` | Sign in to the Microsoft 365 development account used by the tooling. |
| `npm run signout` | Sign out of that Microsoft 365 development account. |

## Main files

| Path | Responsibility |
| --- | --- |
| `manifest.xml` | Outlook activation rules, permissions, ribbon controls, resources, and requirement sets. |
| `src/taskpane/` | Task pane UI, authentication orchestration, Graph and EWS calls, subject display, and compose insertion. |
| `src/auth/` | MSAL.js authentication dialog and Entra ID configuration. |
| `src/commands/` | Read- and compose-mode command implementations, including dialogs and audio recording. |
| `src/dialog.html` | Popup dialog UI and parent-dialog messaging. |