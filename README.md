Outlook Notification Add-in
==========================

Overview
--------
A simple Outlook VSTO add-in that shows custom notifications for incoming mail based on configurable "listeners". Each listener specifies:
- sender (email or name fragment)
- receiver (stored for future use)
- topic (part or whole subject text)
- one or more folders to monitor (per mailbox)

The add-in monitors the selected folders and shows an in-app notification window when a message matches a listener's criteria.

Requirements
------------
- Windows + Outlook
- Visual Studio with Office/SharePoint development tools (VSTO)
- .NET Framework 4.0 (project targets .NET Framework 4.0)

Build & Run
-----------
1. Open the solution/project in Visual Studio.
2. Build the solution (the project builds against .NET Framework 4.0).
3. Start debugging (F5) to launch Outlook with the add-in loaded.

Opening the settings
--------------------
- From code while debugging: open Immediate Window and run:
  `Globals.ThisAddIn.ShowSettingsWindow()`
- A ribbon button labeled "Settings" is provided in the custom "OutlookNotificationAddIn" tab when the runtime creates the ribbon successfully. If you don't see it, use the Immediate Window to open settings.

Settings and listeners
----------------------
- Settings are persisted as XML at:
  `%APPDATA%\OutlookNotificationAddIn\settings.xml`

- The settings UI allows you to create multiple listeners. Each listener has:
  - Sender (email or name fragment) — matching logic treats values containing `@` as email fragments and otherwise as name fragments.
  - Receiver (stored but not used yet)
  - Topic (case-insensitive substring match against subject)
  - Monitored folders: a tree view of all mailboxes/folders in the current Outlook session (checked folders are monitored)

Behavior
--------
- At startup, the add-in reads saved listeners and attaches ItemAdd handlers to the selected folders.
- When a new MailItem arrives in a monitored folder, the add-in checks listeners that include that folder and triggers the first listener that matches.
- Notifications are shown in a small top-most window (`NotificationForm`).

Developer notes
---------------
- Folders are identified by `MAPIFolder.FullFolderPath` and stored as strings. This is simple but can break if mailbox display names change. Consider switching to EntryID for robustness.
- The Listener/Settings UI was implemented in code (designer partials were added manually). If you want Visual Studio's WinForms designer support, convert the forms to designer-managed forms (.resx).
- COM objects are referenced in-memory and `Marshal.ReleaseComObject` is used when removing handlers, but you should review COM lifetime handling to avoid leaks.

Files of interest
-----------------
- `ThisAddIn.cs` — add-in bootstrap, folder monitoring, listener matching and notification display.
- `SettingsData.cs`, `ListenerData.cs` — settings model and listener model.
- `SettingsService.cs` — XML persistence to `%APPDATA%\OutlookNotificationAddIn\settings.xml`.
- `SettingsForm.cs` / `SettingsForm.Designer.cs` — listener manager UI.
- `ListenerForm.cs` / `ListenerForm.Designer.cs` — per-listener editor (sender/topic/folders).
- `NotificationForm.cs` / `NotificationForm.Designer.cs` — notification UI.
- `SettingsRibbon.cs` — ribbon button to open settings (tab name `OutlookNotificationAddIn`).

Future improvements
-------------------
- Store folder EntryIDs instead of FullFolderPath for robustness.
- Allow multiple listeners to all trigger for a single mail item (currently the first match wins).
- Use `Properties.Settings` or registry for persistence instead of a custom XML file.
- Add unit tests around matching logic.

License
-------
Repository uses the license included in the repo (if any). If none, add one as needed.

Contact
-------
This project was created/modified in the workspace `OutlookAddinTemplate`.
