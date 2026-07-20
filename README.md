# OutlookAddinTemplate

This is a C# VSTO (Visual Studio Tools for Office) Add-in template for Microsoft Outlook 2016/2021. It demonstrates how to trigger a custom action when an email from a specific sender address is received, now including support for shared mailboxes.

## Project Structure

- `OutlookAddinTemplate.sln`: The Visual Studio solution file.
- `OutlookAddinTemplate.csproj`: The C# project file for the Add-in.
- `ThisAddIn.cs`: Contains the main logic for the Outlook Add-in, including event handling for new emails in both primary and shared mailboxes.
- `ThisAddIn.Designer.cs`: Auto-generated designer file for `ThisAddIn.cs`.
- `Properties/AssemblyInfo.cs`: Contains assembly metadata and the GUID for the project.

## How to Use

1.  **Open in Visual Studio**: Open the `OutlookAddinTemplate.sln` file in Visual Studio (2017 or later with Office/SharePoint development workload installed).
2.  **Configure Sender Email**: Open `ThisAddIn.cs` and locate the `targetSender` variable. Change its value to the email address you want to monitor:

    ```csharp
    string targetSender = "xyz@company.org"; // Configure your target sender here
    ```

3.  **Implement Custom Action**: Inside the `Items_ItemAdd` method in `ThisAddIn.cs`, locate the `// --- START OF CUSTOM ACTION ---` and `// --- END OF CUSTOM ACTION ---` comments. Replace the `MessageBox.Show` line with your desired C# code to perform the specific action when an email from the `targetSender` is received.

    ```csharp
    if (senderEmailAddress.ToLower() == targetSender.ToLower())
    {
        // --- START OF CUSTOM ACTION --- 
        MessageBox.Show($"Email received from {senderEmailAddress} in {newMail.Parent.FolderPath}! Performing custom action.");
        // Add your specific action here, e.g., logging, moving email, triggering another process
        // For example:
        // newMail.Move(Application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDeletedItems));
        // --- END OF CUSTOM ACTION --- 
    }
    ```

4.  **Build the Project**: Build the project in Visual Studio. This will create the `.vsto` deployment files.
5.  **Install the Add-in**: 
    *   Navigate to the `bin/Debug` (or `bin/Release`) folder within your project directory.
    *   Run the `OutlookAddinTemplate.vsto` file. This will install the add-in.
    *   You might need to trust the publisher if prompted.
6.  **Test**: Open Outlook and send an email from the configured `targetSender` address to your primary inbox or a monitored shared mailbox. The custom action (e.g., a message box) should be triggered.

## Code Explanation

-   **`ThisAddIn_Startup`**: This method is called when the Outlook Add-in is loaded. It now iterates through all available Outlook stores (mailboxes) and attempts to monitor the Inbox of each, including shared mailboxes.
-   **`MonitorFolder(Outlook.MAPIFolder folder)`**: This helper method subscribes to the `ItemAdd` event for a given Outlook folder's `Items` collection. This event fires when a new item is added to the folder.
-   **`Items_ItemAdd(object Item)`**: This event fires when a new email arrives in a monitored folder. The `Item` parameter is the newly added mail item. The template then checks its sender's email address.
-   **Sender Filtering**: The code compares the `SenderEmailAddress` of the new email with the `targetSender` (case-insensitive) to determine if the custom action should be executed.
-   **Custom Action Placeholder**: The `// --- START OF CUSTOM ACTION ---` and `// --- END OF CUSTOM ACTION ---` comments mark the section where you can insert your specific C# logic. Examples include displaying a message, logging the email details, moving the email to a different folder, or interacting with other applications.

## Important Notes

-   This template uses `Microsoft.Office.Interop.Outlook` for interacting with Outlook's object model. Ensure you have the correct Office Primary Interop Assemblies (PIAs) installed.
-   The logic for identifying shared mailboxes is heuristic and might need adjustment depending on your specific Outlook/Exchange environment. It checks `ExchangeStoreType` and also `DisplayName` for keywords like "shared" or "delegate".
-   For deployment to other machines, you may need to sign your VSTO add-in with a certificate and ensure the target machines have the VSTO runtime and .NET Framework installed.
-   The `monitoredInboxes` list is used to keep references to the `Outlook.Items` collections. This is crucial to prevent these objects from being garbage collected, which would stop the `ItemAdd` events from firing reliably.
