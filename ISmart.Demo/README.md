# ISmart offline demo

Open this folder on Windows. Double-click **Run-Demo.cmd** or type `.\Run-Demo.cmd` in VS Code PowerShell. The launcher first checks for the Windows .NET Framework C# compiler, then falls back to the .NET 10 SDK if that compiler is missing. It builds the demo and runs the data checks before opening the window. Build output stays in this folder's bin directory.

With the .NET 10 SDK installed you can also use `dotnet run`. Run `dotnet run -- --self-test` for the sample-data checks only.

Select **Enter demo**. The profile is fictional. No credentials or database are needed. Data lives only in memory and resets on sign-out or exit. The report date stays fixed for the session. This is a separate demonstration of the interface. It does not load the legacy ERP forms or its business logic.

## Try it

1. Note the seven-day sales total. Open Sales, select New entry and save a paid invoice for ₹100 dated today.
2. Return to Overview. The sales total increases by ₹100. Select a chart bar to see the daily amount. Switch between seven and thirty days.
3. Select an attention row to filter the corresponding register. Double-click a row to update it. Select Clear to reset the filter.
4. In Attendance, choose Absent and check that hours become zero. The demo uses a unique employee name per day.
5. Use Ctrl+K for search, Ctrl+Tab or Ctrl+Shift+Tab to change tabs, and Ctrl+W to close the current register. Collapse the menu or switch to dark mode.
6. Sign out, then enter again to restore the sample records.

## Original ERP screens

The current demo keeps the modern login, overview, theme and tab bar. The scrollable sidebar opens the original modules. Choose a screen from Masters, Transactions or Reports. Ctrl+K searches all modules, aliases and form names. Some titles and categories are inferred from source paths. This offline catalog is not a user permissions list.

Place ISmart.Demo beside your ERP folder or inside the original project. The viewer searches for ISmart.csproj in the parent folders and their ERP subfolders. If the project is elsewhere use **Locate ERP source** in the picker. Close and reopen a screen after changing folders. Use only the desktop project you trust. The viewer reads WinForms designer declarations and text column descriptions locally. It does not build or run the legacy application.

The index contains 907 designer files from the project. Twenty sample layouts are included for offline use without the full source. Windows Forms controls are drawn at the original designer coordinates using the new color palette. Runtime-created fields, custom controls, reports, lookups and database operations are not reproduced. Use the scroll bars for large screens. Buttons that require the original application are disabled.

Marketing → Masters → UOM supports creating, finding, editing and deleting sample units in memory. Select Sample registers in the picker for working sales, purchase, production and attendance examples. The other forms are layout previews. Do not enter real employee or customer data. Draft fields are temporary.
