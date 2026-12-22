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
