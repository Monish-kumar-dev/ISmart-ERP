# ISmart offline demo V8.2

Open this folder on Windows. Double-click **Run-Demo.cmd** or type `.\Run-Demo.cmd` in VS Code PowerShell. The launcher first checks for the Windows .NET Framework C# compiler, then falls back to the .NET 10 SDK if that compiler is missing. It builds the demo and runs the data checks before opening the window. Build output stays in this folder's bin directory.

With the .NET 10 SDK installed you can also use `dotnet run`. Run `dotnet run -- --self-test` for the sample-data checks only.

Select **Enter demo**. The profile is fictional. No credentials or database are needed. The working session resets on sign-out or exit. Files saved explicitly remain on your computer. The report date stays fixed for the session. This is a separate demonstration of the interface. It does not load the legacy ERP forms or its business logic.

## Customer Master

Press Ctrl+K and search for Customer Master, or select Masters in Costing or Marketing. Both entries open the same tab. The original catalog assigns Customer to Costing, so that module is highlighted while the tab is active. A fresh demo includes two fictional customers.

- Search across customer fields and contacts, select a status and sort by a column. CSV exports the six visible register columns in the filtered order.
- Ctrl+N starts an entry. Enter a unique code manually. Double-click a row to edit. Choose InActive to retire a record. Codes stay fixed after submission.
- General contains Customer, Office and Factory. Copy office address to factory copies the address and contact fields once and asks before replacing different values.
- Other contains Tax, GST details, Banker & credit days, Applicable taxes and Types. Enter the GSTIN type here before submitting. The demo checks the format of registered GSTINs locally. It does not verify registration or calculate taxes.
- Contact Details and Transport Details support F3 to add a row and F2 to remove a row. Each contact needs a name and each invoice copy needs a label. Ctrl+S submits to the current demo session.
- Save a new V8.2 snapshot through Tools to retain customers, contacts and invoice copies after exit. V7 and V8 snapshots open with an empty customer register. Earlier versions cannot read V8.2 files. Keep earlier snapshots separately.
- The desktop demo uses manual entry for values normally supplied by ERP lookups. It does not connect to SQL Server or post customer data to any other system.

## Item Master

Open **Purchase → Masters → Item Details** or press Ctrl+K and search for **Item Master**. A fresh demo includes RM-001 and FG-002. The Layout button opens the original designer preview for comparison.

- Ctrl+F searches across item fields. Combine multiple words with the active/inactive filter. Click a heading to sort, then CSV to export the matching items and all 85 fields in the displayed order.
- Press Ctrl+N to add an item. Double-click a row or choose Edit to change it. Check Inactivate to retire a sample. Ctrl+S saves the item in the session. Escape cancels the draft after confirmation.
- The editor follows the three original tabs. **Item Details** groups item and stock fields on the left with material, dimensions and weight on the right. **Commercial & Tax** includes the ledger and a one-row sample location checklist. **Specification** puts electrical properties on the left and packing details on the right. Submit and Cancel stay visible when you scroll. F1 lists main groups or account ledgers from saved demo items on the corresponding tab. Browse records a filename only. It never uploads or copies the file. Codes are entered manually and remain fixed after saving. UOM and Purchase UOM refer to Marketing → Masters → UOM. Change those references before removing a unit.
- Enter numbers with a decimal point. For a quick check, edit RM-001, open Item Details and select Calculate Weight. A 2 × 1000 × 2000 mm sheet at 7.85 g/cm³ gives 31.4 kg. Solid Round uses the width field for diameter and the legacy 3.14 factor. Other shapes allow manual weight entry. Tolerances and secondary weights are manual entries. Recalculate after changing dimensions.
- This demo implements selected validations and fields based on FrmItemDetails. It does not reproduce database lookups, generated codes, attachment handling, approval permissions, revision history or posting. All example values including HSN are fictional.
- V8.1 opens V8 snapshots and accepts V7 and V7.1 snapshots with an empty item list. Save new snapshots under a new name because V7 cannot open V8 snapshots and V8.0 omits the new fields when resaving. The startup checks include calculations, missing HSN, unknown UOM, catalog mapping and snapshot round-trip.

## Desktop

- Choose **Enter demo** for fresh samples. **Tools** lets you choose a teal, blue or violet accent. The separate light/dark button controls the background.
- Select a dashboard card to open its register. The small line on each card shows daily totals for the selected period. The three attention buttons cover all dates and apply the exact status filter. Select a column heading to sort a register. Combine date range, status and text filters or select **Clear** to remove them.
- To keep your work, use **Tools → Save demo snapshot**. Save the .ismart file in a folder you control. This plain XML file contains customers, contacts, invoice copy names, saved items, UOM entries, the four sample registers and the color settings. Use fictional data only. It excludes open tabs, unsaved drafts, undo history, filters, favorites and preview forms. Saving is manual. Save again after making further changes.
- To resume, choose **Open saved demo** on the welcome screen. Dates stay as recorded, so older entries may fall outside the current seven-day or thirty-day range. Use **All dates** to see them in a register.
- The launcher includes an in-memory snapshot round-trip check. To check the desktop flow, add a UOM entry, choose a different color and save a snapshot. Sign out, reopen that file and check the unit and color. Entering a fresh demo restores the sample records.

## Workspace shortcuts

- **Open tabs** (Ctrl+Shift+A) shows the overview and each open screen in tab order. Type to filter, then press Enter to switch. Ctrl+K returns to the full catalog. Try “unit of measure”, “goods receipt note”, “attendance punches” or “billing”.
- Close a tab with its ×, the middle mouse button or Ctrl+W. Ctrl+Shift+T reopens the most recently closed tab. Choose **Closed** in search to select from the last ten. The demo keeps supported draft fields and sample register filters in memory until the tab leaves this history or the session ends. Sign-out and exit clear all history.
- In UOM Master, **Undo** (Ctrl+Shift+Z) reverses the latest addition, rename or deletion in this session. Use Ctrl+Z for ordinary text editing. Cancel and Escape ask before discarding a changed draft.
- On Overview select Sales, Purchase, Production or Attendance. Hover over a day for its amount, quantity or hours. Click to pin the day, move away to see the pinned total again and click the same day to unpin it. Changing the chart or rebuilding the dashboard clears the pin. The chart and button animations respect the Windows menu animation setting.
- The startup self-test checks the sample ledger, catalog shape, UOM alias, closed-tab limit and undo operations. For a manual check, type a unit draft, close the tab, reopen it, change theme and check the draft. Save it, press Undo and check the row disappears. Sign out and check Closed is empty on the next login.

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

Marketing → Masters → UOM supports creating, finding, editing and deleting sample units. Select Sample registers in the picker for working sales, purchase, production and attendance examples. Apart from these examples, Customer Master and Item Details, the other forms are layout previews. Do not enter real employee or customer data. Draft fields are temporary.
