# ISmart V9 · Desktop appearance review

This branch starts from the original ERP at 49e5506272012f9529fd6c0f1017d3d2411a222e. The ERP project includes one new file, ErpAppearance.cs. Program.Main installs the theme immediately before the existing login. The files in UI-Review are separate from the application build.

## First check on Windows

Double-click Preview-V9.cmd in this folder. It compiles ThemeCheck.cs and the same ErpAppearance.cs used by the ERP. It uses the Windows .NET Framework compiler and locally installed Windows Forms. There is no SQL connection, real login, third-party viewer or ERP transaction in the check.

The command opens short-lived test windows for Classic, Teal, Blue and Violet and then an interactive sample. The checks cover the primary and late-created buttons, a preserved cell highlight, label and panel colors, original size and position of Submit, a read-only field, keyboard defaults, data count and a single click. Use Preview-V9.cmd --check to omit the final interactive window. High contrast at startup bypasses the theme.

## Build the actual application

Use a separate working copy of this branch. Build ISmart.csproj using the existing .NET Framework 4.0 desktop toolchain, ERP references and normal build procedure. The existing project has references to local files in bin/Debug and other machine-specific paths plus third-party components such as ComponentOne and Crystal Reports. A source archive alone may not be sufficient. Use your approved ERP libraries and a test database, particularly when reviewing workflows that submit data.

For a customized local ERP copy, apply only the three production changes shown in the branch diff. Add ErpAppearance.cs at the project root, include it once as a Compile item and call ErpAppearance.Install() in Program.Main after SetCompatibleTextRenderingDefault and before Application.Run. Preserve local Program.cs and project customizations.

## Choose the appearance without rebuilding

In a PowerShell terminal set one of the following before launching the test executable from that same terminal. Restart the program after changing the setting.

- `$env:ISMART_THEME = "Teal"` uses the default accent.
- `$env:ISMART_THEME = "Blue"` or `$env:ISMART_THEME = "Violet"` changes the accent.
- `$env:ISMART_THEME = "Classic"` bypasses theme installation.
- `$env:ISMART_THEME_SKIP = "FrmUOM,FrmItemDetails"` bypasses individual forms using their class or form names.
- `Remove-Item Env:ISMART_THEME_SKIP -ErrorAction SilentlyContinue` clears the exception list.

Example from the project root after a successful Debug build

```powershell
$env:ISMART_THEME = "Classic"
& ".\bin\Debug\ISMART.exe"
```

## What to check

The theme runs on the startup WinForms thread for forms in the application assembly. It handles the usual nested controls, MDI windows, dialogs and controls added later. It leaves layout coordinates, fonts, text, tab order, control names, permissions and data bindings in place. Standard top tabs retain native drawing with an active accent. Image-only resources and special status colors are treated conservatively. The home menu reads tile BackColor, so its decorative gradient is painted separately. There is no sweep over business data rows.

ComponentOne FlexGrid fixed and highlight styles are attempted via available style properties. Compatible C1 ribbons use a supported built-in light skin when starting from Office2010Blue. Custom controls, third-party internals, report pages and print templates retain their own rendering. Form code that restyles a control later may supersede the theme. Extra UI threads with independent message loops and forms in external assemblies are outside this installation. Controls can have appearance-change handlers, so check behavior alongside visuals.

Screen-Checklist.csv lists 957 non-Properties designer/source pairs from the project file. This is an inventory, including possible reports, controls and components. Mark non-interactive entries N/A. No row is pre-approved. This count differs from the demo navigation catalog.

Suggested one-week sequence

1. Build and compare Classic and Teal. Verify login, accounting year, company, menu permissions and home tiles.
2. Review master forms, required flags, disabled controls, F1 lookups, keyboard shortcuts and tab order.
3. Review sales, purchase and stores. Compare quantities, rates, taxes, grid editing and approval colors on test data.
4. Review production, quality, attendance and payroll. Check C1 grids, keyboard navigation, exceptions and status colors.
5. Review accounts, other modules, reports, exports and print previews. Test common laptop sizes at 100% and 125% scaling.
6. Retest exceptions using the per-form bypass. Compare results against Classic and record screenshots and differences.
7. Keep the existing production build available. Release only the reviewed build through your normal deployment process.
