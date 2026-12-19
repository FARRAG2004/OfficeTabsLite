# Stability checks

Run from the repository root in PowerShell on Windows with Office installed. The tests use the .NET Framework compiler and Office interop assemblies. The Excel test also uses Microsoft.Office.Interop.Excel 15 for the BeforeClose event.

* After building, run `./tests/center.ps1` to exercise navigation, available app switches, style selection and Cancel without writing settings.
* `./tests/run.ps1` uses fake windows and requires no running Office applications.
* `./tests/excel.ps1`, `./tests/word.ps1` and `./tests/powerpoint.ps1` launch real applications. Close Office first and use a disposable Windows profile. Installed add-ins can load and Office may update recent files and session history. Test workbooks and presentations are created under build.
* The smoke tests compile the current source into an external test executable. They do not install or register the add-in. To check in-process behavior, install the matching build in the test profile and confirm that the expected add-in is enabled.
* For manual coverage, test the tab strip with unsaved files. Cancel a save prompt during Close All and confirm subsequent files stay open. Exercise pinned tabs, reopening a file, hiding and unhiding a workbook, and quitting from the window close button.
