SIBLING SHEETS (beta)

INSTALL
1. Extract the zip to a folder. Do not run it from inside the zip.
2. Close Excel.
3. Double-click Install.bat. Administrator rights are not needed.
   If Windows shows "Windows protected your PC": More info > Run anyway.
4. Open Excel. The ribbon has a new "Sibling Sheets" tab.
To remove it: Uninstall.bat

FIRST TRY (with the Samples folder)
1. Open "00 example.xlsx" and click C5 (live load, 3.5).
2. Press the button on the Sibling Sheets tab.
3. Enter 5 as the new value and press "Scan files".
4. Press "Approve all strong matches", then review the rest one by one.
5. Press "Create copies".
Expected: 24 files: 10 strong, 6 unsure, 3 not found, 1 already new, 4 cannot be processed.
The last four are damaged, password protected, macro and old format files on purpose.
"13 protected sheet.xlsx" fails in step 5 because its sheet is protected. That is expected.

GOOD TO KNOW
- Original files are never modified. Copies go to a new folder next to the scanned one,
  named "... - changed copies <date>". Results.xlsx is in the same folder.
- Only .xlsx files are changed. Other files are listed with the reason.
- Open a few copies in Excel and check them before you rely on the results.
- The add-in shows differences. It does not tell you that a calculation is correct or safe.
