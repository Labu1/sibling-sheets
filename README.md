# Sibling Sheets

An Excel add-in that changes one number safely across hundreds of similar workbooks.

> **Status: beta.** The full flow works in 64-bit desktop Excel on one Windows 11 computer with the files in `Samples`. It has not been tried on other computers, in 32-bit Excel or on many real workbooks yet, so check the results yourself before you rely on them.

![Review screen](docs/review.png)

## What is it for?

You have 200 calculation files made from one template, and the same load, rate or unit price has to change in all of them. Find and replace also hits unrelated numbers. A macro that writes to a fixed address hits the wrong cell as soon as someone has inserted a row.

Sibling Sheets recognizes a cell by what it is, not where it is: the label next to it, its unit, the formulas that use it and its old value.

1. Click the number in Excel and enter the new value.
2. Choose a folder. Files are only read, then sorted into **strong**, **unsure** and **not found**.
3. Approve the strong matches together and the unsure ones one by one.
4. Copies are created and recalculated by Excel, and one table shows which result changed and by how much.

## Safety rules

- Original files are never written to. Their contents (SHA-256) are compared before and after.
- A cell that contains a formula is never overwritten.
- If the label, unit, section or old value differs, or two cells are close candidates, you are always asked.
- Every copy is read again. If any constant or formula other than the approved cell changed, the copy is marked `DO NOT TRUST`.
- Your files stay on your computer. The add-in makes no network connections.

## Install

You need Windows 10 or 11, desktop Excel and .NET Framework 4.7.2 or later (included in up-to-date Windows).

1. Download the zip from [Releases](../../releases) and extract it.
2. Close Excel and double-click `Install.bat`. Do not use "Run as administrator".
3. Open Excel. The ribbon has a new **Sibling Sheets** tab.

The add-in is not code signed, so Windows may show a warning. To remove it, run `Uninstall.bat`.

## Languages and regions

The interface is in English. Labels in your workbooks can be in any language. Matching ignores case and accents, and it is tested with English, Turkish and German files. Metric, US and imperial units and common currencies are recognized. Numbers follow your Windows regional format, and an ambiguous entry such as `1,250` is rejected instead of guessed.

## Limits

- Only `.xlsx` files are changed. `.xls`, `.xlsm`, `.xlsb` and password-protected files are listed with the reason.
- One number per run.
- The add-in is installed for one user, so it does not load when Excel runs as administrator or when User Account Control is turned off.
- Links made with `INDIRECT`, `OFFSET` or table references cannot be fully traced.
- The add-in shows differences. It does not tell you that a calculation is correct or a structure is safe. Checking the results is your responsibility.

## Test results

The test files are generated, so real files may be messier.

| 627 files in 3 languages | Result |
|---|---|
| Strong matches | 298, none wrong |
| Files where the user is asked | 263 |
| Copies recalculated with LibreOffice | 521, no unexpected differences |

## Development

```
pip install openpyxl
python tests/generate.py
dotnet run --project tests/Tests.csproj -- tests/data
```

The code is C# with no runtime dependencies. `src/Matcher.cs` recognizes and scores cells, `src/ExcelEngine.cs` lets Excel recalculate, and `src/MainForm.cs` is the window.

## Reporting problems

Open an [issue](../../issues). The most valuable report is a wrong cell that was called strong. **Do not upload confidential files.** A small example with names removed is enough.

## License

[MIT](LICENSE)
