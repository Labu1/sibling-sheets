# Installs Sibling Sheets for the current Windows user only. Administrator rights are not needed.
param([switch]$Uninstall, [switch]$SkipExcelCheck)  # SkipExcelCheck: lets CI test the installation without Excel
$ErrorActionPreference = 'Stop'
$guid = '{7C1B0E52-6D0B-4B57-9A0E-2F4C7C1D5E21}'
$prog = 'SiblingSheets.AddIn'
$target = Join-Path $env:LOCALAPPDATA 'SiblingSheets'
$hkcu = [Microsoft.Win32.Registry]::CurrentUser
$keys = @("Software\Classes\CLSID\$guid", "Software\Classes\Wow6432Node\CLSID\$guid", "Software\Classes\$prog", "Software\Microsoft\Office\Excel\Addins\$prog")
# An early test build was called KardesDosyalar; remove it too
$keys += 'Software\Classes\KardesDosyalar.Eklenti', 'Software\Microsoft\Office\Excel\Addins\KardesDosyalar.Eklenti'

function Set-Key($path, $values) {
    $k = $hkcu.CreateSubKey($path)
    foreach ($v in $values.GetEnumerator()) {
        if ($v.Value -is [int]) { $k.SetValue($v.Key, $v.Value, [Microsoft.Win32.RegistryValueKind]::DWord) } else { $k.SetValue($v.Key, [string]$v.Value) }
    }
    $k.Close()
}

try {
    if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
        Write-Host 'Excel is running. Save your work, close Excel and run this again.' -ForegroundColor Yellow
        Write-Host 'If you already closed it, end the remaining EXCEL.EXE in Task Manager.'
        exit 1
    }
    # Programs that run as administrator ignore add-ins registered for one user (S-1-16-12288: high integrity, S-1-16-16384: system)
    if (-not $Uninstall -and (& "$env:SystemRoot\System32\whoami.exe" /groups | Select-String 'S-1-16-(12288|16384)')) {
        Write-Host 'This window is running as administrator, and add-ins installed that way do not load.' -ForegroundColor Yellow
        Write-Host 'Close it and double-click Install.bat normally. Do not run Excel as administrator either.'
        exit 1
    }
    foreach ($k in $keys) { $hkcu.DeleteSubKeyTree($k, $false) }
    $old = Join-Path $env:LOCALAPPDATA 'KardesDosyalar'
    if (Test-Path $old) { Remove-Item $old -Recurse -Force }
    if ($Uninstall) {
        if (Test-Path $target) { Remove-Item $target -Recurse -Force }
        Write-Host 'Sibling Sheets was removed. The copies you created were not touched.' -ForegroundColor Green
        exit 0
    }

    $release = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue).Release
    if (-not $release -or $release -lt 461808) { throw '.NET Framework 4.7.2 or later is required. It comes with Windows Update.' }
    if (-not $SkipExcelCheck -and -not (Test-Path 'Registry::HKEY_CLASSES_ROOT\Excel.Application')) { throw 'Desktop Excel was not found on this computer.' }

    New-Item -ItemType Directory -Force $target | Out-Null
    $dll = Join-Path $target 'SiblingSheets.dll'
    Copy-Item (Join-Path $PSScriptRoot 'SiblingSheets.dll') $dll -Force
    Unblock-File $dll

    $asm = [Reflection.AssemblyName]::GetAssemblyName($dll).FullName
    $code = 'file:///' + $dll.Replace('\', '/')
    foreach ($root in "Software\Classes\CLSID\$guid", "Software\Classes\Wow6432Node\CLSID\$guid") {
        Set-Key $root @{ '' = $prog }
        Set-Key "$root\InprocServer32" @{ '' = 'mscoree.dll'; ThreadingModel = 'Both'; Class = $prog; Assembly = $asm; RuntimeVersion = 'v4.0.30319'; CodeBase = $code }
        Set-Key "$root\ProgId" @{ '' = $prog }
        Set-Key "$root\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" @{}
    }
    Set-Key "Software\Classes\$prog" @{ '' = $prog }
    Set-Key "Software\Classes\$prog\CLSID" @{ '' = $guid }
    Set-Key "Software\Microsoft\Office\Excel\Addins\$prog" @{ FriendlyName = 'Sibling Sheets'; Description = 'Changes one number safely across many similar workbooks'; LoadBehavior = 3 }

    # Check that Windows can load the add-in and that it can read a workbook
    if (-not (New-Object -ComObject $prog)) { throw 'The add-in was registered but could not be loaded.' }
    $sample = Join-Path (Split-Path $PSScriptRoot) 'Samples\00 example.xlsx'
    if (Test-Path $sample) {
        $book = [Reflection.Assembly]::LoadFrom($dll).GetType('SiblingSheets.Book').GetMethod('Read').Invoke($null, @([string]$sample))
        if ($book.Sheets.Count -lt 1) { throw 'The sample workbook could not be read.' }
    }
    Write-Host 'Installed.' -ForegroundColor Green
    Write-Host 'Open Excel and look for the "Sibling Sheets" tab in the ribbon.'
    exit 0
}
catch {
    Write-Host ('Installation failed: ' + $_.Exception.Message) -ForegroundColor Red
    if ($_.Exception.InnerException) { Write-Host $_.Exception.InnerException.Message }
    Write-Host 'Please report this text at https://github.com/Labu1/sibling-sheets/issues'
    exit 1
}
