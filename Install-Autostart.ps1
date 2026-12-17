<#
  Makes Jira Ticket Watch start when you sign in to Windows, by putting a shortcut
  in your Startup folder. Also adds it to the Start menu.
  Undo:  powershell -ExecutionPolicy Bypass -File Install-Autostart.ps1 -Remove
#>
param([switch]$Remove)

$name    = 'Jira Ticket Watch.lnk'
$startup = Join-Path ([Environment]::GetFolderPath('Startup')) $name
$menu    = Join-Path ([Environment]::GetFolderPath('Programs')) $name

if ($Remove) {
    Remove-Item $startup, $menu -ErrorAction SilentlyContinue
    'Removed. It will no longer start at sign-in (exit the running copy from its tray icon).'
    return
}

$script = Join-Path $PSScriptRoot 'JiraTicketWatch.ps1'
$sh = New-Object -ComObject WScript.Shell
foreach ($path in @($startup, $menu)) {
    $lnk = $sh.CreateShortcut($path)
    $lnk.TargetPath       = "$env:WINDIR\System32\conhost.exe"
    $lnk.Arguments        = "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File `"$script`""
    $lnk.WorkingDirectory = $PSScriptRoot
    $lnk.IconLocation     = "$env:WINDIR\System32\shell32.dll,156"
    $lnk.Description      = 'Notifies you when Jira emails arrive about your tickets'
    $lnk.Save()
}
"Installed: it will start each time you sign in.`n  $startup`n  $menu"
