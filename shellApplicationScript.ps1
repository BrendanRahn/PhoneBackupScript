param(
    [string]$phoneName,
    [string]$destPath
)

# Phone connects as a Media Transfer Protocol (MTP) device, so we need to use the Shell.Application COM object to access it
$shell = New-Object -ComObject Shell.Application

#hex identifier for "This PC" in shell namespace is 0x11
$thisPC = $shell.NameSpace(0x11)

# Find the phone in "This PC" by matching the name
$phoneFolder = $thisPC.Items() | Where-Object { $_.Name -eq $phoneName }
if (-not $phoneFolder) {
    Write-Error "Phone '$phoneName' not found in 'This PC'."
    exit 1
}

$phoneRoot = $phoneFolder.GetFolder.Items() | Where-Object {$_.Name -eq "Internal Storage" }
$dcim = $phoneRoot.GetFolder.Items() | Where-Object { $_.Name -eq "DCIM" }

$copyHereOption = 16 #auto-confirm "Yes to All" for any prompts during copy. Link: https://learn.microsoft.com/en-us/windows/win32/shell/folder-copyhere

$destShell = $shell.NameSpace($destPath)
$destShell.CopyHere($dcim, $copyHereOption)

Write-host "Copy finished"




