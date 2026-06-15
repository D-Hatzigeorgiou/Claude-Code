# Extract all attachments from .msg files into a single output folder.
# Requires: Microsoft Outlook installed (uses Outlook COM object)
# Run in PowerShell: .\extract_attachments.ps1

$InputDir  = "C:\Users\DimitriHatzi_v3iy4ep\Metform Group Pty Ltd\07 - PROJECTS - Documents\01_PROJECTS\0212_FREMANTLE_ADCO\09_PRODUCTION\ISSUE #11"
$OutputDir = "C:\Users\DimitriHatzi_v3iy4ep\Metform Group Pty Ltd\07 - PROJECTS - Documents\01_PROJECTS\0212_FREMANTLE_ADCO\09_PRODUCTION\ISSUE #11\attachments"
$Recursive = $true   # Set to $false to only scan the top-level folder

# ── Create output folder ──────────────────────────────────────────────────────
if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir | Out-Null
}

# ── Collect .msg files ────────────────────────────────────────────────────────
$msgFiles = if ($Recursive) {
    Get-ChildItem -Path $InputDir -Filter "*.msg" -Recurse
} else {
    Get-ChildItem -Path $InputDir -Filter "*.msg"
}

if ($msgFiles.Count -eq 0) {
    Write-Host "No .msg files found in: $InputDir"
    exit
}

Write-Host "Found $($msgFiles.Count) .msg file(s). Extracting attachments...`n"

# ── Start Outlook COM ─────────────────────────────────────────────────────────
$outlook = New-Object -ComObject Outlook.Application
$totalAttachments = 0
$errors = @()

foreach ($file in $msgFiles) {
    try {
        $msg = $outlook.Session.OpenSharedItem($file.FullName)
        $count = $msg.Attachments.Count

        if ($count -eq 0) {
            Write-Host "  [no attachments]  $($file.Name)"
        } else {
            foreach ($att in $msg.Attachments) {
                $name = $att.FileName
                $dest = Join-Path $OutputDir $name

                # Handle filename collisions
                if (Test-Path $dest) {
                    $base = [System.IO.Path]::GetFileNameWithoutExtension($name)
                    $ext  = [System.IO.Path]::GetExtension($name)
                    $i = 1
                    do {
                        $dest = Join-Path $OutputDir "$base ($i)$ext"
                        $i++
                    } while (Test-Path $dest)
                }

                $att.SaveAsFile($dest)
                $totalAttachments++
            }
            Write-Host "  [$("{0,3}" -f $count) attachment(s)]  $($file.Name)"
        }

        $msg.Close(0)   # 0 = olDiscard (don't prompt to save)
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($msg) | Out-Null
    } catch {
        $errors += $file.Name
        Write-Host "  [ERROR]           $($file.Name)  ->  $_"
    }
}

[System.Runtime.Interopservices.Marshal]::ReleaseComObject($outlook) | Out-Null

Write-Host "`nDone. $totalAttachments attachment(s) saved to:`n  $OutputDir"
if ($errors.Count -gt 0) {
    Write-Host "`n$($errors.Count) file(s) had errors (listed above)."
}
