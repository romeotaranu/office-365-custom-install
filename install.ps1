#requires -version 5.1
# ==========================================
# Office Deployment Tool GUI Installer
# US English | Optimized Layout
# ==========================================

#region Self-Elevation
$IsAdmin = ([Security.Principal.WindowsPrincipal] `
    [Security.Principal.WindowsIdentity]::GetCurrent()
).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

if (-not $IsAdmin) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = "powershell.exe"
    $psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`""
    $psi.Verb = "runas"
    [System.Diagnostics.Process]::Start($psi) | Out-Null
    exit
}
#endregion

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ===================== PATHS =====================
$ScriptDir = Split-Path -Parent $PSCommandPath
$SetupExe  = Join-Path $ScriptDir "setup.exe"
$ConfigXml = Join-Path $ScriptDir "config.xml"

if (-not (Test-Path $SetupExe)) {
    [System.Windows.Forms.MessageBox]::Show(
        "setup.exe was not found in the script directory.",
        "Error",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
    exit
}

# ===================== APPLICATION LIST =====================
$Apps = @(
    "Access",
    "Excel",
    "OneDrive (Groove)",
    "Skype for Business",
    "OneNote",
    "PowerPoint",
    "Publisher",
    "Teams",
    "Word"
)

$AppMap = @{
    "Access"             = "Access"
    "Excel"              = "Excel"
    "OneDrive (Groove)"  = "Groove"
    "Skype for Business" = "Lync"
    "OneNote"            = "OneNote"
    "PowerPoint"         = "PowerPoint"
    "Publisher"          = "Publisher"
    "Teams"              = "Teams"
    "Word"               = "Word"
}

# ===================== GUI =====================
$form = New-Object System.Windows.Forms.Form
$form.Text = "Office Deployment Tool Installer"
$form.Size = New-Object System.Drawing.Size(520,680)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false

# ---------- Title ----------
$title = New-Object System.Windows.Forms.Label
$title.Text = "Office Application Selection"
$title.Font = New-Object System.Drawing.Font("Segoe UI",10,[System.Drawing.FontStyle]::Bold)
$title.Location = New-Object System.Drawing.Point(20,15)
$title.Size = New-Object System.Drawing.Size(460,25)
$form.Controls.Add($title)

# ---------- Application Checkboxes ----------
$checkboxes = @()
$startY = 50
$y = $startY

foreach ($app in $Apps) {
    $cb = New-Object System.Windows.Forms.CheckBox
    $cb.Text = $app
    $cb.Checked = $true
    $cb.Location = New-Object System.Drawing.Point(40, $y)
    $cb.Size = New-Object System.Drawing.Size(250,22)
    $form.Controls.Add($cb)
    $checkboxes += $cb
    $y += 26
}

# ---------- Separator ----------
$sep1 = New-Object System.Windows.Forms.Label
$sep1.BorderStyle = "Fixed3D"
$sep1.Location = New-Object System.Drawing.Point(20, ($y + 10))
$sep1.Size = New-Object System.Drawing.Size(460,2)
$form.Controls.Add($sep1)

# ---------- Outlook Selection ----------
$outlookLabel = New-Object System.Windows.Forms.Label
$outlookLabel.Text = "Outlook Version"
$outlookLabel.Font = New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold)
$outlookLabel.Location = New-Object System.Drawing.Point(20, ($y + 25))
$outlookLabel.Size = New-Object System.Drawing.Size(200,20)
$form.Controls.Add($outlookLabel)

$rbOutlookClassic = New-Object System.Windows.Forms.RadioButton
$rbOutlookClassic.Text = "Outlook Classic (Desktop)"
$rbOutlookClassic.Checked = $true
$rbOutlookClassic.Location = New-Object System.Drawing.Point(40, ($y + 50))
$form.Controls.Add($rbOutlookClassic)

$rbOutlookNew = New-Object System.Windows.Forms.RadioButton
$rbOutlookNew.Text = "Outlook New (Microsoft Store)"
$rbOutlookNew.Location = New-Object System.Drawing.Point(40, ($y + 75))
$form.Controls.Add($rbOutlookNew)

# ---------- Separator ----------
$sep2 = New-Object System.Windows.Forms.Label
$sep2.BorderStyle = "Fixed3D"
$sep2.Location = New-Object System.Drawing.Point(20, ($y + 110))
$sep2.Size = New-Object System.Drawing.Size(460,2)
$form.Controls.Add($sep2)

# ---------- Links ----------
$linkBaseY = $y + 125

function Add-Link {
    param($Text, $Url, $Y)

    $link = New-Object System.Windows.Forms.LinkLabel
    $link.Text = $Text
    $link.Location = New-Object System.Drawing.Point(20, $Y)
    $link.Size = New-Object System.Drawing.Size(460,20)
    $link.Add_LinkClicked({ Start-Process $Url })
    $form.Controls.Add($link)
}

Add-Link "Support: https://revolut.me/romeotaranu" "https://revolut.me/romeotaranu" $linkBaseY
Add-Link "GitHub: https://github.com/romeotaranu" "https://github.com/romeotaranu" ($linkBaseY + 25)
Add-Link "Reddit: https://www.reddit.com/user/Technical-Phrase-311" "https://www.reddit.com/user/Technical-Phrase-311" ($linkBaseY + 50)

# ---------- Status ----------
$status = New-Object System.Windows.Forms.Label
$status.Text = "Status: Waiting for selection..."
$status.Location = New-Object System.Drawing.Point(20,560)
$status.Size = New-Object System.Drawing.Size(460,30)
$form.Controls.Add($status)

# ---------- Buttons ----------
$btnInstall = New-Object System.Windows.Forms.Button
$btnInstall.Text = "Start Download and Install"
$btnInstall.Location = New-Object System.Drawing.Point(20,600)
$btnInstall.Size = New-Object System.Drawing.Size(220,40)
$form.Controls.Add($btnInstall)

$btnFinish = New-Object System.Windows.Forms.Button
$btnFinish.Text = "Finish"
$btnFinish.Location = New-Object System.Drawing.Point(260,600)
$btnFinish.Size = New-Object System.Drawing.Size(220,40)
$btnFinish.Enabled = $false
$form.Controls.Add($btnFinish)

# ===================== FUNCTIONS =====================
function Generate-ConfigXML {

    $ExcludedApps = @()

    foreach ($cb in $checkboxes) {
        if (-not $cb.Checked) {
            $ExcludedApps += $AppMap[$cb.Text]
        }
    }

    if ($rbOutlookNew.Checked) {
        $ExcludedApps += "Outlook"
    }

$xml = @"
<Configuration>
  <Add OfficeClientEdition="64" Channel="Current">
    <Product ID="O365BusinessRetail">
      <Language ID="en-us"/>
"@

    foreach ($app in $ExcludedApps | Sort-Object -Unique) {
        $xml += "      <ExcludeApp ID=`"$app`"/>`r`n"
    }

$xml += @"
    </Product>
  </Add>
  <Updates Enabled="TRUE"/>
  <Display Level="Full" AcceptEULA="TRUE"/>
</Configuration>
"@

    $xml | Set-Content -Path $ConfigXml -Encoding UTF8
}

function Run-ODT {
    param($Arguments, $Message)

    $status.Text = "Status: $Message"
    $form.Refresh()

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $SetupExe
    $psi.Arguments = $Arguments
    $psi.WorkingDirectory = $ScriptDir

    $proc = [System.Diagnostics.Process]::Start($psi)
    $proc.WaitForExit()
}

# ===================== EVENTS =====================
$btnInstall.Add_Click({
    $btnInstall.Enabled = $false

    Generate-ConfigXML

    Run-ODT "/download config.xml"  "Downloading Office files..."
    Run-ODT "/configure config.xml" "Installing Office..."

    $status.Text = "Status: Installation completed."
    $btnFinish.Enabled = $true
})

$btnFinish.Add_Click({
    $form.Close()
})

# ===================== START =====================
[void]$form.ShowDialog()
