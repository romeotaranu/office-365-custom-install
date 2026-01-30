# Office Deployment Tool - GUI Configurator
# Creates XML configuration and deploys Office using setup.exe
# Supports Office 365, Office 2021, and Office 2024 (64-bit only, English US)
# Place this script in the same folder as setup.exe from Office Deployment Tool

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Get script directory where setup.exe should be located
$scriptPath = Split-Path -Parent $MyInvocation.MyCommand.Path
$setupExe = Join-Path $scriptPath "setup.exe"

# Office versions and their Product IDs
$officeVersions = @{
    "Microsoft 365 Apps for Business" = @{
        ProductID = "O365BusinessRetail"
        Channel = "Current"
        Description = "Subscription-based Office 365 for small/medium business"
    }
    "Microsoft 365 Apps for Enterprise" = @{
        ProductID = "O365ProPlusRetail"
        Channel = "Current"
        Description = "Subscription-based Office 365 with advanced enterprise features"
    }
    "Office LTSC Professional Plus 2024" = @{
        ProductID = "ProPlus2024Volume"
        Channel = "PerpetualVL2024"
        Description = "Volume licensed Office 2024 - requires activation key"
    }
    "Office LTSC Standard 2024" = @{
        ProductID = "Standard2024Volume"
        Channel = "PerpetualVL2024"
        Description = "Volume licensed Office 2024 Standard - requires activation key"
    }
    "Office LTSC Professional Plus 2021" = @{
        ProductID = "ProPlus2021Volume"
        Channel = "PerpetualVL2021"
        Description = "Volume licensed Office 2021 - requires activation key"
    }
    "Office LTSC Standard 2021" = @{
        ProductID = "Standard2021Volume"
        Channel = "PerpetualVL2021"
        Description = "Volume licensed Office 2021 Standard - requires activation key"
    }
}

# Office applications that can be excluded
$officeApps = @{
    "Access" = "Access"
    "Excel" = "Excel"
    "Groove" = "OneDrive for Business"
    "Lync" = "Skype for Business"
    "OneNote" = "OneNote"
    "Outlook" = "Outlook"
    "PowerPoint" = "PowerPoint"
    "Publisher" = "Publisher"
    "Teams" = "Microsoft Teams"
    "Word" = "Word"
}

# Update channels for Microsoft 365
$updateChannels = @{
    "Current Channel" = "Current"
    "Monthly Enterprise Channel" = "MonthlyEnterprise"
    "Semi-Annual Enterprise Channel (Preview)" = "SemiAnnualPreview"
    "Semi-Annual Enterprise Channel" = "SemiAnnual"
}

# Function to generate XML configuration
function Generate-OfficeXML {
    param(
        [string]$ProductID,
        [string]$Channel,
        [array]$ExcludedApps,
        [bool]$AcceptEULA,
        [string]$DisplayLevel
    )
    
    $xml = "<Configuration>`n"
    $xml += "  <Add OfficeClientEdition=`"64`" Channel=`"$Channel`">`n"
    $xml += "    <Product ID=`"$ProductID`">`n"
    $xml += "      <Language ID=`"en-us`"/>`n"
    
    # Add excluded apps
    if ($ExcludedApps.Count -gt 0) {
        foreach ($app in $ExcludedApps) {
            $xml += "      <ExcludeApp ID=`"$app`"/>`n"
        }
    }
    
    $xml += "    </Product>`n"
    $xml += "  </Add>`n"
    $xml += "  <Updates Enabled=`"TRUE`"/>`n"
    
    $eulaValue = if ($AcceptEULA) { "TRUE" } else { "FALSE" }
    $xml += "  <Display Level=`"$DisplayLevel`" AcceptEULA=`"$eulaValue`"/>`n"
    $xml += "</Configuration>"
    
    return $xml
}

# Function to save and execute Office deployment
function Deploy-Office {
    param(
        [string]$ConfigXML,
        [string]$Action
    )
    
    try {
        # Save configuration XML
        $configFile = Join-Path $scriptPath "configuration.xml"
        $ConfigXML | Out-File -FilePath $configFile -Encoding UTF8 -Force
        
        Write-Host "`n========================================"
        Write-Host "Office Deployment Tool - Configurator"
        Write-Host "========================================`n"
        
        Write-Host "Configuration XML created at:"
        Write-Host "$configFile`n"
        
        Write-Host "XML Configuration:"
        Write-Host $ConfigXML
        Write-Host "`n========================================`n"
        
        # Check if setup.exe exists
        if (-not (Test-Path $setupExe)) {
            [System.Windows.Forms.MessageBox]::Show(
                "ERROR: setup.exe not found!`n`nExpected location: $setupExe`n`nPlease download the Office Deployment Tool from Microsoft and extract setup.exe to the same folder as this script.",
                "Setup.exe Not Found",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            )
            return $false
        }
        
        Write-Host "Found setup.exe at: $setupExe`n"
        
        # Execute based on action
        if ($Action -eq "download" -or $Action -eq "both") {
            Write-Host "Starting Office download..."
            Write-Host "This may take a while depending on your internet connection.`n"
            
            $downloadProcess = Start-Process -FilePath $setupExe -ArgumentList "/download `"$configFile`"" -Wait -NoNewWindow -PassThru
            
            if ($downloadProcess.ExitCode -eq 0) {
                Write-Host "Office files downloaded successfully!`n"
            } else {
                Write-Host "Download failed with exit code: $($downloadProcess.ExitCode)`n"
                [System.Windows.Forms.MessageBox]::Show(
                    "Download failed with exit code: $($downloadProcess.ExitCode)",
                    "Download Failed",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Error
                )
                return $false
            }
        }
        
        if ($Action -eq "configure" -or $Action -eq "both") {
            Write-Host "Starting Office installation..."
            Write-Host "This process will run in the background.`n"
            
            $installProcess = Start-Process -FilePath $setupExe -ArgumentList "/configure `"$configFile`"" -Wait -NoNewWindow -PassThru
            
            if ($installProcess.ExitCode -eq 0) {
                Write-Host "Office installation completed successfully!`n"
                
                [System.Windows.Forms.MessageBox]::Show(
                    "Office has been installed successfully!`n`nYou can now find Office applications in your Start Menu.",
                    "Installation Complete",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Information
                )
                return $true
            } else {
                Write-Host "Installation failed with exit code: $($installProcess.ExitCode)`n"
                
                [System.Windows.Forms.MessageBox]::Show(
                    "Installation failed!`n`nExit code: $($installProcess.ExitCode)`n`nPlease check the log file for details.",
                    "Installation Failed",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Error
                )
                return $false
            }
        }
        
        return $true
        
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "ERROR: $($_.Exception.Message)",
            "Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        return $false
    }
}

# Create main form
$form = New-Object System.Windows.Forms.Form
$form.Text = "Office Deployment Tool - Configuration"
$form.Size = New-Object System.Drawing.Size(700, 720)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false

# Title
$labelTitle = New-Object System.Windows.Forms.Label
$labelTitle.Location = New-Object System.Drawing.Point(20, 15)
$labelTitle.Size = New-Object System.Drawing.Size(650, 30)
$labelTitle.Text = "Office Deployment Tool - Configuration Wizard"
$labelTitle.Font = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($labelTitle)

$labelSubtitle = New-Object System.Windows.Forms.Label
$labelSubtitle.Location = New-Object System.Drawing.Point(20, 45)
$labelSubtitle.Size = New-Object System.Drawing.Size(650, 20)
$labelSubtitle.Text = "Configure and deploy Microsoft Office 64-bit English US"
$labelSubtitle.ForeColor = [System.Drawing.Color]::Gray
$form.Controls.Add($labelSubtitle)

# GroupBox: Office Version
$groupVersion = New-Object System.Windows.Forms.GroupBox
$groupVersion.Location = New-Object System.Drawing.Point(20, 75)
$groupVersion.Size = New-Object System.Drawing.Size(650, 140)
$groupVersion.Text = "Office Version"
$form.Controls.Add($groupVersion)

$labelVersion = New-Object System.Windows.Forms.Label
$labelVersion.Location = New-Object System.Drawing.Point(15, 25)
$labelVersion.Size = New-Object System.Drawing.Size(620, 20)
$labelVersion.Text = "Select Office version to install:"
$groupVersion.Controls.Add($labelVersion)

$comboVersion = New-Object System.Windows.Forms.ComboBox
$comboVersion.Location = New-Object System.Drawing.Point(15, 50)
$comboVersion.Size = New-Object System.Drawing.Size(620, 25)
$comboVersion.DropDownStyle = "DropDownList"
$officeVersions.Keys | Sort-Object | ForEach-Object { $comboVersion.Items.Add($_) | Out-Null }
$comboVersion.SelectedIndex = 0
$groupVersion.Controls.Add($comboVersion)

$labelVersionDesc = New-Object System.Windows.Forms.Label
$labelVersionDesc.Location = New-Object System.Drawing.Point(15, 85)
$labelVersionDesc.Size = New-Object System.Drawing.Size(620, 40)
$labelVersionDesc.ForeColor = [System.Drawing.Color]::Blue
$labelVersionDesc.Text = $officeVersions[$comboVersion.SelectedItem].Description
$comboVersion.Add_SelectedIndexChanged({
    $labelVersionDesc.Text = $officeVersions[$comboVersion.SelectedItem].Description
    
    # Show/hide update channel based on version
    if ($comboVersion.SelectedItem -like "*365*") {
        $groupUpdateChannel.Visible = $true
    } else {
        $groupUpdateChannel.Visible = $false
    }
})
$groupVersion.Controls.Add($labelVersionDesc)

# GroupBox: Update Channel (only for Microsoft 365)
$groupUpdateChannel = New-Object System.Windows.Forms.GroupBox
$groupUpdateChannel.Location = New-Object System.Drawing.Point(20, 225)
$groupUpdateChannel.Size = New-Object System.Drawing.Size(650, 80)
$groupUpdateChannel.Text = "Update Channel (Microsoft 365 only)"
$groupUpdateChannel.Visible = $true
$form.Controls.Add($groupUpdateChannel)

$labelChannel = New-Object System.Windows.Forms.Label
$labelChannel.Location = New-Object System.Drawing.Point(15, 25)
$labelChannel.Size = New-Object System.Drawing.Size(620, 20)
$labelChannel.Text = "Select update channel:"
$groupUpdateChannel.Controls.Add($labelChannel)

$comboChannel = New-Object System.Windows.Forms.ComboBox
$comboChannel.Location = New-Object System.Drawing.Point(15, 45)
$comboChannel.Size = New-Object System.Drawing.Size(620, 25)
$comboChannel.DropDownStyle = "DropDownList"
$updateChannels.Keys | ForEach-Object { $comboChannel.Items.Add($_) | Out-Null }
$comboChannel.SelectedIndex = 0
$groupUpdateChannel.Controls.Add($comboChannel)

# GroupBox: Applications
$groupApps = New-Object System.Windows.Forms.GroupBox
$groupApps.Location = New-Object System.Drawing.Point(20, 315)
$groupApps.Size = New-Object System.Drawing.Size(650, 230)
$groupApps.Text = "Applications to Install"
$form.Controls.Add($groupApps)

$labelApps = New-Object System.Windows.Forms.Label
$labelApps.Location = New-Object System.Drawing.Point(15, 25)
$labelApps.Size = New-Object System.Drawing.Size(620, 20)
$labelApps.Text = "Uncheck applications you DO NOT want to install:"
$groupApps.Controls.Add($labelApps)

# Create checkboxes for applications (2 columns)
$appCheckboxes = @{}
$xPos = 15
$yPos = 50
$col = 0

$sortedApps = $officeApps.GetEnumerator() | Sort-Object Value

foreach ($app in $sortedApps) {
    $checkbox = New-Object System.Windows.Forms.CheckBox
    $checkbox.Location = New-Object System.Drawing.Point($xPos, $yPos)
    $checkbox.Size = New-Object System.Drawing.Size(300, 20)
    $checkbox.Text = $app.Value
    $checkbox.Checked = $true
    $checkbox.Tag = $app.Key
    $groupApps.Controls.Add($checkbox)
    $appCheckboxes[$app.Key] = $checkbox
    
    $col++
    if ($col -eq 2) {
        $col = 0
        $xPos = 15
        $yPos += 25
    } else {
        $xPos = 330
    }
}

# Select All / Deselect All buttons
$btnSelectAll = New-Object System.Windows.Forms.Button
$btnSelectAll.Location = New-Object System.Drawing.Point(15, 195)
$btnSelectAll.Size = New-Object System.Drawing.Size(150, 25)
$btnSelectAll.Text = "Select All"
$btnSelectAll.Add_Click({
    $appCheckboxes.Values | ForEach-Object { $_.Checked = $true }
})
$groupApps.Controls.Add($btnSelectAll)

$btnDeselectAll = New-Object System.Windows.Forms.Button
$btnDeselectAll.Location = New-Object System.Drawing.Point(175, 195)
$btnDeselectAll.Size = New-Object System.Drawing.Size(150, 25)
$btnDeselectAll.Text = "Deselect All"
$btnDeselectAll.Add_Click({
    $appCheckboxes.Values | ForEach-Object { $_.Checked = $false }
})
$groupApps.Controls.Add($btnDeselectAll)

# GroupBox: Installation Options
$groupOptions = New-Object System.Windows.Forms.GroupBox
$groupOptions.Location = New-Object System.Drawing.Point(20, 555)
$groupOptions.Size = New-Object System.Drawing.Size(650, 80)
$groupOptions.Text = "Installation Options"
$form.Controls.Add($groupOptions)

$checkAcceptEULA = New-Object System.Windows.Forms.CheckBox
$checkAcceptEULA.Location = New-Object System.Drawing.Point(15, 25)
$checkAcceptEULA.Size = New-Object System.Drawing.Size(620, 20)
$checkAcceptEULA.Text = "Automatically accept End User License Agreement (EULA)"
$checkAcceptEULA.Checked = $true
$groupOptions.Controls.Add($checkAcceptEULA)

$checkDisplayInstall = New-Object System.Windows.Forms.CheckBox
$checkDisplayInstall.Location = New-Object System.Drawing.Point(15, 50)
$checkDisplayInstall.Size = New-Object System.Drawing.Size(620, 20)
$checkDisplayInstall.Text = "Show installation progress (uncheck for silent installation)"
$checkDisplayInstall.Checked = $true
$groupOptions.Controls.Add($checkDisplayInstall)

# Action Buttons
$btnDownload = New-Object System.Windows.Forms.Button
$btnDownload.Location = New-Object System.Drawing.Point(20, 650)
$btnDownload.Size = New-Object System.Drawing.Size(200, 40)
$btnDownload.Text = "1. Download Office Files"
$btnDownload.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$btnDownload.Add_Click({
    # Get selected version
    $selectedVersion = $comboVersion.SelectedItem
    $versionInfo = $officeVersions[$selectedVersion]
    
    # Determine channel
    if ($selectedVersion -like "*365*") {
        $channel = $updateChannels[$comboChannel.SelectedItem]
    } else {
        $channel = $versionInfo.Channel
    }
    
    # Get excluded apps
    $excludedApps = @()
    foreach ($app in $appCheckboxes.GetEnumerator()) {
        if (-not $app.Value.Checked) {
            $excludedApps += $app.Key
        }
    }
    
    # Generate XML
    $displayLevel = if ($checkDisplayInstall.Checked) { "Full" } else { "None" }
    
    $xml = Generate-OfficeXML `
        -ProductID $versionInfo.ProductID `
        -Channel $channel `
        -ExcludedApps $excludedApps `
        -AcceptEULA $checkAcceptEULA.Checked `
        -DisplayLevel $displayLevel
    
    # Deploy (download only)
    $result = Deploy-Office -ConfigXML $xml -Action "download"
    
    if ($result) {
        [System.Windows.Forms.MessageBox]::Show(
            "Office files downloaded successfully!`n`nYou can now click Install Office to proceed with installation.",
            "Download Complete",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Information
        )
    }
})
$form.Controls.Add($btnDownload)

$btnInstall = New-Object System.Windows.Forms.Button
$btnInstall.Location = New-Object System.Drawing.Point(230, 650)
$btnInstall.Size = New-Object System.Drawing.Size(200, 40)
$btnInstall.Text = "2. Install Office"
$btnInstall.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$btnInstall.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
$btnInstall.ForeColor = [System.Drawing.Color]::White
$btnInstall.FlatStyle = "Flat"
$btnInstall.Add_Click({
    # Get selected version
    $selectedVersion = $comboVersion.SelectedItem
    $versionInfo = $officeVersions[$selectedVersion]
    
    # Confirm installation
    $confirmResult = [System.Windows.Forms.MessageBox]::Show(
        "Ready to install: $selectedVersion`n`nThis will install Office on your computer.`n`nContinue?",
        "Confirm Installation",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    
    if ($confirmResult -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }
    
    # Determine channel
    if ($selectedVersion -like "*365*") {
        $channel = $updateChannels[$comboChannel.SelectedItem]
    } else {
        $channel = $versionInfo.Channel
    }
    
    # Get excluded apps
    $excludedApps = @()
    foreach ($app in $appCheckboxes.GetEnumerator()) {
        if (-not $app.Value.Checked) {
            $excludedApps += $app.Key
        }
    }
    
    # Generate XML
    $displayLevel = if ($checkDisplayInstall.Checked) { "Full" } else { "None" }
    
    $xml = Generate-OfficeXML `
        -ProductID $versionInfo.ProductID `
        -Channel $channel `
        -ExcludedApps $excludedApps `
        -AcceptEULA $checkAcceptEULA.Checked `
        -DisplayLevel $displayLevel
    
    # Deploy (install only)
    Deploy-Office -ConfigXML $xml -Action "configure"
})
$form.Controls.Add($btnInstall)

$btnDownloadAndInstall = New-Object System.Windows.Forms.Button
$btnDownloadAndInstall.Location = New-Object System.Drawing.Point(440, 650)
$btnDownloadAndInstall.Size = New-Object System.Drawing.Size(230, 40)
$btnDownloadAndInstall.Text = "Download and Install (One-Click)"
$btnDownloadAndInstall.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
$btnDownloadAndInstall.BackColor = [System.Drawing.Color]::FromArgb(16, 124, 16)
$btnDownloadAndInstall.ForeColor = [System.Drawing.Color]::White
$btnDownloadAndInstall.FlatStyle = "Flat"
$btnDownloadAndInstall.Add_Click({
    # Get selected version
    $selectedVersion = $comboVersion.SelectedItem
    $versionInfo = $officeVersions[$selectedVersion]
    
    # Confirm installation
    $confirmResult = [System.Windows.Forms.MessageBox]::Show(
        "Ready to download and install: $selectedVersion`n`nThis will download Office files and install Office on your computer.`nThis may take 15-30 minutes depending on your internet connection.`n`nContinue?",
        "Confirm Download and Installation",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    
    if ($confirmResult -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }
    
    # Determine channel
    if ($selectedVersion -like "*365*") {
        $channel = $updateChannels[$comboChannel.SelectedItem]
    } else {
        $channel = $versionInfo.Channel
    }
    
    # Get excluded apps
    $excludedApps = @()
    foreach ($app in $appCheckboxes.GetEnumerator()) {
        if (-not $app.Value.Checked) {
            $excludedApps += $app.Key
        }
    }
    
    # Generate XML
    $displayLevel = if ($checkDisplayInstall.Checked) { "Full" } else { "None" }
    
    $xml = Generate-OfficeXML `
        -ProductID $versionInfo.ProductID `
        -Channel $channel `
        -ExcludedApps $excludedApps `
        -AcceptEULA $checkAcceptEULA.Checked `
        -DisplayLevel $displayLevel
    
    # Deploy (both download and install)
    Deploy-Office -ConfigXML $xml -Action "both"
})
$form.Controls.Add($btnDownloadAndInstall)

# Show the form
[void]$form.ShowDialog()
