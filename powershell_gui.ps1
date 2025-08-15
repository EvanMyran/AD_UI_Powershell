<#
This block of code is a GUI meant to utilize the many scripts that have been written at The Bancorp. Users should have the ability to 
perform multiples tasks to edit the ad.
REDACTED VERSION
 Author: Evan Myran, Mikal Bennett
 StartDate: 06/10/2025
 LatestUpdate: 07/28/2025
#>

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.ComponentModel

# Import Active Directory module, Excel
Import-Module ActiveDirectory 
Import-Module ImportExcel
#Import-Module Excel

#get vdirectory 
#(only works if this script is saved as a .ps1 file and run from a file)
$global:ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$global:currentUserListMode = "active"

#FORMATING 

#gui form
$adGuiForm = New-Object System.Windows.Forms.Form
$adGuiForm.Text = "Active Directory GUI"
$adGuiForm.ClientSize = New-Object System.Drawing.Size(1400,900)
$adGuiForm.ForeColor = "black"

#gui label
$adGuiLabel = New-Object System.Windows.Forms.Label
$adGuiLabel.Text = "GUI for Editing the AD"
$adGuiLabel.AutoSize = $true
$adGuiLabel.Font = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
$adGuiForm.BackColor = "white"
$adGuiLabel.Location = New-Object System.Drawing.Point(10,10)

#button - read me
$btnReadMe = New-Object System.Windows.Forms.Button
$btnReadMe.Text = "WARNING/HELP PAGE"
$btnReadMe.Font = "Verdana, 12, style=Bold"
$btnReadMe.ForeColor = "red"
$btnReadMe.AutoSize = $true
$btnReadMe.Location = New-Object System.Drawing.Point(350,10)

#IMPORT EXCEL BUTTON
$btnImportExcel = New-Object System.Windows.Forms.Button
$btnImportExcel.Text = "Import Excel List"
$btnImportExcel.Font = "Verdana, 12, style=Bold"
$btnImportExcel.ForeColor = "black"
$btnImportExcel.BackColor = "LightGreen"
$btnImportExcel.AutoSize = $true
$btnImportExcel.Add_Click({ Import-UserList })

#Export Excel Button
$btnExportMain = New-Object System.Windows.Forms.Button
$btnExportMain.Text = "Export to Excel"
$btnExportMain.Font = "Verdana, 12, style=Bold"
$btnExportMain.ForeColor = "black"
$btnExportMain.BackColor = "green"
$btnExportMain.AutoSize = $true

# EXECUTE BUTTON
$btnExecute = New-Object System.Windows.Forms.Button
$btnExecute.Text = "Execute"
$btnExecute.Font = "Verdana, 12, style=Bold"
$btnExecute.ForeColor = "white"
$btnExecute.BackColor = "Red"
$btnExecute.size = New-Object System.Drawing.Size(300,50)

#clear button
$clearBtn = New-Object System.Windows.Forms.Button
$clearBtn.Text = "Clear"
$clearBtn.Font = "Verdana, 12, style=Bold"
$clearBtn.AutoSize = $true 
$clearBtn.Add_Click({ ListClear })

#Select Users from selected group
$btnSelectGroupMembers = New-Object System.Windows.Forms.Button
$btnSelectGroupMembers.Text = "Select Group Members"
$btnSelectGroupMembers.Font = "Verdana, 12, style=Bold"
$btnSelectGroupMembers.ForeColor = "blue"
$btnSelectGroupMembers.AutoSize = $true

#ddl label
$ddlLabel = New-Object System.Windows.Forms.Label
$ddlLabel.Text = "Actions: "
$ddlLabel.AutoSize = $true
$ddlLabel.Font = "Verdana, 12, style=Bold"
$ddlLabel.Location = New-Object System.Drawing.Point(10,50)

#drop down menu for actions
$ddlAction = New-Object System.Windows.Forms.ComboBox
$ddlAction.Location = New-Object System.Drawing.Point(100,50)
$ddlAction.Width = "400"
$ddlAction.DropDownStyle = 'DropDownList'  #optional: Makes the dropdown non-editable

# Add items manually
[void]$ddlAction.Items.Add("Pick an action")
[void]$ddlAction.Items.Add("Get AD group membership")
[void]$ddlAction.Items.Add("Add user(s) to group(s)")
[void]$ddlAction.Items.Add("Remove user(s) from group(s)")
[void]$ddlAction.Items.Add("Put on Leave")
[void]$ddlAction.Items.Add("Take off Leave")
[void]$ddlAction.Items.Add("Disable user(s)")
[void]$ddlAction.Items.Add("Disabled user(s) to a Site")
[void]$ddlAction.Items.Add("Add user(s) to Chime")
[void]$ddlAction.Items.Add("Remove user(s) from Chime")

# Label
$lbl = New-Object System.Windows.Forms.Label
$lbl.Text = "Search for AD Users"
$lbl.Location = New-Object System.Drawing.Point(10,10)
$lbl.AutoSize = $true

# Label
$lbl1 = New-Object System.Windows.Forms.Label
$lbl1.Text = "Search for AD Groups"
$lbl1.Location = New-Object System.Drawing.Point(700,10)
$lbl1.AutoSize = $true

# Search Box
$searchBox = New-Object System.Windows.Forms.TextBox
$searchBox.Location = New-Object System.Drawing.Point(10,40)
$searchBox.Size = New-Object System.Drawing.Size(250, 25)
$searchBox.Add_KeyPress({
    $char = $_.KeyChar

    if ($char -notmatch '[a-zA-Z0-9\-_]' -and [int]$char -ne 8) {
        $_.Handled = $true  # Block the key
    }
})

# Search Box
$searchBox1 = New-Object System.Windows.Forms.TextBox
$searchBox1.Location = New-Object System.Drawing.Point(700,40)
$searchBox1.Size = New-Object System.Drawing.Size(250, 25)
$searchBox1.Add_KeyPress({
    $char = $_.KeyChar

    if ($char -notmatch '[a-zA-Z0-9\-_]' -and [int]$char -ne 8) {
        $_.Handled = $true  # Block the key
    }
})

# Results ListBox
$listBox = New-Object System.Windows.Forms.CheckedListBox
$listBox.Location = New-Object System.Drawing.Point(10, 80)
$listBox.Size = New-Object System.Drawing.Size(670, 400)

# Properties ListBox
$groupBox = New-Object System.Windows.Forms.CheckedListBox
$groupBox.Location = New-Object System.Drawing.Point(700, 80)
$groupBox.Size = New-Object System.Drawing.Size(670, 400)

#Site Box
$siteBox = New-Object System.Windows.Forms.CheckedListBox
$siteBox.Location = New-Object System.Drawing.Point(700, 80)
$siteBox.Size = New-Object System.Drawing.Size(670, 400)
$siteBox.Visible = $false  # Start hidden

# Display selected users
$selectedUsersBox = New-Object System.Windows.Forms.TextBox
$selectedUsersBox.Location = New-Object System.Drawing.Point(10, 490)
$selectedUsersBox.Size = New-Object System.Drawing.Size(670, 150)
$selectedUsersBox.Multiline = $true
$selectedUsersBox.ReadOnly = $true
$selectedUsersBox.ScrollBars = 'Vertical'

# Display selected groups
$selectedGroupsBox = New-Object System.Windows.Forms.TextBox
$selectedGroupsBox.Location = New-Object System.Drawing.Point(700, 490)
$selectedGroupsBox.Size = New-Object System.Drawing.Size(670, 150)
$selectedGroupsBox.Multiline = $true
$selectedGroupsBox.ReadOnly = $true
$selectedGroupsBox.ScrollBars = 'Vertical'

# Display selected groups
$selectedSitesBox = New-Object System.Windows.Forms.TextBox
$selectedSitesBox.Location = New-Object System.Drawing.Point(700, 490)
$selectedSitesBox.Size = New-Object System.Drawing.Size(670, 150)
$selectedSitesBox.Multiline = $true
$selectedSitesBox.ReadOnly = $true
$selectedSitesBox.ScrollBars = 'Vertical'
$selectedSitesBox.Visible = $false

# Search Button
$searchButton = New-Object System.Windows.Forms.Button
$searchButton.Text = "Search"
$searchButton.Location = New-Object System.Drawing.Point(270, 40)
$searchButton.Size = New-Object System.Drawing.Size(100, 25)

# Search Button
$searchButton1 = New-Object System.Windows.Forms.Button
$searchButton1.Text = "Search"
$searchButton1.Location = New-Object System.Drawing.Point(960, 40)
$searchButton1.Size = New-Object System.Drawing.Size(100, 25)

# Label
$lbl2 = New-Object System.Windows.Forms.Label
$lbl2.Text = "Search for OU Sites to Transfer off an OU"
$lbl2.Location = New-Object System.Drawing.Point(700,10)
$lbl2.AutoSize = $true
$lbl2.Visible = $false

# Label
$note = New-Object System.Windows.Forms.Label
$note.Text = "*this function will also enable the users account"
$note.Location = New-Object System.Drawing.Point(550,120)
$note.AutoSize = $true
$note.Visible = $false

# Label
$note2 = New-Object System.Windows.Forms.Label
$note2.Text = "*this function will also disable the users account"
$note2.Location = New-Object System.Drawing.Point(550,120)
$note2.AutoSize = $true
$note2.Visible = $false

# Label
$lbl3 = New-Object System.Windows.Forms.Label
$lbl3.Text = "Search for Chime Locations"
$lbl3.Location = New-Object System.Drawing.Point(700,10)
$lbl3.AutoSize = $true
$lbl3.Visible = $false

#Chime Box
$chimeBox = New-Object System.Windows.Forms.CheckedListBox
$chimeBox.Location = New-Object System.Drawing.Point(700, 80)
$chimeBox.Size = New-Object System.Drawing.Size(670, 400)
$chimeBox.Visible = $false  # Start hidden

# Display selected groups
$selectedChimeBox = New-Object System.Windows.Forms.TextBox
$selectedChimeBox.Location = New-Object System.Drawing.Point(700, 490)
$selectedChimeBox.Size = New-Object System.Drawing.Size(670, 150)
$selectedChimeBox.Multiline = $true
$selectedChimeBox.ReadOnly = $true
$selectedChimeBox.ScrollBars = 'Vertical'
$selectedChimeBox.Visible = $false

#label for workbar
$wbLabel = New-Object System.Windows.Forms.Label
$ddlAction.Add_SelectedIndexChanged({
    $selected = $ddlAction.SelectedItem.ToString()
    $wbLabel.Text = "Selected Action: " + $selected
})
$wbLabel.AutoSize = $true
$wbLabel.Font = "Verdana, 16, style=Bold"
$wbLabel.Location = New-Object System.Drawing.Point(10,90)

$btnCustomQuery = New-Object System.Windows.Forms.Button
$btnCustomQuery.Text = "Run Custom AD Query"
$btnCustomQuery.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btnCustomQuery.BackColor = "LightSkyBlue"
$btnCustomQuery.Size = New-Object System.Drawing.Size(200, 30)
$btnCustomQuery.Location = New-Object System.Drawing.Point(600, 10)
$btnCustomQuery.Add_Click({ Show-CustomQueryForm })
$tabMain.Controls.Add($btnCustomQuery)

#PANEL FORMATING
$panel = New-Object System.Windows.Forms.Panel
$panel.Size = New-Object System.Drawing.Size(1380, 900)
$panel.Location = New-Object System.Drawing.Point(10, 40)
$panel.BackColor = 'LightGray'

# Toolbar Buttons & Labels inside the AD Actions Tab Panel
$btnImportExcel.Location     = New-Object System.Drawing.Point(930, 5)
$btnExportMain.Location      = New-Object System.Drawing.Point(930, 40)
$btnSelectGroupMembers.Location = New-Object System.Drawing.Point(1110, 5)

$ddlLabel.Location           = New-Object System.Drawing.Point(10, 50)
$ddlAction.Location          = New-Object System.Drawing.Point(100, 48)
$ddlAction.Width             = 300

$wbLabel.Location            = New-Object System.Drawing.Point(420, 45)

# Search Box Labels
$lbl.Location                = New-Object System.Drawing.Point(10, 90)
$lbl1.Location               = New-Object System.Drawing.Point(700, 90)

# Search Boxes
$searchBox.Location          = New-Object System.Drawing.Point(10, 120)
$searchBox1.Location         = New-Object System.Drawing.Point(700, 120)

# Search Buttons
$searchButton.Location       = New-Object System.Drawing.Point(270, 120)
$searchButton1.Location      = New-Object System.Drawing.Point(960, 120)

# Search Results
$listBox.Location            = New-Object System.Drawing.Point(10, 160)
$groupBox.Location           = New-Object System.Drawing.Point(700, 160)
$siteBox.Location            = $groupBox.Location
$chimeBox.Location           = $groupBox.Location

$listBox.Size                = New-Object System.Drawing.Size(670, 300)
$groupBox.Size               = New-Object System.Drawing.Size(670, 300)
$siteBox.Size                = $groupBox.Size
$chimeBox.Size               = $groupBox.Size

# Selection Displays
$selectedUsersBox.Location   = New-Object System.Drawing.Point(10, 470)
$selectedGroupsBox.Location  = New-Object System.Drawing.Point(700, 470)
$selectedSitesBox.Location   = $selectedGroupsBox.Location
$selectedChimeBox.Location   = $selectedGroupsBox.Location

$selectedUsersBox.Size       = New-Object System.Drawing.Size(670, 150)
$selectedGroupsBox.Size      = New-Object System.Drawing.Size(670, 150)
$selectedSitesBox.Size       = $selectedGroupsBox.Size
$selectedChimeBox.Size       = $selectedGroupsBox.Size

# Labels
$lbl2.Location               = $lbl1.Location
$lbl3.Location               = $lbl1.Location

# Notes
$note.Location               = New-Object System.Drawing.Point(10, 630)
$note2.Location              = $note.Location

# Execute + Clear
$btnExecute.Location         = New-Object System.Drawing.Point(1000, 700)
$clearBtn.Location           = New-Object System.Drawing.Point(1110, 40)

# Create TabControl
$tabControl = New-Object System.Windows.Forms.TabControl
$tabControl.Size = New-Object System.Drawing.Size(1380, 900)
$tabControl.Location = New-Object System.Drawing.Point(10, 60)
$adGuiForm.Controls.Add($tabControl)

# Create the main AD tab and add the original panel
$tabMain = New-Object System.Windows.Forms.TabPage
$tabMain.Text = "AD Actions"
$tabMain.Controls.Add($panel)

# Create the scheduled task tab
$tabScheduler = New-Object System.Windows.Forms.TabPage
$tabScheduler.Text = "Scheduled Tasks"

# Add tabs to TabControl
$tabControl.TabPages.AddRange(@($tabMain, $tabScheduler))

#FUNCTIONS
#click event - read me
$btnReadMe.Add_Click({openReadMe})

#function - openReadMe
function openReadMe {
    #path of script
    $filePath = Join-Path -Path $scriptDir -ChildPath "guiREADME.txt"

    # Check if the file exists
    if (Test-Path $filePath) {
        Start-Process $filePath
    } else {
        [System.Windows.Forms.MessageBox]::Show("guiREADME.txt not found in script directory.`nTried: $filePath")
    }
}

function Import-UserList
{
    $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $openFileDialog.Filter = "Excel Files|*.xlsx;*.xls"
    $openFileDialog.Title = "Select Excel file with usernames"

    [System.Windows.Forms.MessageBox]::Show(
        "Please ensure your Excel file includes a column titled 'sAMAccountName' (case-sensitive).`n" +
        "This column is required to import users.",
        "Excel Format Reminder",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    )

    if ($openFileDialog.ShowDialog() -eq "OK") {
        try {
            $excelPath = $openFileDialog.FileName
            $data = Import-Excel -Path $excelPath

            if (-not $data.sAMAccountName) {
                [System.Windows.Forms.MessageBox]::Show("Column 'sAMAccountName' not found in Excel file.")
                return
            }

            foreach ($userRow in $data) {
                $userName = $userRow.sAMAccountName.Trim()
                if (-not $selectedUsers.Contains($userName)) {
                    $selectedUsers.Add($userName)
                }
            }

            Refresh-SelectedDisplays
            Update-UserList
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error reading Excel: $_")
        }
    }
}

$btnSelectGroupMembers.Add_Click({
    $selectedUsers.Clear()

    foreach ($groupName in $selectedGroups) {
        try {
            $members = Get-ADGroupMember -Identity $groupName -Recursive | Where-Object { $_.objectClass -eq 'user' }
            foreach ($member in $members) {
                $sam = $member.sAMAccountName
                if ($sam -and -not $selectedUsers.Contains($sam)) {
                    $selectedUsers.Add($sam)
                }
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Failed to get members of group '$groupName': $_")
        }
    }

    Refresh-SelectedDisplays
    Update-UserList
})

$ddlAction.SelectedIndex = 0  # Automatically selects the first item

<#
REDACTED PATHS FOR USERS IN AD
$searchBases = @( 

)
#>

#LOAD FUNCTIONS

# Load users from all OUs
$allUsers = Get-ADUser -Filter * -Properties Name | Select-Object Name, sAMAccountName | Sort-Object Name

# Load all groups

$allGroups = Get-ADGroup -Filter * | Where-Object { $_.Name -match '^[a-zA-Z0-9]' } | Select-Object Name | Sort-Object Name

<#
REDACTED
$siteBase = ""
#>

# Load users from all OUs
$allSites = @()
foreach ($base in $siteBase) {
    $siteOUs = Get-ADOrganizationalUnit -SearchBase $siteBase -SearchScope OneLevel -Filter * | Select-Object Name, DistinguishedName
    $allSites += $siteOUs
}

# Sort AFTER the loop and reassign
$allSites = $allSites | Sort-Object Name

<#
REDACTED
$siteBase1 = ""
#>

# Load users from all OUs
$onLeaveUsers = @()
foreach ($base in $siteBase1) {
    $users = Get-ADUser -SearchBase $siteBase1 -Filter * -Properties Name | Select-Object Name, sAMAccountName 
    $onLeaveUsers += $users
}

# Sort AFTER the loop and reassign
$onLeaveUsers = $onLeaveUsers | Sort-Object Name

<#
REDACTED
$siteBase3 = ""
#>

# Load users from all OUs
$disabledUsers = @()
foreach ($base in $siteBase3) {
    $users = Get-ADUser -SearchBase $siteBase3 -Filter * -Properties Name | Select-Object Name, sAMAccountName 
    $disabledUsers += $users
}

# Sort AFTER the loop and reassign
$disabledUsers = $disabledUsers | Sort-Object Name

<#
REDACTED
$siteBase4 = @(
    ""
)
#>

# Load users from all OUs w Chime
$chimeUsers = @()
foreach ($base in $siteBase4) {
    $users = Get-ADUser -SearchBase $base -Filter * -Properties Name | Select-Object Name, sAMAccountName 
    $chimeUsers += $users
}

# Sort AFTER the loop and reassign
$chimeUsers = $chimeUsers | Sort-Object Name


$chimeSites = @()
foreach ($base in $siteBase4) {
    $chimeOU = Get-ADOrganizationalUnit -Identity $base

    # Extract the site name from the DN
    # Example DN: OU=Chime,OU=Users,OU=Orlando,OU=Sites,...
    if ($chimeOU.DistinguishedName -match "REDACTED") {
        $siteName = $matches[1]
        $displayName = "Chime-$siteName"

        # Create a custom object to store both name and DN
        $chimeSites += [PSCustomObject]@{
            Name = $displayName
            DistinguishedName = $chimeOU.DistinguishedName
        }
    }
}

# Sort AFTER the loop and reassign
$chimeSites = $chimeSites | Sort-Object Name

#Write-Host $chimeSites

#load selected users
$selectedUsers = [System.Collections.Generic.List[string]]::new()
$selectedGroups = [System.Collections.Generic.List[string]]::new()
$selectedSites = [System.Collections.Generic.List[string]]::new()
$selectedOnLeaveUsers = [System.Collections.Generic.List[string]]::new()
$selectedDisabledUsers = [System.Collections.Generic.List[string]]::new()
$selectedChimeUsers = [System.Collections.Generic.List[string]]::new()
$selectedChimeSites = [System.Collections.Generic.List[string]]::new()

# Function: Filter users
function Update-UserList {
    $query = $searchBox.Text
    $listBox.Items.Clear()
    $global:currentUserListMode = "active"

    if (-not $query -or $query.Trim().Length -lt 2) {
        return  # don't search until 2+ chars
    }

    $filtered = Get-ADUser -Filter "Name -like '*$query*'" -Properties Name, sAMAccountName |
        Select-Object Name, sAMAccountName | Sort-Object Name

    foreach ($user in $filtered) {
        $display = "$($user.Name) [$($user.sAMAccountName)]"
        $isChecked = $selectedUsers -contains $user.sAMAccountName
        [void]$listBox.Items.Add($display, $isChecked)
    }
}


function Update-GroupList {
    $query = $searchBox1.Text
    $groupBox.Items.Clear()

    $filtered = $allGroups | Where-Object { $_.Name -match $query }

    foreach ($group in $filtered) {
        $isChecked = $selectedGroups -contains $group.Name
        [void]$groupBox.Items.Add($group.Name, $isChecked)
    }
}
 
function Update-SiteList {
    $query = $searchBox1.Text
    $siteBox.Items.Clear()

    $siteBase = "REDACTED"
    $siteOUs = Get-ADOrganizationalUnit -SearchBase $siteBase -SearchScope OneLevel -Filter * |
        Sort-Object Name

    $filtered = $allSites | Where-Object { $_.Name -match $query }

    foreach ($site in $filtered) {
        $display = $site.Name
        $isChecked = $selectedSites -contains $display
        [void]$siteBox.Items.Add($display, $isChecked)
    }
}

function Update-onLeaveUserList {
    $query = $searchBox.Text
    $listBox.Items.Clear()
    $global:currentUserListMode = "onLeave"

    $filtered = $onLeaveUsers | Where-Object { $_.Name -match $query }

    # Separate selected and unselected items
    foreach ($user in $filtered) {
        $display = "$($user.Name) [$($user.sAMAccountName)]"
        $isChecked = $selectedOnLeaveUsers -contains $user.sAMAccountName
        $listBox.Items.Add($display, $isChecked)
    }
}

function Update-DisabledUserList {
    $query = $searchBox.Text
    $listBox.Items.Clear()
    $global:currentUserListMode = "disabled"

    $filtered = $disabledUsers | Where-Object { $_.Name -match $query }

    # Separate selected and unselected items
    foreach ($user in $filtered) {
        $display = "$($user.Name) [$($user.sAMAccountName)]"
        $isChecked = $selectedDisabledUsers -contains $user.sAMAccountName
        $listBox.Items.Add($display, $isChecked)
    }
}

function Update-ChimeUserList {
    $query = $searchBox.Text
    $listBox.Items.Clear()
    $global:currentUserListMode = "chime"

    $filtered = $chimeUsers | Where-Object { $_.Name -match $query }

    # Separate selected and unselected items
    foreach ($user in $filtered) {
        $display = "$($user.Name) [$($user.sAMAccountName)]"
        $isChecked = $selectedChimeUsers -contains $user.sAMAccountName
        $listBox.Items.Add($display, $isChecked)
    }
}

function Update-ChimeSiteList {
    $query = $searchBox1.Text
    $chimeBox.Items.Clear()

    $filtered = $chimeSites | Where-Object { $_.Name -match $query }

    foreach ($site in $filtered) {
        $display = $site.Name
        $isChecked = $selectedChimeSites -contains $display
        [void]$chimeBox.Items.Add($display, $isChecked)
    }
}

#CLEAR + REFRESH FUNCTIONS
function ListClear {
    # Clear search bars (fixed names)
    $searchBox.Text = ""
    $searchBox1.Text = ""

    # Clear selected user display boxes (fixed object type)
    $selectedUsersBox.Text = ""
    $selectedGroupsBox.Text = ""
    $selectedSitesBox.Text = ""
    $selectedChimeBox.Text = ""

    # Uncheck all in user list
    for ($i = 0; $i -lt $listBox.Items.Count; $i++) {
        $listBox.SetItemChecked($i, $false)
    }

    # Uncheck all in group list
    for ($i = 0; $i -lt $groupBox.Items.Count; $i++) {
        $groupBox.SetItemChecked($i, $false)
    }

    # Uncheck all in site list
    for ($i = 0; $i -lt $siteBox.Items.Count; $i++) {
        $siteBox.SetItemChecked($i, $false)
    }

    # Uncheck all in OU list
    for ($i = 0; $i -lt $OUBox.Items.Count; $i++) {
        $OUBox.SetItemChecked($i, $false)
    }

    # Uncheck all in OU list
    for ($i = 0; $i -lt $chimeBox.Items.Count; $i++) {
        $OUBox.SetItemChecked($i, $false)
    }

    # Clear tracking lists
    $selectedUsers.Clear()
    $selectedGroups.Clear()
    $selectedSites.Clear()
    $selectedOnLeaveUsers.Clear()
    $selectedDisabledUsers.Clear()
    $selectedChimeSites.Clear()
    $selectedChimeUsers.Clear()

    Refresh-SelectedDisplays
}
function Refresh-SelectedDisplays {
    if ($currentUserListMode -eq "active") {
        $selectedUsersBox.Text = $selectedUsers -join "`r`n"
    } elseif ($currentUserListMode -eq "onLeave") {
        $selectedUsersBox.Text = $selectedOnLeaveUsers -join "`r`n"
    } elseif ($currentUserListMode -eq "disabled") {
        $selectedUsersBox.Text = $selectedDisabledUsers -join "`r`n"
    } elseif ($currentUserListMode -eq "chime") {
        $selectedUsersBox.Text = $selectedChimeUsers -join "`r`n"
    }

    $selectedGroupsBox.Text = $selectedGroups -join "`r`n"
    $selectedSitesBox.Text = $selectedSites -join "`r`n"
    $selectedChimeBox.Text = $selectedChimeSites -join "`r`n"
}

#SEARCH BOX FUNCTIONS

# Bind real-time search
$searchBox.Add_TextChanged({
    if ($currentUserListMode -eq "active") {
        Update-UserList
    } elseif ($currentUserListMode -eq "onLeave") {
        Update-onLeaveUserList
    } elseif ($currentUserListMode -eq "disabled") {
        Update-DisabledUserList
    } elseif ($currentUserListMode -eq "chime") {
        Update-ChimeUserList
    }
})
$searchBox1.Add_TextChanged({ Update-GroupList })
$searchBox1.Add_TextChanged({ Update-SiteList })

# Bind search buttons (optional)
$searchButton.Add_Click({ Update-UserList })
$searchButton1.Add_Click({ Update-GroupList })
$searchButton1.Add_Click({ Update-SiteList })
$searchButton.Add_Click({ Update-onLeaveUserList })
$searchButton1.Add_Click({ Update-OUList })
$searchButton.Add_Click({ Update-DisabledUserList })

# Initial population
Update-UserList
Update-GroupList
Update-SiteList
Update-ChimeSiteList

#USER CHECK AND UNCHECK

# Handle user check/uncheck
$listBox.Add_ItemCheck({
    $displayText = $listBox.Items[$_.Index]
    if ($currentUserListMode -eq "active") {
        if ($displayText -match '\[(.*?)\]') {
            $sAM = $matches[1]

            if ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked) {
                if (-not $selectedUsers.Contains($sAM)) {
                    $selectedUsers.Add($sAM)
                }
            } else {
                $selectedUsers.Remove($sAM)
            }

            Refresh-SelectedDisplays
        }
    } elseif ($currentUserListMode -eq "onLeave") {
        if ($displayText -match '\[(.*?)\]') {
            $sAM = $matches[1]

            if ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked) {
                if (-not $selectedOnLeaveUsers.Contains($sAM)) {
                    $selectedOnLeaveUsers.Add($sAM)
                }
            } else {
                $selectedOnLeaveUsers.Remove($sAM)
            }

            Refresh-SelectedDisplays
        }
    } elseif ($currentUserListMode -eq "disabled") {
        if ($displayText -match '\[(.*?)\]') {
            $sAM = $matches[1]

            if ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked) {
                if (-not $selectedDisabledUsers.Contains($sAM)) {
                    $selectedDisabledUsers.Add($sAM)
                }
            } else {
                $selectedDisabledUsers.Remove($sAM)
            }

            Refresh-SelectedDisplays
        }
    } elseif ($currentUserListMode -eq "chime") {
        if ($displayText -match '\[(.*?)\]') {
            $sAM = $matches[1]

            if ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked) {
                if (-not $selectedChimeUsers.Contains($sAM)) {
                    $selectedChimeUsers.Add($sAM)
                }
            } else {
                $selectedChimeUsers.Remove($sAM)
            }

            Refresh-SelectedDisplays
        }
    } 
})

# Handle group check/uncheck
$groupBox.Add_ItemCheck({
    $groupName = $groupBox.Items[$_.Index]

    if ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked) {
        if (-not $selectedGroups.Contains($groupName)) {
            $selectedGroups.Add($groupName)
        }
    } else {
        $selectedGroups.Remove($groupName)
    }

    Refresh-SelectedDisplays
})

# Handle user check/uncheck
$siteBox.Add_ItemCheck({
    $siteName = $siteBox.Items[$_.Index]

    if ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked) {
        if (-not $selectedSites.Contains($siteName)) {
            $selectedSites.Add($siteName)
        }
    } else {
        if ($selectedSites.Contains($siteName)) {
            $selectedSites.Remove($siteName)
        }
    }

    Refresh-SelectedDisplays
})

$chimeBox.Add_ItemCheck({
    $siteName = $chimeBox.Items[$_.Index]

    if ($_.NewValue -eq [System.Windows.Forms.CheckState]::Checked) {
        if (-not $selectedChimeSites.Contains($siteName)) {
            $selectedChimeSites.Add($siteName)
        }
    } else {
        $selectedChimeSites.Remove($siteName)
    }

    $selectedChimeBox.Text = $selectedChimeSites -join "`r`n"
})

function Show-ADPropertySelector {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Select AD Properties to Export"
    $form.Size = '350,400'
    $form.StartPosition = "CenterScreen"
    $form.TopMost = $true

    $chkList = New-Object System.Windows.Forms.CheckedListBox
    $chkList.Size = '300,250'
    $chkList.Location = '10,10'
    $chkList.CheckOnClick = $true

    <#
    REDACTED
    $adProps = @(
        ""
    )
        #>

    foreach ($prop in $adProps) {
        [void]$chkList.Items.Add($prop, $true)
    }

    $chkGroupOrigin = New-Object System.Windows.Forms.CheckBox
    $chkGroupOrigin.Text = "Include 'SelectedFromGroups' column"
    $chkGroupOrigin.Location = '10,270'
    $chkGroupOrigin.Size = '300,20'
    $chkGroupOrigin.Checked = $true
    $form.Controls.Add($chkGroupOrigin)

    $btnOK = New-Object System.Windows.Forms.Button
    $btnOK.Text = "Export"
    $btnOK.Location = '110,300'
    $btnOK.Size = '100,30'
    $btnOK.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.AcceptButton = $btnOK

    $form.Controls.AddRange(@($chkList, $btnOK))

    $dialogResult = $form.ShowDialog()
    if ($dialogResult -eq [System.Windows.Forms.DialogResult]::OK) {
        return [PSCustomObject]@{
            Properties    = @($chkList.CheckedItems)
            IncludeGroups = $chkGroupOrigin.Checked
        }
    } else {
        return $null
    }
}

$btnExportMain.Add_Click({
    # Prompt for properties and group option
    $selection = Show-ADPropertySelector
    if (-not $selection) { return }

    $selectedProps = $selection.Properties
    $includeGroups = $selection.IncludeGroups

    $usersToExport = switch ($currentUserListMode) {
        "active"   { $selectedUsers }
        "onLeave"  { $selectedOnLeaveUsers }
        "disabled" { $selectedDisabledUsers }
        "chime"    { $selectedChimeUsers }
        default    { @() }
    }

    if ($usersToExport.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("No users selected for export.")
        return
    }

    # PRE-BUILD: Group membership lookup table
    $groupMembersTable = @{}
    if ($includeGroups -and $selectedGroups.Count -gt 0) {
        foreach ($group in $selectedGroups) {
            try {
                $members = Get-ADGroupMember -Identity $group -Recursive |
                    Where-Object { $_.objectClass -eq 'user' } |
                    Select-Object -ExpandProperty sAMAccountName

                $groupMembersTable[$group] = [System.Collections.Generic.HashSet[string]]::new()
                foreach ($sam in $members) {
                    $null = $groupMembersTable[$group].Add($sam)
                }
            } catch {
                [System.Windows.Forms.MessageBox]::Show("Error retrieving group '$group': $($_.Exception.Message)")
                $groupMembersTable[$group] = [System.Collections.Generic.HashSet[string]]::new()
            }
        }
    }

    # BUILD: User export records
    $filteredData = @()
    foreach ($user in $usersToExport) {
        try {
            $userData = Get-ADUser -Identity $user -Properties $selectedProps
            $obj = [ordered]@{}
            foreach ($prop in $selectedProps) {
                $obj[$prop] = $userData.$prop
            }

            # Add group origin
            if ($includeGroups -and $groupMembersTable.Count -gt 0) {
                $userGroups = @()
                foreach ($group in $groupMembersTable.Keys) {
                    if ($groupMembersTable[$group].Contains($user)) {
                        $userGroups += $group
                    }
                }
                $obj["SelectedFromGroups"] = ($userGroups -join ", ")
            }

            $filteredData += [pscustomobject]$obj
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error getting data for user '$user': $($_.Exception.Message)")
        }
    }

    # Prompt save location
    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
    $saveDialog.Title = "Save AD Export"
    $saveDialog.FileName = "AD_Export.xlsx"

    if ($saveDialog.ShowDialog() -eq "OK") {
        try {
            $filteredData | Export-Excel -Path $saveDialog.FileName `
                -WorksheetName "AD Export" `
                -AutoSize -BoldTopRow -AutoFilter `
                -Title "Selected AD Properties" `
                -FreezeTopRow -Show
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Export failed: $($_.Exception.Message)")
        }
    }
})

#BOX VISIBILITY, CHANGE OF FORM
$ddlAction.Add_SelectedIndexChanged({
    $selected = $ddlAction.SelectedItem.ToString()
    $btnExecute.Text = "Execute Script: " + $selected
    $searchBox.Text = ""

    # Default state: show group box, hide site box
    $groupBox.Visible = $true
    $groupBox.Enabled = $true
    $siteBox.Visible = $false
    $chimeBox.Visible = $false

    $lbl1.Visible = $true        # Group label
    $lbl2.Visible = $false       # Site label
    $lbl3.Visible = $false

    $searchBox1.Visible = $true  # Group search

    $selectedGroupsBox.Visible = $true
    $selectedSitesBox.Visible = $false
    $selectedChimeBox.Visible = $false

    $searchButton1.Visible = $true

    $note.Visible = $false
    $note2.Visible = $false

    # Special case: Put on Leave — disable group box (but keep visible)
    if ($selected -eq "Get AD group membership") {
        $groupBox.Enabled = $false

    } elseif ($selected -eq "Put on Leave") {
        $groupBox.Enabled = $false

    } elseif ($selected -eq "Take off Leave") {
        $groupBox.Visible = $false
        $siteBox.Visible = $true

        $lbl1.Visible = $false
        $lbl2.Visible = $true

        $selectedGroupsBox.Visible = $false
        $selectedSitesBox.Visible = $true

        $listBox.Items.Clear()
        Update-onLeaveUserList
        Update-SiteList

    } elseif ($selected -eq "Disable user(s)") {
        $groupBox.Enabled = $false
        $note2.Visible = $true

        $listBox.Items.Clear()
        Update-UserList

    } elseif ($selected -eq "Disabled user(s) to a Site") {
        $groupBox.Visible = $false
        $siteBox.Visible = $true

        $lbl1.Visible = $false
        $lbl2.Visible = $true
        $note.Visible = $true

        $selectedGroupsBox.Visible = $false
        $selectedSitesBox.Visible = $true

        $listBox.Items.Clear()
        Update-DisabledUserList
        Update-SiteList
    } elseif ($selected -eq "Add user(s) to Chime") {
        $groupBox.Visible = $false
        $chimeBox.Visible = $true

        $lbl1.Visible = $false
        $lbl3.Visible = $true

        $selectedGroupsBox.Visible = $false
        $selectedChimeBox.Visible = $true

        $listBox.Items.Clear()
        Update-UserList
        Update-ChimeSiteList

    } elseif ($selected -eq "Remove user(s) from Chime") {
        $groupBox.Visible = $false
        $siteBox.Visible = $true

        $lbl1.Visible = $false
        $lbl2.Visible = $true

        $selectedGroupsBox.Visible = $false
        $selectedSitesBox.Visible = $true

        $listBox.Items.Clear()
        Update-ChimeUserList
        Update-SiteList

    }

    # Refresh group list only if group box is active
    if ($groupBox.Visible -and $groupBox.Enabled) {
        Update-GroupList
        Update-UserList
    }

    # Update group box background for visual feedback
    $groupBox.BackColor = if ($groupBox.Enabled) { [System.Drawing.SystemColors]::Window } else { [System.Drawing.SystemColors]::Control }
})

#CUSTOM QUERY FUNCTION
function Show-CustomQueryForm {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Custom AD Query"
    $form.Size = New-Object System.Drawing.Size(850, 800)
    $form.StartPosition = "CenterScreen"
    $form.TopMost = $true
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # OBJECT TYPE
    $lblObjectType = New-Object System.Windows.Forms.Label
    $lblObjectType.Text = "Object Type:"
    $lblObjectType.Location = '10,10'
    $lblObjectType.AutoSize = $true

    $cbObjectType = New-Object System.Windows.Forms.ComboBox
    $cbObjectType.Location = '100,8'
    $cbObjectType.Size = '200,25'
    $cbObjectType.DropDownStyle = 'DropDownList'
    $cbObjectType.Items.AddRange(@("User", "Group", "Computer", "OrganizationalUnit"))
    $cbObjectType.SelectedIndex = 0

    # Filter Builder
    $lblProp = New-Object System.Windows.Forms.Label
    $lblProp.Text = "Property:"; $lblProp.Location = '10,40'; $lblProp.AutoSize = $true
    $txtProp = New-Object System.Windows.Forms.TextBox; $txtProp.Location = '10,60'; $txtProp.Size = '150,25'; $txtProp.Text = "Name"

    $lblOp = New-Object System.Windows.Forms.Label
    $lblOp.Text = "Operator:"; $lblOp.Location = '170,40'; $lblOp.AutoSize = $true
    $txtOp = New-Object System.Windows.Forms.TextBox; $txtOp.Location = '170,60'; $txtOp.Size = '60,25'; $txtOp.Text = "-like"

    $lblVal = New-Object System.Windows.Forms.Label
    $lblVal.Text = "Value:"; $lblVal.Location = '240,40'; $lblVal.AutoSize = $true
    $txtVal = New-Object System.Windows.Forms.TextBox; $txtVal.Location = '240,60'; $txtVal.Size = '150,25'; $txtVal.Text = "*"

    $btnAddFilter = New-Object System.Windows.Forms.Button
    $btnAddFilter.Text = "Add Filter"
    $btnAddFilter.Location = '400,60'; $btnAddFilter.Size = '100,25'

    $btnClearFilters = New-Object System.Windows.Forms.Button
    $btnClearFilters.Text = "Clear Filters"
    $btnClearFilters.Location = '510,60'; $btnClearFilters.Size = '100,25'

    $lstFilters = New-Object System.Windows.Forms.ListBox
    $lstFilters.Location = '10,100'; $lstFilters.Size = '600,80'

    $lblJoinLogic = New-Object System.Windows.Forms.Label
    $lblJoinLogic.Text = "Join filters with:"; $lblJoinLogic.Location = '620,40'; $lblJoinLogic.AutoSize = $true
    $cbJoinLogic = New-Object System.Windows.Forms.ComboBox
    $cbJoinLogic.Items.AddRange(@("AND", "OR"))
    $cbJoinLogic.SelectedIndex = 0
    $cbJoinLogic.Location = '620,60'; $cbJoinLogic.Size = '100,25'

    # OUTPUT PROPERTIES
    $lblProps = New-Object System.Windows.Forms.Label
    $lblProps.Text = "Select output properties:"
    $lblProps.Location = '10,190'; $lblProps.AutoSize = $true

    $chkProps = New-Object System.Windows.Forms.CheckedListBox
    $chkProps.Location = '10,210'; $chkProps.Size = '300,140'
    foreach ($p in @("REDACTED")) {
        $null = $chkProps.Items.Add($p, $true)
    }

    # SEARCH BASE
    $lblSearchBase = New-Object System.Windows.Forms.Label
    $lblSearchBase.Text = "Search Base (optional):"
    $lblSearchBase.Location = '10,360'; $lblSearchBase.AutoSize = $true

    $txtSearchBase = New-Object System.Windows.Forms.TextBox
    $txtSearchBase.Location = '10,380'; $txtSearchBase.Size = '790,25'

    # ADVANCED FILTER
    $lblScript = New-Object System.Windows.Forms.Label
    $lblScript.Text = "PowerShell Query Script:"
    $lblScript.Location = '10,410'
    $lblScript.AutoSize = $true
    
    $txtScript = New-Object System.Windows.Forms.TextBox
    $txtScript.Location = '10,430'
    $txtScript.Size = '810,100'
    $txtScript.Multiline = $true
    $txtScript.ScrollBars = "Both"
    $txtScript.WordWrap = $false
    $txtScript.Font = "Consolas, 10"

    # Buttons
    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = "Run Query"
    $btnRun.Location = '10,540'; $btnRun.Size = '120,30'
    $btnRun.BackColor = "LightSkyBlue"
    $btnRun.ForeColor = "Black"

    $btnExport = New-Object System.Windows.Forms.Button
    $btnExport.Text = "Export to Excel"
    $btnExport.Location = '140,540'; $btnExport.Size = '120,30'
    $btnExport.BackColor = "MediumSeaGreen"
    $btnExport.ForeColor = "White"

    # Results Grid
    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Location = '10,580'; $grid.Size = '810,220'
    $grid.ReadOnly = $true
    $grid.AutoSizeColumnsMode = 'Fill'
    $grid.AllowUserToAddRows = $false

    # Add Filter Logic
    $btnAddFilter.Add_Click({
        $filter = "$($txtProp.Text.Trim()) $($txtOp.Text.Trim()) '$($txtVal.Text.Trim())'"
        if (-not $lstFilters.Items.Contains($filter)) {
            $lstFilters.Items.Add($filter) | Out-Null
        }
    })

    # Clear Filter Logic
    $btnClearFilters.Add_Click({
        $lstFilters.Items.Clear()
        $txtProp.Text = "Name"; $txtOp.Text = "-like"; $txtVal.Text = "*"
        $cbJoinLogic.SelectedIndex = 0
        $txtAdvancedFilter.Clear()
        $txtSearchBase.Clear()
    })

    # Run Query Logic
    $btnRun.Add_Click({
        $grid.DataSource = $null

        $scriptText = $txtScript.Text.Trim()
        if (-not $scriptText) {
            [System.Windows.Forms.MessageBox]::Show("Please enter a PowerShell command to run.")
            return
        }
        
        # Optional: protect against destructive commands
        if ($scriptText -match 'Remove-|Set-|New-|Disable-|Enable-') {
            [System.Windows.Forms.MessageBox]::Show("Destructive commands are not allowed.")
            return
        }
        
        try {
            $results = Invoke-Expression $scriptText
        
            if (-not $results) {
                [System.Windows.Forms.MessageBox]::Show("The script returned no results.")
                return
            }
        
            # Convert results to DataTable
            $dt = New-Object System.Data.DataTable
            $firstRow = $results[0]
            foreach ($prop in $firstRow.PSObject.Properties.Name) {
                $null = $dt.Columns.Add($prop)
            }
        
            foreach ($item in $results) {
                $row = $dt.NewRow()
                foreach ($prop in $item.PSObject.Properties.Name) {
                    $row[$prop] = $item.$prop
                }
                $dt.Rows.Add($row)
            }
        
            $script:QueryDataTable = $dt
            $grid.DataSource = $dt
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Script failed:`n$($_.Exception.Message)")
        }
        
    })

    # Export to Excel
    $btnExport.Add_Click({
        if (-not $script:QueryDataTable -or $script:QueryDataTable.Rows.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("No data to export.")
            return
        }

        $saveFileDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveFileDialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
        $saveFileDialog.FileName = "AD_Query_Results.xlsx"

        if ($saveFileDialog.ShowDialog() -eq "OK") {
            $path = $saveFileDialog.FileName
            $data = foreach ($row in $script:QueryDataTable.Rows) {
                $obj = [ordered]@{}
                foreach ($col in $script:QueryDataTable.Columns) {
                    $obj[$col.ColumnName] = $row[$col]
                }
                [pscustomobject]$obj
            }

            $data | Export-Excel -Path $path `
                -WorksheetName "Results" `
                -AutoSize -AutoFilter `
                -BoldTopRow -FreezeTopRow `
                -TableName "ADQueryExport" `
                -Show
        }
    })
    $form.Controls.AddRange(@(
        $lblObjectType, $cbObjectType,
        $lblProp, $txtProp, $lblOp, $txtOp, $lblVal, $txtVal,
        $btnAddFilter, $btnClearFilters, $lstFilters,
        $lblJoinLogic, $cbJoinLogic,
        $lblProps, $chkProps,
        $lblSearchBase, $txtSearchBase,
        $lblScript, $txtScript,
        $btnRun, $btnExport,
        $grid
    ))

    # Add controls to form


    $form.ShowDialog()
}

#EXECUTION OPERATION
#click event - execute
$btnExecute.Add_Click({
    $selectedAction = $ddlAction.SelectedItem.ToString()

    switch ($selectedAction) {
        "Add user(s) to group(s)" {
            if ($selectedUsers.Count -eq 0 -or $selectedGroups.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Please select at least one user and one group before executing.")
                return
            }

            $log = @()
            $date = Get-Date

            foreach ($group in $selectedGroups) {
                foreach ($user in $selectedUsers) {
                    try {
                        $alreadyInGroup = Get-ADGroupMember -Identity $group | Where-Object { $_.SamAccountName -eq $user }

                        if ($alreadyInGroup) {
                            $log += "SKIPPED: User '$user' is already in group '$group'"
                            continue
                        }

                        # Simulate adding user to group
                        Add-ADGroupMember -Identity $group -Members $user -WhatIf -ErrorAction Stop

                        $logLine = "Date: $date | Action: $selectedAction | Added '$user' to group '$group'"
                        $logLine >> "REDACTED"

                        $log += $logLine
                        Write-Host $logLine
                    } catch {
                        $log += "FAILED to add user '$user' to group '$group': $_"
                    }
                }
            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Results:`n`n" + ($log -join "`r`n"))
        }

    }

    switch ($selectedAction) {
        "Remove user(s) from group(s)" {
            if ($selectedUsers.Count -eq 0 -or $selectedGroups.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Please select at least one user and one group before executing.")
                return
            }

            $log = @()
            $date = Get-Date

            foreach ($group in $selectedGroups) {
                foreach ($user in $selectedUsers) {
                    try {
                        # Check if user is actually a member before removing
                        $isMember = Get-ADGroupMember -Identity $group | Where-Object { $_.SamAccountName -eq $user }

                        if (-not $isMember) {
                            $log += "SKIPPED: User '$user' is not in group '$group'; nothing to remove."
                            continue
                        }

                        # Simulate removal (use -WhatIf to test)
                        Remove-ADGroupMember -Identity $group -Members $user -Confirm:$false -WhatIf -ErrorAction Stop

                        $logLine = "Date: $date | Action: $selectedAction | Removed user '$user' from group '$group'"
                        $logLine >> "REDACTED"
                        $log += $logLine
                        Write-Host $logLine
                    } catch {
                        $log += "FAILED to remove user '$user' from group '$group': $_"
                    }
                }
            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Results:`n`n" + ($log -join "`r`n"))
        }

    }

    switch ($selectedAction) {
        "Put on Leave" {
            $log = @()
            $date = Get-Date
            $onLeaveOU = "REDACTED"

            foreach ($user in $selectedUsers) {
                try {
                    $userObj = Get-ADUser -Identity $user
                    $userDN = $userObj.DistinguishedName

                    # Check if already in On Leave OU
                    if ($userDN.EndsWith($onLeaveOU)) {
                        $log += "SKIPPED: User '$user' is already in the On Leave OU."
                        continue
                    }

                    # Perform simulated move
                    Move-ADObject -Identity $userDN -TargetPath $onLeaveOU -WhatIf -ErrorAction Stop

                    $logLine = "Date: $date | Action: $selectedAction | Moved user '$user' to '$onLeaveOU'"
                    $logLine >> "REDACTED"
                    $log += $logLine
                    Write-Host $logLine

                } catch {
                    $log += "FAILED to move user '$user': $_"
                }
            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Put on Leave Results:`n`n" + ($log -join "`r`n"))
        }

    }

    switch ($selectedAction) {
        "Take off Leave" {

            $log = @()
            $date = Get-Date
            
            #Write-Host "pre foreach loops"
            #Write-Host $selectedOnLeaveUsers
            foreach ($user in $selectedOnLeaveUsers) {
                try {
                    # Get the full DN of the user
                    $userObj = Get-ADUser -Identity $user
                    $userDN = $userObj.DistinguishedName
                    $onLeaveOU = "REDACTED"
                    
                    Write-Host "pre if loops"

                        # Check if the user is currently in the On Leave OU
                    if (-not $userDN.EndsWith($onLeaveOU)) {
                        $log += "SKIPPED: User '$user' is not in the On Leave OU and was not moved."
                        continue
                    }

                    # Check that a site is selected
                    if (-not $selectedSites -or $selectedSites.Count -eq 0) {
                        $log += "SKIPPED: No site selected for user '$user'."
                        continue
                    }

                    # Build new OU path for move
                    $targetOU = "REDACTED"

                    # Perform the move (simulate with -WhatIf)
                    Move-ADObject -Identity $userDN -TargetPath $targetOU -WhatIf -ErrorAction Stop

                    Write-Host "pre log lines"

                    # Log the action
                    $logLine = "Date: $date | Action: $selectedAction | Moved user '$user' to OU '$targetOU'"
                    $logLine >> "gui_logs.txt"
                    $log += $logLine
                    Write-Host $logLine
                } catch {
                    $log += "FAILED to move user '$user': $_"
                }

            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Take off Leave Results:`n`n" + ($log -join "`r`n"))
            
        }
    }

    switch ($selectedAction) {
        "Disable user(s)" {
            $log = @()
            $date = Get-Date
            $disabledOU = "REDACTED"

            foreach ($user in $selectedUsers) {
                try {
                    $userObj = Get-ADUser -Identity $user
                    $userDN = $userObj.DistinguishedName

                    # Check if already in On Leave OU
                    if ($userDN.EndsWith($disabledOU)) {
                        $log += "SKIPPED: User '$user' is already in the Disabled OU."
                        continue
                    }

                    if ($userObj.Enabled) {
                        Disable-ADAccount -Identity $user -WhatIf -ErrorAction Stop
                        $log += "Disabled: User '$user' account has been disabled."
                    } else {
                        $log += "User $user account already disabled"
                    }

                    # Perform simulated move
                    Move-ADObject -Identity $userDN -TargetPath $disabledOU -WhatIf -ErrorAction Stop

                    $logLine = "Date: $date | Action: $selectedAction | Moved user '$user' to '$onLeaveOU'"
                    $logLine >> "gui_logs.txt"
                    $log += $logLine
                    Write-Host $logLine

                } catch {
                    $log += "FAILED to move user '$user': $_"
                }
            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Disable user(s) Results:`n`n" + ($log -join "`r`n"))
        }

    }

    switch ($selectedAction) {
        "Disabled user(s) to a Site" {
            $disabledOU = "REDACTED"
            $log = @()
            $date = Get-Date

            foreach ($user in $selectedDisabledUsers) {
                try {
                    $userObj = Get-ADUser -Identity $user
                    $userDN = $userObj.DistinguishedName

                    # Check if user is currently in the Disabled OU
                    if (-not $userDN.EndsWith($disabledOU)) {
                        $log += "SKIPPED: User '$user' is not in the Disabled OU and was not moved."
                        continue
                    }

                    # Validate site selection
                    if (-not $selectedSites -or $selectedSites.Count -eq 0) {
                        $log += "SKIPPED: No site selected for user '$user'."
                        continue
                    }

                    if ($userObj.Disabled) {
                        Enable-ADAccount -Identity $user -WhatIf -ErrorAction Stop
                        $log += "Enabled: User '$user' account has been enabled."
                    } else {
                        $log += "User $user account already enabled"
                    }

                    # Build new OU path dynamically
                    $targetOU = "REDACTED"

                    # Perform the move (use -WhatIf to simulate)
                    Move-ADObject -Identity $userDN -TargetPath $targetOU -WhatIf -ErrorAction Stop

                    $logLine = "Date: $date | Action: $selectedAction | Moved user '$user' to OU '$targetOU'"
                    $logLine >> "gui_logs.txt"
                    $log += $logLine
                    Write-Host $logLine
                } catch {
                    $log += "FAILED to move user '$user': $_"
                }
            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Move disabled users results:`n`n" + ($log -join "`r`n"))
        }

    }

    switch ($selectedAction) {
        "Add user(s) to Chime" {
            if ($selectedUsers.Count -eq 0 -or $selectedChimeSites.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Please select at least one user and one Chime site before executing.")
                return
            }

            $log = @()
            $date = Get-Date

            foreach ($chimeSiteName in $selectedChimeSites) {
                # Find the corresponding DN for the display name
                $targetOU = ($chimeSites | Where-Object { $_.Name -eq $chimeSiteName }).DistinguishedName

                if (-not $targetOU) {
                    $log += "ERROR: Could not find DistinguishedName for '$chimeSiteName'"
                    continue
                }

                foreach ($user in $selectedUsers) {
                    try {
                        $userObj = Get-ADUser -Identity $user
                        $userDN = $userObj.DistinguishedName

                        if ($userDN -like "*$targetOU") {
                            $log += "SKIPPED: User '$user' is already in Chime OU '$chimeSiteName'"
                            continue
                        }

                        Move-ADObject -Identity $userDN -TargetPath $targetOU -WhatIf -ErrorAction Stop

                        $logLine = "Date: $date | Action: $selectedAction | Moved '$user' to Chime OU '$chimeSiteName'"
                        $logLine >> "gui_logs.txt"
                        $log += $logLine
                        Write-Host $logLine
                    } catch {
                        $log += "FAILED to move user '$user' to '$chimeSiteName': $_"
                    }
                }
            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Results:`n`n" + ($log -join "`r`n"))
        }

        
    }

    switch ($selectedAction) {
        "Remove user(s) from Chime" {
            if ($selectedChimeUsers.Count -eq 0 -or $selectedSites.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Please select at least one user and one group before executing.")
                return
            }

            $log = @()
            $date = Get-Date

            foreach ($site in $selectedSites) {
                # Build the destination OU path (non-Chime target)
                $targetOU = "REDACTED"

                foreach ($user in $selectedChimeUsers) {
                    try {
                        $userObj = Get-ADUser -Identity $user
                        $userDN = $userObj.DistinguishedName

                        # Ensure the user is actually in a Chime OU
                        if ($userDN -notlike "*OU=Chime,*") {
                            $log += "SKIPPED: User '$user' is not in a Chime OU; no move needed."
                            continue
                        }

                        # Move the user out of Chime into target OU
                        Move-ADObject -Identity $userDN -TargetPath $targetOU -WhatIf -ErrorAction Stop

                        $logLine = "Date: $date | Action: $selectedAction | Moved '$user' from Chime to OU '$targetOU'"
                        $logLine >> "gui_logs.txt"
                        $log += $logLine
                        Write-Host $logLine
                    } catch {
                        $log += "FAILED to move user '$user': $_"
                    }
                }
            }

            [System.Windows.Forms.MessageBox]::Show("WhatIf Results:`n`n" + ($log -join "`r`n"))
        }

    }

    switch ($selectedAction) {
        "Get AD group membership" {
            if ($selectedUsers.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Please select at least one user.")
                return
            }
    
            $log = @()
            $date = Get-Date
            foreach ($user in $selectedUsers) {
                try {
                    $userObj = Get-ADUser -Identity $user -Properties MemberOf
                    $groupDNs = $userObj.MemberOf
    
                    if (-not $groupDNs) {
                        $log += "User '$user' is not a member of any groups."
                        continue
                    }
    
                    $groupNames = $groupDNs | ForEach-Object {
                        ($_ -split ',')[0] -replace '^CN='
                    }
                    $logLine = "Date: $date | Action: $selectedAction | Selected users: $($selectedUsers -join ', ') | Selected groups: $($selectedGroups -join ', ')"
                    $logLine >> "gui_logs.txt"
                    $log += "Groups for user '$user':"
                    $log += $groupNames
                    $log += ""  # Blank line between users
                } catch {
                    $log += "FAILED to retrieve groups for user '$user': $_"
                }
            }
    
            # Create a new form
            $resultsForm = New-Object System.Windows.Forms.Form
            $resultsForm.Text = "Group Membership Results"
            $resultsForm.Size = New-Object System.Drawing.Size(800, 600)
            $resultsForm.StartPosition = "CenterScreen"

            # Create a TextBox
            $resultsTextBox = New-Object System.Windows.Forms.TextBox
            $resultsTextBox.Multiline = $true
            $resultsTextBox.ReadOnly = $true
            $resultsTextBox.ScrollBars = "Both"
            $resultsTextBox.WordWrap = $false
            $resultsTextBox.Dock = "Fill"
            $resultsTextBox.Font = New-Object System.Drawing.Font("Consolas", 10)
            $resultsTextBox.Text = ($log -join "`r`n")

            # Create Export to Excel Button
            $btnExport = New-Object System.Windows.Forms.Button
            $btnExport.Text = "Export to Excel"
            $btnExport.Dock = "Bottom"
            $btnExport.Height = 40
            $btnExport.Font = "Verdana,10,style=Bold"
            $btnExport.BackColor = "LightGreen"

            # Click handler
            $btnExport.Add_Click({
                $exportData = @()
                $seenPairs = [System.Collections.Generic.HashSet[string]]::new()

                foreach ($user in $selectedUsers | Sort-Object -Unique) {
                    try {
                        $userObj = Get-ADUser -Identity $user -Properties MemberOf
                        $groupDNs = $userObj.MemberOf

                        if (-not $groupDNs) {
                            $pairKey = "$user|(None)"
                            if (-not $seenPairs.Contains($pairKey)) {
                                $exportData += [pscustomobject]@{ User = $user; Group = "(None)" }
                                $seenPairs.Add($pairKey)
                            }
                            continue
                        }

                        $groupNames = $groupDNs | ForEach-Object {
                            ($_ -split ',')[0] -replace '^CN='
                        }

                        foreach ($group in $groupNames) {
                            $pairKey = "$user|$group"
                            if (-not $seenPairs.Contains($pairKey)) {
                                $exportData += [pscustomobject]@{ User = $user; Group = $group }
                                $seenPairs.Add($pairKey)
                            }
                        }
                    } catch {
                        $exportData += [pscustomobject]@{ User = $user; Group = "ERROR: $_" }
                    }
                }

                $saveFileDialog = New-Object System.Windows.Forms.SaveFileDialog
                $saveFileDialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
                $saveFileDialog.Title = "Save Group Membership Report"
                $saveFileDialog.FileName = "GroupMembership.xlsx"

                if ($saveFileDialog.ShowDialog() -eq "OK") {
                    $filePath = $saveFileDialog.FileName
                    $exportData | Export-Excel -Path $filePath `
                        -AutoSize -BoldTopRow -AutoFilter `
                        -Title "Group Membership" `
                        -WorksheetName "Membership" `
                        -FreezeTopRow -Show
                }
            })

            # Add controls to form
            $resultsForm.Controls.Add($resultsTextBox)
            $resultsForm.Controls.Add($btnExport)

            # Show the form
            $resultsForm.ShowDialog()
        }
    }
})

# ======================Scheduler======================

# ─── SCHEDULER TAB LAYOUT ──────────────────────────────────────────────

# Title Label
$schedLabel = New-Object System.Windows.Forms.Label
$schedLabel.Text = "Scheduled Task Manager"
$schedLabel.Font = New-Object System.Drawing.Font("Segoe UI", 16, [System.Drawing.FontStyle]::Bold)
$schedLabel.Location = New-Object System.Drawing.Point(20, 20)
$schedLabel.AutoSize = $true

# Task Type Dropdown
$lblTaskType = New-Object System.Windows.Forms.Label
$lblTaskType.Text = "Task Type:"
$lblTaskType.Location = '20,70'
$lblTaskType.AutoSize = $true

$ddlTaskType = New-Object System.Windows.Forms.ComboBox
$ddlTaskType.Location = '120,65'
$ddlTaskType.Size = '250,25'
$ddlTaskType.DropDownStyle = 'DropDownList'
$ddlTaskType.Items.AddRange(@("Custom Script"))

# Script Body Label + Box
$lblScriptBody = New-Object System.Windows.Forms.Label
$lblScriptBody.Text = "Script or Arguments:"
$lblScriptBody.Location = '20,110'
$lblScriptBody.AutoSize = $true

$txtScriptBody = New-Object System.Windows.Forms.TextBox
$txtScriptBody.Location = '20,130'
$txtScriptBody.Size = '600,100'
$txtScriptBody.Multiline = $true
$txtScriptBody.ScrollBars = "Both"
$txtScriptBody.Font = "Consolas, 10"

# Frequency Dropdown
$lblFreq = New-Object System.Windows.Forms.Label
$lblFreq.Text = "Frequency:"
$lblFreq.Location = '20,250'
$lblFreq.AutoSize = $true

$ddlFreq = New-Object System.Windows.Forms.ComboBox
$ddlFreq.Location = '120,245'
$ddlFreq.Size = '150,25'
$ddlFreq.DropDownStyle = 'DropDownList'
$ddlFreq.Items.AddRange(@(
    "Daily",
    "Weekly",
    "Biweekly",
    "Monthly",
    "Every X Days",
    "Once"
))

# Label
$lblWeekdays = New-Object System.Windows.Forms.Label
$lblWeekdays.Text = "Days of Week:"
$lblWeekdays.Location = '300,280'
$lblWeekdays.AutoSize = $true
$lblWeekdays.Visible = $false

# Weekday Selector
$chkWeekdays = New-Object System.Windows.Forms.CheckedListBox
$chkWeekdays.Location = '400,275'
$chkWeekdays.Size = '150,100'
$chkWeekdays.CheckOnClick = $true
$chkWeekdays.Items.AddRange(@("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"))
$chkWeekdays.Visible = $false



$lblXDays = New-Object System.Windows.Forms.Label
$lblXDays.Text = "Interval (days):"
$lblXDays.Location = '20,280'
$lblXDays.AutoSize = $true
$lblXDays.Visible = $false

$numXDays = New-Object System.Windows.Forms.NumericUpDown
$numXDays.Location = '120,275'
$numXDays.Size = '100,25'
$numXDays.Minimum = 1
$numXDays.Maximum = 365
$numXDays.Value = 2
$numXDays.Visible = $false

$ddlFreq.Add_SelectedIndexChanged({
    $showX = $ddlFreq.SelectedItem -eq "Every X Days"
    $lblXDays.Visible = $showX
    $numXDays.Visible = $showX

    $showWeekly = ($ddlFreq.SelectedItem -eq "Weekly" -or $ddlFreq.SelectedItem -eq "Biweekly")
    $lblWeekdays.Visible = $showWeekly
    $chkWeekdays.Visible = $showWeekly

    $showMonthly = ($ddlFreq.SelectedItem -eq "Monthly")
    $lblMonthlyDay.Visible = $showMonthly
    $numMonthlyDay.Visible = $showMonthly
})

# Label for Task Name
$lblTaskName = New-Object System.Windows.Forms.Label
$lblTaskName.Text = "Task Name:"
$lblTaskName.Location = '650,70'
$lblTaskName.AutoSize = $true

# TextBox for Task Name
$txtTaskName = New-Object System.Windows.Forms.TextBox
$txtTaskName.Location = '650,90'
$txtTaskName.Size = '400,25'

$tabScheduler.Controls.AddRange(@($lblTaskName, $txtTaskName))

# Start Time Picker
$lblStartTime = New-Object System.Windows.Forms.Label
$lblStartTime.Text = "Start Time:"
$lblStartTime.Location = '300,250'
$lblStartTime.AutoSize = $true

$dtStartTime = New-Object System.Windows.Forms.DateTimePicker
$dtStartTime.Format = [System.Windows.Forms.DateTimePickerFormat]::Time
$dtStartTime.ShowUpDown = $true
$dtStartTime.Location = '390,245'
$dtStartTime.Size = '120,25'

# Create Task Button
$btnCreateTask = New-Object System.Windows.Forms.Button
$btnCreateTask.Text = "Create Scheduled Task"
$btnCreateTask.Font = "Verdana, 10, style=Bold"
$btnCreateTask.BackColor = "LightSkyBlue"
$btnCreateTask.Size = '250,40'
$btnCreateTask.Location = '20,300'
$btnCreateTask.Add_Click({

$frequency = $ddlFreq.SelectedItem.ToString()
$startTime = $dtStartTime.Value
$startDate = $dtStartDate.Value  # <-- assuming you added this new date picker

# Combine start date and time
$startDateTime = (Get-Date -Date $startDate.Date).AddHours($startTime.Hour).AddMinutes($startTime.Minute)

$taskName = "AD_GUI_Task_" + [guid]::NewGuid().ToString().Substring(0, 8)
$scriptPath = $txtScriptPath.Text.Trim()
$psPath = "REDACTED"
$psArgs = "REDACTED"
$action = New-ScheduledTaskAction -Execute $psPath -Argument $psArgs

# Base action
$scriptPath = $txtScriptPath.Text.Trim()
$psPath = "REDACTED"
$psArgs = "REDACTED"
$action = New-ScheduledTaskAction -Execute $psPath -Argument $psArgs

# Determine trigger
switch ($frequency) {
    "Daily" {
        $trigger = New-ScheduledTaskTrigger -Daily -At $startDateTime
    }
    "Weekly" {
        $days = @()
        for ($i = 0; $i -lt $chkWeekdays.Items.Count; $i++) {
            if ($chkWeekdays.GetItemChecked($i)) {
                $days += $chkWeekdays.Items[$i]
            }
        }
        if ($days.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Please select at least one weekday.")
            return
        }
        $trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $days -At $startDateTime
    }
    "Biweekly" {
        $days = @()
        for ($i = 0; $i -lt $chkWeekdays.Items.Count; $i++) {
            if ($chkWeekdays.GetItemChecked($i)) {
                $days += $chkWeekdays.Items[$i]
            }
        }
        if ($days.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Please select at least one weekday.")
            return
        }
        $trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $days -At $startDateTime
        $trigger.Repetition.Interval = [TimeSpan]::FromDays(14)
    }
    "Monthly" {
    $dayOfMonth = [int]$numMonthlyDay.Value
    $trigger = New-ScheduledTaskTrigger -Monthly -DaysOfMonth $dayOfMonth -At $startDateTime
}

    "Every X Days" {
        $interval = $numXDays.Value
        $trigger = New-ScheduledTaskTrigger -Once -At $startDateTime
        $trigger.Repetition.Interval = [TimeSpan]::FromDays($interval)
        $trigger.Repetition.Duration = [TimeSpan]::FromDays(36500)  # approx 100 years
    }
    "Once" {
        $trigger = New-ScheduledTaskTrigger -Once -At $startDateTime
    }
    default {
        [System.Windows.Forms.MessageBox]::Show("Invalid frequency.")
        return
    }
}

# Register the task
$taskName = $txtTaskName.Text.Trim()

if (-not $taskName) {
    [System.Windows.Forms.MessageBox]::Show("Please enter a task name.")
    return
}

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Description "Scheduled by AD GUI" -User "SYSTEM"
[System.Windows.Forms.MessageBox]::Show("Scheduled Task '$taskName' created.")


})

# Label
$lblScriptFile = New-Object System.Windows.Forms.Label
$lblScriptFile.Text = "Script File:"
$lblScriptFile.Location = '650,130'
$lblScriptFile.AutoSize = $true

#Admin Reminder
$lblReminder = New-Object System.Windows.Forms.Label
$lblReminder.Text = "Creating tasks requires running this tool as Administrator."
$lblReminder.ForeColor = "Red"
$lblReminder.Location = '20,750'
$lblReminder.AutoSize = $true
$tabScheduler.Controls.Add($lblReminder)

#Start Day Picker
$lblStartDate = New-Object System.Windows.Forms.Label
$lblStartDate.Text = "Start Date:"
$lblStartDate.Location = '20,210'
$lblStartDate.AutoSize = $true

$dtStartDate = New-Object System.Windows.Forms.DateTimePicker
$dtStartDate.Format = 'Short'
$dtStartDate.Location = '120,205'
$dtStartDate.Size = '120,25'

# Label monthly select
$lblMonthlyDay = New-Object System.Windows.Forms.Label
$lblMonthlyDay.Text = "Day of Month:"
$lblMonthlyDay.Location = '300,310'
$lblMonthlyDay.AutoSize = $true
$lblMonthlyDay.Visible = $false

# Numeric input for day selection
$numMonthlyDay = New-Object System.Windows.Forms.NumericUpDown
$numMonthlyDay.Location = '400,305'
$numMonthlyDay.Size = '60,25'
$numMonthlyDay.Minimum = 1
$numMonthlyDay.Maximum = 31
$numMonthlyDay.Value = 1
$numMonthlyDay.Visible = $false

# TextBox to show selected path
$txtScriptPath = New-Object System.Windows.Forms.TextBox
$txtScriptPath.Location = '650,150'
$txtScriptPath.Size = '400,25'
$txtScriptPath.ReadOnly = $true

# Browse Button
$btnBrowseScript = New-Object System.Windows.Forms.Button
$btnBrowseScript.Text = "Browse..."
$btnBrowseScript.Location = '1060,150'
$btnBrowseScript.Size = '100,25'
$btnBrowseScript.Add_Click({
    $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $openFileDialog.Filter = "PowerShell Scripts (*.ps1)|*.ps1"
    $openFileDialog.Title = "Select a PowerShell Script"

    if ($openFileDialog.ShowDialog() -eq "OK") {
        $txtScriptPath.Text = $openFileDialog.FileName
    }
})

# Task List Grid
$taskGrid = New-Object System.Windows.Forms.DataGridView
$taskGrid.Location = '20,370'
$taskGrid.Size = '1140,400'
$taskGrid.ReadOnly = $true
$taskGrid.AllowUserToAddRows = $false
$taskGrid.AutoSizeColumnsMode = 'Fill'

# Load Sample Data (placeholder)
$taskTable = New-Object System.Data.DataTable
$taskTable.Columns.Add("TaskName") | Out-Null
$taskTable.Columns.Add("Trigger") | Out-Null
$taskTable.Columns.Add("LastRunTime") | Out-Null

function Load-ScheduledTasks {
    $taskTable.Clear()

    $tasks = Get-ScheduledTask | Where-Object {
        $_.TaskName -like "AD_GUI_Task_*"
    }

    foreach ($task in $tasks) {
        try {
            $taskInfo = Get-ScheduledTaskInfo -TaskName $task.TaskName
            $triggers = $task.Triggers

            $nextRun = $taskInfo.NextRunTime
            if ($nextRun -eq $null -or $nextRun -lt (Get-Date)) {
                # Skip tasks that won't run again
                continue
            }

            $triggerSummary = ($triggers | ForEach-Object {
                if ($_.Frequency -eq 'Weekly') {
                    "$($_.Frequency) $($_.DaysOfWeek -join ', ') $($_.StartBoundary.Substring(11,5))"
                } elseif ($_.Frequency -eq 'Daily') {
                    "$($_.Frequency) $($_.StartBoundary.Substring(11,5))"
                } elseif ($_.Frequency -eq 'OneTime') {
                    "Once at $($_.StartBoundary)"
                } elseif ($_.Frequency -eq 'Monthly') {
                    "$($_.Frequency) on day $($_.DaysOfMonth -join ', ') at $($_.StartBoundary.Substring(11,5))"
                } else {
                    "$($_.Frequency) $($_.StartBoundary)"
                }
            }) -join "; "

            $taskTable.Rows.Add($task.TaskName, $triggerSummary, $taskInfo.LastRunTime) | Out-Null
        } catch {
            # Skip tasks with access issues
            continue
        }
    }

    $taskGrid.DataSource = $null
    $taskGrid.DataSource = $taskTable
}

$btnRefreshTasks = New-Object System.Windows.Forms.Button
$btnRefreshTasks.Text = "Refresh Tasks"
$btnRefreshTasks.Location = '1000,20'
$btnRefreshTasks.Size = '120,30'
$btnRefreshTasks.BackColor = "LightYellow"
$btnRefreshTasks.Add_Click({ Load-ScheduledTasks })

$tabScheduler.Controls.Add($btnRefreshTasks)

# Add all to the tabScheduler
$tabScheduler.Controls.AddRange(@(
    $schedLabel, $lblTaskType, $ddlTaskType,
    $lblScriptBody, $txtScriptBody,
    $lblFreq, $ddlFreq,
    $lblXDays, $numXDays,
    $lblWeekdays, $chkWeekdays,
    $lblStartDate, $dtStartDate,
    $lblStartTime, $dtStartTime,
    $btnCreateTask, $lblScriptFile, 
    $txtScriptPath, $btnBrowseScript,
    $taskGrid, $lblMonthlyDay,
    $numMonthlyDay
))

#add lable, close form
# Add top-level controls to the form

$panel.Controls.AddRange(@(
    $btnImportExcel,
    $btnExportMain,
    $btnSelectGroupMembers,
    $ddlLabel,
    $ddlAction,
    $wbLabel,
    $lbl,
    $lbl1,
    $searchBox,
    $searchBox1,
    $searchButton,
    $searchButton1,
    $listBox,
    $groupBox,
    $siteBox,
    $chimeBox,
    $selectedUsersBox,
    $selectedGroupsBox,
    $selectedSitesBox,
    $selectedChimeBox,
    $lbl2,
    $lbl3,
    $note,
    $note2,
    $btnExecute,
    $clearBtn
))

$adGuiForm.Controls.AddRange(@(
    $adGuiLabel,
    $btnReadMe,
    $tabControl,
    $btnCustomQuery
))

Load-ScheduledTasks
$adGuiForm.ShowDialog()
$adGuiForm.Dispose()