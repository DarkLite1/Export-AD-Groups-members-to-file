#Requires -Version 5.1
#Requires -Modules ActiveDirectory, ImportExcel
#Requires -Modules Toolbox.ActiveDirectory, Toolbox.HTML

<#
    .SYNOPSIS
        Create a .JSON file for each AD group in a specific OU that has an
        email address.

    .DESCRIPTION
        Create a .JSON file for each active directory group found within a
        specific organizational unit that has an email address.

        Each .JSON file has the name of a group and contains the group
        properties and group members.

    .PARAMETER ImportFile
        A .json file containing the script arguments.

    .PARAMETER LogFolder
        Location for the log files.
#>

param (
    [Parameter(Mandatory)]
    [String]$importFile,
    [String[]]$ScriptAdmin = @(
        $env:POWERSHELL_SCRIPT_ADMIN,
        $env:POWERSHELL_SCRIPT_ADMIN_BACKUP
    )
)

begin {
    try {
        $ErrorActionPreference = 'Stop'

        Get-ScriptRuntimeHC -Start

        #region Import input file
        $importFileContent = Get-Content $importFile -Raw -EA Stop | ConvertFrom-Json

        if (-not ($MailTo = $importFileContent.MailTo)) {
            throw "Input file '$importFileContent': No 'MailTo' addresses found."
        }

        if (-not ($OUs = $importFileContent.AD.OU)) {
            throw "Input file '$importFileContent': No 'AD.OU' found."
        }

        if (-not ($ScriptName = $importFileContent.ScriptName)) {
            throw "Input file '$importFileContent': No 'ScriptName' found."
        }

        if (-not ($LogFolder = $importFileContent.LogFolder)) {
            throw "Input file '$importFileContent': No 'LogFolder' found."
        }

        if (-not (Test-Path $LogFolder -PathType Container)) {
            throw "Log folder '$LogFolder' not found."
        }
        #endregion

        #region Create log folder with date
        $date = Get-Date

        try {
            $params = @{
                Path        = Join-Path $LogFolder $date.ToString('yyyy-MM-dd HHmmss')
                ItemType    = 'Directory'
                Force       = $true
                ErrorAction = 'Stop'
            }
            $logFolderPath = New-Item @params
        }
        catch {
            throw "Failed creating the log folder '$($params.Path)': $_"
        }
        #endregion
    }
    catch {
        Write-Warning $_
        Send-MailHC -To $ScriptAdmin -Subject 'FAILURE' -Priority 'High' -Message $_ -Header $ScriptName
        exit 1
    }
}

process {
    try {
        $errorList = @()

        foreach ($ou in $OUs) {
            #region Get groups
            try {
                Write-Verbose "Get groups in ou '$ou'"

                $adGroups = Get-ADGroup -SearchBase $ou -Filter * -EA Stop -Properties DisplayName, SamAccountName, Created, Members, Description, CanonicalName, Mail, GroupCategory, GroupScope, info, ManagedBy
            }
            catch {
                throw "Failed to get groups in ou '$ou': $_"
            }
            #endregion

            #region Create log folder for OU
            try {
                $params = @{
                    Path        = Join-Path $logFolderPath $ou
                    ItemType    = 'Directory'
                    Force       = $true
                    ErrorAction = 'Stop'
                }
                Write-Verbose "Create log folder '$($params.Path)'"

                $ouLogFolderPath = New-Item @params
            }
            catch {
                throw "Failed to create log folder for ou '$ou': $_"
            }
            #endregion

            #region Get group members and create group file
            foreach (
                $group in
                $adGroups | Where-Object { $_.Mail }
            ) {
                try {
                    $dataToExport = [ordered]@{
                        adGroupDetails = $group |
                        Select-Object -Property Created, CanonicalName, Name,
                        DisplayName, Description, Mail, info,
                        @{
                            Name       = 'GroupCategory'
                            Expression = { $_.GroupCategory.ToString() }
                        },
                        @{
                            Name       = 'GroupScope'
                            Expression = { $_.GroupScope.ToString() }
                        },
                        @{
                            Name       = 'OU'
                            Expression = { ConvertTo-OuNameHC $_.CanonicalName }
                        },
                        @{
                            Name       = 'ManagedBy'
                            Expression = {
                                if ($_.ManagedBy) { Get-ADDisplayNameHC $_.ManagedBy }
                            }
                        },
                        @{
                            Name       = 'Members'
                            Expression = { $_.Members.Count }
                        }
                        adGroupMembers = [ordered]@{
                            users  = @()
                            groups = @()
                        }
                    }

                    #region Get group members
                    try {
                        Write-Verbose "'$($group.Name)' Get group members"

                        $adGroupMembers = Get-ADGroupMember $group
                        Write-Verbose "'$($group.Name)' Found $($adGroupMembers.Count) group members"

                        $adGroupMembersAllUsers = $null

                        if ($adGroupMembers) {
                            if ($adGroupMembers.objectClass -contains 'group') {
                                $dataToExport.adGroupMembers.groups = $adGroupMembers |
                                Where-Object { $_.objectClass -eq 'group' } |
                                Select-Object -ExpandProperty 'Name' | Sort-Object

                                $adGroupMembersAllUsers = Get-ADGroupMember $group -Recursive
                            }
                            else {
                                $adGroupMembersAllUsers = $adGroupMembers
                            }

                            $dataToExport.adGroupMembers.users = $adGroupMembersAllUsers |
                            Select-Object -ExpandProperty 'Name' | Sort-Object
                        }
                    }
                    catch {
                        throw "Failed to retrieve group members: $_"
                    }
                    #endregion

                    #region Export file
                    try {
                        $logFilePath = Join-Path $ouLogFolderPath "$($group.Name).json"

                        Write-Verbose "'$($group.Name)' Create file '$logFilePath'"

                        $dataToExport |
                        ConvertTo-Json -Depth 7 |
                        Out-File -LiteralPath $logFilePath
                    }
                    catch {
                        throw "Failed to create log file '$logFilePath': $_"
                    }
                    #endregion
                }
                catch {
                    $errorMessage = "Failure for group '$($group.Name)': $_"

                    Write-Warning $errorMessage

                    $errorList += $errorMessage
                }
            }
            #endregion
        }

        $mailParams = @{
            To        = $MailTo
            Bcc       = $ScriptAdmin
            Subject   = "$($adGroups.Count) groups"
            LogFolder = $logParams.LogFolder
            Header    = $ScriptName
            Save      = $LogFile + ' - Mail.html'
        }

        #region Format HTML
        $mailParams.Attachments = $excelParams.Path

        $mailParams.Message = "A total of <b>$(@($adGroups).count) groups</b> have been found. <p><i>* Check the attachment for details </i></p>
            $($OUs | ConvertTo-OuNameHC -OU | Sort-Object | ConvertTo-HtmlListHC -Header 'Organizational units:')"
        #endregion

        Get-ScriptRuntimeHC -Stop
        # Send-MailHC @mailParams
    }
    catch {
        Write-Warning $_
        Send-MailHC -To $ScriptAdmin -Subject 'FAILURE' -Priority 'High' -Message $_ -Header $ScriptName
        exit 1
    }
}