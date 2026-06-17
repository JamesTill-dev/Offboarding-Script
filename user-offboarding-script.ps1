# ================== CONFIGURE THESE VALUES ==================
# Disabled users OU DN (on-prem AD)
$DisabledOU = "OU=Disabled Users,OU=<COMPANY_OU>,DC=<DOMAIN>,DC=local"

# AD groups to KEEP (by Name, not DN)
$KeepGroups = @("Domain Users")

# Azure AD / M365 configuration
$AutoDisabledGroupId   = "<GUID_AUTO_DISABLED_GROUP>"   # Auto_Disabled users per Automatic Azure process
$DisabledUsersGroupId  = "<GUID_DISABLED_USERS_GROUP>"  # Disabled Users per Automatic Azure Process

# M365 group names to KEEP (by displayName)
$M365GroupsToKeep = @("") # Not sure which groups we want to keep here, if any.

# Out-of-office message
$InternalOOF = "This user is no longer with the company. Please contact IT at helpdesk@<COMPANY_DOMAIN>.com for further information."
$ExternalOOF = "Your message is undeliverable to your intended recipient. If you are in need of a new contact for your correspondence, please contact IT at helpdesk@<COMPANY_DOMAIN>.com for further information."

# Ask for the username to disable (SAM & UPN assumed to match 'jsmith'/'jsmith@domain')
$UserSamAccountName = Read-Host -Prompt "Enter the username of the user you are disabling"
$UserPrincipalName  = "$UserSamAccountName@<TENANT>.onmicrosoft.com"  # or your primary SMTP domain
# ===========================================================

# --------- AD SECTION ---------

# Get the user with group membership and description
$adUser = Get-ADUser -Identity $UserSamAccountName -Properties MemberOf,Description -ErrorAction Stop

if (-not $adUser) {
    Write-Host "User $UserSamAccountName not found in AD. Exiting."
    return
}

# Confirmation
Write-Host "You are about to offboard: $($adUser.SamAccountName) ($($adUser.DistinguishedName))"
$confirm = Read-Host -Prompt "Type Y to continue"

if ($confirm -ne "Y") {
    Write-Host "Operation cancelled."
    return
}

try {
    # Remove AD group memberships (except keep list)
    $userGroups = @()
    if ($adUser.MemberOf) {
        $userGroups = $adUser.MemberOf | Get-ADGroup
    }

    $groupsToRemove = $userGroups | Where-Object { $KeepGroups -notcontains $_.Name }

    if ($groupsToRemove) {
        Remove-ADPrincipalGroupMembership -Identity $adUser.DistinguishedName `
            -MemberOf $groupsToRemove.DistinguishedName `
            -Confirm:$false
    }

    # Disable AD account
    Disable-ADAccount -Identity $adUser.DistinguishedName

    # NLE description tag
    $today  = Get-Date -Format "MM-dd-yyyy"
    $nleTag = "NLE: $today"

    $currentDesc = $adUser.Description
    $newDesc = if ([string]::IsNullOrWhiteSpace($currentDesc)) {
        $nleTag
    } else {
        "$currentDesc | $nleTag"
    }

    Set-ADUser -Identity $adUser.DistinguishedName -Description $newDesc

    # Hide from GAL
    Set-ADUser -Identity $adUser.DistinguishedName `
        -Replace @{ msExchHideFromAddressLists = $true } `
        -Clear  showInAddressBook

    # Move to Disabled OU
    Move-ADObject -Identity $adUser.DistinguishedName -TargetPath $DisabledOU

    Write-Host "AD offboarding complete for $UserSamAccountName."
}
catch {
    Write-Host "Error in AD offboarding: $($_.Exception.Message)"
    return
}

# --------- M365 SECTION (Exchange Online + Graph) ---------

# Connect to Microsoft 365 (run under appropriate account)
try {
    Write-Host "Connecting to Microsoft 365..."
    Connect-ExchangeOnline
    Connect-MgGraph -Scopes "User.ReadWrite.All","Group.ReadWrite.All","Directory.ReadWrite.All"
}
catch {
    Write-Host "Error connecting to M365: $($_.Exception.Message)"
    return
}

try {
    # Get the Graph user
    $mgUser = Get-MgUser -UserId $UserPrincipalName -ErrorAction Stop

    # 1) Block sign-in & revoke sessions
    Update-MgUser -UserId $mgUser.Id -AccountEnabled:$false
    Revoke-MgUserSignInSession -UserId $mgUser.Id

    # 2) Remove M365 / Azure AD group memberships (except keep list)
    $memberOf = Get-MgUserMemberOf -UserId $mgUser.Id -All
    $groupsToRemoveM365 = @()

    foreach ($item in $memberOf) {
        if ($item.'@odata.type' -eq "#microsoft.graph.group") {
            $displayName = $item.AdditionalProperties.displayName
            if (-not $M365GroupsToKeep -or $M365GroupsToKeep -notcontains $displayName) {
                $groupsToRemoveM365 += $item
            }
        }
    }

    foreach ($g in $groupsToRemoveM365) {
        Write-Host "Removing from M365 group: $($g.AdditionalProperties.displayName)"
        Remove-MgGroupMemberByRef -GroupId $g.Id -DirectoryObjectId $mgUser.Id -ErrorAction SilentlyContinue
    }

    # 3) Add user to specific Azure AD groups
    if ($AutoDisabledGroupId) {
        New-MgGroupMemberByRef -GroupId $AutoDisabledGroupId -DirectoryObjectId $mgUser.Id
        Write-Host "Added user to 'Auto_Disabled users per Automatic Azure process'."
    }

    if ($DisabledUsersGroupId) {
        New-MgGroupMemberByRef -GroupId $DisabledUsersGroupId -DirectoryObjectId $mgUser.Id
        Write-Host "Added user to 'Disabled Users per Automatic Azure Process'."

        # Note: If Auto_Disabled users automatically adds to Disabled Users group, the line above may be redundant.
    }

    # 4) Set Out of Office / auto-reply on mailbox
    Set-MailboxAutoReplyConfiguration -Identity $UserPrincipalName `
        -AutoReplyState Enabled `
        -InternalMessage $InternalOOF `
        -ExternalMessage $ExternalOOF

    # 5) Convert mailbox to shared mailbox
    Set-Mailbox -Identity $UserPrincipalName -Type Shared

    # 6) Remove all direct licenses
    $licenseDetails = Get-MgUserLicenseDetail -UserId $mgUser.Id
    $skuIds = $licenseDetails.SkuId
    if ($skuIds -and $skuIds.Count -gt 0) {
        Set-MgUserLicense -UserId $mgUser.Id -AddLicenses @() -RemoveLicenses $skuIds
        Write-Host "Removed direct licenses for $UserPrincipalName."
    }
    else {
        Write-Host "No direct licenses found for $UserPrincipalName (might be group-based)."
    }

    Write-Host "M365 offboarding complete for $UserPrincipalName."
}
catch {
    Write-Host "Error in M365 offboarding: $($_.Exception.Message)"
}
finally {
    Disconnect-ExchangeOnline -Confirm:$false
}
