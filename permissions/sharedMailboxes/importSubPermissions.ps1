#################################################
# HelloID-Conn-Prov-Target-Microsoft-Exchange-Online-ImportSubPermissions-SharedMailboxes
# Import sub permissions
# PowerShell V2
#################################################

# Configure dynamically based on permission data returned from EXO
$permissionMetadataByType = @{
    FullAccess   = @{ Reference = 'FullAccess'; DisplayName = 'Full Access Mailbox' }
    SendAs       = @{ Reference = 'SendAs'; DisplayName = 'Send As Mailbox' }
    SendOnBehalf = @{ Reference = 'SendOnBehalf'; DisplayName = 'Send On Behalf Mailbox' }
}

# Define source filter for Exchange Online shared mailboxes
# Option 1 (default): use custom attributes
$filterField = 'CustomAttribute2'
$filterValue = 'HelloID Dynamic Shared Mailbox'

# Option 2: use displayName strategy
# $filterField = 'DisplayName'
# $filterValue = 'smb_'

# Enable TLS1.2
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

# PowerShell commands to import
$commands = @(
    "Get-User",
    "Get-EXOMailbox",
    "Get-EXOMailboxPermission",
    "Get-EXORecipientPermission"
)

#region functions
function Resolve-ExchangeOnlineError {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [object]
        $ErrorObject
    )
    process {
        $httpErrorObj = [PSCustomObject]@{
            ScriptLineNumber = $ErrorObject.InvocationInfo.ScriptLineNumber
            Line             = $ErrorObject.InvocationInfo.Line
            ErrorDetails     = $ErrorObject.Exception.Message
            FriendlyMessage  = $ErrorObject.Exception.Message
        }
        if (-not [string]::IsNullOrEmpty($ErrorObject.ErrorDetails.Message)) {
            $httpErrorObj.ErrorDetails = $ErrorObject.ErrorDetails.Message
        }
        elseif ($ErrorObject.Exception.GetType().FullName -eq 'System.Net.WebException') {
            if ($null -ne $ErrorObject.Exception.Response) {
                $streamReaderResponse = [System.IO.StreamReader]::new($ErrorObject.Exception.Response.GetResponseStream()).ReadToEnd()
                if (-not [string]::IsNullOrEmpty($streamReaderResponse)) {
                    $httpErrorObj.ErrorDetails = $streamReaderResponse
                }
            }
        }
        try {
            $errorObjectConverted = $httpErrorObj.ErrorDetails | ConvertFrom-Json -ErrorAction Stop

            if ($null -ne $errorObjectConverted.error_description) {
                $httpErrorObj.FriendlyMessage = $errorObjectConverted.error_description
            }
            elseif ($null -ne $errorObjectConverted.error) {
                if ($null -ne $errorObjectConverted.error.message) {
                    $httpErrorObj.FriendlyMessage = $errorObjectConverted.error.message
                    if ($null -ne $errorObjectConverted.error.code) {
                        $httpErrorObj.FriendlyMessage = $httpErrorObj.FriendlyMessage + " Error code: $($errorObjectConverted.error.code)"
                    }
                }
                else {
                    $httpErrorObj.FriendlyMessage = $errorObjectConverted.error
                }
            }
            else {
                $httpErrorObj.FriendlyMessage = $httpErrorObj.ErrorDetails
            }
        }
        catch {
            $httpErrorObj.FriendlyMessage = $httpErrorObj.ErrorDetails
        }
        Write-Output $httpErrorObj
    }
}

function Get-MSEntraCertificate {
    [CmdletBinding()]
    param()
    try {
        $rawCertificate = [system.convert]::FromBase64String($actionContext.Configuration.AppCertificateBase64String)
        $certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($rawCertificate, $actionContext.Configuration.AppCertificatePassword, [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
        Write-Output $certificate
    }
    catch {
        $PSCmdlet.ThrowTerminatingError($_)
    }
}
#endregion functions

try {
    Write-Information 'Starting Exchange Online permission entitlement import for shared mailboxes (separate entitlements)'

    $actionMessage = 'importing module [ExchangeOnlineManagement]'

    $importModuleSplatParams = @{
        Name        = 'ExchangeOnlineManagement'
        Cmdlet      = $commands
        Verbose     = $false
        ErrorAction = 'Stop'
    }

    $null = Import-Module @importModuleSplatParams

    Write-Information "Imported module [$($importModuleSplatParams.Name)]"

    $actionMessage = 'retrieving certificate'
    $certificate = Get-MSEntraCertificate

    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/connect-exchangeonline?view=exchange-ps
    $actionMessage = 'connecting to Microsoft Exchange Online'

    $createExchangeSessionSplatParams = @{
        Organization          = $actionContext.Configuration.Organization
        AppID                 = $actionContext.Configuration.AppId
        Certificate           = $certificate
        CommandName           = $commands
        ShowBanner            = $false
        ShowProgress          = $false
        TrackPerformance      = $false
        SkipLoadingCmdletHelp = $true
        SkipLoadingFormatData = $true
        ErrorAction           = 'Stop'
    }

    $null = Connect-ExchangeOnline @createExchangeSessionSplatParams

    Write-Information 'Connected to Microsoft Exchange Online'

    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-exomailbox?view=exchange-ps
    $actionMessage = "getting user mailboxes from Microsoft Exchange Online"
    $getUserMailboxesParams = @{
        RecipientTypeDetails = 'UserMailbox'
        ResultSize           = 'Unlimited'
        Properties           = 'GrantSendOnBehalfTo'
        ErrorAction          = 'Stop'
    }

    $userMailboxes = Get-EXOMailbox @getUserMailboxesParams | Select-Object Guid, Name, UserPrincipalName, ExternalDirectoryObjectId, GrantSendOnBehalfTo

    $userMailboxesUpnGrouped = $userMailboxes | Group-Object -Property 'UserPrincipalName' -AsHashTable -AsString
    $userMailboxesGuidGrouped = $userMailboxes | Group-Object -Property 'Guid' -AsHashTable -AsString
    $userMailboxesNameGrouped = $userMailboxes | Group-Object -Property 'Name' -AsHashTable -AsString
    Write-Information "Successfully queried [$($userMailboxes.count)] user mailboxes"

    # Cleanup for memory
    $userMailboxes = $null

    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-exomailbox?view=exchange-ps
    $actionMessage = "getting shared mailboxes from Microsoft Exchange Online"
    $getSharedMailboxesParams = @{
        RecipientTypeDetails = 'SharedMailbox'
        ResultSize           = 'Unlimited'
        # The filter field must be requested (and selected below), otherwise the filter never matches
        Properties           = (@('GrantSendOnBehalfTo', $filterField) | Select-Object -Unique)
        ErrorAction          = 'Stop'
    }

    $sharedMailboxes = Get-EXOMailbox @getSharedMailboxesParams | Select-Object -Property (@('DisplayName', 'Name', 'Guid', 'ExternalDirectoryObjectId', 'UserPrincipalName', 'GrantSendOnBehalfTo', $filterField) | Select-Object -Unique)

    Write-Information "Successfully queried [$($sharedMailboxes.count)] shared mailboxes"
    
    # Filter shared mailboxes with the matching filter criteria
    if ($filterField -eq 'DisplayName') {
        $sharedMailboxes = $sharedMailboxes | Where-Object { $_.DisplayName -like "$filterValue*" }
    }
    else {
        $sharedMailboxes = $sharedMailboxes | Where-Object { $_.$filterField -eq $filterValue }
    }
    
    Write-Information "Successfully queried [$($sharedMailboxes.count)] shared mailboxes matching filter [$filterField = $filterValue]"
  
    # Query all Send As permissions once
    $actionMessage = "getting all recipient permissions from Microsoft Exchange Online"
    $getAllRecipientPermissionsParams = @{
        ResultSize   = 'Unlimited'
        AccessRights = 'SendAs'
        ErrorAction  = 'Stop'
    }
    $allSendAsPermissions = Get-EXORecipientPermission @getAllRecipientPermissionsParams | Where-Object { $_.AccessControlType -eq 'Allow' } | Select-Object Identity, Trustee
    $allSendAsPermissionsGrouped = $allSendAsPermissions | Group-Object -Property 'Identity' -AsHashTable -AsString
    Write-Information "Successfully queried [$($allSendAsPermissions.count)] recipient permissions (SendAs)"
    # Cleanup for memory
    $allSendAsPermissions = $null

    $actionMessage = 'querying mailbox permissions'
    
    foreach ($sharedMailbox in $sharedMailboxes) {
        # Make sure the displayname has a value of max 100 char
        if (-not([string]::IsNullOrEmpty($sharedMailbox.DisplayName))) {
            $displayName = $sharedMailbox.DisplayName.Substring(0, [System.Math]::Min(100, $sharedMailbox.DisplayName.Length))
        }
        else {
            $displayName = $sharedMailbox.Guid
        }

        #region Full Access Permission
        $fullAccessMetadata = $permissionMetadataByType['FullAccess']
        $getFullAccessPermissionsParams = @{
            Identity    = $sharedMailbox.Guid
            ResultSize  = 'Unlimited'
            ErrorAction = 'Stop'
        }
        
        $fullAccessUsers = @()
        $fullAccessPermissions = Get-EXOMailboxPermission @getFullAccessPermissionsParams | 
        Where-Object { $_.AccessRights -eq 'FullAccess' -and $_.Deny -eq $false } |
        Select-Object User
        
        foreach ($record in $fullAccessPermissions) {
            [string]$fullAccessUser = $userMailboxesUpnGrouped[$record.User].Guid
            if ($fullAccessUser) { $fullAccessUsers += $fullAccessUser }
        }
        
        $numberOfFullAccess += $fullAccessUsers.Count

        $permission = @{
            PermissionReference      = @{
                Reference = $fullAccessMetadata.Reference
            }
            DisplayName              = "Permission - $($fullAccessMetadata.DisplayName)"
            SubPermissionReference   = @{
                Id         = $sharedMailbox.ExternalDirectoryObjectId
                Permission = 'FullAccess'
            }
            SubPermissionDisplayName = "$displayName - Full Access"
        }
        
        # The code below splits a list of permission members into batches of 500
        # Each batch is assigned to $permission.AccountReferences and the permission object will be returned to HelloID for each batch
        # Ensure batching is based on the number of account references to prevent exceeding the maximum limit of 500 account references per batch
        $batchSize = 500
        for ($i = 0; $i -lt ($fullAccessUsers | Measure-Object).Count; $i += $batchSize) {
            $permission.AccountReferences = $fullAccessUsers[$i..([Math]::Min($i + $batchSize - 1, $fullAccessUsers.Count - 1))]
            Write-Output $permission
        }
        #endregion Full Access Permission

        #region Send As Permission
        $sendAsMetadata = $permissionMetadataByType['SendAs']
        $sendAsUsers = @()
        $sendAsPermissions = $allSendAsPermissionsGrouped[$sharedMailbox.Name]
        if ($null -ne $sendAsPermissions) {
            foreach ($record in $sendAsPermissions) {
                [string]$sendAsUser = $userMailboxesUpnGrouped[$record.Trustee].Guid
                if ($sendAsUser) { $sendAsUsers += $sendAsUser }
            }
        }
        
        $numberOfSendAs += $sendAsUsers.Count

        $permission = @{
            PermissionReference      = @{
                Reference = $sendAsMetadata.Reference
            }
            DisplayName              = "Permission - $($sendAsMetadata.DisplayName)"
            SubPermissionReference   = @{
                Id         = $sharedMailbox.ExternalDirectoryObjectId
                Permission = 'SendAs'
            }
            SubPermissionDisplayName = "$displayName - Send As"
        }
        
        # The code below splits a list of permission members into batches of 500
        # Each batch is assigned to $permission.AccountReferences and the permission object will be returned to HelloID for each batch
        # Ensure batching is based on the number of account references to prevent exceeding the maximum limit of 500 account references per batch
        $batchSize = 500
        for ($i = 0; $i -lt ($sendAsUsers | Measure-Object).Count; $i += $batchSize) {
            $permission.AccountReferences = $sendAsUsers[$i..([Math]::Min($i + $batchSize - 1, $sendAsUsers.Count - 1))]
            Write-Output $permission
        }
        #endregion Send As Permission

        #region Send On Behalf Permission
        $sendOnBehalfMetadata = $permissionMetadataByType['SendOnBehalf']
        $sendOnBehalfUsers = @()
        if ($null -ne $sharedMailbox.GrantSendOnBehalfTo -and $sharedMailbox.GrantSendOnBehalfTo.Count -gt 0) {
            foreach ($trustee in $sharedMailbox.GrantSendOnBehalfTo) {
                [string]$sendOnBehalfUser = $null
                $trusteeValue = [string]$trustee

                # GrantSendOnBehalfTo can contain different identity formats (UPN, GUID, Name)
                $trusteeMailbox = $userMailboxesUpnGrouped[$trusteeValue]
                if (-not $trusteeMailbox) {
                    $trusteeMailbox = $userMailboxesGuidGrouped[$trusteeValue]
                }
                if (-not $trusteeMailbox) {
                    $trusteeMailbox = $userMailboxesNameGrouped[$trusteeValue]
                }

                if ($trusteeMailbox) {
                    [string]$sendOnBehalfUser = $trusteeMailbox.Guid
                }

                if (-not $sendOnBehalfUser) {
                    $resolvedGuid = Get-EXOMailbox -Identity $trusteeValue -RecipientTypeDetails UserMailbox -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty Guid
                    if ($resolvedGuid) {
                        $sendOnBehalfUser = [string]$resolvedGuid
                    }
                }

                if ($sendOnBehalfUser) { $sendOnBehalfUsers += $sendOnBehalfUser }
            }
        }
        
        $numberOfSendOnBehalf += $sendOnBehalfUsers.Count

        $permission = @{
            PermissionReference      = @{
                Reference = $sendOnBehalfMetadata.Reference
            }
            DisplayName              = "Permission - $($sendOnBehalfMetadata.DisplayName)"
            SubPermissionReference   = @{
                Id         = $sharedMailbox.ExternalDirectoryObjectId
                Permission = 'SendOnBehalf'
            }
            SubPermissionDisplayName = "$displayName - Send On Behalf"
        }
        
        # The code below splits a list of permission members into batches of 500
        # Each batch is assigned to $permission.AccountReferences and the permission object will be returned to HelloID for each batch
        # Ensure batching is based on the number of account references to prevent exceeding the maximum limit of 500 account references per batch
        $batchSize = 500
        for ($i = 0; $i -lt ($sendOnBehalfUsers | Measure-Object).Count; $i += $batchSize) {
            $permission.AccountReferences = $sendOnBehalfUsers[$i..([Math]::Min($i + $batchSize - 1, $sendOnBehalfUsers.Count - 1))]
            Write-Output $permission
        }
        #endregion Send On Behalf Permission
    }

    Write-Information "Target permission import for shared mailboxes completed. Full Access: [$numberOfFullAccess] | Send As: [$numberOfSendAs] | Send on Behalf: [$numberOfSendOnBehalf]"
}
catch {
    $ex = $PSItem
    if ($($ex.Exception.GetType().FullName -eq 'Microsoft.PowerShell.Commands.HttpResponseException') -or
        $($ex.Exception.GetType().FullName -eq 'System.Net.WebException')) {
        $errorObj = Resolve-ExchangeOnlineError -ErrorObject $ex
        $auditMessage = "Error $($actionMessage). Error: $($errorObj.FriendlyMessage)"
        $warningMessage = "Error at Line [$($errorObj.ScriptLineNumber)]: $($errorObj.Line). Error: $($errorObj.ErrorDetails)"
    }
    else {
        $auditMessage = "Error $($actionMessage). Error: $($ex.Exception.Message)"
        $warningMessage = "Error at Line [$($ex.InvocationInfo.ScriptLineNumber)]: $($ex.InvocationInfo.Line). Error: $($ex.Exception.Message)"
    }

    Write-Warning $warningMessage
    Write-Error $auditMessage
}
finally {
    # Docs: https://learn.microsoft.com/en-us/powershell/module/exchange/disconnect-exchangeonline?view=exchange-ps
    $actionMessage = 'disconnecting from Microsoft Exchange Online'

    $deleteExchangeSessionSplatParams = @{
        Confirm     = $false
        ErrorAction = 'Stop'
    }

    $null = Disconnect-ExchangeOnline @deleteExchangeSessionSplatParams

    Write-Information 'Disconnected from Microsoft Exchange Online'
}
