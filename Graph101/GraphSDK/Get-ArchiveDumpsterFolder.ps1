<#
.SYNOPSIS
    Finds the Recoverable Items (dumpster) folder in a user's Online Archive using
    the Microsoft Graph PowerShell SDK and the archive support in the beta Mail API.

.DESCRIPTION
    1. Gets the archive mailbox ID (MBX:{archiveGuid}@{tenantId}) from
       GET /beta/users/{id}/settings/exchange  ->  inPlaceArchiveMailboxId
    2. Passes that ID in place of the user ID on /beta/users/{id}/mailFolders
    3. Gets msgfolderroot (the well-known name that resolves against the archive).
       Its parentFolderId is the archive's non-IPM Root folder.
    4. Lists Root's child folders and picks out the Recoverable Items root
       (wellKnownName archiverecoverableitemsroot, or display name "Recoverable Items").
    5. Lists the dumpster subfolders (Deletions, Purges, Versions, DiscoveryHolds, ...).

    Modules : Microsoft.Graph.Authentication, Microsoft.Graph.Beta.Users, Microsoft.Graph.Beta.Mail
    Perms   : User.Read.All (settings/exchange) + Mail.ReadBasic / Mail.Read
              Delegated only works for the signed-in user's own archive.
              Use app-only to read other users' archives.

.PARAMETER Mailbox
    UPN or object ID of the user whose archive you want.

.PARAMETER ArchiveMailboxId
    Optional. Skip the settings/exchange lookup if you already have the
    MBX:{guid}@{tenantId} value.

.EXAMPLE
    .\Get-ArchiveDumpsterFolder.ps1 -Mailbox glen@48cwny.onmicrosoft.com

.EXAMPLE
    .\Get-ArchiveDumpsterFolder.ps1 -Mailbox user@contoso.com -TenantId <tenantId> -ClientId <appId> -CertificateThumbprint <thumbprint>

.EXAMPLE
    $r = .\Get-ArchiveDumpsterFolder.ps1 -Mailbox user@contoso.com
    Get-MgBetaUserMailFolderMessage -UserId $r.ArchiveMailboxId -MailFolderId $r.Purges.Id -Top 10 -Property id,subject,lastModifiedDateTime
#>
#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Beta.Users, Microsoft.Graph.Beta.Mail
[CmdletBinding(DefaultParameterSetName = 'Delegated')]
param(
    [Parameter(Mandatory, Position = 0)]
    [string]$Mailbox,

    [string]$ArchiveMailboxId,

    [Parameter(ParameterSetName = 'Delegated')]
    [Parameter(ParameterSetName = 'AppOnly', Mandatory)]
    [string]$TenantId,

    [Parameter(ParameterSetName = 'AppOnly', Mandatory)]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'AppOnly', Mandatory)]
    [string]$CertificateThumbprint
)

$ErrorActionPreference = 'Stop'

# Beta SDK models sometimes expose newer properties only through AdditionalProperties,
# so check the typed property first, then the raw camelCase key.
function Get-GraphValue {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    $prop = $Object.PSObject.Properties[$Name]
    if ($prop -and -not [string]::IsNullOrEmpty([string]$prop.Value)) { return $prop.Value }
    $extra = $Object.AdditionalProperties
    if ($extra -and $extra.ContainsKey($Name)) { return $extra[$Name] }
    return $null
}

function Find-Folder {
    param($Folders, [string[]]$WellKnownNames, [string]$DisplayName)
    $match = $Folders | Where-Object { $_.WellKnownName -and ($WellKnownNames -contains $_.WellKnownName) } |
        Select-Object -First 1
    if (-not $match) {
        $match = $Folders | Where-Object { $_.DisplayName -eq $DisplayName } | Select-Object -First 1
    }
    return $match
}

# --- Connect --------------------------------------------------------------------------
$ctx = Get-MgContext
if ($PSCmdlet.ParameterSetName -eq 'AppOnly') {
    Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome
}
elseif (-not $ctx) {
    $connect = @{ Scopes = @('User.Read.All', 'Mail.Read'); NoWelcome = $true }
    if ($TenantId) { $connect.TenantId = $TenantId }
    Connect-MgGraph @connect
}
$ctx = Get-MgContext
if ($ctx.AuthType -eq 'Delegated' -and $ctx.Account -and $ctx.Account -ne $Mailbox) {
    Write-Warning "Delegated access only covers the signed-in user's own archive ($($ctx.Account)). Use app-only auth for $Mailbox."
}

# --- 1. Archive mailbox ID ------------------------------------------------------------
if (-not $ArchiveMailboxId) {
    $exchangeSettings = Get-MgBetaUserSettingExchange -UserId $Mailbox
    $ArchiveMailboxId = Get-GraphValue $exchangeSettings 'inPlaceArchiveMailboxId'
    if (-not $ArchiveMailboxId) {
        throw "settings/exchange returned no inPlaceArchiveMailboxId for $Mailbox. Is an Online Archive enabled?"
    }
}
Write-Verbose "Archive mailbox ID: $ArchiveMailboxId"

$folderProps = 'id', 'displayName', 'wellKnownName', 'parentFolderId', 'childFolderCount', 'totalItemCount'

# --- 2. Archive Root (parent of msgfolderroot) ----------------------------------------
$msgFolderRoot = Get-MgBetaUserMailFolder -UserId $ArchiveMailboxId -MailFolderId 'msgfolderroot' -Property $folderProps
$archiveRootId = $msgFolderRoot.ParentFolderId
if (-not $archiveRootId) { throw "msgfolderroot in the archive returned no parentFolderId." }
Write-Verbose "Archive Top of Information Store: $($msgFolderRoot.Id)"
Write-Verbose "Archive Root: $archiveRootId"

# --- 3. Recoverable Items root under Root ---------------------------------------------
$rootChildren = Get-MgBetaUserMailFolderChildFolder -UserId $ArchiveMailboxId -MailFolderId $archiveRootId -All -Property $folderProps

$dumpster = Find-Folder $rootChildren @('archiverecoverableitemsroot', 'recoverableitemsroot') 'Recoverable Items'
if (-not $dumpster) {
    $rootChildren | Format-Table DisplayName, WellKnownName, ChildFolderCount, TotalItemCount -AutoSize | Out-String | Write-Host
    throw "Recoverable Items root not found under the archive Root folder (children listed above)."
}

# --- 4. Dumpster subfolders -----------------------------------------------------------
$dumpsterChildren = @(Get-MgBetaUserMailFolderChildFolder -UserId $ArchiveMailboxId -MailFolderId $dumpster.Id -All -Property $folderProps)

Write-Host "Archive mailbox        : $ArchiveMailboxId"
Write-Host "Recoverable Items root : $($dumpster.DisplayName) [$($dumpster.WellKnownName)]"
Write-Host "  Id                   : $($dumpster.Id)"
$dumpsterChildren | Sort-Object DisplayName |
    Format-Table DisplayName, WellKnownName, TotalItemCount, ChildFolderCount -AutoSize | Out-String | Write-Host

[pscustomobject]@{
    Mailbox              = $Mailbox
    ArchiveMailboxId     = $ArchiveMailboxId
    ArchiveRootId        = $archiveRootId
    ArchiveMsgFolderRoot = $msgFolderRoot
    RecoverableItemsRoot = $dumpster
    Deletions            = Find-Folder $dumpsterChildren @('archiverecoverableitemsdeletions', 'recoverableitemsdeletions') 'Deletions'
    Purges               = Find-Folder $dumpsterChildren @('archiverecoverableitemspurges', 'recoverableitemspurges') 'Purges'
    Versions             = Find-Folder $dumpsterChildren @('archiverecoverableitemsversions', 'recoverableitemsversions') 'Versions'
    DiscoveryHolds       = Find-Folder $dumpsterChildren @('archiverecoverableitemsdiscoveryholds', 'recoverableitemsdiscoveryholds') 'DiscoveryHolds'
    SubFolders           = $dumpsterChildren
}
