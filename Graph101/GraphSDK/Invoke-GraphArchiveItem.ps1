#Requires -Version 7.2
#Requires -Modules Microsoft.Graph.Authentication

<#
.SYNOPSIS
    Emulates the EWS ArchiveItem operation using Microsoft Graph.

.DESCRIPTION
    Moves items from a user's primary mailbox into their In-Place Archive and recreates the
    source folder path in the archive, as EWS ArchiveItem did. Graph has no server-side
    equivalent, so each item is exported and imported with the mailbox import/export APIs,
    validated in the archive, and only then removed from the source.

    For each item the script:
      1. Looks in the mirrored archive folder for a copy from an earlier run, matched on the
         SourceMailboxItemId property, so a re-run or a retried import doesn't create duplicates.
      2. Stamps the source item with SourceMailboxItemId (its immutable ID). The export stream is
         opaque and mailboxItem has no update method, so the property is written to the source
         just before export and carried into the archive by the full-fidelity stream.
      3. Exports (batched, up to 20 items per request) and imports into the mirrored folder.
      4. Validates the archived copy: it exists, the message class matches, the size is within
         tolerance and SourceMailboxItemId matches the source immutable ID.
      5. Removes the source item (soft delete by default) only after validation passes.

    Items are identified by immutable ID throughout. The script sends Prefer: IdType="ImmutableId"
    on every request (Mail API, import/export and the import POST), enumerates source items with
    the Outlook mail API, and passes the same immutable IDs to exportItems and the source delete.
    Folder IDs aren't covered by immutable IDs, so folders use their standard IDs.

    Reports item counts, item sizes, payload transferred, phase timings, throttling and rates.

.PARAMETER Mailbox
    UPN or object ID of the user whose primary mailbox items are archived.

.PARAMETER ItemId
    Item archive mode: one or more message IDs (immutable IDs preferred) in the primary mailbox.
    Each item goes to the archive folder that mirrors its own source folder.

.PARAMETER SourceFolderPath
    Folder archive mode: path from the top of the mailbox, e.g. 'Inbox\Projects\2023'.
    The first segment can also be a well-known name such as 'inbox' or 'sentitems'.

.PARAMETER SourceFolderId
    Folder archive mode: Graph mail folder ID of the source folder.

.PARAMETER IncludeSubfolders
    Also archive the items in every subfolder of the source folder, each to its own mirrored path.

.PARAMETER ReceivedBefore
    Folder archive mode: only archive items received before this date.

.PARAMETER SourceDisposal
    What happens to the source item after a validated import:
      SoftDelete  (default) Exchange soft delete into Recoverable Items.
      HardDelete  Permanent delete; falls back to SoftDelete when a hold or retention blocks it.
      None        Copy only; the source item is kept, along with its SourceMailboxItemId stamp.

.PARAMETER ExportBatchSize
    Items per exportItems request (1-20).

.PARAMETER SizeTolerancePercent
    Allowed difference between the source and archived item size (minimum allowance 4 KB). The
    stamp and Exchange's own size calculation mean the sizes rarely match exactly.

.PARAMETER SkipDuplicateCheck
    Don't look for existing archived copies before importing.

.PARAMETER MaxRetries
    Retries per request for throttling (429/503), transient server errors and network failures.
    These come on top of the Graph SDK's own retry handler (Get-MgRequestContext), so ThrottleEvents
    counts only the throttling that gets past the SDK's retries.

.PARAMETER StampPropertySetId
    Property set GUID for the SourceMailboxItemId named property.

.PARAMETER ImportExportApiVersion
    Graph version used for /admin/exchange/mailboxes. Archive mailbox support is beta only.

.PARAMETER ResultCsvPath
    Optional path for a per-item results CSV.

.EXAMPLE
    Connect-MgGraph -Scopes Mail.ReadWrite,MailboxFolder.ReadWrite,MailboxItem.ReadWrite,MailboxItem.ImportExport,User.Read.All
    .\Invoke-GraphArchiveItem.ps1 -Mailbox me@contoso.com -SourceFolderPath 'Inbox\Projects' -ReceivedBefore 2024-01-01 -WhatIf

    Shows which archive folders would be created and which items would be archived.

.EXAMPLE
    .\Invoke-GraphArchiveItem.ps1 -Mailbox user@contoso.com -SourceFolderPath Inbox -IncludeSubfolders -ResultCsvPath .\archive.csv -Verbose

.EXAMPLE
    .\Invoke-GraphArchiveItem.ps1 -Mailbox user@contoso.com -ItemId $immutableId1, $immutableId2 -SourceDisposal None

.NOTES
    Requires PowerShell 7.2+ and the Microsoft.Graph.Authentication module (Microsoft Graph PowerShell SDK).

    Permissions
      Delegated (signed-in user's own mailbox only):
          Mail.ReadWrite, MailboxFolder.ReadWrite, MailboxItem.ReadWrite, MailboxItem.ImportExport, User.Read.All
      Application:
          Mail.ReadWrite, MailboxFolder.ReadWrite.All, MailboxItem.ReadWrite.All, MailboxItem.ImportExport.All, User.Read.All
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium', DefaultParameterSetName = 'FolderPath')]
param(
    [Parameter(Mandatory)]
    [string]$Mailbox,

    [Parameter(Mandatory, ParameterSetName = 'Item')]
    [string[]]$ItemId,

    [Parameter(Mandatory, ParameterSetName = 'FolderPath')]
    [string]$SourceFolderPath,

    [Parameter(Mandatory, ParameterSetName = 'FolderId')]
    [string]$SourceFolderId,

    [Parameter(ParameterSetName = 'FolderPath')]
    [Parameter(ParameterSetName = 'FolderId')]
    [switch]$IncludeSubfolders,

    [Parameter(ParameterSetName = 'FolderPath')]
    [Parameter(ParameterSetName = 'FolderId')]
    [datetime]$ReceivedBefore,

    [ValidateSet('SoftDelete', 'HardDelete', 'None')]
    [string]$SourceDisposal = 'SoftDelete',

    [ValidateRange(1, 20)]
    [int]$ExportBatchSize = 20,

    [ValidateRange(0, 100)]
    [double]$SizeTolerancePercent = 5,

    [switch]$SkipDuplicateCheck,

    [ValidateRange(0, 20)]
    [int]$MaxRetries = 8,

    [guid]$StampPropertySetId = '6f1c2a47-8d3e-4b9a-a5c2-3e7d9b1f0c84',

    [ValidateSet('beta', 'v1.0')]
    [string]$ImportExportApiVersion = 'beta',

    [string]$ResultCsvPath
)

$ErrorActionPreference = 'Stop'

#region Constants and run state
$GraphRoot         = 'https://graph.microsoft.com'
$UserSeg           = [uri]::EscapeDataString($Mailbox).Replace('%40', '@')   # keep the UPN readable; Graph accepts a literal @ in the path
$ImmutableHeader   = @{ Prefer = 'IdType="ImmutableId"' }
$StampPropId       = "String {$StampPropertySetId} Name SourceMailboxItemId"
$SizePropId        = 'Integer 0x0E08'   # PidTagMessageSize
$ClassPropId       = 'String 0x001A'    # PidTagMessageClass
$SourceSelect      = 'id,parentFolderId,subject,receivedDateTime'
$SourceExpand      = "singleValueExtendedProperties(`$filter=id eq '$SizePropId' or id eq '$ClassPropId' or id eq '$StampPropId')"
$FolderSelect      = 'id,displayName,parentFolderId,parentMailboxUrl,type'
$ArchiveLabel      = '[Archive]'
$ReceivedBeforeUtc = if ($PSBoundParameters.ContainsKey('ReceivedBefore')) { $ReceivedBefore.ToUniversalTime() } else { $null }

$script:Cmdlet                = $PSCmdlet
$script:DuplicateCheckEnabled = -not $SkipDuplicateCheck
$script:ExpandOnItemGet       = $true

$PrimaryMailboxId = $null
$ArchiveMailboxId = $null
$PrimaryMbxUrl    = $null
$ArchiveMbxUrl    = $null
$PrimaryRootId    = $null

$StatusNameMap = @{
    BadRequest = 400; Unauthorized = 401; Forbidden = 403; NotFound = 404; Conflict = 409
    TooManyRequests = 429; InternalServerError = 500; BadGateway = 502; ServiceUnavailable = 503; GatewayTimeout = 504
}

$Stats = [ordered]@{
    ItemsQueued          = 0
    ItemsArchived        = 0
    ItemsAlreadyArchived = 0
    ItemsFailed          = 0
    SourceDeleted        = 0
    SourceRemoveFailed   = 0
    FoldersCreated       = 0
    ItemBytes            = [long]0   # source item size (PidTagMessageSize) of archived items
    PayloadBytes         = [long]0   # decoded export stream bytes
    WireBytes            = [long]0   # base64 downloaded from export plus uploaded to import
    GraphRequests        = 0
    ImportRequests       = 0
    ThrottleEvents       = 0
    TransientRetries     = 0
    RetryWaitSeconds     = 0.0
}
$PhaseTime = [ordered]@{
    Discover = 0.0; Folders = 0.0; DuplicateCheck = 0.0; Stamp = 0.0
    Export = 0.0; Import = 0.0; Validate = 0.0; Delete = 0.0
}

$Results           = [System.Collections.Generic.List[object]]::new()
$ArchiveChildCache = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
$SourceChainCache  = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
$ImportSessions    = @{}
$RunClock          = [System.Diagnostics.Stopwatch]::StartNew()
$ProcessClock      = [System.Diagnostics.Stopwatch]::new()
#endregion

#region Helpers
function Add-PhaseTime {
    param([string]$Phase, [System.Diagnostics.Stopwatch]$Clock)
    $PhaseTime[$Phase] += $Clock.Elapsed.TotalSeconds
}

function Format-Bytes {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N2} MB' -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return '{0:N1} KB' -f ($Bytes / 1KB) }
    return '{0:N0} B' -f $Bytes
}

function ConvertTo-PathId {
    param([string]$Id)
    [uri]::EscapeDataString($Id)
}

function Join-Query {
    param([string]$Base, [System.Collections.IDictionary]$Query)
    $pairs = foreach ($key in $Query.Keys) { '{0}={1}' -f $key, [uri]::EscapeDataString([string]$Query[$key]) }
    '{0}?{1}' -f $Base, ($pairs -join '&')
}

function Get-FolderMailboxUrl {
    # Folders in an auto-expanding archive can live in an auxiliary mailbox; parentMailboxUrl routes to it.
    param($Folder)
    if ($Folder -and $Folder.parentMailboxUrl) { return ([string]$Folder.parentMailboxUrl).TrimEnd('/') }
    return $ArchiveMbxUrl
}

function Get-ExtendedPropertyValue {
    param($Entity, [ValidateSet('Size', 'Class', 'Stamp')][string]$Kind)
    # Graph normalises property IDs in responses (e.g. 'Integer 0xe08'), so match loosely.
    foreach ($prop in @($Entity.singleValueExtendedProperties)) {
        if ($null -eq $prop) { continue }
        $id = [string]$prop.id
        $hit = if ($Kind -eq 'Size') { $id -match '^Integer\s+0x0*e08$' }
               elseif ($Kind -eq 'Class') { $id -match '^String\s+0x0*1a$' }
               else { ($id -match [regex]::Escape($StampPropertySetId.ToString())) -and ($id -match 'Name\s+SourceMailboxItemId$') }
        if ($hit) { return $prop.value }
    }
    return $null
}
#endregion

#region Throttling and retry
function Test-RetryableStatus {
    param($StatusCode)
    return ($null -ne $StatusCode) -and (@(429, 500, 502, 503, 504) -contains [int]$StatusCode)
}

function Get-RetryDelaySeconds {
    param([int]$Attempt, $RetryAfterSeconds)
    $jitter = Get-Random -Minimum 0.0 -Maximum 1.0
    if ($RetryAfterSeconds -and $RetryAfterSeconds -gt 0) { return [double]$RetryAfterSeconds + $jitter }
    return [math]::Min([math]::Pow(2, $Attempt), 120) + $jitter
}

function Register-Retry {
    param($StatusCode, [double]$DelaySeconds, [string]$What)
    if (@(429, 503) -contains $StatusCode) { $Stats.ThrottleEvents++ } else { $Stats.TransientRetries++ }
    $Stats.RetryWaitSeconds += $DelaySeconds
    $code = if ($null -ne $StatusCode) { "HTTP $StatusCode" } else { 'network error' }
    Write-Verbose ('{0}: {1}, waiting {2:N1}s' -f $What, $code, $DelaySeconds)
}

function Get-HttpErrorInfo {
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)
    $info = [pscustomobject]@{ StatusCode = $null; RetryAfterSeconds = $null; IsNetwork = $false; Detail = $ErrorRecord.Exception.Message }

    $ex = $ErrorRecord.Exception
    while ($null -ne $ex) {
        $respProp = $ex.PSObject.Properties['Response']
        if ($null -eq $info.StatusCode -and $null -ne $respProp -and $null -ne $respProp.Value) {
            $resp = $respProp.Value
            try { $info.StatusCode = [int]$resp.StatusCode } catch { }
            try {
                $ra = $resp.Headers.RetryAfter
                if ($null -ne $ra -and $null -ne $ra.Delta) { $info.RetryAfterSeconds = $ra.Delta.TotalSeconds }
                elseif ($null -ne $ra -and $null -ne $ra.Date) { $info.RetryAfterSeconds = [math]::Max(0, ($ra.Date - [DateTimeOffset]::UtcNow).TotalSeconds) }
            } catch { }
        }
        if ($ex -is [System.Net.Http.HttpRequestException] -or $ex -is [System.TimeoutException] -or
            $ex -is [System.Threading.Tasks.TaskCanceledException] -or $ex -is [System.IO.IOException] -or
            $ex -is [System.Net.Sockets.SocketException]) {
            $info.IsNetwork = $true
        }
        $ex = $ex.InnerException
    }

    if ($null -eq $info.StatusCode) {
        $text = "$($ErrorRecord.Exception.Message) $($ErrorRecord.ErrorDetails.Message)"
        foreach ($name in $StatusNameMap.Keys) {
            if ($text -match "\b$name\b") { $info.StatusCode = $StatusNameMap[$name]; break }
        }
    }

    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        $info.Detail = $ErrorRecord.ErrorDetails.Message
        try {
            $json = $ErrorRecord.ErrorDetails.Message | ConvertFrom-Json -ErrorAction Stop
            if ($json.error) { $info.Detail = '{0}: {1}' -f $json.error.code, $json.error.message }
        } catch { }
    }
    $info
}

function Invoke-Graph {
    param(
        [Parameter(Mandatory)][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        $Body,
        [switch]$AllowNotFound
    )
    # Reads must still run under -WhatIf; writes are gated by ShouldProcess before this is called.
    $WhatIfPreference = $false
    $ConfirmPreference = 'None'
    $request = @{ Method = $Method; Uri = $Uri; Headers = $ImmutableHeader; OutputType = 'PSObject'; ErrorAction = 'Stop' }
    if ($null -ne $Body) {
        $request.Body = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 10 -Compress }
        $request.ContentType = 'application/json'
    }

    $attempt = 0
    while ($true) {
        $attempt++
        $Stats.GraphRequests++
        try {
            return Invoke-MgGraphRequest @request
        }
        catch {
            $err = Get-HttpErrorInfo $_
            if ($AllowNotFound -and $err.StatusCode -eq 404) { return $null }
            $retryable = if ($null -ne $err.StatusCode) { Test-RetryableStatus $err.StatusCode } else { $err.IsNetwork }
            if (-not $retryable -or $attempt -gt $MaxRetries) {
                Write-Debug $_.Exception.ToString()
                $message = if ($null -ne $err.StatusCode) {
                    '{0} {1} failed (HTTP {2}): {3}' -f $Method, $Uri, $err.StatusCode, $err.Detail
                }
                else {
                    '{0} {1} failed before reaching Graph ({2}: {3}). Check the SDK session: run the same call with Invoke-MgGraphRequest -Debug, or Disconnect-MgGraph and connect again.' -f $Method, $Uri, $_.Exception.GetType().Name, $err.Detail
                }
                $failure = [System.Exception]::new($message, $_.Exception)
                $failure.Data['StatusCode'] = $err.StatusCode
                throw $failure
            }
            $delay = Get-RetryDelaySeconds $attempt $err.RetryAfterSeconds
            Register-Retry $err.StatusCode $delay "$Method $Uri"
            Start-Sleep -Milliseconds ([int]($delay * 1000))
        }
    }
}

function Get-GraphCollection {
    # Follows @odata.nextLink and writes every item to the pipeline. Wrap calls in @().
    param([string]$Uri)
    $next = $Uri
    while ($next) {
        $page = Invoke-Graph -Method GET -Uri $next
        foreach ($entry in @($page.value)) { if ($null -ne $entry) { $entry } }
        $next = $page.'@odata.nextLink'
    }
}
#endregion

#region Mailbox and folder discovery
function Get-MailboxIds {
    $response = Invoke-Graph -Method GET -Uri "$GraphRoot/beta/users/$UserSeg/settings/exchange"
    $entries = if ($response.PSObject.Properties['value']) { @($response.value) } else { @($response) }
    $primary = $entries | ForEach-Object { $_.primaryMailboxId } | Where-Object { $_ } | Select-Object -First 1
    $archive = $entries | ForEach-Object { $_.inPlaceArchiveMailboxId } | Where-Object { $_ } | Select-Object -First 1
    if (-not $primary) { throw "No primaryMailboxId returned for $Mailbox." }
    if (-not $archive) { throw "$Mailbox has no In-Place Archive (no inPlaceArchiveMailboxId returned)." }
    [pscustomobject]@{ Primary = [string]$primary; Archive = [string]$archive }
}

function Get-MailboxTopLevel {
    # Finds the IPM root without relying on well-known names (unsupported for archives).
    # Works whether /folders returns only top-level folders or the whole hierarchy: top-level
    # folders are the ones whose parent isn't itself in the list.
    # If the list also holds folders from outside the IPM subtree (search folders, for example), there
    # is more than one candidate parent: the root is the one that parents the default folders, otherwise
    # the one with the most children.
    param([string]$MailboxUrl)
    $all = @(Get-GraphCollection (Join-Query "$MailboxUrl/folders" ([ordered]@{ '$select' = "$FolderSelect,wellKnownName"; '$top' = '250' })))
    $ids = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($folder in $all) { [void]$ids.Add([string]$folder.id) }
    $groups = @($all | Where-Object { -not $ids.Contains([string]$_.parentFolderId) } | Group-Object -Property { [string]$_.parentFolderId } -CaseSensitive)
    $defaultNames = 'inbox', 'sentitems', 'deleteditems', 'drafts', 'archive', 'junkemail', 'outbox', 'conversationhistory'
    $rootGroup = $groups | Where-Object { @($_.Group | Where-Object { $defaultNames -contains [string]$_.wellKnownName }).Count -gt 0 } | Select-Object -First 1
    if (-not $rootGroup) { $rootGroup = $groups | Sort-Object -Property Count -Descending | Select-Object -First 1 }
    [pscustomobject]@{
        RootId   = if ($rootGroup) { [string]$rootGroup.Name } else { $null }
        TopLevel = [System.Collections.Generic.List[object]]::new([object[]]@(if ($rootGroup) { $rootGroup.Group }))
    }
}

function Get-SourceFolderChain {
    # Source folder path from the top of the primary mailbox, as import/export folder objects.
    param([string]$FolderId)
    if ($SourceChainCache.ContainsKey($FolderId)) { return , $SourceChainCache[$FolderId] }
    $chain = [System.Collections.Generic.List[object]]::new()
    $current = $FolderId
    while ($current -and $current -cne $PrimaryRootId) {
        if ($chain.Count -ge 64) { throw "Folder $FolderId isn't under the top of the primary mailbox." }
        $folder = Invoke-Graph -Method GET -Uri (Join-Query "$PrimaryMbxUrl/folders/$(ConvertTo-PathId $current)" ([ordered]@{ '$select' = 'id,displayName,parentFolderId,type' }))
        if ([string]$folder.id -ceq $PrimaryRootId) { break }
        $chain.Insert(0, $folder)
        $current = [string]$folder.parentFolderId
    }
    if ($chain.Count -eq 0) { throw "Folder $FolderId is the mailbox root, so its items can't be archived." }
    $SourceChainCache[$FolderId] = $chain
    return , $chain
}

function Get-ArchiveChildren {
    param([string]$ParentId)
    if (-not $ParentId) { return , $ArchiveChildCache['__root__'] }
    if (-not $ArchiveChildCache.ContainsKey($ParentId)) {
        $uri = Join-Query "$ArchiveMbxUrl/folders/$(ConvertTo-PathId $ParentId)/childFolders" ([ordered]@{ '$select' = $FolderSelect; '$top' = '250' })
        $ArchiveChildCache[$ParentId] = [System.Collections.Generic.List[object]]::new([object[]]@(Get-GraphCollection $uri))
    }
    return , $ArchiveChildCache[$ParentId]
}

function Resolve-ArchiveFolder {
    # Mirrors the source path in the archive, creating missing folders as ArchiveItem did.
    param($Chain)
    $parentId = $null
    $folder = $null
    $path = ''
    foreach ($segment in $Chain) {
        $name = [string]$segment.displayName
        $path = "$path\$name"
        $children = Get-ArchiveChildren $parentId
        $folder = $children | Where-Object { $_.displayName -eq $name } | Select-Object -First 1
        if (-not $folder) {
            if (-not $script:Cmdlet.ShouldProcess("$ArchiveLabel$path", 'Create archive folder')) {
                return [pscustomobject]@{ id = $null; Path = $path; parentMailboxUrl = $null }
            }
            $createUri = if ($parentId) { "$ArchiveMbxUrl/folders/$(ConvertTo-PathId $parentId)/childFolders" } else { "$ArchiveMbxUrl/folders" }
            $folderType = if ($segment.type) { [string]$segment.type } else { 'IPF.Note' }
            try {
                $folder = Invoke-Graph -Method POST -Uri $createUri -Body @{ displayName = $name; type = $folderType }
                $children.Add($folder)
                $Stats.FoldersCreated++
                Write-Verbose "Created archive folder $path"
            }
            catch {
                # It may have been created since the hierarchy was cached; refresh and look again.
                $createError = $_
                if ($parentId) { [void]$ArchiveChildCache.Remove($parentId) }
                else { $ArchiveChildCache['__root__'] = (Get-MailboxTopLevel $ArchiveMbxUrl).TopLevel }
                $children = Get-ArchiveChildren $parentId
                $folder = $children | Where-Object { $_.displayName -eq $name } | Select-Object -First 1
                if (-not $folder) { throw "Couldn't create archive folder '$path': $($createError.Exception.Message)" }
            }
        }
        $parentId = [string]$folder.id
    }
    $folder | Add-Member -NotePropertyName Path -NotePropertyValue $path -Force
    return $folder
}

function Resolve-SourceFolderPath {
    param([string]$Path)
    $segments = @($Path.Trim('\', '/') -split '[\\/]' | Where-Object { $_ })
    if ($segments.Count -eq 0) { throw 'SourceFolderPath is empty.' }
    $current = 'msgfolderroot'
    $folder = $null
    for ($i = 0; $i -lt $segments.Count; $i++) {
        $segment = $segments[$i]
        $uri = Join-Query "$GraphRoot/v1.0/users/$UserSeg/mailFolders/$(ConvertTo-PathId $current)/childFolders" ([ordered]@{ '$select' = 'id,displayName'; '$top' = '250'; includeHiddenFolders = 'true' })
        $folder = @(Get-GraphCollection $uri) | Where-Object { $_.displayName -eq $segment } | Select-Object -First 1
        if (-not $folder -and $i -eq 0) {
            # Allow a well-known name (inbox, sentitems, ...) for the first segment.
            try { $folder = Invoke-Graph -Method GET -Uri "$GraphRoot/v1.0/users/$UserSeg/mailFolders/$(ConvertTo-PathId $segment)?`$select=id,displayName" -AllowNotFound }
            catch { $folder = $null }
        }
        if (-not $folder) { throw "Couldn't find folder '$segment' in '$Path'." }
        $current = [string]$folder.id
    }
    return [string]$folder.id
}

function Get-SubfolderIds {
    param([string]$FolderId)
    $uri = Join-Query "$GraphRoot/v1.0/users/$UserSeg/mailFolders/$(ConvertTo-PathId $FolderId)/childFolders" ([ordered]@{ '$select' = 'id'; '$top' = '250' })
    foreach ($child in @(Get-GraphCollection $uri)) {
        [string]$child.id
        Get-SubfolderIds ([string]$child.id)
    }
}
#endregion

#region Source items
function New-WorkItem {
    param($Message)
    $stamp = Get-ExtendedPropertyValue $Message 'Stamp'
    [pscustomobject]@{
        ImmutableId      = [string]$Message.id
        FolderId         = [string]$Message.parentFolderId
        Subject          = $Message.subject
        Received         = $Message.receivedDateTime
        Size             = [long](Get-ExtendedPropertyValue $Message 'Size')
        MessageClass     = Get-ExtendedPropertyValue $Message 'Class'
        AlreadyStamped   = ($null -ne $stamp -and [string]$stamp -ceq [string]$Message.id)
        SourceFolderIeId = $null
        SourcePath       = $null
        Target           = $null
        ExportData       = $null
        ExportError      = $null
        TargetItemId     = $null
        Validation       = $null
        Result           = $null
    }
}

function Get-SourceItems {
    # Enumerates everything up front: deleting while paging would shift the pages and skip items.
    param([string]$FolderId)
    $query = [ordered]@{ '$select' = $SourceSelect; '$expand' = $SourceExpand; '$top' = '250' }
    if ($ReceivedBeforeUtc) { $query['$filter'] = 'receivedDateTime lt {0}' -f $ReceivedBeforeUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'") }
    $uri = Join-Query "$GraphRoot/v1.0/users/$UserSeg/mailFolders/$(ConvertTo-PathId $FolderId)/messages" $query
    foreach ($message in @(Get-GraphCollection $uri)) { New-WorkItem $message }
}

function Set-SourceStamp {
    param($Item)
    $body = @{ singleValueExtendedProperties = @(@{ id = $StampPropId; value = $Item.ImmutableId }) }
    $null = Invoke-Graph -Method PATCH -Uri "$GraphRoot/v1.0/users/$UserSeg/messages/$(ConvertTo-PathId $Item.ImmutableId)" -Body $body
}
#endregion

#region Export, import, validate, delete
function Export-ItemBatch {
    param([object[]]$Items)
    $response = Invoke-Graph -Method POST -Uri "$PrimaryMbxUrl/exportItems" -Body @{ itemIds = @($Items | ForEach-Object { $_.ImmutableId }) }
    $values = @($response.value)
    $byId = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($entry in $values) {
        if ($entry -and $entry.itemId -and -not $byId.ContainsKey([string]$entry.itemId)) { $byId[[string]$entry.itemId] = $entry }
    }
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $item = $Items[$i]
        $entry = $null
        # Match on ID; fall back to position. Validation catches any mismatch via the stamp.
        if (-not $byId.TryGetValue([string]$item.ImmutableId, [ref]$entry) -and $values.Count -eq $Items.Count) { $entry = $values[$i] }
        if ($entry -and $entry.data) {
            $item.ExportData = [string]$entry.data
            $length = $item.ExportData.Length
            $Stats.PayloadBytes += [long][math]::Floor($length * 3 / 4)
            $Stats.WireBytes += [long]$length * 2
        }
        else {
            $item.ExportError = if ($entry -and $entry.error) { $entry.error | ConvertTo-Json -Compress -Depth 5 } else { 'no matching entry in the export response' }
        }
    }
}

function Get-ImportUrl {
    param([string]$MailboxUrl, [switch]$Renew)
    $session = $ImportSessions[$MailboxUrl]
    if ($Renew -or -not $session -or $session.Expires -lt [DateTimeOffset]::UtcNow.AddMinutes(5)) {
        $response = Invoke-Graph -Method POST -Uri "$MailboxUrl/createImportSession"
        $expires = [DateTimeOffset]::UtcNow.AddMinutes(30)
        try { $expires = [DateTimeOffset]$response.expirationDateTime } catch { }
        $session = [pscustomobject]@{ Url = [string]$response.importUrl; Expires = $expires }
        $ImportSessions[$MailboxUrl] = $session
        Write-Verbose "New import session for $MailboxUrl (expires $($expires.ToString('u')))"
    }
    return $session.Url
}

function Import-ArchiveItem {
    # The importUrl is preauthenticated (no Authorization header), so it's called directly.
    param($Item, $TargetFolder)
    $mailboxUrl = Get-FolderMailboxUrl $TargetFolder
    $body = '{{"FolderId":{0},"Mode":"create","Data":"{1}"}}' -f ([string]$TargetFolder.id | ConvertTo-Json), $Item.ExportData
    $attempt = 0
    $renewals = 0
    $renew = $false
    while ($true) {
        $attempt++
        $Stats.ImportRequests++
        $url = Get-ImportUrl -MailboxUrl $mailboxUrl -Renew:$renew
        $renew = $false
        $status = $null; $content = $null; $retryAfter = $null; $networkError = $null
        try {
            $response = Invoke-WebRequest -Method Post -Uri $url -Body $body -ContentType 'application/json' -Headers $ImmutableHeader -SkipHttpErrorCheck -TimeoutSec 600
            $status = [int]$response.StatusCode
            $content = [string]$response.Content
            if ($response.Headers.ContainsKey('Retry-After')) {
                $seconds = 0.0
                if ([double]::TryParse([string]@($response.Headers['Retry-After'])[0], [ref]$seconds)) { $retryAfter = $seconds }
            }
        }
        catch { $networkError = $_.Exception.Message }

        if ($null -ne $status -and $status -ge 200 -and $status -lt 300) {
            $newId = ($content | ConvertFrom-Json).itemId
            if (-not $newId) { throw "Import returned HTTP $status without an itemId: $content" }
            return [string]$newId
        }
        if ((@(401, 403) -contains $status) -and ($renewals -lt 2)) {
            # Import session token expired or was rejected; get a new session and try again.
            $renewals++
            $renew = $true
            continue
        }
        $retryable = [bool]$networkError -or (Test-RetryableStatus $status)
        if (-not $retryable -or $attempt -gt $MaxRetries) {
            $why = if ($networkError) { $networkError } else { $content }
            throw "Import into $ArchiveLabel$($TargetFolder.Path) failed (HTTP $status): $why"
        }
        if ($networkError -or ($null -ne $status -and $status -ge 500)) {
            # The import may have completed even though the response was lost. Don't import twice.
            $existing = Find-ArchivedCopy $Item $TargetFolder
            if ($existing) { return [string]$existing.id }
        }
        $delay = Get-RetryDelaySeconds $attempt $retryAfter
        Register-Retry $status $delay 'importItem'
        Start-Sleep -Milliseconds ([int]($delay * 1000))
    }
}

function Find-ArchivedCopy {
    param($Item, $TargetFolder)
    if (-not $script:DuplicateCheckEnabled -or -not $TargetFolder.id) { return $null }
    $value = ([string]$Item.ImmutableId).Replace("'", "''")
    $filter = "singleValueExtendedProperties/any(ep: ep/id eq '$StampPropId' and ep/value eq '$value')"
    $uri = Join-Query "$(Get-FolderMailboxUrl $TargetFolder)/folders/$(ConvertTo-PathId $TargetFolder.id)/items" ([ordered]@{ '$filter' = $filter; '$select' = 'id,size,type'; '$top' = '10' })
    try {
        $hit = @(Get-GraphCollection $uri) | Select-Object -First 1
        return $hit
    }
    catch {
        if (@(400, 501) -contains $_.Exception.Data['StatusCode']) {
            $script:DuplicateCheckEnabled = $false
            Write-Warning "Duplicate check turned off: the archive items endpoint didn't accept the extended-property filter. Re-runs can now create duplicates. $($_.Exception.Message)"
            return $null
        }
        throw
    }
}

function Test-ArchivedCopy {
    param($Item, $TargetFolder, [string]$ArchivedItemId)
    $base = "$(Get-FolderMailboxUrl $TargetFolder)/folders/$(ConvertTo-PathId $TargetFolder.id)/items/$(ConvertTo-PathId $ArchivedItemId)"
    $copy = $null
    $attempts = 0
    while (-not $copy -and $attempts -lt 3) {
        $attempts++
        $query = [ordered]@{ '$select' = 'id,size,type' }
        if ($script:ExpandOnItemGet) { $query['$expand'] = "singleValueExtendedProperties(`$filter=id eq '$StampPropId')" }
        try {
            $copy = Invoke-Graph -Method GET -Uri (Join-Query $base $query) -AllowNotFound
        }
        catch {
            if ($script:ExpandOnItemGet -and $_.Exception.Data['StatusCode'] -eq 400) {
                $script:ExpandOnItemGet = $false
                Write-Warning 'The archive item endpoint rejected $expand on extended properties, so validation will skip the SourceMailboxItemId check.'
                $attempts--
                continue
            }
            throw
        }
        if (-not $copy) { Start-Sleep -Seconds 2 }
    }

    if (-not $copy) {
        return [pscustomobject]@{ Valid = $false; Reason = 'imported item not found in the archive folder'; SizeDelta = $null; StampVerified = $null; Copy = $null }
    }

    $problems = [System.Collections.Generic.List[string]]::new()
    if ($Item.MessageClass -and $copy.type -and [string]$copy.type -ne [string]$Item.MessageClass) {
        $problems.Add("message class '$($copy.type)' doesn't match source '$($Item.MessageClass)'")
    }
    $delta = [long]$copy.size - [long]$Item.Size
    $allowed = [math]::Max([double]$Item.Size * $SizeTolerancePercent / 100, 4096)
    if ($Item.Size -gt 0 -and [math]::Abs($delta) -gt $allowed) {
        $problems.Add("size $($copy.size) bytes vs source $($Item.Size) bytes")
    }
    $stampVerified = $null
    if ($script:ExpandOnItemGet) {
        $stamp = Get-ExtendedPropertyValue $copy 'Stamp'
        $stampVerified = ($null -ne $stamp -and [string]$stamp -ceq [string]$Item.ImmutableId)
        if (-not $stampVerified) { $problems.Add('SourceMailboxItemId is missing or different') }
    }
    [pscustomobject]@{ Valid = ($problems.Count -eq 0); Reason = ($problems -join '; '); SizeDelta = $delta; StampVerified = $stampVerified; Copy = $copy }
}

function Remove-SourceItem {
    param($Item)
    if ($SourceDisposal -eq 'None') { return 'Kept (copy mode)' }
    $mode = if ($SourceDisposal -eq 'HardDelete') { 'hardDelete' } else { 'softDelete' }
    $base = "$PrimaryMbxUrl/folders/$(ConvertTo-PathId $Item.SourceFolderIeId)/items/$(ConvertTo-PathId $Item.ImmutableId)"
    try {
        $null = Invoke-Graph -Method DELETE -Uri "$base`?disposalType=$mode"
        return "Deleted ($mode)"
    }
    catch {
        $deleteError = $_
        $code = $deleteError.Exception.Data['StatusCode']
        if ($code -eq 403 -and $mode -eq 'hardDelete') {
            $null = Invoke-Graph -Method DELETE -Uri "$base`?disposalType=softDelete"
            return 'Deleted (softDelete; hardDelete blocked by a hold or retention)'
        }
        if ($code -eq 404) {
            # Only count a 404 as deleted if the item really has gone from the source.
            $still = Invoke-Graph -Method GET -Uri "$GraphRoot/v1.0/users/$UserSeg/messages/$(ConvertTo-PathId $Item.ImmutableId)?`$select=id" -AllowNotFound
            if (-not $still) { return 'Deleted (already gone)' }
        }
        throw $deleteError
    }
}

#endregion

#region Results and progress
function Write-RunProgress {
    $done = $Results.Count
    $total = [math]::Max($Stats.ItemsQueued, $done)
    $seconds = $ProcessClock.Elapsed.TotalSeconds
    $itemRate = if ($seconds -gt 0) { $Stats.ItemsArchived / $seconds } else { 0 }
    $mbPerMin = if ($seconds -gt 0) { ($Stats.ItemBytes / 1MB) / ($seconds / 60) } else { 0 }
    $doneRate = if ($seconds -gt 0) { $done / $seconds } else { 0 }
    $eta = if ($doneRate -gt 0 -and $total -gt $done) { [int](($total - $done) / $doneRate) } else { -1 }
    $percent = if ($total -gt 0) { [math]::Min(100, [int]($done * 100 / $total)) } else { 0 }
    $status = '{0}/{1} | {2:N2} items/s | {3:N2} MB/min | throttled {4}x ({5:N0}s waiting)' -f $done, $total, $itemRate, $mbPerMin, $Stats.ThrottleEvents, $Stats.RetryWaitSeconds
    Write-Progress -Activity "Archiving $Mailbox to its In-Place Archive" -Status $status -PercentComplete $percent -SecondsRemaining $eta
}

function Complete-Item {
    param($Item, [string]$Status, [string]$Detail, [string]$Disposal)
    switch ($Status) {
        'Archived'        { $Stats.ItemsArchived++; $Stats.ItemBytes += [long]$Item.Size }
        'AlreadyArchived' { $Stats.ItemsAlreadyArchived++ }
        'WhatIf'          { }
        default           { $Stats.ItemsFailed++ }
    }
    if ($Disposal -like 'Deleted*') { $Stats.SourceDeleted++ }
    elseif ($Disposal -like 'Not removed*') { $Stats.SourceRemoveFailed++ }

    $validation = $Item.Validation
    $record = [pscustomobject][ordered]@{
        Time              = [DateTime]::UtcNow.ToString('o')
        Status            = $Status
        Subject           = $Item.Subject
        Received          = $Item.Received
        SourcePath        = $Item.SourcePath
        TargetPath        = if ($Item.Target) { $Item.Target.Path } else { $null }
        SizeBytes         = $Item.Size
        ArchivedSizeBytes = if ($validation -and $validation.Copy) { $validation.Copy.size } else { $null }
        StampVerified     = if ($validation) { $validation.StampVerified } else { $null }
        SourceImmutableId = $Item.ImmutableId
        TargetItemId      = $Item.TargetItemId
        SourceDisposal    = $Disposal
        Detail            = $Detail
    }
    $Results.Add($record)
    if ($Item.PSObject.Properties['Result']) { $Item.Result = $record }
    Write-RunProgress
}

function Get-RunSummary {
    $elapsed = $RunClock.Elapsed
    $processSeconds = [math]::Max($ProcessClock.Elapsed.TotalSeconds, 0.001)
    $activeSeconds = [math]::Max($processSeconds - $Stats.RetryWaitSeconds, 0.001)
    $phases = [ordered]@{}
    foreach ($key in $PhaseTime.Keys) { $phases[$key] = [math]::Round($PhaseTime[$key], 1) }
    [pscustomobject][ordered]@{
        Mailbox                     = $Mailbox
        ArchiveMailboxId            = $ArchiveMailboxId
        Mode                        = $script:Cmdlet.ParameterSetName
        SourceDisposal              = $SourceDisposal
        ItemsQueued                 = $Stats.ItemsQueued
        ItemsArchived               = $Stats.ItemsArchived
        ItemsAlreadyArchived        = $Stats.ItemsAlreadyArchived
        ItemsFailed                 = $Stats.ItemsFailed
        SourceItemsRemoved          = $Stats.SourceDeleted
        SourceRemoveFailures        = $Stats.SourceRemoveFailed
        ArchiveFoldersCreated       = $Stats.FoldersCreated
        ArchivedItemSize            = Format-Bytes $Stats.ItemBytes
        ExportPayload               = Format-Bytes $Stats.PayloadBytes
        ApproxNetworkTransfer       = Format-Bytes $Stats.WireBytes
        TotalElapsed                = $elapsed.ToString('hh\:mm\:ss')
        ProcessingSeconds           = [math]::Round($ProcessClock.Elapsed.TotalSeconds, 1)
        ItemsPerSecond              = [math]::Round($Stats.ItemsArchived / $processSeconds, 2)
        ItemsPerHour                = [math]::Round($Stats.ItemsArchived / $processSeconds * 3600, 0)
        ArchivedMBPerMinute         = [math]::Round(($Stats.ItemBytes / 1MB) / ($processSeconds / 60), 2)
        PayloadMBPerSecond          = [math]::Round(($Stats.PayloadBytes / 1MB) / $processSeconds, 2)
        ItemsPerSecondExcludingWait = [math]::Round($Stats.ItemsArchived / $activeSeconds, 2)
        GraphRequests               = $Stats.GraphRequests
        ImportRequests              = $Stats.ImportRequests
        ThrottleEvents              = $Stats.ThrottleEvents
        TransientRetries            = $Stats.TransientRetries
        RetryWaitSeconds            = [math]::Round($Stats.RetryWaitSeconds, 1)
        PhaseSeconds                = [pscustomobject]$phases
        ResultCsv                   = $ResultCsvPath
        Results                     = $Results
    }
}
#endregion

#region Batch pipeline
function Invoke-ArchiveBatch {
    param([object[]]$Batch)
    $toExport = [System.Collections.Generic.List[object]]::new()
    $clock = [System.Diagnostics.Stopwatch]::new()

    foreach ($item in $Batch) {
        if (-not $item.Target -or -not $item.Target.id) {
            Complete-Item $item 'WhatIf' "Archive folder $ArchiveLabel$($item.Target.Path) doesn't exist yet"
            continue
        }
        if (-not $script:Cmdlet.ShouldProcess("'$($item.Subject)' ($($item.ImmutableId))", "Archive to $ArchiveLabel$($item.Target.Path)")) {
            Complete-Item $item 'WhatIf'
            continue
        }

        # A copy from an earlier (interrupted) run: validate it and finish the move.
        $clock.Restart()
        try { $existing = Find-ArchivedCopy $item $item.Target }
        catch { Complete-Item $item 'Failed' "Duplicate check failed: $($_.Exception.Message)"; continue }
        Add-PhaseTime 'DuplicateCheck' $clock
        if ($existing) {
            $item.TargetItemId = [string]$existing.id
            try {
                $clock.Restart()
                $item.Validation = Test-ArchivedCopy $item $item.Target $item.TargetItemId
                Add-PhaseTime 'Validate' $clock
                if ($item.Validation.Copy -and $item.Validation.Copy.id) { $item.TargetItemId = [string]$item.Validation.Copy.id }
                if (-not $item.Validation.Valid) {
                    Complete-Item $item 'ValidationFailed' "Existing archive copy failed validation, source kept: $($item.Validation.Reason)"
                    continue
                }
                $clock.Restart()
                try { $disposal = Remove-SourceItem $item } catch { $disposal = "Not removed: $($_.Exception.Message)" }
                Add-PhaseTime 'Delete' $clock
                Complete-Item $item 'AlreadyArchived' 'Copy from an earlier run found and validated' $disposal
            }
            catch { Complete-Item $item 'Failed' $_.Exception.Message }
            continue
        }

        if (-not $item.AlreadyStamped) {
            try {
                $clock.Restart()
                Set-SourceStamp $item
                Add-PhaseTime 'Stamp' $clock
            }
            catch { Complete-Item $item 'Failed' "Couldn't stamp SourceMailboxItemId: $($_.Exception.Message)"; continue }
        }
        $toExport.Add($item)
    }
    if ($toExport.Count -eq 0) { return }

    $clock.Restart()
    try { Export-ItemBatch $toExport.ToArray() }
    catch {
        foreach ($item in $toExport) { Complete-Item $item 'Failed' "Export failed: $($_.Exception.Message)" }
        return
    }
    finally { Add-PhaseTime 'Export' $clock }

    foreach ($item in $toExport) {
        try {
            if (-not $item.ExportData) { Complete-Item $item 'Failed' "Export returned no data: $($item.ExportError)"; continue }

            $clock.Restart()
            $item.TargetItemId = Import-ArchiveItem $item $item.Target
            Add-PhaseTime 'Import' $clock

            $clock.Restart()
            $item.Validation = Test-ArchivedCopy $item $item.Target $item.TargetItemId
            Add-PhaseTime 'Validate' $clock
            # Record the ID the archive returned with the immutable-ID header.
            if ($item.Validation.Copy -and $item.Validation.Copy.id) { $item.TargetItemId = [string]$item.Validation.Copy.id }
            if (-not $item.Validation.Valid) {
                Complete-Item $item 'ValidationFailed' "Source kept: $($item.Validation.Reason)"
                continue
            }

            $clock.Restart()
            try { $disposal = Remove-SourceItem $item } catch { $disposal = "Not removed: $($_.Exception.Message)" }
            Add-PhaseTime 'Delete' $clock
            Complete-Item $item 'Archived' $null $disposal
        }
        catch { Complete-Item $item 'Failed' $_.Exception.Message }
        finally { $item.ExportData = $null }
    }
}
#endregion

#region Main
if (-not (Get-MgContext)) { throw 'Not connected to Microsoft Graph. Run Connect-MgGraph first (see Get-Help for the scopes).' }

# Don't call Set-MgRequestContext here. It discards the SDK's HTTP client, and once any
# Invoke-MgGraphRequest has used an absolute URI the SDK can no longer rebuild that client
# (its session environment is left without an Azure AD endpoint), so every later call in the
# session fails with "Invalid URI: The format of the URI could not be determined."
# The SDK's own retry handler therefore stays on, and ThrottleEvents only counts throttling that
# got past it. For exact counts, run Set-MgRequestContext -MaxRetry 0 straight after
# Connect-MgGraph, before any other Graph call.

try {
    #region Discovery
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $mailboxIds = Get-MailboxIds
    $PrimaryMailboxId = $mailboxIds.Primary
    $ArchiveMailboxId = $mailboxIds.Archive
    $PrimaryMbxUrl = "$GraphRoot/$ImportExportApiVersion/admin/exchange/mailboxes/$PrimaryMailboxId"
    $ArchiveMbxUrl = "$GraphRoot/$ImportExportApiVersion/admin/exchange/mailboxes/$ArchiveMailboxId"
    Write-Verbose "Primary mailbox $PrimaryMailboxId, archive mailbox $ArchiveMailboxId"

    $PrimaryRootId = (Get-MailboxTopLevel $PrimaryMbxUrl).RootId
    if (-not $PrimaryRootId) { throw "Couldn't find the root folder of the primary mailbox." }
    $ArchiveChildCache['__root__'] = (Get-MailboxTopLevel $ArchiveMbxUrl).TopLevel

    $work = [System.Collections.Generic.List[object]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    if ($PSCmdlet.ParameterSetName -eq 'Item') {
        foreach ($id in $ItemId) {
            $uri = Join-Query "$GraphRoot/v1.0/users/$UserSeg/messages/$(ConvertTo-PathId $id)" ([ordered]@{ '$select' = $SourceSelect; '$expand' = $SourceExpand })
            $message = Invoke-Graph -Method GET -Uri $uri -AllowNotFound
            if (-not $message) {
                Complete-Item ([pscustomobject]@{ ImmutableId = $id }) 'NotFound' 'Item not found in the primary mailbox'
                continue
            }
            if ($seen.Add([string]$message.id)) { $work.Add((New-WorkItem $message)) }
        }
    }
    else {
        $startFolder = if ($PSCmdlet.ParameterSetName -eq 'FolderPath') { Resolve-SourceFolderPath $SourceFolderPath } else { $SourceFolderId }
        $folderIds = @($startFolder)
        if ($IncludeSubfolders) { $folderIds += @(Get-SubfolderIds $startFolder) }
        foreach ($folderId in $folderIds) {
            foreach ($workItem in @(Get-SourceItems $folderId)) {
                if ($seen.Add($workItem.ImmutableId)) { $work.Add($workItem) }
            }
        }
    }
    Add-PhaseTime 'Discover' $clock
    Write-Verbose "$($work.Count) item(s) to archive"
    #endregion

    #region Map each source folder to its archive folder
    $clock.Restart()
    $folderMap = [System.Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
    foreach ($workItem in $work) {
        if ($folderMap.ContainsKey($workItem.FolderId)) { continue }
        try {
            $chain = Get-SourceFolderChain $workItem.FolderId
            $folderMap[$workItem.FolderId] = [pscustomobject]@{
                SourcePath = '\' + (($chain | ForEach-Object { $_.displayName }) -join '\')
                SourceIeId = [string]$chain[$chain.Count - 1].id
                Target     = Resolve-ArchiveFolder $chain
                Error      = $null
            }
        }
        catch {
            $folderMap[$workItem.FolderId] = [pscustomobject]@{ SourcePath = $null; SourceIeId = $null; Target = $null; Error = $_.Exception.Message }
        }
    }
    Add-PhaseTime 'Folders' $clock
    #endregion

    #region Process in export batches
    $Stats.ItemsQueued = $work.Count
    $ProcessClock.Start()
    $batch = [System.Collections.Generic.List[object]]::new()
    foreach ($workItem in $work) {
        $mapping = $folderMap[$workItem.FolderId]
        $workItem.SourcePath = $mapping.SourcePath
        if ($mapping.Error) { Complete-Item $workItem 'Failed' "Couldn't map the folder to the archive: $($mapping.Error)"; continue }
        $workItem.SourceFolderIeId = $mapping.SourceIeId
        $workItem.Target = $mapping.Target

        if ($batch.Count -ge $ExportBatchSize) {
            Invoke-ArchiveBatch $batch.ToArray()
            $batch.Clear()
        }
        $batch.Add($workItem)
    }
    if ($batch.Count -gt 0) { Invoke-ArchiveBatch $batch.ToArray() }
    $ProcessClock.Stop()
    #endregion
}
finally {
    $ProcessClock.Stop()
    Write-Progress -Activity "Archiving $Mailbox to its In-Place Archive" -Completed
    if ($ResultCsvPath -and $Results.Count -gt 0) {
        $Results | Export-Csv -Path $ResultCsvPath -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false
    }
    Get-RunSummary
}
#endregion