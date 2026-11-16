<#
.SYNOPSIS
    Imports MIME (.eml) files into a mailbox folder as non-draft messages using
    the Microsoft Graph beta mailFolder: importMime action.

.DESCRIPTION
    Each file is read as raw bytes, Base64-encoded and POSTed to
      /beta/{me|users/{id}}/mailFolders/{folderId}/importMime
    with Content-Type: text/plain (no JSON envelope), per the importMime guide.

    Source (pick one):
      -Path          one or more files (wildcards / Get-ChildItem pipeline supported)
      -SourceFolder  a local directory; every file matching -Filter (default *.eml)
                     is imported. Add -Recurse to include subdirectories.

    Destination (pick one):
      -FolderId      a folder id or well-known name (inbox, archive, deleteditems ...)
      -FolderPath    a display-name path from the mailbox root, e.g. "\Inbox\Imports\2026"

    Requires the Microsoft.Graph.Authentication module.

    Permissions:
      Delegated   : Mail-Advanced.ReadWrite (+ Mail.ReadBasic for folder lookups)
      Application : Mail-Advanced.ReadWrite.All (+ Mail.ReadBasic.All)

    NOTE: importMime is a /beta API - subject to change, not supported for production.

.EXAMPLE
    .\Import-MimeToFolder.ps1 -Mailbox gscales@48cwny.onmicrosoft.com -Path C:\Temp\test.eml

.EXAMPLE
    # Every .eml in C:\Exports\EML into \Inbox\Imported
    .\Import-MimeToFolder.ps1 -Mailbox gscales@48cwny.onmicrosoft.com -SourceFolder C:\Exports\EML -FolderPath "\Inbox\Imported"

.EXAMPLE
    # Include subdirectories, verify each item, log results
    .\Import-MimeToFolder.ps1 -Mailbox gscales@48cwny.onmicrosoft.com -SourceFolder C:\Exports\EML -Recurse `
        -FolderPath "\Archive\2025" -Verify | Export-Csv .\import-results.csv -NoTypeInformation

.EXAMPLE
    Get-ChildItem C:\Exports\EML -Filter *.eml |
        .\Import-MimeToFolder.ps1 -Mailbox me -FolderId archive
#>
[CmdletBinding(DefaultParameterSetName = 'File_FolderId')]
param(
    # UPN / user id of the target mailbox, or "me" for the signed-in user (delegated only)
    [Parameter(Mandatory)]
    [string]$Mailbox,

    # One or more .eml files (wildcards supported, accepts Get-ChildItem pipeline input)
    [Parameter(Mandatory, ParameterSetName = 'File_FolderId',   ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Parameter(Mandatory, ParameterSetName = 'File_FolderPath', ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Alias('FullName')]
    [string[]]$Path,

    # Local directory to import every matching file from
    [Parameter(Mandatory, ParameterSetName = 'Dir_FolderId')]
    [Parameter(Mandatory, ParameterSetName = 'Dir_FolderPath')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$SourceFolder,

    # File filter used with -SourceFolder
    [Parameter(ParameterSetName = 'Dir_FolderId')]
    [Parameter(ParameterSetName = 'Dir_FolderPath')]
    [string]$Filter = '*.eml',

    # Include subdirectories of -SourceFolder (all files go to the same mailbox folder)
    [Parameter(ParameterSetName = 'Dir_FolderId')]
    [Parameter(ParameterSetName = 'Dir_FolderPath')]
    [switch]$Recurse,

    # Folder id or well-known folder name
    [Parameter(ParameterSetName = 'File_FolderId')]
    [Parameter(ParameterSetName = 'Dir_FolderId')]
    [string]$FolderId = 'inbox',

    # Display-name path from the top of the information store, e.g. "\Inbox\Imports"
    [Parameter(Mandatory, ParameterSetName = 'File_FolderPath')]
    [Parameter(Mandatory, ParameterSetName = 'Dir_FolderPath')]
    [string]$FolderPath,

    # Only used if there is no existing Connect-MgGraph session
    [string]$TenantId,

    # Read each imported message back and check isDraft / parentFolderId
    [switch]$Verify
)

begin {
    $ErrorActionPreference = 'Stop'

    $graphV1   = 'https://graph.microsoft.com/v1.0'
    $graphBeta = 'https://graph.microsoft.com/beta'
    $userBase  = if ($Mailbox -eq 'me') { 'me' } else { "users/$Mailbox" }

    # ---- Connect (reuse an existing session if there is one) -------------------
    $ctx = Get-MgContext
    if (-not $ctx) {
        $connectParams = @{
            Scopes    = @('Mail-Advanced.ReadWrite', 'Mail.ReadBasic')
            NoWelcome = $true
        }
        if ($TenantId) { $connectParams.TenantId = $TenantId }
        Connect-MgGraph @connectParams
        $ctx = Get-MgContext
    }
    if ($ctx.AuthType -eq 'Delegated' -and $ctx.Scopes -notcontains 'Mail-Advanced.ReadWrite') {
        Write-Warning "Current delegated token does not list Mail-Advanced.ReadWrite - importMime will likely return 403."
    }

    # ---- Folder resolution ------------------------------------------------------
    function Get-GraphMailFolderByPath {
        param(
            [string]$UserBase,
            [string]$FolderPath
        )
        $parts = $FolderPath.Trim('\').Split('\') | Where-Object { $_ }
        if (-not $parts) { throw "FolderPath '$FolderPath' does not contain any folder names." }

        $currentId = 'msgfolderroot'
        $folder    = $null
        foreach ($part in $parts) {
            # OData escaping (' -> '') then URL-encode so names with &, #, + etc. survive
            $filterValue = [uri]::EscapeDataString($part.Replace("'", "''"))
            $uri = "$graphV1/$UserBase/mailFolders/$currentId/childFolders" +
                   "?`$filter=displayName eq '$filterValue'&`$select=id,displayName"
            $result = Invoke-MgGraphRequest -Method GET -Uri $uri
            $folder = @($result.value)[0]
            if (-not $folder) { throw "Folder '$part' not found (path '$FolderPath')." }
            $currentId = $folder.id
        }
        return $folder
    }

    # ---- Import a single file, returns a result object -------------------------
    function Import-MimeFile {
        param([string]$File)

        $result = [ordered]@{
            File      = $File
            Status    = $null
            MessageId = $null
            Subject   = $null
            IsDraft   = $null
            Verified  = $null
            RequestId = $null
            Error     = $null
        }

        try {
            $bytes = [System.IO.File]::ReadAllBytes($File)
            $b64   = [Convert]::ToBase64String($bytes)

            if ($b64.Length -gt 4MB) {
                Write-Warning "$File is $([math]::Round($b64.Length / 1MB, 1)) MB once Base64-encoded and may exceed Graph request size limits."
            }

            $headers = $null
            $response = Invoke-MgGraphRequest -Method POST -Uri $importUri `
                -Body $b64 -ContentType 'text/plain' `
                -ResponseHeadersVariable headers

            if ($headers -and $headers['request-id']) { $result.RequestId = @($headers['request-id'])[0] }
            $result.Status    = 'Imported'
            $result.MessageId = $response.id
            $result.Subject   = $response.subject
            $result.IsDraft   = $response.isDraft

            if ($Verify) {
                $check = Invoke-MgGraphRequest -Method GET `
                    -Uri "$graphBeta/$userBase/messages/$($response.id)?`$select=id,subject,isDraft,parentFolderId"
                $result.IsDraft  = $check.isDraft
                $result.Verified = (-not $check.isDraft) -and ($check.parentFolderId -eq $targetFolder.id)
                if (-not $result.Verified) {
                    Write-Warning "Verification failed for $File (isDraft=$($check.isDraft), parentFolderId=$($check.parentFolderId))"
                }
            }

            Write-Host "Imported: $File -> $($response.subject)"
        }
        catch {
            $result.Status = 'Failed'
            $result.Error  = if ($_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
            Write-Warning "Failed: $File - $($result.Error)"
        }

        [pscustomobject]$result
    }

    if ($PSBoundParameters.ContainsKey('FolderPath')) {
        $targetFolder = Get-GraphMailFolderByPath -UserBase $userBase -FolderPath $FolderPath
    }
    else {
        # Resolve well-known names (inbox etc.) to a real id so -Verify can compare parentFolderId
        $targetFolder = Invoke-MgGraphRequest -Method GET `
            -Uri "$graphV1/$userBase/mailFolders/$FolderId`?`$select=id,displayName"
    }
    Write-Host "Target folder: $($targetFolder.displayName) ($($targetFolder.id))"

    $importUri = "$graphBeta/$userBase/mailFolders/$($targetFolder.id)/importMime"
    $imported  = 0
    $failed    = 0
}

process {
    if ($SourceFolder) {
        # Directory mode - runs once (process executes a single time with no pipeline input)
        $files = @(Get-ChildItem -LiteralPath $SourceFolder -Filter $Filter -File -Recurse:$Recurse |
                   Sort-Object FullName)
        Write-Host "Found $($files.Count) file(s) matching '$Filter' in $SourceFolder$(if ($Recurse) { ' (recursive)' })"

        $i = 0
        foreach ($f in $files) {
            $i++
            Write-Progress -Activity "Importing to '$($targetFolder.displayName)'" `
                -Status "$i of $($files.Count): $($f.Name)" -PercentComplete (($i / $files.Count) * 100)

            $r = Import-MimeFile -File $f.FullName
            if ($r.Status -eq 'Imported') { $imported++ } else { $failed++ }
            $r
        }
        Write-Progress -Activity "Importing to '$($targetFolder.displayName)'" -Completed
    }
    else {
        foreach ($item in $Path) {
            foreach ($file in (Resolve-Path -Path $item).ProviderPath) {
                $r = Import-MimeFile -File $file
                if ($r.Status -eq 'Imported') { $imported++ } else { $failed++ }
                $r
            }
        }
    }
}

end {
    Write-Host "Done. $imported imported, $failed failed into '$($targetFolder.displayName)'."
}