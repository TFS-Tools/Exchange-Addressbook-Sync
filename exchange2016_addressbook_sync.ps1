<#
.SYNOPSIS
    Exchange 2016 Address Book Sync v4 - One-to-many (CodeTwo-style) via Public Folder master + EWS CreateItems.

.DESCRIPTION
    Builds contacts from AD groups into a Public Folder master folder, then distributes to target
    mailboxes via CreateItems (v3 sort order). Supports Incremental and FullRefresh.

    Request math (approximate):
      v3 FullRefresh: ~M * N Create operations (+ photo overhead)
      v4 FullRefresh: ~ceil(N/10) master batches + M * ceil(N/10) mailbox CreateItems batches
      v4 Incremental: only changed/deleted keys on master + affected mailboxes (sync_state.json)

.PARAMETER TestMode
    Use production source AD group; target only REPLACE_TEST_AD_GROUP.

.PARAMETER SyncMode
    Incremental (default) or FullRefresh.

.EXAMPLE
    .\exchange2016_addressbook_sync_v4.ps1 -TestMode
    .\exchange2016_addressbook_sync_v4.ps1 -SyncMode FullRefresh

.NOTES
    Requires: Active Directory module, EWS Managed API (on Exchange server), ApplicationImpersonation
    for the run-as account on all target mailboxes. See README.md.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [switch]$TestMode = $false,

    [Parameter(Mandatory = $false)]
    [ValidateSet('Incremental', 'FullRefresh')]
    [string]$SyncMode = 'Incremental'
)

# =======================================
# CONFIGURATION — edit this block for your organization
# =======================================

# --- Active Directory groups (LDAP distinguished names) ---
$DefaultContactSourceADGroup = "REPLACE_CONTACT_SOURCE_AD_GROUP_DN"
$DefaultMailboxTargetADGroup = "REPLACE_MAILBOX_TARGET_AD_GROUP_DN"
$DefaultTestADGroup          = "REPLACE_TEST_AD_GROUP_DN"

# --- Company / Public Folder master ---
$DefaultCompanySubfolder          = "ExampleCorp"   # display name under PF and in each mailbox Contacts
$DefaultPublicFolderPath          = ""                   # empty = PF root; else e.g. "Firmenadressbuch"
$DefaultPublicFolderMailboxName   = "REPLACE_PUBLIC_FOLDER_MAILBOX_NAME"           # for Get-Mailbox -PublicFolder and Set-Mailbox -DefaultPublicFolderMailbox
$DefaultPublicFolderMailboxSmtp   = ""                   # empty = auto-detect first public folder mailbox

# --- Contact sort order in target folders (Outlook list order) ---
# Display names matching this wildcard are listed first (A-Z), then everyone else by surname A-Z.
# Leave empty ("") to sort all contacts by surname only.
$DefaultContactSortPriorityPrefix = "ExampleCorp*"

# --- Mailbox Contacts root folder names (Outlook DE/EN) ---
$DefaultMailboxContactsFolderNames = @('Kontakte', 'Contacts')

# --- Files and logging ---
$DefaultAreaCodeMappingFile = Join-Path $PSScriptRoot "area_code_mapping.txt"
$DefaultSyncStateFile       = Join-Path $PSScriptRoot "sync_state.json"
$DefaultLogDirectory        = "C:\temp"

# --- Exchange / EWS (on the Exchange server) ---
$DefaultExchangeInstallPath   = "REPLACE_EXCHANGE_INSTALL_PATH"
$DefaultEWSUrl                = "https://127.0.0.1/EWS/Exchange.asmx"
$DefaultExchangeVersion       = "Exchange2016"
$DefaultUseDefaultCredentials = $true
$DefaultEnablePublicFolder    = $true
$DefaultBatchSize             = 10
$DefaultMaxEwsRetries         = 5
$DefaultEwsRetryBaseSeconds   = 5

$Config = @{
    ContactSourceADGroup         = $DefaultContactSourceADGroup
    MailboxTargetADGroup         = $DefaultMailboxTargetADGroup
    TestADGroup                  = $DefaultTestADGroup
    CompanySubfolder             = $DefaultCompanySubfolder
    PublicFolderPath             = $DefaultPublicFolderPath
    PublicFolderMailboxName      = $DefaultPublicFolderMailboxName
    PublicFolderMailboxSmtp      = $DefaultPublicFolderMailboxSmtp
    ContactSortPriorityPrefix    = $DefaultContactSortPriorityPrefix
    MailboxContactsFolderNames   = $DefaultMailboxContactsFolderNames
    AreaCodeMappingFile          = $DefaultAreaCodeMappingFile
    SyncStateFile                = $DefaultSyncStateFile
    LogDirectory                 = $DefaultLogDirectory
    ExchangeInstallPath          = $DefaultExchangeInstallPath
    EWSUrl                       = $DefaultEWSUrl
    ExchangeVersion              = $DefaultExchangeVersion
    UseDefaultCredentials        = $DefaultUseDefaultCredentials
    EnablePublicFolder           = $DefaultEnablePublicFolder
    BatchSize                    = $DefaultBatchSize
    MaxEwsRetries                = $DefaultMaxEwsRetries
    EwsRetryBaseSeconds          = $DefaultEwsRetryBaseSeconds
    TestMode                     = $TestMode.IsPresent
    SyncMode                     = $SyncMode
}

$script:EwsStats = @{
    TotalRequests = 0
    ByOperation   = @{}
}
$script:EwsDllLoaded = $false
$script:LogWriter = $null
$script:UsedPublicFolderEntryIdFallback = $false

# SearchKey extended property (PidTagSearchKey 0x300B0102)
$script:SearchKeyPropertySet = $null

function Write-Log {
    param(
        [string]$Message,
        [string]$Color = "White"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "[$timestamp] $Message"
    Write-Host $logMessage -ForegroundColor $Color
    if ($script:LogWriter) {
        Add-Content -Path $script:LogWriter -Value $logMessage -Encoding UTF8
    }
}

function Add-EwsStat {
    param([string]$Operation)
    $script:EwsStats.TotalRequests++
    if (-not $script:EwsStats.ByOperation.ContainsKey($Operation)) {
        $script:EwsStats.ByOperation[$Operation] = 0
    }
    $script:EwsStats.ByOperation[$Operation]++
}

function Invoke-EwsWithRetry {
    param(
        [string]$OperationName,
        [scriptblock]$Action
    )
    $attempt = 0
    while ($true) {
        try {
            Add-EwsStat -Operation $OperationName
            return & $Action
        }
        catch {
            $attempt++
            $ex = $_.Exception
            $isBusy = $false
            if ($ex -is [Microsoft.Exchange.WebServices.Data.ServiceResponseException]) {
                if ($ex.ErrorCode -eq [Microsoft.Exchange.WebServices.Data.ServiceError]::ErrorServerBusy) {
                    $isBusy = $true
                }
            }
            if ($ex.Message -match 'server busy|throttl|429|503') { $isBusy = $true }

            if ($isBusy -and $attempt -le $Config.MaxEwsRetries) {
                $wait = [math]::Min(300, $Config.EwsRetryBaseSeconds * [math]::Pow(2, $attempt - 1))
                Write-Log "[THROTTLE] $OperationName attempt $attempt - waiting ${wait}s: $($ex.Message)" "Yellow"
                Start-Sleep -Seconds $wait
                continue
            }
            throw
        }
    }
}

function Initialize-Ews {
    if (-not $script:EwsDllLoaded) {
        $ewsPath = Join-Path $Config.ExchangeInstallPath "Bin\Microsoft.Exchange.WebServices.dll"
        if (-not (Test-Path $ewsPath)) { throw "EWS DLL not found: $ewsPath" }
        Add-Type -Path $ewsPath
        $script:EwsDllLoaded = $true
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
        $script:SearchKeyPropertySet = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(
            0x300B,
            [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::Binary
        )
    }
}

function Invoke-EwsConvertIds {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.AlternateIdBase[]]$SourceIds,
        [Microsoft.Exchange.WebServices.Data.IdFormat]$DestinationFormat
    )
    $list = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.AlternateIdBase]'
    foreach ($id in $SourceIds) { [void]$list.Add($id) }
    return $Service.ConvertIds($list, $DestinationFormat)
}

function New-EwsFolderIdFromConvertResponse {
    param(
        $ConvertResponse,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service = $null
    )
    $alt = $ConvertResponse.AlternateId
    try {
        return New-Object Microsoft.Exchange.WebServices.Data.FolderId -ArgumentList @($alt)
    }
    catch {
        if ($alt.UniqueId) {
            return New-Object Microsoft.Exchange.WebServices.Data.FolderId -ArgumentList @($alt.UniqueId)
        }
        throw
    }
}

function New-EwsItemId {
    param(
        [string]$UniqueId,
        [string]$ChangeKey = $null
    )
    Initialize-Ews
    if ([string]::IsNullOrWhiteSpace($UniqueId)) { throw 'UniqueId is required for New-EwsItemId' }

    # Exchange 2016 EWS: ChangeKey is read-only after 1-arg ctor; use 2-arg ctor when available
    if (-not [string]::IsNullOrWhiteSpace($ChangeKey)) {
        try {
            return New-Object Microsoft.Exchange.WebServices.Data.ItemId -ArgumentList @($UniqueId, $ChangeKey)
        }
        catch { }
    }
    return New-Object Microsoft.Exchange.WebServices.Data.ItemId -ArgumentList @($UniqueId)
}

function Get-EwsItemIdBatchList {
    param([array]$ItemIds)
    $list = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]'
    foreach ($raw in @($ItemIds)) {
        if ($raw -is [System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]]) {
            foreach ($inner in $raw) { [void]$list.Add($inner) }
            continue
        }
        if ($raw -is [Microsoft.Exchange.WebServices.Data.ItemId]) {
            [void]$list.Add($raw)
        }
        elseif ($raw -and $raw.UniqueId) {
            [void]$list.Add((New-EwsItemId -UniqueId $raw.UniqueId -ChangeKey $raw.ChangeKey))
        }
    }
    # Comma prevents PowerShell from unwrapping a single-element list to one ItemId
    return ,$list
}

function Invoke-EwsDeleteItems {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [array]$ItemIds
    )
    $itemIdList = Get-EwsItemIdBatchList -ItemIds $ItemIds
    if ($null -eq $itemIdList -or $itemIdList.Count -eq 0) { return }

    if ($itemIdList -is [Microsoft.Exchange.WebServices.Data.ItemId]) {
        $idArray = @($itemIdList)
    }
    else {
        $idArray = [Microsoft.Exchange.WebServices.Data.ItemId[]]$itemIdList.ToArray()
    }
    $hardDelete = [Microsoft.Exchange.WebServices.Data.DeleteMode]::HardDelete
    $allOccurrences = [Microsoft.Exchange.WebServices.Data.AffectedTaskOccurrence]::AllOccurrences

    # Exchange 2016 EWS + PowerShell: use ItemId[] and $null for nullable args (MS contact batch sample)
    try {
        [void]$Service.DeleteItems($idArray, $hardDelete, $null, $allOccurrences)
        return
    }
    catch { }

    try {
        [void]$Service.DeleteItems($idArray, $hardDelete)
        return
    }
    catch { }

    foreach ($id in $idArray) {
        $item = [Microsoft.Exchange.WebServices.Data.Item]::Bind($Service, $id)
        $item.Delete($hardDelete)
    }
}

function New-ExchangeService {
    param(
        [string]$ImpersonateSmtp = $null,
        [switch]$ForPublicFolder
    )
    Initialize-Ews
    $exchangeVersion = [Microsoft.Exchange.WebServices.Data.ExchangeVersion]::$($Config.ExchangeVersion)
    $service = New-Object Microsoft.Exchange.WebServices.Data.ExchangeService($exchangeVersion)
    $service.UseDefaultCredentials = $Config.UseDefaultCredentials
    $service.Url = $Config.EWSUrl

    if ($ImpersonateSmtp) {
        $service.ImpersonatedUserId = New-Object Microsoft.Exchange.WebServices.Data.ImpersonatedUserId(
            [Microsoft.Exchange.WebServices.Data.ConnectingIdType]::SmtpAddress,
            $ImpersonateSmtp
        )
    }

    if ($ForPublicFolder) {
        $pfMailbox = Resolve-PublicFolderMailboxSmtp
        if ($pfMailbox) {
            $service.HttpHeaders.Remove("X-AnchorMailbox") | Out-Null
            $service.HttpHeaders.Remove("X-PublicFolderMailbox") | Out-Null
            $null = $service.HttpHeaders.Add("X-AnchorMailbox", $pfMailbox)
            $null = $service.HttpHeaders.Add("X-PublicFolderMailbox", $pfMailbox)
        }
    }

    return $service
}

function Ensure-ExchangeManagementShell {
    if (Get-PSSnapin -Name Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction SilentlyContinue) { return }
    Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop
}

function Get-PublicFolderMasterPath {
    if ([string]::IsNullOrWhiteSpace($Config.PublicFolderPath)) {
        return "\$($Config.CompanySubfolder)"
    }
    return "\$($Config.PublicFolderPath)\$($Config.CompanySubfolder)"
}

function Get-PublicFolderParentPath {
    if ([string]::IsNullOrWhiteSpace($Config.PublicFolderPath)) { return "\" }
    return "\$($Config.PublicFolderPath)"
}

function Test-EwsErrorIsPublicFolderUnavailable {
    param([string]$Message)
    return ($Message -match 'keine Server|no public folder|PublicFolder|ErrorNoPublicFolder')
}

function Test-EwsErrorIsDuplicateFolder {
    param([string]$Message)
    return ($Message -match 'bereits vorhanden|already exists|folder with the specified name|Ordner.*angegebenen Namen')
}

function Get-DeepExceptionMessage {
    param($Exception)
    $messages = @()
    $ex = $Exception
    while ($ex) {
        if ($ex.Message) { $messages += $ex.Message }
        $ex = $ex.InnerException
    }
    return ($messages -join ' ')
}

function Find-PublicFolderSubfolderByDisplayName {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        $ParentFolder,
        [string]$DisplayName
    )
    $view = New-Object Microsoft.Exchange.WebServices.Data.FolderView(200)
    $view.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Shallow

    # Try 1: Service.FindFolders with IsEqualTo filter (same filter v3 used successfully)
    try {
        $filter = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
            [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName, $DisplayName)
        $results = Invoke-EwsWithRetry -OperationName 'FindFoldersFilter' -Action {
            $Service.FindFolders($ParentFolder.Id, $filter, $view)
        }
        if ($results.Folders.Count -gt 0) {
            Write-Log "[PF] Found subfolder via filter (Service.FindFolders): $DisplayName" "Gray"
            return Invoke-EwsWithRetry -OperationName 'BindMasterSubfolder' -Action {
                [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $results.Folders[0].Id)
            }
        }
    }
    catch {
        Write-Log "[PF] FindFolders(filter+service) failed: $($_.Exception.Message)" "Yellow"
    }

    # Try 2: Folder.FindFolders with filter (like v3)
    try {
        $filter2 = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
            [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName, $DisplayName)
        $results2 = Invoke-EwsWithRetry -OperationName 'FindFoldersFilterFolder' -Action {
            $ParentFolder.FindFolders($filter2, $view)
        }
        if ($results2.Folders.Count -gt 0) {
            Write-Log "[PF] Found subfolder via filter (Folder.FindFolders): $DisplayName" "Gray"
            return Invoke-EwsWithRetry -OperationName 'BindMasterSubfolderF' -Action {
                [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $results2.Folders[0].Id)
            }
        }
    }
    catch {
        Write-Log "[PF] FindFolders(filter+folder) failed: $($_.Exception.Message)" "Yellow"
    }

    # Try 3: unfiltered Service enumerate
    try {
        $results3 = Invoke-EwsWithRetry -OperationName 'FindFoldersUnfilt' -Action {
            $Service.FindFolders($ParentFolder.Id, $view)
        }
        Write-Log "[PF] Unfiltered Service.FindFolders returned $($results3.Folders.Count) folder(s)" "Gray"
        foreach ($f in $results3.Folders) {
            if ($f.DisplayName -eq $DisplayName) {
                return Invoke-EwsWithRetry -OperationName 'BindMasterSubfolderU' -Action {
                    [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $f.Id)
                }
            }
        }
    }
    catch {
        Write-Log "[PF] FindFolders(unfiltered) failed: $($_.Exception.Message)" "Yellow"
    }

    return $null
}

function Resolve-ExistingMasterFolderViaCmdlet {
    param([Microsoft.Exchange.WebServices.Data.ExchangeService]$Service)
    try {
        Ensure-ExchangeManagementShell
        $path = Get-PublicFolderMasterPath
        $null = Get-PublicFolder $path -ErrorAction Stop
        Write-Log "[PF] Resolving existing folder via Get-PublicFolder: $path" "Gray"
        return Bind-PublicFolderByEntryId -Service $Service -PublicFolderPath $path
    }
    catch {
        $err = Get-DeepExceptionMessage -Exception $_.Exception
        Write-Log "[PF] EntryId resolve failed: $err" "Yellow"
        return $null
    }
}

function Convert-MapiPublicFolderIdToEwsFolderId {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$MapiEntryId,
        [string]$PublicFolderMailboxSmtp
    )
    # Get-PublicFolder EntryId is MAPI/Hex, not a raw EWS FolderId (runtime: "Id is malformed")
    # MapiEntryId does not exist in this Exchange 2016 EWS DLL (runtime confirmed); only HexEntryId/EntryId
    $formats = @(
        [Microsoft.Exchange.WebServices.Data.IdFormat]::HexEntryId,
        [Microsoft.Exchange.WebServices.Data.IdFormat]::EntryId
    )
    $lastError = $null

    # Use parameterless constructor + property assignment to avoid overload resolution issues
    # with older Exchange 2016 EWS DLL builds (confirmed: multi-arg constructors missing at runtime)
    foreach ($fmt in $formats) {
        try {
            $altPf = New-Object Microsoft.Exchange.WebServices.Data.AlternatePublicFolderId
            $altPf.Format = $fmt
            $altPf.FolderId = $MapiEntryId
            $src = [Microsoft.Exchange.WebServices.Data.AlternateIdBase[]]@($altPf)
            $responses = Invoke-EwsWithRetry -OperationName 'ConvertIdsPF' -Action {
                Invoke-EwsConvertIds -Service $Service -SourceIds $src -DestinationFormat ([Microsoft.Exchange.WebServices.Data.IdFormat]::EwsId)
            }
            if ($responses[0].ErrorCode -eq [Microsoft.Exchange.WebServices.Data.ServiceError]::NoError) {
                return New-EwsFolderIdFromConvertResponse -ConvertResponse $responses[0]
            }
            $lastError = $responses[0].ErrorMessage
        }
        catch { $lastError = Get-DeepExceptionMessage -Exception $_.Exception }
    }

    if ($PublicFolderMailboxSmtp) {
        foreach ($fmt in $formats) {
            try {
                $altId = New-Object Microsoft.Exchange.WebServices.Data.AlternateId
                $altId.Format = $fmt
                $altId.UniqueId = $MapiEntryId
                $altId.Mailbox = [string]$PublicFolderMailboxSmtp
                $src = [Microsoft.Exchange.WebServices.Data.AlternateIdBase[]]@($altId)
                $responses = Invoke-EwsWithRetry -OperationName 'ConvertIdsAlt' -Action {
                    Invoke-EwsConvertIds -Service $Service -SourceIds $src -DestinationFormat ([Microsoft.Exchange.WebServices.Data.IdFormat]::EwsId)
                }
                if ($responses[0].ErrorCode -eq [Microsoft.Exchange.WebServices.Data.ServiceError]::NoError) {
                    return New-EwsFolderIdFromConvertResponse -ConvertResponse $responses[0]
                }
                $lastError = $responses[0].ErrorMessage
            }
            catch { $lastError = Get-DeepExceptionMessage -Exception $_.Exception }
        }
    }

    throw "Could not convert public folder MAPI EntryId to EWS Id: $lastError"
}

function Bind-PublicFolderByEntryId {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$PublicFolderPath
    )
    Ensure-ExchangeManagementShell
    $pf = Get-PublicFolder $PublicFolderPath -ErrorAction Stop
    $mapiEntryId = $pf.EntryId.ToString()
    $pfSmtp = Resolve-PublicFolderMailboxSmtp
    if (-not $pfSmtp) { throw "Public folder mailbox SMTP not resolved for EntryId conversion" }
    $folderId = Convert-MapiPublicFolderIdToEwsFolderId -Service $Service -MapiEntryId $mapiEntryId -PublicFolderMailboxSmtp $pfSmtp
    return Invoke-EwsWithRetry -OperationName 'BindPublicFolderByEntryId' -Action {
        [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $folderId)
    }
}

function Get-OrCreateMasterFolderViaShell {
    param([Microsoft.Exchange.WebServices.Data.ExchangeService]$Service)

    Ensure-ExchangeManagementShell
    $masterPath = Get-PublicFolderMasterPath
    $parentPath = Get-PublicFolderParentPath
    $script:UsedPublicFolderEntryIdFallback = $true
    Write-Log "[PF] Using Get-PublicFolder EntryId fallback (EWS hierarchy unavailable): $masterPath" "Yellow"

    if (-not [string]::IsNullOrWhiteSpace($Config.PublicFolderPath)) {
        try { $null = Get-PublicFolder $parentPath -ErrorAction Stop }
        catch {
            Write-Log "[PF] Creating parent folder: $parentPath" "Cyan"
            $parentName = $Config.PublicFolderPath.Trim('\')
            New-PublicFolder -Name $parentName -Path "\" -ErrorAction Stop | Out-Null
        }
    }

    $exists = $false
    try {
        $null = Get-PublicFolder $masterPath -ErrorAction Stop
        $exists = $true
    }
    catch { $exists = $false }

    if ($Config.SyncMode -eq 'FullRefresh' -and $exists) {
        Write-Log "[PF] FullRefresh: removing existing folder $masterPath" "Cyan"
        Remove-PublicFolder $masterPath -Recurse -ErrorAction Stop
        $exists = $false
    }

    if (-not $exists) {
        Write-Log "[PF] Creating folder via New-PublicFolder: $masterPath" "Cyan"
        if ([string]::IsNullOrWhiteSpace($Config.PublicFolderPath)) {
            New-PublicFolder -Name $Config.CompanySubfolder -Path "\" -ErrorAction Stop | Out-Null
        }
        else {
            New-PublicFolder -Name $Config.CompanySubfolder -Path $parentPath -ErrorAction Stop | Out-Null
        }
    }

    return Bind-PublicFolderByEntryId -Service $Service -PublicFolderPath $masterPath
}

function Resolve-PublicFolderMailboxSmtp {
    if (-not [string]::IsNullOrWhiteSpace($Config.PublicFolderMailboxSmtp)) {
        return $Config.PublicFolderMailboxSmtp
    }
    try {
        Ensure-ExchangeManagementShell
        $mbx = Get-Mailbox -PublicFolder $Config.PublicFolderMailboxName -ErrorAction Stop
        if ($mbx -and $mbx.PrimarySmtpAddress) {
            Write-Log "[INFO] Auto-detected public folder mailbox: $($mbx.PrimarySmtpAddress)" "Gray"
            return $mbx.PrimarySmtpAddress.ToString()
        }
    }
    catch {
        try {
            $mbx = Get-Mailbox -PublicFolder -ResultSize 1 -ErrorAction Stop | Select-Object -First 1
            if ($mbx -and $mbx.PrimarySmtpAddress) {
                Write-Log "[INFO] Auto-detected public folder mailbox: $($mbx.PrimarySmtpAddress)" "Gray"
                return $mbx.PrimarySmtpAddress.ToString()
            }
        }
        catch {
            Write-Log "[WARNING] Could not auto-detect PF mailbox via Exchange shell: $($_.Exception.Message)" "Yellow"
        }
    }
    return $null
}

function Get-ContactSyncKey {
    param([object]$ContactData)
    if ($ContactData.PrimarySmtpAddress) {
        return $ContactData.PrimarySmtpAddress.Trim().ToLowerInvariant()
    }
    if ($ContactData.SamAccountName) {
        return "sam:$($ContactData.SamAccountName.ToLowerInvariant())"
    }
    $dn = if ($ContactData.DisplayName) { $ContactData.DisplayName } else { "unknown" }
    return "name:$($dn.ToLowerInvariant())"
}

function Get-ContactContentFingerprint {
    param([object]$ContactData)
    $photoLen = if ($ContactData.Photo) { $ContactData.Photo.Length } else { 0 }
    $parts = @(
        $ContactData.DisplayName,
        $ContactData.FirstName,
        $ContactData.LastName,
        $ContactData.Phone,
        $ContactData.MobilePhone,
        $ContactData.HomePhone,
        $ContactData.Fax,
        $ContactData.PrimarySmtpAddress,
        $ContactData.StreetAddress,
        $ContactData.City,
        $ContactData.PostalCode,
        $ContactData.CountryOrRegion,
        $ContactData.Department,
        $ContactData.Title,
        $ContactData.Office,
        $ContactData.Company,
        $photoLen
    )
    $raw = ($parts -join "|")
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($raw)
    $hash = [System.Security.Cryptography.SHA256]::Create().ComputeHash($bytes)
    return [Convert]::ToBase64String($hash)
}

function Get-SearchKeyBase64 {
    param([byte[]]$SearchKeyBytes)
    if (-not $SearchKeyBytes -or $SearchKeyBytes.Length -eq 0) { return $null }
    return [Convert]::ToBase64String($SearchKeyBytes)
}

# --- v3 business logic (unchanged behavior) ---

function Load-AreaCodeMapping {
    param([string]$Path)
    $mapping = @{}
    if (-not (Test-Path $Path)) {
        Write-Host "[WARNING] Area code mapping file not found: $Path" -ForegroundColor Yellow
        return $mapping
    }
    try {
        Get-Content -Path $Path -ErrorAction Stop | ForEach-Object {
            $line = $_.Trim()
            if ([string]::IsNullOrWhiteSpace($line)) { return }
            if ($line.StartsWith("#")) { return }
            $parts = $line -split "=", 2
            if ($parts.Count -eq 2) {
                $area = $parts[0].Trim()
                $code = $parts[1].Trim()
                if ($area -and $code) { $mapping[$area] = $code }
            }
        }
    }
    catch {
        Write-Host "[ERROR] Failed to load area code mapping: $($_.Exception.Message)" -ForegroundColor Red
    }
    return $mapping
}

function Normalize-PhoneNumber {
    param([string]$Phone)
    if ([string]::IsNullOrWhiteSpace($Phone)) { return $null }
    $clean = $Phone -replace '[^\d\+]', ''
    if ($clean.StartsWith("+49")) { return "0" + $clean.Substring(3) }
    if ($clean.StartsWith("0049")) { return "0" + $clean.Substring(4) }
    return $clean
}

function Get-LicenseCodeFromPhone {
    param([string]$Phone, [hashtable]$AreaCodeMapping)
    $normalized = Normalize-PhoneNumber -Phone $Phone
    if (-not $normalized) { return $null }
    $keys = $AreaCodeMapping.Keys | Sort-Object Length -Descending
    foreach ($key in $keys) {
        if ($normalized.StartsWith($key)) { return $AreaCodeMapping[$key] }
    }
    return $null
}

function Resolve-LicenseCodeForContact {
    param([object]$Contact, [hashtable]$AreaCodeMapping)
    $phones = @($Contact.Phone, $Contact.MobilePhone, $Contact.HomePhone, $Contact.IPPhone, $Contact.Fax)
    foreach ($p in $phones) {
        $code = Get-LicenseCodeFromPhone -Phone $p -AreaCodeMapping $AreaCodeMapping
        if ($code) { return $code }
    }
    return $null
}

function Add-DuplicateNameShortcodes {
    param([array]$AddressList, [hashtable]$AreaCodeMapping)
    $updatedCount = 0
    $groups = $AddressList |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_.FirstName) -and -not [string]::IsNullOrWhiteSpace($_.LastName) } |
        Group-Object { ("{0}|{1}" -f $_.FirstName.Trim().ToLowerInvariant(), $_.LastName.Trim().ToLowerInvariant()) }

    foreach ($grp in $groups) {
        if ($grp.Count -lt 2) { continue }
        $nameKey = $grp.Group[0].FirstName, $grp.Group[0].LastName -join " "
        Write-Host "[DUPLICATE] Found $($grp.Count) entries for '$nameKey'" -ForegroundColor Yellow
        foreach ($contact in $grp.Group) {
            $code = Resolve-LicenseCodeForContact -Contact $contact -AreaCodeMapping $AreaCodeMapping
            if ($code) {
                $baseName = if ($contact.FirstName -and $contact.LastName) {
                    ("{0} {1}" -f $contact.FirstName, $contact.LastName).Trim()
                } else { $contact.DisplayName }
                $contact.DisplayName = "{0} ({1})" -f $baseName, $code
                Write-Host "[DUPLICATE] Tagging '$baseName' with '$code'" -ForegroundColor Cyan
                $updatedCount++
            }
        }
    }
    return $updatedCount
}

function New-ContactFromData {
    param(
        [object]$ContactData,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service
    )
    $contact = New-Object Microsoft.Exchange.WebServices.Data.Contact($Service)
    $contact.GivenName = $ContactData.FirstName
    $contact.Surname = $ContactData.LastName
    $contact.DisplayName = $ContactData.DisplayName
    $contact.CompanyName = $ContactData.Company

    if ($ContactData.Phone) {
        $contact.PhoneNumbers[[Microsoft.Exchange.WebServices.Data.PhoneNumberKey]::BusinessPhone] = $ContactData.Phone
    }
    if ($ContactData.MobilePhone -and -not [string]::IsNullOrWhiteSpace($ContactData.MobilePhone)) {
        $contact.PhoneNumbers[[Microsoft.Exchange.WebServices.Data.PhoneNumberKey]::MobilePhone] = $ContactData.MobilePhone
    }
    if ($ContactData.HomePhone -and -not [string]::IsNullOrWhiteSpace($ContactData.HomePhone)) {
        $contact.PhoneNumbers[[Microsoft.Exchange.WebServices.Data.PhoneNumberKey]::HomePhone] = $ContactData.HomePhone
    }
    if ($ContactData.Fax -and -not [string]::IsNullOrWhiteSpace($ContactData.Fax)) {
        $contact.PhoneNumbers[[Microsoft.Exchange.WebServices.Data.PhoneNumberKey]::BusinessFax] = $ContactData.Fax
    }
    if ($ContactData.PrimarySmtpAddress) {
        $contact.EmailAddresses[[Microsoft.Exchange.WebServices.Data.EmailAddressKey]::EmailAddress1] = $ContactData.PrimarySmtpAddress
    }
    if ($ContactData.StreetAddress -or $ContactData.City -or $ContactData.PostalCode -or $ContactData.CountryOrRegion) {
        $physicalAddress = New-Object Microsoft.Exchange.WebServices.Data.PhysicalAddressEntry
        if ($ContactData.StreetAddress) { $physicalAddress.Street = $ContactData.StreetAddress }
        if ($ContactData.City) { $physicalAddress.City = $ContactData.City }
        if ($ContactData.PostalCode) { $physicalAddress.PostalCode = $ContactData.PostalCode }
        if ($ContactData.CountryOrRegion) { $physicalAddress.CountryOrRegion = $ContactData.CountryOrRegion }
        $contact.PhysicalAddresses[[Microsoft.Exchange.WebServices.Data.PhysicalAddressKey]::Business] = $physicalAddress
    }
    if ($ContactData.Department) { $contact.Department = $ContactData.Department }
    if ($ContactData.Title) { $contact.JobTitle = $ContactData.Title }
    if ($ContactData.Office) { $contact.OfficeLocation = $ContactData.Office }

    return $contact
}

function Get-SourceUsers {
    if (-not (Get-Module -Name ActiveDirectory -ListAvailable)) {
        Import-Module ActiveDirectory -ErrorAction Stop
    }
    $sourceADGroup = $Config.ContactSourceADGroup
    Write-Host "Getting users from AD group: $sourceADGroup" -ForegroundColor Yellow

    $groupMembers = Get-ADGroupMember -Identity $sourceADGroup -Recursive -ErrorAction Stop
    $adUsers = @()
    $adContacts = @()

    foreach ($member in $groupMembers) {
        $isContactObject = ($member.objectClass | Where-Object { $_ -eq "contact" }) -ne $null
        if ($isContactObject) {
            try {
                $contact = Get-ADObject -Identity $member.DistinguishedName -Properties *, thumbnailPhoto -ErrorAction Stop
                $contact | Add-Member -MemberType NoteProperty -Name "IsADContact" -Value $true -Force
                $adContacts += $contact
            }
            catch { Write-Warning "Could not retrieve contact $($member.DistinguishedName): $($_.Exception.Message)" }
        }
        elseif ($member.objectClass -contains "user") {
            try {
                $user = Get-ADUser -Identity $member.DistinguishedName -Properties *, thumbnailPhoto -ErrorAction Stop
                $user | Add-Member -MemberType NoteProperty -Name "IsADContact" -Value $false -Force
                $adUsers += $user
            }
            catch { Write-Warning "Could not retrieve user $($member.DistinguishedName): $($_.Exception.Message)" }
        }
    }
    return $adContacts + $adUsers
}

function Build-AddressList {
    param([array]$SourceUsers)
    $addressList = $SourceUsers | ForEach-Object {
        $isContact = if ($_.PSObject.Properties['IsADContact']) { $_.IsADContact } else { $_.objectClass -contains "contact" }
        [PSCustomObject]@{
            DisplayName                = $_.DisplayName
            FirstName                  = $_.GivenName
            LastName                   = $_.Surname
            PostalCode                 = $_.PostalCode
            City                       = $_.City
            CountryOrRegion            = $_.CountryOrRegion
            Company                    = $_.Company
            Department                 = $_.Department
            Office                     = $_.Office
            Phone                      = $_.TelephoneNumber
            MobilePhone                = $_.MobilePhone
            PrimarySmtpAddress         = if ($_.PrimarySmtpAddress) { $_.PrimarySmtpAddress } elseif ($_.Mail) { $_.Mail } else { $_.UserPrincipalName }
            StreetAddress              = $_.StreetAddress
            HomePhone                  = $_.HomePhone
            Fax                        = $_.Fax
            Title                      = $_.Title
            SamAccountName             = $_.SamAccountName
            UserPrincipalName          = $_.UserPrincipalName
            Photo                      = $_.thumbnailPhoto
            IsContact                  = $isContact
            SyncKey                    = $null
            ContentFingerprint         = $null
        }
    }

    $sortPrefix = $Config.ContactSortPriorityPrefix
    $surnameSort = @{
        Expression = {
            $displayName = if ($_.DisplayName) { $_.DisplayName } else { "$($_.FirstName) $($_.LastName)" }
            $surname = if ($_.LastName) { $_.LastName } elseif ($_.DisplayName) { ($_.DisplayName -split ' ')[-1] } else { '' }
            if ($sortPrefix -and ($displayName -like $sortPrefix)) { $displayName }
            else {
                $firstLetter = if ($surname) { $surname.Substring(0, 1).ToUpper() } else { 'Z' }
                $firstLetter + $surname
            }
        }
        Ascending  = $true
    }

    if ([string]::IsNullOrWhiteSpace($sortPrefix)) {
        $sortedAddressList = $addressList | Sort-Object -Property $surnameSort
        Write-Log "[INFO] Sort order: surname A-Z ($($sortedAddressList.Count) total)" "DarkGray"
    }
    else {
        $sortedAddressList = $addressList | Sort-Object -Property @(
            @{
                Expression = {
                    $displayName = if ($_.DisplayName) { $_.DisplayName } else { "$($_.FirstName) $($_.LastName)" }
                    -not ($displayName -like $sortPrefix)
                }
                Ascending  = $true
            },
            $surnameSort
        )
        $priorityCount = @($sortedAddressList | Where-Object {
                $dn = if ($_.DisplayName) { $_.DisplayName } else { "$($_.FirstName) $($_.LastName)" }
                $dn -like $sortPrefix
            }).Count
        Write-Log "[INFO] Sort order: $priorityCount '$sortPrefix' first (A-Z), then surname A-Z ($($sortedAddressList.Count) total)" "DarkGray"
    }

    foreach ($entry in $sortedAddressList) {
        $entry.SyncKey = Get-ContactSyncKey -ContactData $entry
        $entry.ContentFingerprint = Get-ContactContentFingerprint -ContactData $entry
    }

    return $sortedAddressList
}

function Get-OrderedSyncKeysFromAddressList {
    param(
        [array]$AddressList,
        [string[]]$FilterKeys
    )
    $allowed = $null
    if ($FilterKeys -and $FilterKeys.Count -gt 0) {
        $allowed = @{}
        foreach ($k in $FilterKeys) { $allowed[$k] = $true }
    }
    $ordered = New-Object 'System.Collections.Generic.List[string]'
    foreach ($entry in $AddressList) {
        if (-not $entry.SyncKey) { continue }
        if ($null -eq $allowed -or $allowed.ContainsKey($entry.SyncKey)) {
            [void]$ordered.Add($entry.SyncKey)
        }
    }
    return [string[]]$ordered.ToArray()
}

function Get-TargetUsers {
    $targetADGroup = if ($Config.TestMode) { $Config.TestADGroup } else { $Config.MailboxTargetADGroup }
    if ($Config.TestMode) {
        Write-Host "[TEST MODE] Using test AD group for mailbox targets: $targetADGroup" -ForegroundColor Cyan
    }
    $adUsers = Get-ADGroupMember -Identity $targetADGroup -Recursive | Get-ADUser -Properties * -ErrorAction Stop
    return $adUsers | ForEach-Object {
        [PSCustomObject]@{
            DisplayName        = $_.DisplayName
            UserPrincipalName  = $_.UserPrincipalName
            PrimarySmtpAddress = if ($_.PrimarySmtpAddress) { $_.PrimarySmtpAddress } elseif ($_.Mail) { $_.Mail } else { $_.UserPrincipalName }
            SamAccountName     = $_.SamAccountName
        }
    }
}

function Load-SyncState {
    $empty = @{
        Version   = 1
        Master    = @{ FolderUniqueId = $null; Contacts = @{} }
        Mailboxes = @{}
    }
    if (-not (Test-Path $Config.SyncStateFile)) { return $empty }
    try {
        $raw = Get-Content -Path $Config.SyncStateFile -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
        $state = @{
            Version   = if ($raw.Version) { $raw.Version } else { 1 }
            LastRun   = $raw.LastRun
            Master    = @{ FolderUniqueId = $raw.Master.FolderUniqueId; Contacts = @{} }
            Mailboxes = @{}
        }
        if ($raw.Master.Contacts) {
            $raw.Master.Contacts.PSObject.Properties | ForEach-Object {
                $state.Master.Contacts[$_.Name] = @{
                    ItemId      = $_.Value.ItemId
                    ChangeKey   = $_.Value.ChangeKey
                    SearchKey   = $_.Value.SearchKey
                    Fingerprint = $_.Value.Fingerprint
                }
            }
        }
        if ($raw.Mailboxes) {
            $raw.Mailboxes.PSObject.Properties | ForEach-Object {
                $mbxContacts = @{}
                if ($_.Value.Contacts) {
                    $_.Value.Contacts.PSObject.Properties | ForEach-Object {
                        $mbxContacts[$_.Name] = @{
                            ItemId    = $_.Value.ItemId
                            ChangeKey = $_.Value.ChangeKey
                            SearchKey = $_.Value.SearchKey
                        }
                    }
                }
                $state.Mailboxes[$_.Name] = @{
                    SubfolderId = $_.Value.SubfolderId
                    Contacts    = $mbxContacts
                }
            }
        }
        return $state
    }
    catch {
        Write-Log "[WARNING] Could not load sync state, starting fresh: $($_.Exception.Message)" "Yellow"
        return $empty
    }
}

function Save-SyncState {
    param($State)
    $export = @{
        Version = 1
        LastRun = (Get-Date).ToString("o")
        Master  = @{
            FolderUniqueId = $State.Master.FolderUniqueId
            Contacts       = $State.Master.Contacts
        }
        Mailboxes = $State.Mailboxes
    }
    $jsonParams = @{ Depth = 10 }
    if ($PSVersionTable.PSVersion.Major -ge 6) { $jsonParams.Compress = $true }
    $export | ConvertTo-Json @jsonParams | Set-Content -Path $Config.SyncStateFile -Encoding UTF8
}

function Get-OrCreateMasterFolder {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$SavedFolderUniqueId
    )

    # If we have a saved FolderId from a previous run, bind directly - bypasses FindFolders entirely
    if (-not [string]::IsNullOrWhiteSpace($SavedFolderUniqueId) -and $Config.SyncMode -ne 'FullRefresh') {
        try {
            $bound = Invoke-EwsWithRetry -OperationName "BindMasterById" -Action {
                $sid = New-Object Microsoft.Exchange.WebServices.Data.FolderId -ArgumentList @($SavedFolderUniqueId)
                [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $sid)
            }
            Write-Log "[PF] Master folder bound via saved ID (no FindFolders needed)" "Green"
            return $bound
        }
        catch {
            Write-Log "[PF] Saved master folder ID invalid, will recreate: $($_.Exception.Message)" "Yellow"
        }
    }

    try {
        $publicRoot = Invoke-EwsWithRetry -OperationName "BindPublicFoldersRoot" -Action {
            [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::PublicFoldersRoot)
        }
    }
    catch {
        $msg = $_.Exception.Message
        if (Test-EwsErrorIsPublicFolderUnavailable -Message $msg) {
            return Get-OrCreateMasterFolderViaShell -Service $Service
        }
        throw
    }

    if ([string]::IsNullOrWhiteSpace($Config.PublicFolderPath)) {
        $parentFolder = $publicRoot
    }
    else {
        $folderView = New-Object Microsoft.Exchange.WebServices.Data.FolderView(100)
        $folderView.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Shallow
        $searchFilter = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
            [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName,
            $Config.PublicFolderPath
        )
        $results = Invoke-EwsWithRetry -OperationName "FindPublicFolderParent" -Action {
            $publicRoot.FindFolders($searchFilter, $folderView)
        }
        if ($results.Folders.Count -eq 0) {
            $mainFolder = New-Object Microsoft.Exchange.WebServices.Data.Folder($Service)
            $mainFolder.DisplayName = $Config.PublicFolderPath
            $mainFolder.FolderClass = "IPF.Contact"
            Invoke-EwsWithRetry -OperationName "CreatePublicFolderParent" -Action { $mainFolder.Save($publicRoot.Id) }
            $parentFolder = $mainFolder
        }
        else { $parentFolder = $results.Folders[0] }
    }

    # Check via cmdlet first - EWS FindFolders returns 0 for PF on this Exchange (confirmed runtime)
    $pfPathExists = $false
    try {
        Ensure-ExchangeManagementShell
        $null = Get-PublicFolder (Get-PublicFolderMasterPath) -ErrorAction Stop
        $pfPathExists = $true
    }
    catch { $pfPathExists = $false }

    # If folder exists AND we need FullRefresh: delete it so EWS Save can recreate it cleanly
    if ($pfPathExists -and $Config.SyncMode -eq 'FullRefresh') {
        Write-Log "[PF] FullRefresh: removing existing PF folder via cmdlet" "Cyan"
        Remove-PublicFolder -Identity (Get-PublicFolderMasterPath) -Recurse -Confirm:$false -ErrorAction Stop
        $pfPathExists = $false
        Start-Sleep -Seconds 2
    }

    # For Incremental: try to bind the existing folder via EWS first
    if ($pfPathExists) {
        $masterFolder = Find-PublicFolderSubfolderByDisplayName -Service $Service -ParentFolder $parentFolder -DisplayName $Config.CompanySubfolder
        if ($masterFolder) { return $masterFolder }

        # Incremental: bind via Get-PublicFolder EntryId (EWS FindFolders returns 0 on this server)
        if ($Config.SyncMode -ne 'FullRefresh') {
            $resolved = Resolve-ExistingMasterFolderViaCmdlet -Service $Service
            if ($resolved) {
                Write-Log "[PF] Master folder bound via Get-PublicFolder EntryId (incremental, no delete)" "Green"
                return $resolved
            }
        }

        # FullRefresh or EntryId bind failed: delete and recreate via EWS Save
        Write-Log "[PF] FindFolders returned 0 for existing folder; deleting via cmdlet to recreate via EWS" "Yellow"
        Remove-PublicFolder -Identity (Get-PublicFolderMasterPath) -Recurse -Confirm:$false -ErrorAction Stop
        Write-Log "[PF] Removed via cmdlet, will recreate via EWS" "Cyan"
        Start-Sleep -Seconds 2
    }

    # Create via EWS - returns FolderId directly without needing ConvertIds
    $targetFolder = New-Object Microsoft.Exchange.WebServices.Data.Folder($Service)
    $targetFolder.DisplayName = $Config.CompanySubfolder
    $targetFolder.FolderClass = "IPF.Contact"
    try {
        Invoke-EwsWithRetry -OperationName "CreateMasterSubfolder" -Action { $targetFolder.Save($parentFolder.Id) }
        Write-Log "[PF] Created master folder via EWS Save: $($Config.CompanySubfolder)" "Green"
        return $targetFolder
    }
    catch {
        $errMsg = Get-DeepExceptionMessage -Exception $_.Exception
        Write-Log "[PF] EWS Save failed after cmdlet delete: $errMsg" "Red"
        throw
    }
}

function Remove-AllItemsInFolder {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId
    )
    $itemIds = Get-AllItemIdsInFolder -Service $Service -FolderId $FolderId
    if ($itemIds.Count -eq 0) { return 0 }

    $deleted = 0
    for ($i = 0; $i -lt $itemIds.Count; $i += $Config.BatchSize) {
        $end = [math]::Min($i + $Config.BatchSize - 1, $itemIds.Count - 1)
        $batch = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]'
        for ($j = $i; $j -le $end; $j++) { [void]$batch.Add($itemIds[$j]) }
        Invoke-EwsWithRetry -OperationName "DeleteItems" -Action {
            Invoke-EwsDeleteItems -Service $Service -ItemIds $batch
        } | Out-Null
        $deleted += $batch.Count
    }
    return $deleted
}

function Get-AllItemIdsInFolder {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId
    )
    $allIds = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]'
    $view = New-Object Microsoft.Exchange.WebServices.Data.ItemView($Config.BatchSize)
    $view.PropertySet = [Microsoft.Exchange.WebServices.Data.PropertySet]::IdOnly

    do {
        $results = Invoke-EwsWithRetry -OperationName "FindItems" -Action {
            $Service.FindItems($FolderId, $view)
        }
        foreach ($item in $results.Items) { $allIds.Add($item.Id) }
        if ($results.MoreAvailable) { $view.Offset += $results.Items.Count }
    } while ($results.MoreAvailable)

    return ,$allIds
}

function Get-ExistingMasterContactsIndex {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId
    )
    $index = @{}
    $view = New-Object Microsoft.Exchange.WebServices.Data.ItemView($Config.BatchSize)
    $propSet = New-Object Microsoft.Exchange.WebServices.Data.PropertySet(
        [Microsoft.Exchange.WebServices.Data.BasePropertySet]::IdOnly,
        [Microsoft.Exchange.WebServices.Data.ContactSchema]::EmailAddress1
    )
    $propSet.Add($script:SearchKeyPropertySet)
    $view.PropertySet = $propSet

    do {
        $results = Invoke-EwsWithRetry -OperationName "FindItemsMasterIndex" -Action {
            $Service.FindItems($FolderId, $view)
        }
        if ($results.Items.Count -gt 0) {
            Invoke-EwsWithRetry -OperationName "LoadPropertiesForItems" -Action {
                $Service.LoadPropertiesForItems($results.Items, $propSet)
            } | Out-Null
        }
        foreach ($item in $results.Items) {
            $email = $null
            if ($item -is [Microsoft.Exchange.WebServices.Data.Contact]) {
                $email = $item.EmailAddresses[[Microsoft.Exchange.WebServices.Data.EmailAddressKey]::EmailAddress1]
            }
            $key = if ($email) { $email.Address.Trim().ToLowerInvariant() } else { $item.Id.UniqueId }
            $sk = $null
            foreach ($ep in $item.ExtendedProperties) {
                if ($ep.PropertyDefinition -eq $script:SearchKeyPropertySet) {
                    $sk = Get-SearchKeyBase64 -SearchKeyBytes $ep.Value
                    break
                }
            }
            $index[$key] = @{
                ItemId     = $item.Id.UniqueId
                ChangeKey  = $item.Id.ChangeKey
                SearchKey  = $sk
            }
        }
        if ($results.MoreAvailable) { $view.Offset += $results.Items.Count }
    } while ($results.MoreAvailable)

    return $index
}

function Invoke-CreateContactBatch {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [array]$ContactDataBatch,
        [hashtable]$MasterContactsByKey = $null,
        [switch]$DeferPhotos
    )
    $contacts = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.Contact]'
    foreach ($cd in $ContactDataBatch) {
        $contacts.Add((New-ContactFromData -ContactData $cd -Service $Service))
    }

    $responses = Invoke-EwsWithRetry -OperationName "CreateItems" -Action {
        $Service.CreateItems($contacts, $FolderId, $null, $null)
    }

    $created = @{}
    for ($i = 0; $i -lt $responses.Count; $i++) {
        if ($responses[$i].ErrorCode -ne [Microsoft.Exchange.WebServices.Data.ServiceError]::NoError) { continue }
        $cd = $ContactDataBatch[$i]
        $itemId = $null
        if ($responses[$i].Item -and $responses[$i].Item.Id) { $itemId = $responses[$i].Item.Id }
        elseif ($contacts[$i].Id) { $itemId = $contacts[$i].Id }

        if ($itemId -and -not $DeferPhotos -and $cd.Photo -and $cd.Photo.Length -gt 0) {
            try {
                Invoke-EwsWithRetry -OperationName "SetContactPhoto" -Action {
                    $bound = [Microsoft.Exchange.WebServices.Data.Contact]::Bind($Service, $itemId)
                    $bound.SetContactPicture($cd.Photo)
                    $bound.Update([Microsoft.Exchange.WebServices.Data.ConflictResolutionMode]::AlwaysOverwrite)
                } | Out-Null
            }
            catch {
                Write-Log "[WARNING] Photo set failed for $($cd.DisplayName): $($_.Exception.Message)" "Yellow"
            }
        }

        if ($itemId) {
            $sk = $null
            if ($MasterContactsByKey -and $cd.SyncKey -and $MasterContactsByKey[$cd.SyncKey]) {
                $sk = $MasterContactsByKey[$cd.SyncKey].SearchKey
            }
            else {
                try {
                    $bound = Invoke-EwsWithRetry -OperationName "BindContactSearchKey" -Action {
                        [Microsoft.Exchange.WebServices.Data.Contact]::Bind($Service, $itemId, (New-Object Microsoft.Exchange.WebServices.Data.PropertySet($script:SearchKeyPropertySet)))
                    }
                    foreach ($ep in $bound.ExtendedProperties) {
                        if ($ep.PropertyDefinition -eq $script:SearchKeyPropertySet) {
                            $sk = Get-SearchKeyBase64 -SearchKeyBytes $ep.Value
                            break
                        }
                    }
                }
                catch { }
            }

            $created[$cd.SyncKey] = @{
                ItemId      = $itemId.UniqueId
                ChangeKey   = $itemId.ChangeKey
                SearchKey   = $sk
                Fingerprint = $cd.ContentFingerprint
                EwsItemId   = $itemId
                ContactData = $cd
            }
        }
    }
    return $created
}

function Invoke-UpdateContactBatch {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [array]$Updates  # @{ ContactData; ItemId; ChangeKey }
    )
    $contacts = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.Contact]'
    foreach ($u in $Updates) {
        $c = New-ContactFromData -ContactData $u.ContactData -Service $Service
        $c.Id = New-EwsItemId -UniqueId $u.ItemId -ChangeKey $u.ChangeKey
        $contacts.Add($c)
    }

    Invoke-EwsWithRetry -OperationName "UpdateItems" -Action {
        $Service.UpdateItems(
            $contacts,
            [Microsoft.Exchange.WebServices.Data.ConflictResolutionMode]::AlwaysOverwrite,
            [Microsoft.Exchange.WebServices.Data.MessageDisposition]::SaveOnly,
            [Microsoft.Exchange.WebServices.Data.SendInvitationsOrCancellationsMode]::SendToNone
        )
    } | Out-Null

    foreach ($u in $Updates) {
        if ($u.ContactData.Photo -and $u.ContactData.Photo.Length -gt 0) {
            try {
                $id = New-EwsItemId -UniqueId $u.ItemId -ChangeKey $u.ChangeKey
                Invoke-EwsWithRetry -OperationName "SetContactPhotoUpdate" -Action {
                    $bound = [Microsoft.Exchange.WebServices.Data.Contact]::Bind($Service, $id)
                    $bound.SetContactPicture($u.ContactData.Photo)
                    $bound.Update([Microsoft.Exchange.WebServices.Data.ConflictResolutionMode]::AlwaysOverwrite)
                } | Out-Null
            }
            catch {
                Write-Log "[WARNING] Photo update failed for $($u.ContactData.DisplayName): $($_.Exception.Message)" "Yellow"
            }
        }
    }
}

function Sync-MasterPublicFolder {
    param(
        [array]$AddressList,
        [hashtable]$SyncState
    )

    $pfService = New-ExchangeService -ForPublicFolder
    $masterFolder = Get-OrCreateMasterFolder -Service $pfService -SavedFolderUniqueId $SyncState.Master.FolderUniqueId
    $folderId = $masterFolder.Id
    $SyncState.Master.FolderUniqueId = $folderId.UniqueId

    $stats = @{ Created = 0; Updated = 0; Deleted = 0 }

    if ($Config.SyncMode -eq 'FullRefresh') {
        $removed = Remove-AllItemsInFolder -Service $pfService -FolderId $folderId
        Write-Log "[MASTER] FullRefresh removed $removed existing items" "Cyan"
        $SyncState.Master.Contacts = @{}
    }

    $existingByEmail = Get-ExistingMasterContactsIndex -Service $pfService -FolderId $folderId
    $stateContacts = @{}
    if ($SyncState.Master.Contacts -is [hashtable]) {
        $stateContacts = $SyncState.Master.Contacts
    }
    elseif ($SyncState.Master.Contacts) {
        $SyncState.Master.Contacts.PSObject.Properties | ForEach-Object { $stateContacts[$_.Name] = $_.Value }
    }

    $masterWasReset = $false
    # FindItems often returns 0 on Ex2016 even when items exist; verify via ItemId bind before wiping state
    if ($existingByEmail.Count -eq 0 -and $stateContacts.Count -gt 0 -and $Config.SyncMode -ne 'FullRefresh') {
        $folderActuallyEmpty = $true
        $bindAttempts = 0
        foreach ($k in $stateContacts.Keys) {
            $sampleEntry = $stateContacts[$k]
            if (-not $sampleEntry.ItemId) { continue }
            $bindAttempts++
            try {
                Invoke-EwsWithRetry -OperationName 'BindMasterSampleItem' -Action {
                    $sid = New-EwsItemId -UniqueId $sampleEntry.ItemId -ChangeKey $sampleEntry.ChangeKey
                    [Microsoft.Exchange.WebServices.Data.Item]::Bind($pfService, $sid) | Out-Null
                }
                $folderActuallyEmpty = $false
                Write-Log "[MASTER] FindItems blind but master item bind OK - keeping $($stateContacts.Count) state entries (no full re-sync)" "DarkGray"
                break
            }
            catch { }
            if ($bindAttempts -ge 8) { break }
        }
        if ($folderActuallyEmpty) {
            Write-Log "[MASTER] Folder is empty but state has $($stateContacts.Count) entries; folder was recreated - forcing full master re-sync" "Yellow"
            $stateContacts = @{}
            $SyncState.Master.Contacts = @{}
            $masterWasReset = $true
        }
    }

    $desiredKeys = @{}
    foreach ($c in $AddressList) { $desiredKeys[$c.SyncKey] = $c }

    $toCreate = @()
    $toUpdate = @()
    foreach ($c in $AddressList) {
        $st = $stateContacts[$c.SyncKey]
        if (-not $st) {
            $emailKey = if ($c.PrimarySmtpAddress) { $c.PrimarySmtpAddress.Trim().ToLowerInvariant() } else { $null }
            if ($emailKey -and $existingByEmail.ContainsKey($emailKey)) {
                $ex = $existingByEmail[$emailKey]
                $toUpdate += @{
                    ContactData = $c
                    ItemId      = $ex.ItemId
                    ChangeKey   = $ex.ChangeKey
                }
            }
            else { $toCreate += $c }
        }
        elseif ($st.Fingerprint -ne $c.ContentFingerprint) {
            $toUpdate += @{
                ContactData = $c
                ItemId      = $st.ItemId
                ChangeKey   = $st.ChangeKey
            }
        }
    }

    $toDeleteKeys = @()
    foreach ($key in $stateContacts.Keys) {
        if (-not $desiredKeys.ContainsKey($key)) { $toDeleteKeys += $key }
    }

    for ($i = 0; $i -lt $toCreate.Count; $i += $Config.BatchSize) {
        $end = [math]::Min($i + $Config.BatchSize - 1, $toCreate.Count - 1)
        $batch = $toCreate[$i..$end]
        $created = Invoke-CreateContactBatch -Service $pfService -FolderId $folderId -ContactDataBatch $batch
        foreach ($k in $created.Keys) {
            $entry = $created[$k]
            $stateContacts[$k] = @{
                ItemId      = $entry.ItemId
                ChangeKey   = $entry.ChangeKey
                SearchKey   = if ($entry.SearchKey) { $entry.SearchKey } else { $null }
                Fingerprint = if ($entry.Fingerprint) { $entry.Fingerprint } elseif ($entry.ContactData) { $entry.ContactData.ContentFingerprint } else { $null }
            }
            $stats.Created++
        }
    }

    for ($i = 0; $i -lt $toUpdate.Count; $i += $Config.BatchSize) {
        $end = [math]::Min($i + $Config.BatchSize - 1, $toUpdate.Count - 1)
        $batch = $toUpdate[$i..$end]
        Invoke-UpdateContactBatch -Service $pfService -Updates $batch
        foreach ($u in $batch) {
            $stateContacts[$u.ContactData.SyncKey] = @{
                ItemId      = $u.ItemId
                ChangeKey   = $u.ChangeKey
                SearchKey   = $stateContacts[$u.ContactData.SyncKey].SearchKey
                Fingerprint = $u.ContactData.ContentFingerprint
            }
            $stats.Updated++
        }
    }

    $deletedSnapshots = @()
    if ($toDeleteKeys.Count -gt 0) {
        Write-Log "[MASTER] Removing $($toDeleteKeys.Count) contact(s) no longer in AD source" "Cyan"
        $idsToDelete = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]'
        foreach ($key in $toDeleteKeys) {
            $st = $stateContacts[$key]
            if ($st) {
                $deletedSnapshots += [PSCustomObject]@{
                    SyncKey   = $key
                    SearchKey = $st.SearchKey
                    ItemId    = $st.ItemId
                    ChangeKey = $st.ChangeKey
                }
                if ($st.ItemId) {
                    $idsToDelete.Add((New-EwsItemId -UniqueId $st.ItemId -ChangeKey $st.ChangeKey))
                }
            }
            [void]$stateContacts.Remove($key)
            $stats.Deleted++
        }
        for ($i = 0; $i -lt $idsToDelete.Count; $i += $Config.BatchSize) {
            $end = [math]::Min($i + $Config.BatchSize - 1, $idsToDelete.Count - 1)
            $batch = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]'
            for ($j = $i; $j -le $end; $j++) { [void]$batch.Add($idsToDelete[$j]) }
            Invoke-EwsWithRetry -OperationName "DeleteItems" -Action {
                Invoke-EwsDeleteItems -Service $pfService -ItemIds $batch
            } | Out-Null
        }
    }

    $SyncState.Master.Contacts = $stateContacts
    return @{
        FolderId        = $folderId
        Stats           = $stats
        MasterItemIds   = (Get-MasterContactItemIds -Service $pfService -FolderId $folderId -StateContacts $stateContacts)
        ChangedKeys       = @($toCreate | ForEach-Object { $_.SyncKey }) + @($toUpdate | ForEach-Object { $_.ContactData.SyncKey }) + $toDeleteKeys
        DeletedSnapshots  = $deletedSnapshots
        MasterWasReset    = $masterWasReset
    }
}

function Get-MasterContactItemIds {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [hashtable]$StateContacts = $null
    )
    $fromFind = Get-AllItemIdsInFolder -Service $Service -FolderId $FolderId
    if ($fromFind.Count -gt 0) { return $fromFind }

    if ($StateContacts -and $StateContacts.Count -gt 0) {
        $fromState = Get-MasterItemIdsFromContactsState -MasterContacts $StateContacts
        if ($fromState.Count -gt 0) {
            Write-Log "[MASTER] FindItems returned 0; using $($fromState.Count) ItemIds from sync state" "Yellow"
            return $fromState
        }
    }
    return $fromFind
}

function Get-MasterItemIdsFromContactsState {
    param([hashtable]$MasterContacts)
    $list = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]'
    foreach ($key in $MasterContacts.Keys) {
        $st = $MasterContacts[$key]
        if ($st.ItemId) {
            $list.Add((New-EwsItemId -UniqueId $st.ItemId -ChangeKey $st.ChangeKey))
        }
    }
    return ,$list
}

function Convert-OwaFolderIdToEwsFolderId {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$MailboxSmtp,
        [string]$OwaFolderId
    )
    if (-not $OwaFolderId) { throw 'OwaFolderId is empty' }

    Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue
    $encoded = $null
    try { $encoded = [System.Web.HttpUtility]::UrlEncode($OwaFolderId) } catch { }

    # Diagnostic: StoreId+raw and OwaId+UrlEncode return NoError; OwaId+UrlEncode can leave UniqueId null
    $attempts = @(
        @{ Format = [Microsoft.Exchange.WebServices.Data.IdFormat]::StoreId; Uid = $OwaFolderId }
        @{ Format = [Microsoft.Exchange.WebServices.Data.IdFormat]::OwaId; Uid = $encoded }
        @{ Format = [Microsoft.Exchange.WebServices.Data.IdFormat]::OwaId; Uid = $OwaFolderId }
    ) | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Uid) }

    $lastError = $null
    foreach ($attempt in $attempts) {
        try {
            $alt = New-Object Microsoft.Exchange.WebServices.Data.AlternateId
            $alt.Format = $attempt.Format
            $alt.Mailbox = $MailboxSmtp
            $alt.UniqueId = $attempt.Uid
            $src = [Microsoft.Exchange.WebServices.Data.AlternateIdBase[]]@($alt)
            $responses = Invoke-EwsWithRetry -OperationName 'ConvertIdsOwa' -Action {
                Invoke-EwsConvertIds -Service $Service -SourceIds $src -DestinationFormat ([Microsoft.Exchange.WebServices.Data.IdFormat]::EwsId)
            }
            if ($responses[0].ErrorCode -ne [Microsoft.Exchange.WebServices.Data.ServiceError]::NoError) {
                $lastError = $responses[0].ErrorMessage
                continue
            }
            if (-not $responses[0].AlternateId) {
                $lastError = "ConvertIds NoError but AlternateId is null (format=$($attempt.Format))"
                continue
            }
            return New-EwsFolderIdFromConvertResponse -ConvertResponse $responses[0] -Service $Service
        }
        catch { $lastError = Get-DeepExceptionMessage -Exception $_.Exception }
    }

    throw "Could not convert mailbox folder id to EWS FolderId: $lastError"
}

function Get-MailboxContactsFolderPathPattern {
    $escaped = @($Config.MailboxContactsFolderNames | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { [regex]::Escape($_) })
    if ($escaped.Count -eq 0) { $escaped = @('Kontakte', 'Contacts') }
    return '(\\|/)(' + ($escaped -join '|') + ')(\\|/)'
}

function Test-MailboxFolderIsUnderContacts {
    param([string]$FolderPath)
    if ([string]::IsNullOrWhiteSpace($FolderPath)) { return $false }
    if ($FolderPath -match 'GelÃ¶schte Elemente|Deleted Items|\\Deleted\\|/Deleted/') { return $false }
    return ($FolderPath -match (Get-MailboxContactsFolderPathPattern))
}

function Find-MailboxFoldersByDisplayNameViaShell {
    param(
        [string]$Smtp,
        [string]$DisplayName
    )
    Ensure-ExchangeManagementShell
    $stats = Get-MailboxFolderStatistics -Identity $Smtp -ErrorAction Stop
    $escaped = [regex]::Escape($DisplayName)
    $matches = @($stats | Where-Object {
            (Test-MailboxFolderIsUnderContacts -FolderPath $_.FolderPath) -and
            (($_.Name -eq $DisplayName) -or ($_.FolderPath -match "(\\|/)$escaped`$"))
        })
    $contactsPattern = Get-MailboxContactsFolderPathPattern
    $matches = @($matches | Sort-Object {
            if ($_.FolderPath -match "$contactsPattern$escaped`$") { 0 } else { 1 }
        })
    return $matches
}

function Get-EwsFolderIdFromMailboxFolderStatistics {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$MailboxSmtp,
        $FolderStatistics
    )
    $owaId = $FolderStatistics.FolderId.ToString()
    return Convert-OwaFolderIdToEwsFolderId -Service $Service -MailboxSmtp $MailboxSmtp -OwaFolderId $owaId
}

function Remove-MailboxCompanySubfolderViaEws {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$MailboxSmtp,
        $FolderStatistics
    )
    $folderId = Get-EwsFolderIdFromMailboxFolderStatistics -Service $Service -MailboxSmtp $MailboxSmtp -FolderStatistics $FolderStatistics
    Invoke-EwsWithRetry -OperationName 'DeleteUserSubfolderEws' -Action {
        $folder = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $folderId)
        $folder.Delete([Microsoft.Exchange.WebServices.Data.DeleteMode]::HardDelete)
    } | Out-Null
    return $true
}

function Remove-MailboxCompanySubfoldersViaShell {
    param(
        [string]$Smtp,
        [string]$DisplayName,
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service = $null,
        [string]$MailboxSmtp = $null
    )
    $folders = Find-MailboxFoldersByDisplayNameViaShell -Smtp $Smtp -DisplayName $DisplayName
    if ($folders.Count -eq 0) { return $false }

    $hasRemoveCmdlet = $null -ne (Get-Command Remove-MailboxFolder -ErrorAction SilentlyContinue)

    foreach ($f in $folders) {
        Write-Log "  [MAILBOX] Removing: $($f.FolderPath)" "Yellow"
        if ($hasRemoveCmdlet) {
            Remove-MailboxFolder -Identity $f.FolderId -Force:$true -Confirm:$false -ErrorAction Stop
        }
        elseif ($Service -and $MailboxSmtp) {
            Remove-MailboxCompanySubfolderViaEws -Service $Service -MailboxSmtp $MailboxSmtp -FolderStatistics $f | Out-Null
        }
        else {
            throw 'Remove-MailboxFolder cmdlet not available and no EWS service for folder delete'
        }
    }
    return $true
}

function New-MailboxCompanySubfolderViaShell {
    param(
        [string]$Smtp,
        [string]$DisplayName
    )
    Ensure-ExchangeManagementShell
    $lastError = $null
    foreach ($folderName in $Config.MailboxContactsFolderNames) {
        if ([string]::IsNullOrWhiteSpace($folderName)) { continue }
        $suffix = ":\$folderName"
        try {
            $parentIdentity = "${Smtp}${suffix}"
            $parent = Get-MailboxFolder -Identity $parentIdentity -ErrorAction Stop
            Write-Log "  [MAILBOX] New-MailboxFolder under $parentIdentity" "Cyan"
            $created = New-MailboxFolder -Parent $parent.Identity -Name $DisplayName -ErrorAction Stop
            return $created
        }
        catch {
            $lastError = Get-DeepExceptionMessage -Exception $_.Exception
            if (Test-EwsErrorIsDuplicateFolder -Message $lastError) {
                $found = Find-MailboxFoldersByDisplayNameViaShell -Smtp $Smtp -DisplayName $DisplayName
                if ($found.Count -gt 0) { return $found[0] }
            }
        }
    }
    throw "New-MailboxFolder failed for ${Smtp}: $lastError"
}

function Get-OrCreateUserContactsSubfolderViaShell {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$TargetSmtp,
        [switch]$Recreate
    )
    $existing = Find-MailboxFoldersByDisplayNameViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder

    if ($existing.Count -gt 0 -and ($Recreate -or $Config.SyncMode -eq 'FullRefresh')) {
        Remove-MailboxCompanySubfoldersViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder -Service $Service -MailboxSmtp $TargetSmtp | Out-Null
        Start-Sleep -Milliseconds 500
        $existing = @()
    }

    if ($existing.Count -gt 0) {
        Write-Log "  [MAILBOX] Subfolder found via Get-MailboxFolderStatistics: $($existing[0].FolderPath)" "Green"
        $ewsFromEnum = Get-UserCompanySubfolderIdViaEwsDirectEnum -Service $Service -TargetSmtp $TargetSmtp
        if ($ewsFromEnum) { return $ewsFromEnum }
        try {
            return Get-EwsFolderIdFromMailboxFolderStatistics -Service $Service -MailboxSmtp $TargetSmtp -FolderStatistics $existing[0]
        }
        catch {
            Write-Log "  [MAILBOX] ConvertIds from statistics failed, will use EWS create path: $($_.Exception.Message)" "Yellow"
        }
    }

    $created = New-MailboxCompanySubfolderViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder
    Start-Sleep -Milliseconds 300
    if ($created.FolderPath) { $stat = $created }
    else { $stat = Get-MailboxFolderStatistics -Identity $created.Identity -ErrorAction Stop }
    Write-Log "  [MAILBOX] Subfolder ready via shell: $($stat.FolderPath)" "Green"
    return Get-EwsFolderIdFromMailboxFolderStatistics -Service $Service -MailboxSmtp $TargetSmtp -FolderStatistics $stat
}

function Find-UserSubfolderById {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        $ContactsFolder,
        [string]$DisplayName
    )
    # Try filter first
    try {
        $fv = New-Object Microsoft.Exchange.WebServices.Data.FolderView(200)
        $fv.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Shallow
        $sf = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
            [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName, $DisplayName)
        $r = Invoke-EwsWithRetry -OperationName "FindUserSubfolderFilter" -Action {
            $ContactsFolder.FindFolders($sf, $fv)
        }
        Write-Log "  [DBG] FindFolders filter count=$($r.Folders.Count)" "DarkGray"
        if ($r.Folders.Count -gt 0) { return $r.Folders[0] }
    }
    catch { }

    # Enumerate subfolders (diagnostic: Service.FindFolders(Contacts.Id) returns 8 including company folder)
    try {
        $fv2 = New-Object Microsoft.Exchange.WebServices.Data.FolderView(500)
        $fv2.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Shallow
        $r2 = Invoke-EwsWithRetry -OperationName "FindUserSubfolderEnum" -Action {
            $Service.FindFolders($ContactsFolder.Id, $fv2)
        }
        $subfolderNames = @($r2.Folders | ForEach-Object { $_.DisplayName }) -join ', '
        Write-Log "  [DBG] Contacts subfolders found ($($r2.Folders.Count)): $subfolderNames" "DarkGray"
        foreach ($f in $r2.Folders) {
            if ($f.DisplayName -eq $DisplayName) { return $f }
        }
    }
    catch { }

    # Deep traversal from MsgFolderRoot as last resort (catches folders misplaced under other parents)
    try {
        $fv3 = New-Object Microsoft.Exchange.WebServices.Data.FolderView(500)
        $fv3.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Deep
        $sf3 = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
            [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName, $DisplayName)
        $r3 = Invoke-EwsWithRetry -OperationName "FindUserSubfolderDeep" -Action {
            $Service.FindFolders([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot, $sf3, $fv3)
        }
        if ($r3.Folders.Count -gt 0) {
            Write-Log "  [DBG] Found via Deep traversal: $($r3.Folders[0].DisplayName)" "DarkGray"
            return $r3.Folders[0]
        }
    }
    catch { }

    return $null
}

function Remove-MailboxContactsByDeletedSnapshots {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$UserService,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [hashtable]$MbxState,
        [array]$DeletedSnapshots
    )
    $stats = @{ Deleted = 0; Errors = 0; NotFound = 0 }
    if (-not $DeletedSnapshots -or $DeletedSnapshots.Count -eq 0) { return $stats }

    Write-Log "  [MAILBOX] Deleting $($DeletedSnapshots.Count) contact(s) removed from AD/master" "Cyan"
    foreach ($snap in $DeletedSnapshots) {
        $targetId = $null
        $mbxEntry = if ($MbxState.Contacts) { $MbxState.Contacts[$snap.SyncKey] } else { $null }
        if ($mbxEntry -and $mbxEntry.ItemId) {
            $targetId = New-EwsItemId -UniqueId $mbxEntry.ItemId -ChangeKey $mbxEntry.ChangeKey
        }
        if (-not $targetId -and $snap.SearchKey) {
            $targetId = Find-ItemIdBySearchKey -Service $UserService -FolderId $FolderId -SearchKeyBase64 $snap.SearchKey
        }
        if (-not $targetId -and $snap.SyncKey -match '@') {
            $targetId = Find-ItemIdByEmailInFolder -Service $UserService -FolderId $FolderId -Email $snap.SyncKey
        }
        if (-not $targetId) {
            $stats.NotFound++
            Write-Log "  [MAILBOX] Could not locate '$($snap.SyncKey)' in folder for delete (FindItems blind?)" "Yellow"
            continue
        }
        try {
            Invoke-EwsWithRetry -OperationName 'DeleteItems' -Action {
                Invoke-EwsDeleteItems -Service $UserService -ItemIds @($targetId)
            } | Out-Null
            $stats.Deleted++
            if ($MbxState.Contacts) { [void]$MbxState.Contacts.Remove($snap.SyncKey) }
        }
        catch {
            $stats.Errors++
            Write-Log "  [MAILBOX] Delete failed for '$($snap.SyncKey)': $($_.Exception.Message)" "Yellow"
        }
    }
    return $stats
}

function Write-MailboxPublishOrderLog {
    param([array]$AddressList, [string[]]$Keys)
    if ($Keys.Count -eq 0 -or -not $AddressList) { return }
    $byKeyPreview = @{}
    foreach ($c in $AddressList) { if ($c.SyncKey) { $byKeyPreview[$c.SyncKey] = $c.DisplayName } }
    $firstName = if ($byKeyPreview.ContainsKey($Keys[0])) { $byKeyPreview[$Keys[0]] } else { $Keys[0] }
    $lastName = if ($byKeyPreview.ContainsKey($Keys[$Keys.Count - 1])) { $byKeyPreview[$Keys[$Keys.Count - 1]] } else { $Keys[$Keys.Count - 1] }
    Write-Log "  [MAILBOX] CreateItems order: first='$firstName' last='$lastName' ($($Keys.Count) items)" "DarkGray"
}

function Set-DeferredContactPhotos {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [hashtable]$CreatedBySyncKey
    )
    $photoCount = 0
    foreach ($k in $CreatedBySyncKey.Keys) {
        $entry = $CreatedBySyncKey[$k]
        $cd = $entry.ContactData
        if (-not $cd -or -not $cd.Photo -or $cd.Photo.Length -eq 0) { continue }
        $itemId = $entry.EwsItemId
        if (-not $itemId -and $cd.PrimarySmtpAddress) {
            $itemId = Find-ItemIdByEmailInFolder -Service $Service -FolderId $FolderId -Email $cd.PrimarySmtpAddress
        }
        if (-not $itemId) { continue }
        try {
            Invoke-EwsWithRetry -OperationName "SetContactPhoto" -Action {
                $bound = [Microsoft.Exchange.WebServices.Data.Contact]::Bind($Service, $itemId)
                $bound.SetContactPicture($cd.Photo)
                $bound.Update([Microsoft.Exchange.WebServices.Data.ConflictResolutionMode]::AlwaysOverwrite)
            } | Out-Null
            $photoCount++
        }
        catch {
            Write-Log "[WARNING] Photo set failed for $($cd.DisplayName): $($_.Exception.Message)" "Yellow"
        }
    }
    if ($photoCount -gt 0) {
        Write-Log "  [MAILBOX] Set $photoCount photo(s) after all contacts created (v3 order)" "DarkGray"
    }
}

function Invoke-MailboxFullRepublish {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$UserService,
        [string]$TargetSmtp,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [array]$AddressList,
        [hashtable]$MasterContactsByKey,
        [hashtable]$MbxState
    )
    Write-Log "  [MAILBOX] Republishing $($MasterContactsByKey.Count) contact(s) (folder cleanup after missed delete)" "Yellow"
    $clearResult = Clear-MailboxSubfolderBeforeFullPublish -UserService $UserService -TargetSmtp $TargetSmtp -FolderId $FolderId
    $destFolderId = if ($clearResult.RecreateFolder) {
        Get-OrCreateUserContactsSubfolder -Service $UserService -TargetSmtp $TargetSmtp -SavedFolderUniqueId $null -Recreate:$false
    }
    else { $clearResult.FolderId }

    $keys = Get-OrderedSyncKeysFromAddressList -AddressList $AddressList -FilterKeys @($MasterContactsByKey.Keys)
    Write-MailboxPublishOrderLog -AddressList $AddressList -Keys $keys
    $createResult = Sync-MailboxContactsViaCreateItems -UserService $UserService -FolderId $destFolderId -AddressList $AddressList -Keys $keys -MbxState $MbxState -MasterContactsByKey $MasterContactsByKey
    return @{
        FolderId     = $destFolderId
        CopyBatches  = $createResult.Batches
        Copied       = $createResult.Created
        Errors       = $createResult.Errors
    }
}

function Remove-MailboxContactsNotInMaster {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$UserService,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [hashtable]$MbxState,
        [hashtable]$MasterContactsByKey
    )
    $stats = @{ Deleted = 0; Errors = 0 }
    if (-not $MbxState.Contacts -or $MbxState.Contacts.Count -eq 0) { return $stats }

    $staleKeys = @($MbxState.Contacts.Keys | Where-Object { -not $MasterContactsByKey.ContainsKey($_) })
    if ($staleKeys.Count -eq 0) { return $stats }

    Write-Log "  [MAILBOX] Removing $($staleKeys.Count) contact(s) no longer in master/AD" "Cyan"
    foreach ($key in $staleKeys) {
        $existing = $MbxState.Contacts[$key]
        if (-not $existing -or -not $existing.ItemId) {
            [void]$MbxState.Contacts.Remove($key)
            continue
        }
        try {
            $delId = New-EwsItemId -UniqueId $existing.ItemId -ChangeKey $existing.ChangeKey
            Invoke-EwsWithRetry -OperationName "DeleteItems" -Action {
                Invoke-EwsDeleteItems -Service $UserService -ItemIds @($delId)
            } | Out-Null
            $stats.Deleted++
            [void]$MbxState.Contacts.Remove($key)
        }
        catch { $stats.Errors++ }
    }
    return $stats
}

function Sync-MailboxContactsViaCreateItems {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$UserService,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [array]$AddressList,
        [string[]]$Keys,
        [hashtable]$MbxState,
        [hashtable]$MasterContactsByKey = $null
    )
    $byKey = @{}
    foreach ($c in $AddressList) { $byKey[$c.SyncKey] = $c }

    $toCreate = New-Object 'System.Collections.Generic.List[object]'
    foreach ($key in $Keys) {
        if ($byKey.ContainsKey($key)) { [void]$toCreate.Add($byKey[$key]) }
    }

    $stats = @{ Batches = 0; Created = 0; Errors = 0 }
    $allCreated = @{}
    for ($i = 0; $i -lt $toCreate.Count; $i += $Config.BatchSize) {
        $end = [math]::Min($i + $Config.BatchSize - 1, $toCreate.Count - 1)
        $batch = @()
        for ($j = $i; $j -le $end; $j++) { $batch += $toCreate[$j] }
        $created = Invoke-CreateContactBatch -Service $UserService -FolderId $FolderId -ContactDataBatch $batch -MasterContactsByKey $MasterContactsByKey -DeferPhotos
        $stats.Batches++
        foreach ($k in $created.Keys) {
            $entry = $created[$k]
            $allCreated[$k] = $entry
            $MbxState.Contacts[$k] = @{
                ItemId    = $entry.ItemId
                ChangeKey = $entry.ChangeKey
                SearchKey = if ($entry.SearchKey) { $entry.SearchKey } else { $null }
            }
            $stats.Created++
        }
        $stats.Errors += ($batch.Count - $created.Count)
    }
    if ($allCreated.Count -gt 0) {
        Set-DeferredContactPhotos -Service $UserService -FolderId $FolderId -CreatedBySyncKey $allCreated
    }
    return $stats
}

function Clear-MailboxSubfolderBeforeFullPublish {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$UserService,
        [string]$TargetSmtp,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId
    )
    $existingIds = Get-AllItemIdsInFolder -Service $UserService -FolderId $FolderId
    if ($existingIds.Count -gt 0) {
        $removed = Remove-AllItemsInFolder -Service $UserService -FolderId $FolderId
        Write-Log "  [MAILBOX] Cleared $removed item(s) via EWS before full publish" "DarkGray"
        return @{ FolderId = $FolderId; RecreateFolder = $false }
    }

    $stat = @(Find-MailboxFoldersByDisplayNameViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder)
    $count = if ($stat.Count -gt 0) { [int]$stat[0].ItemsInFolder } else { 0 }
    if ($count -le 0) {
        return @{ FolderId = $FolderId; RecreateFolder = $false }
    }

    Write-Log "  [MAILBOX] FindItems blind but $count item(s) in folder; deleting subfolder via EWS for clean import" "Yellow"
    try {
        Invoke-EwsWithRetry -OperationName 'DeleteUserSubfolderFull' -Action {
            $f = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($UserService, $FolderId)
            $f.Delete([Microsoft.Exchange.WebServices.Data.DeleteMode]::HardDelete)
        }
    }
    catch {
        Write-Log "  [MAILBOX] Could not delete subfolder via EWS: $($_.Exception.Message)" "Yellow"
    }
    return @{ FolderId = $null; RecreateFolder = $true }
}

function Get-UserCompanySubfolderIdViaEwsDirectEnum {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [string]$TargetSmtp
    )
    if (-not $TargetSmtp) { return $null }
    $folderService = $Service
    if (-not $folderService.ImpersonatedUserId) {
        $folderService = New-ExchangeService -ImpersonateSmtp $TargetSmtp
    }
    try {
        $contactsFolder = Invoke-EwsWithRetry -OperationName 'BindContactsForEnum' -Action {
            [Microsoft.Exchange.WebServices.Data.Folder]::Bind(
                $folderService,
                [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Contacts)
        }
        $fvDirect = New-Object Microsoft.Exchange.WebServices.Data.FolderView(500)
        $fvDirect.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Shallow
        $directEnum = $folderService.FindFolders($contactsFolder.Id, $fvDirect)
        foreach ($df in $directEnum.Folders) {
            if ($df.DisplayName -eq $Config.CompanySubfolder) {
                Write-Log "  [MAILBOX] Subfolder via EWS under Contacts: $($Config.CompanySubfolder)" "Green"
                return $df.Id
            }
        }
    }
    catch {
        Write-Log "  [DBG] EWS Contacts subfolder enum failed: $($_.Exception.Message)" "DarkGray"
    }
    return $null
}

function Get-OrCreateUserContactsSubfolder {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [switch]$Recreate,
        [string]$SavedFolderUniqueId,
        [string]$TargetSmtp
    )

    $kontakteFolders = @()
    if ($TargetSmtp) {
        $kontakteFolders = @(Find-MailboxFoldersByDisplayNameViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder)
    }
    # No /Kontakte/... folder in statistics: do not use saved EWS id (often points at "GelÃ¶schte Elemente" â€” log 183314 / CMD2 paths=[]).
    if ($kontakteFolders.Count -eq 0) {
        $SavedFolderUniqueId = $null
        Write-Log "  [MAILBOX] No company folder under Kontakte/Contacts; resolving via EWS only" "Yellow"
    }

    if ($TargetSmtp) {
        $ewsId = Get-UserCompanySubfolderIdViaEwsDirectEnum -Service $Service -TargetSmtp $TargetSmtp
        if ($ewsId) {
            if ($Recreate -or $Config.SyncMode -eq 'FullRefresh') {
                Invoke-EwsWithRetry -OperationName 'DeleteUserSubfolderRecreate' -Action {
                    $bound = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $ewsId)
                    $bound.Delete([Microsoft.Exchange.WebServices.Data.DeleteMode]::HardDelete)
                } | Out-Null
            }
            else { return $ewsId }
        }
    }

    if ($TargetSmtp) {
        try {
            return Get-OrCreateUserContactsSubfolderViaShell -Service $Service -TargetSmtp $TargetSmtp -Recreate:$Recreate
        }
        catch {
            if ($_.Exception.Message -match 'MapiExceptionLogonFailed|80040111') {
                Write-Log "  [MAILBOX] Exchange shell folder API unavailable for this mailbox (EWS path continues)" "DarkGray"
            }
            else {
                Write-Log "  [MAILBOX] Shell folder resolve failed, trying EWS: $($_.Exception.Message)" "Yellow"
            }
        }
    }

    # Saved FolderId only when statistics confirmed a Kontakte path (never for GelÃ¶schte-only mailboxes)
    if (-not [string]::IsNullOrWhiteSpace($SavedFolderUniqueId) -and -not $Recreate -and $kontakteFolders.Count -gt 0) {
        try {
            $bound = Invoke-EwsWithRetry -OperationName "BindUserSubfolderById" -Action {
                $sid = New-Object Microsoft.Exchange.WebServices.Data.FolderId -ArgumentList @($SavedFolderUniqueId)
                $ps = New-Object Microsoft.Exchange.WebServices.Data.PropertySet(
                    [Microsoft.Exchange.WebServices.Data.BasePropertySet]::IdOnly,
                    [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName
                )
                [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $sid, $ps)
            }
            if ($bound.DisplayName -eq $Config.CompanySubfolder) {
                Write-Log "  [MAILBOX] Subfolder bound via saved ID: $($bound.DisplayName)" "DarkGray"
                return $bound.Id
            }
            Write-Log "  [MAILBOX] Saved ID points to '$($bound.DisplayName)' not '$($Config.CompanySubfolder)' - re-resolving" "Yellow"
        }
        catch {
            Write-Log "  [MAILBOX] Saved subfolder ID invalid, will recreate: $($_.Exception.Message)" "Yellow"
        }
    }

    # EWS FindFolders first (diagnostic: Bind WellKnown Contacts + impersonation finds subfolder)
    $folderService = New-ExchangeService -ImpersonateSmtp $TargetSmtp
    $contactsFolder = Invoke-EwsWithRetry -OperationName "BindContacts" -Action {
        [Microsoft.Exchange.WebServices.Data.Folder]::Bind(
            $folderService,
            [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::Contacts)
    }
    Write-Log "  [DBG] Contacts ChildFolderCount=$($contactsFolder.ChildFolderCount) DisplayName=$($contactsFolder.DisplayName)" "DarkGray"

    # Direct enum (no filter) - diagnostic-equivalent path inside full script
    try {
        $fvDirect = New-Object Microsoft.Exchange.WebServices.Data.FolderView(500)
        $fvDirect.Traversal = [Microsoft.Exchange.WebServices.Data.FolderTraversal]::Shallow
        $directEnum = $folderService.FindFolders($contactsFolder.Id, $fvDirect)
        Write-Log "  [DBG] Direct Service.FindFolders count=$($directEnum.Folders.Count)" "DarkGray"
        foreach ($df in $directEnum.Folders) {
            if ($df.DisplayName -eq $Config.CompanySubfolder) {
                Write-Log "  [MAILBOX] Subfolder found via direct EWS enum: $($Config.CompanySubfolder)" "Green"
                return $df.Id
            }
        }
    }
    catch {
        Write-Log "  [DBG] Direct FindFolders failed: $($_.Exception.Message)" "DarkGray"
    }

    $existingSubfolder = Find-UserSubfolderById -Service $folderService -ContactsFolder $contactsFolder -DisplayName $Config.CompanySubfolder
    if ($existingSubfolder) {
        if ($Recreate -or $Config.SyncMode -eq 'FullRefresh') {
            Invoke-EwsWithRetry -OperationName "DeleteUserSubfolder" -Action {
                $existingSubfolder.Delete([Microsoft.Exchange.WebServices.Data.DeleteMode]::HardDelete)
            }
        }
        else {
            Write-Log "  [MAILBOX] Subfolder found via EWS FindFolders: $($Config.CompanySubfolder)" "Green"
            return $existingSubfolder.Id
        }
    }

    # Shell path if EWS enumeration missed (statistics + ConvertIds)
    if ($TargetSmtp) {
        try {
            return Get-OrCreateUserContactsSubfolderViaShell -Service $folderService -TargetSmtp $TargetSmtp -Recreate:$Recreate
        }
        catch {
            $shellErr = Get-DeepExceptionMessage -Exception $_.Exception
            if ($shellErr -match 'MapiExceptionLogonFailed|80040111') {
                Write-Log "  [MAILBOX] Exchange shell folder API unavailable (EWS path continues)" "DarkGray"
            }
            else {
                $shellShort = ($shellErr -split "`r?`n")[0]
                Write-Log "  [MAILBOX] Shell subfolder path failed: $shellShort" "Yellow"
            }
        }
    }

    $targetFolder = New-Object Microsoft.Exchange.WebServices.Data.Folder($folderService)
    $targetFolder.DisplayName = $Config.CompanySubfolder
    $targetFolder.FolderClass = "IPF.Contact"
    try {
        Invoke-EwsWithRetry -OperationName "CreateUserSubfolder" -Action { $targetFolder.Save($contactsFolder.Id) }
        return $targetFolder.Id
    }
    catch {
        $errMsg = Get-DeepExceptionMessage -Exception $_.Exception
        if (Test-EwsErrorIsDuplicateFolder -Message $errMsg) {
            $dupFolder = Find-UserSubfolderById -Service $folderService -ContactsFolder $contactsFolder -DisplayName $Config.CompanySubfolder
            if ($dupFolder) {
                Write-Log "  [MAILBOX] Using existing subfolder from EWS after duplicate Save" "Green"
                return $dupFolder.Id
            }
            if ($TargetSmtp) {
                $dupStats = Find-MailboxFoldersByDisplayNameViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder
                if ($dupStats.Count -gt 0) {
                    Write-Log "  [MAILBOX] Using existing subfolder from statistics after duplicate Save" "Green"
                    return Get-EwsFolderIdFromMailboxFolderStatistics -Service $folderService -MailboxSmtp $TargetSmtp -FolderStatistics $dupStats[0]
                }
            }
        }
        throw
    }
}

function Find-ItemIdByEmailInFolder {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [string]$Email
    )
    if ([string]::IsNullOrWhiteSpace($Email)) { return $null }
    $searchFilter = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
        [Microsoft.Exchange.WebServices.Data.EmailAddressSchema]::EmailAddress1,
        $Email.Trim()
    )
    $itemView = New-Object Microsoft.Exchange.WebServices.Data.ItemView(1)
    $findResults = Invoke-EwsWithRetry -OperationName 'FindItemsByEmail' -Action {
        $Service.FindItems($FolderId, $searchFilter, $itemView)
    }
    if ($findResults.Items.Count -gt 0) { return $findResults.Items[0].Id }
    return $null
}

function Find-ItemIdBySearchKey {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Microsoft.Exchange.WebServices.Data.FolderId]$FolderId,
        [string]$SearchKeyBase64
    )
    if (-not $SearchKeyBase64) { return $null }
    $targetBytes = [Convert]::FromBase64String($SearchKeyBase64)
    $view = New-Object Microsoft.Exchange.WebServices.Data.ItemView(50)
    $propSet = New-Object Microsoft.Exchange.WebServices.Data.PropertySet(
        [Microsoft.Exchange.WebServices.Data.BasePropertySet]::IdOnly
    )
    $propSet.Add($script:SearchKeyPropertySet)
    $view.PropertySet = $propSet

    do {
        $results = Invoke-EwsWithRetry -OperationName "FindItemsBySearchKey" -Action {
            $Service.FindItems($FolderId, $view)
        }
        if ($results.Items.Count -gt 0) {
            Invoke-EwsWithRetry -OperationName "LoadSearchKeyProps" -Action {
                $Service.LoadPropertiesForItems($results.Items, $propSet)
            } | Out-Null
        }
        foreach ($item in $results.Items) {
            foreach ($ep in $item.ExtendedProperties) {
                if ($ep.PropertyDefinition -eq $script:SearchKeyPropertySet) {
                    $bytes = $ep.Value
                    if ($bytes -and [Convert]::ToBase64String($bytes) -eq $SearchKeyBase64) {
                        return $item.Id
                    }
                }
            }
        }
        if ($results.MoreAvailable) { $view.Offset += $results.Items.Count }
    } while ($results.MoreAvailable)

    return $null
}

function Get-MailboxCompanyFolderItemCount {
    param([string]$Smtp)
    try {
        $statFolders = @(Find-MailboxFoldersByDisplayNameViaShell -Smtp $Smtp -DisplayName $Config.CompanySubfolder)
        if ($statFolders.Count -gt 0) {
            $c = $statFolders[0].ItemsInFolder
            if ($null -eq $c) { $c = $statFolders[0].ItemCount }
            return [int]$c
        }
    }
    catch { }
    return -1
}

function Write-MailboxSubfolderDiagnostics {
    param([string]$TargetSmtp)
    try {
        $statFolders = @(Find-MailboxFoldersByDisplayNameViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder)
        if ($statFolders.Count -eq 0) {
            $roots = $Config.MailboxContactsFolderNames -join '/'
            Write-Log "  [VERIFY] No '$($Config.CompanySubfolder)' subfolder under $roots for $TargetSmtp" "Yellow"
            return -1
        }
        $f = $statFolders[0]
        $path = if ($f.FolderPath) { $f.FolderPath } else { $f.Name }
        $count = Get-MailboxCompanyFolderItemCount -Smtp $TargetSmtp
        if ($count -lt 0) { $count = 0 }
        Write-Log "  [VERIFY] $path ItemsInFolder=$count" "Green"
        return $count
    }
    catch {
        Write-Log "  [VERIFY] Folder check failed for ${TargetSmtp}: $($_.Exception.Message)" "Yellow"
        return -1
    }
}

function Test-MailboxNeedsSync {
    param(
        [string]$TargetSmtp,
        [string[]]$ChangedKeys,
        [array]$DeletedSnapshots,
        [hashtable]$MasterContactsByKey,
        [hashtable]$SyncState,
        [bool]$IsNewMailbox
    )
    if ($IsNewMailbox) { return $true }
    if ($Config.SyncMode -ne 'Incremental') { return $true }
    if ($ChangedKeys.Count -gt 0) { return $true }
    if ($DeletedSnapshots.Count -gt 0) { return $true }

    $masterCount = if ($MasterContactsByKey) { $MasterContactsByKey.Count } else { 0 }
    $folderCount = Get-MailboxCompanyFolderItemCount -Smtp $TargetSmtp
    if ($folderCount -ge 0) {
        if ($folderCount -gt $masterCount) { return $true }
        if ($folderCount -lt $masterCount) { return $true }
    }

    if ($SyncState.Mailboxes.ContainsKey($TargetSmtp)) {
        $mbx = $SyncState.Mailboxes[$TargetSmtp]
        if ($mbx.Contacts -and $mbx.Contacts.Count -gt 0) {
            foreach ($k in $mbx.Contacts.Keys) {
                if (-not $MasterContactsByKey.ContainsKey($k)) { return $true }
            }
        }
    }

    return $false
}

function Copy-MasterItemsToMailbox {
    param(
        [string]$TargetSmtp,
        [System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]]$MasterItemIds,
        [hashtable]$SyncState,
        [string[]]$ChangedKeys,
        [hashtable]$MasterContactsByKey,
        [array]$AddressList,
        [array]$DeletedSnapshots = @(),
        [switch]$MasterWasReset
    )

    $stats = @{ CopyBatches = 0; Copied = 0; Deleted = 0; Errors = 0; Skipped = $false }
    $userService = New-ExchangeService -ImpersonateSmtp $TargetSmtp

    if ($MasterItemIds.Count -eq 0 -and $MasterContactsByKey -and $MasterContactsByKey.Count -gt 0) {
        $MasterItemIds = Get-MasterItemIdsFromContactsState -MasterContacts $MasterContactsByKey
        Write-Log "  Using $($MasterItemIds.Count) master ItemIds from sync state (FindItems blind)" "DarkGray"
    }

    $isNewMailbox = -not $SyncState.Mailboxes.ContainsKey($TargetSmtp)
    if (-not (Test-MailboxNeedsSync -TargetSmtp $TargetSmtp -ChangedKeys $ChangedKeys -DeletedSnapshots $DeletedSnapshots -MasterContactsByKey $MasterContactsByKey -SyncState $SyncState -IsNewMailbox $isNewMailbox)) {
        $stats.Skipped = $true
        return $stats
    }

    $recreate = ($Config.SyncMode -eq 'FullRefresh')
    $savedSubfolderId = if ($SyncState.Mailboxes.ContainsKey($TargetSmtp)) { $SyncState.Mailboxes[$TargetSmtp].SubfolderId } else { $null }
    $kontaktePaths = @(Find-MailboxFoldersByDisplayNameViaShell -Smtp $TargetSmtp -DisplayName $Config.CompanySubfolder)
    if ($kontaktePaths.Count -eq 0) { $savedSubfolderId = $null }
    $destFolderId = Get-OrCreateUserContactsSubfolder -Service $userService -Recreate:$recreate -SavedFolderUniqueId $savedSubfolderId -TargetSmtp $TargetSmtp

    if ($recreate -or $isNewMailbox) {
        $mbxState = @{ Contacts = @{} }
    }
    else {
        $mbxState = $SyncState.Mailboxes[$TargetSmtp]
        if (-not $mbxState) { $mbxState = @{ Contacts = @{} } }
        if ($mbxState.Contacts -isnot [hashtable]) {
            $converted = @{}
            if ($mbxState.Contacts) {
                $mbxState.Contacts.PSObject.Properties | ForEach-Object { $converted[$_.Name] = $_.Value }
            }
            $mbxState.Contacts = $converted
        }
    }

    $masterKeyCount = if ($MasterContactsByKey) { $MasterContactsByKey.Count } else { 0 }
    $useFullMailboxCopy = $isNewMailbox -or ($Config.SyncMode -eq 'FullRefresh')
    if (-not $useFullMailboxCopy -and -not $MasterWasReset -and $masterKeyCount -gt 0 -and $ChangedKeys.Count -ge $masterKeyCount) {
        $useFullMailboxCopy = $true
    }

    if (-not $useFullMailboxCopy -and $Config.SyncMode -eq 'Incremental' -and -not $isNewMailbox) {
        $folderItemCount = Get-MailboxCompanyFolderItemCount -Smtp $TargetSmtp
        if ($folderItemCount -gt $masterKeyCount) {
            Write-Log "  [MAILBOX] Folder has $folderItemCount item(s), master has $masterKeyCount - incremental delete before republish" "DarkGray"
        }
    }

    if ($useFullMailboxCopy) {
        if (-not $AddressList -or $AddressList.Count -eq 0) {
            Write-Log "  [MAILBOX] AddressList missing - cannot apply v3 sort order for CreateItems" "Yellow"
        }
        if ([string]::IsNullOrWhiteSpace($Config.ContactSortPriorityPrefix)) {
            Write-Log "  [MAILBOX] Full publish via CreateItems (surname A-Z)" "Cyan"
        }
        else {
            Write-Log "  [MAILBOX] Full publish via CreateItems ($($Config.ContactSortPriorityPrefix) first A-Z, then surname A-Z)" "Cyan"
        }
        $mbxState = @{ Contacts = @{} }
        $clearResult = Clear-MailboxSubfolderBeforeFullPublish -UserService $userService -TargetSmtp $TargetSmtp -FolderId $destFolderId
        if ($clearResult.RecreateFolder) {
            $destFolderId = Get-OrCreateUserContactsSubfolder -Service $userService -TargetSmtp $TargetSmtp -SavedFolderUniqueId $null -Recreate:$false
        }
        else {
            $destFolderId = $clearResult.FolderId
        }

        $keys = Get-OrderedSyncKeysFromAddressList -AddressList $AddressList -FilterKeys @($MasterContactsByKey.Keys)
        Write-MailboxPublishOrderLog -AddressList $AddressList -Keys $keys
        $createResult = Sync-MailboxContactsViaCreateItems -UserService $userService -FolderId $destFolderId -AddressList $AddressList -Keys $keys -MbxState $mbxState -MasterContactsByKey $MasterContactsByKey
        $stats.CopyBatches = $createResult.Batches
        $stats.Copied = $createResult.Created
        $stats.Errors = $createResult.Errors
    }
    elseif ($Config.SyncMode -eq 'Incremental' -and -not $isNewMailbox) {
        if ($MasterWasReset) {
            Write-Log "  [MAILBOX] Master PF rebuilt - republishing $($MasterContactsByKey.Count) contact(s) (items only, keep subfolder)" "Cyan"
            $cleared = Remove-AllItemsInFolder -UserService $userService -FolderId $destFolderId
            if ($cleared -gt 0) {
                Write-Log "  [MAILBOX] Cleared $cleared item(s) after master rebuild" "DarkGray"
            }
            $mbxState.Contacts = @{}
            $keys = @(Get-OrderedSyncKeysFromAddressList -AddressList $AddressList -FilterKeys @($MasterContactsByKey.Keys))
            Write-MailboxPublishOrderLog -AddressList $AddressList -Keys $keys
            $createResult = Sync-MailboxContactsViaCreateItems -UserService $userService -FolderId $destFolderId -AddressList $AddressList -Keys $keys -MbxState $mbxState -MasterContactsByKey $MasterContactsByKey
            $stats.CopyBatches = $createResult.Batches
            $stats.Copied = $createResult.Created
            $stats.Errors = $createResult.Errors
            $mbxState.SubfolderId = $destFolderId.UniqueId
            $SyncState.Mailboxes[$TargetSmtp] = $mbxState
            Write-MailboxSubfolderDiagnostics -TargetSmtp $TargetSmtp | Out-Null
            return $stats
        }

        if ($DeletedSnapshots.Count -gt 0) {
            $snapDelete = Remove-MailboxContactsByDeletedSnapshots -UserService $userService -FolderId $destFolderId -MbxState $mbxState -DeletedSnapshots $DeletedSnapshots
            $stats.Deleted += $snapDelete.Deleted
            $stats.Errors += $snapDelete.Errors
            $folderCount = Get-MailboxCompanyFolderItemCount -Smtp $TargetSmtp
            if (($snapDelete.NotFound -gt 0) -or ($snapDelete.Deleted -lt $DeletedSnapshots.Count) -or ($folderCount -gt $MasterContactsByKey.Count)) {
                Write-Log "  [MAILBOX] Delete via snapshot incomplete (deleted=$($snapDelete.Deleted)/$($DeletedSnapshots.Count), folder=$folderCount); republishing $($MasterContactsByKey.Count) contact(s)" "Yellow"
                $republish = Invoke-MailboxFullRepublish -UserService $userService -TargetSmtp $TargetSmtp -FolderId $destFolderId -AddressList $AddressList -MasterContactsByKey $MasterContactsByKey -MbxState $mbxState
                $destFolderId = $republish.FolderId
                $stats.CopyBatches += $republish.CopyBatches
                $stats.Copied += $republish.Copied
                $stats.Errors += $republish.Errors
                $mbxState.SubfolderId = $destFolderId.UniqueId
                $SyncState.Mailboxes[$TargetSmtp] = $mbxState
                Write-MailboxSubfolderDiagnostics -TargetSmtp $TargetSmtp | Out-Null
                return $stats
            }
        }
        else {
            $staleKeys = @($mbxState.Contacts.Keys | Where-Object { -not $MasterContactsByKey.ContainsKey($_) })
            if ($staleKeys.Count -gt 0) {
                Write-Log "  [MAILBOX] Removing $($staleKeys.Count) stale mailbox contact(s) (not in master)" "Cyan"
                $removeStale = Remove-MailboxContactsNotInMaster -UserService $userService -FolderId $destFolderId -MbxState $mbxState -MasterContactsByKey $MasterContactsByKey
                $stats.Deleted += $removeStale.Deleted
                $stats.Errors += $removeStale.Errors
            }
        }

        $deletedSyncKeys = @{}
        foreach ($snap in $DeletedSnapshots) {
            if ($snap.SyncKey) { $deletedSyncKeys[$snap.SyncKey] = $true }
        }
        $changedKeysForCreate = @($ChangedKeys | Where-Object { $MasterContactsByKey.ContainsKey($_) -and -not $deletedSyncKeys.ContainsKey($_) })
        if ($changedKeysForCreate.Count -gt 0) {
            $keysToProcess = @(Get-OrderedSyncKeysFromAddressList -AddressList $AddressList -FilterKeys $changedKeysForCreate)
            if ($keysToProcess.Count -gt 50 -and $keysToProcess.Count -ge ($MasterContactsByKey.Count * 0.25) -and -not $MasterWasReset) {
                Write-Log "  [MAILBOX] Delta has $($keysToProcess.Count) keys (unexpected bulk); republishing $($MasterContactsByKey.Count) contact(s)" "Yellow"
                $republish = Invoke-MailboxFullRepublish -UserService $userService -TargetSmtp $TargetSmtp -FolderId $destFolderId -AddressList $AddressList -MasterContactsByKey $MasterContactsByKey -MbxState $mbxState
                $destFolderId = $republish.FolderId
                $stats.CopyBatches = $republish.CopyBatches
                $stats.Copied = $republish.Copied
                $stats.Errors = $republish.Errors
            }
            else {
                foreach ($key in $keysToProcess) {
                    $existing = $mbxState.Contacts[$key]
                    if ($existing -and $existing.ItemId) {
                        try {
                            $delId = New-EwsItemId -UniqueId $existing.ItemId -ChangeKey $existing.ChangeKey
                            Invoke-EwsWithRetry -OperationName "DeleteItems" -Action {
                                Invoke-EwsDeleteItems -Service $userService -ItemIds @($delId)
                            } | Out-Null
                            $stats.Deleted++
                        }
                        catch { $stats.Errors++ }
                        [void]$mbxState.Contacts.Remove($key)
                    }
                }
                Write-Log "  [MAILBOX] Incremental CreateItems for $($keysToProcess.Count) contact(s)" "Cyan"
                Write-MailboxPublishOrderLog -AddressList $AddressList -Keys $keysToProcess
                $createResult = Sync-MailboxContactsViaCreateItems -UserService $userService -FolderId $destFolderId -AddressList $AddressList -Keys $keysToProcess -MbxState $mbxState -MasterContactsByKey $MasterContactsByKey
                $stats.CopyBatches = $createResult.Batches
                $stats.Copied = $createResult.Created
                $stats.Errors += $createResult.Errors
            }
        }
        else {
            Write-Log "  [MAILBOX] Incremental: no mailbox changes" "DarkGray"
        }

        if ($Config.SyncMode -eq 'Incremental' -and -not $isNewMailbox) {
            $folderAfter = Get-MailboxCompanyFolderItemCount -Smtp $TargetSmtp
            if ($folderAfter -gt $masterKeyCount) {
                Write-Log "  [MAILBOX] Folder still has $folderAfter item(s) after incremental ops (master $masterKeyCount) - republishing" "Yellow"
                $republish = Invoke-MailboxFullRepublish -UserService $userService -TargetSmtp $TargetSmtp -FolderId $destFolderId -AddressList $AddressList -MasterContactsByKey $MasterContactsByKey -MbxState $mbxState
                $destFolderId = $republish.FolderId
                $stats.CopyBatches += $republish.CopyBatches
                $stats.Copied += $republish.Copied
                $stats.Errors += $republish.Errors
            }
        }
    }

    $mbxState.SubfolderId = $destFolderId.UniqueId
    $SyncState.Mailboxes[$TargetSmtp] = $mbxState
    $verified = Write-MailboxSubfolderDiagnostics -TargetSmtp $TargetSmtp
    if ($verified -eq 0 -and $stats.Copied -gt 0) {
        Write-Log "  [MAILBOX] Copied=$($stats.Copied) but folder shows 0 items - check subfolder path in Outlook" "Yellow"
    }
    return $stats
}

# =======================================
# MAIN
# =======================================

$startTime = Get-Date
$logFile = Join-Path $Config.LogDirectory "exchange_sync_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
$logDir = Split-Path $logFile -Parent
if (-not (Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$script:LogWriter = $logFile

try {
    Write-Log "Exchange 2016 Address Book Sync v4 (PF master, mailbox CreateItems, v3 sort order)" "Cyan"
    Write-Log "SyncMode: $($Config.SyncMode) | BatchSize: $($Config.BatchSize) | CompanySubfolder: $($Config.CompanySubfolder)" "Cyan"

    if (-not $Config.EnablePublicFolder) {
        throw "v4 requires EnablePublicFolder=true (Public Folder is the sync master)."
    }

    if ($Config.TestMode) {
        Write-Log "[TEST MODE] Production sources, test targets only" "Cyan"
    }

    $sourceUsers = Get-SourceUsers
    $addressList = Build-AddressList -SourceUsers $sourceUsers
    $areaCodeMapping = Load-AreaCodeMapping -Path $Config.AreaCodeMappingFile
    $disambiguated = Add-DuplicateNameShortcodes -AddressList $addressList -AreaCodeMapping $areaCodeMapping
    Write-Log "[INFO] Address list: $($addressList.Count) entries, $disambiguated disambiguated" "Cyan"

    $targetUsers = Get-TargetUsers
    Write-Log "[INFO] Target mailboxes: $($targetUsers.Count)" "Cyan"

    $syncState = Load-SyncState
    if ($syncState.Master.Contacts -isnot [hashtable]) {
        $syncState.Master.Contacts = @{}
    }
    if ($syncState.Mailboxes -isnot [hashtable]) {
        $syncState.Mailboxes = @{}
    }

    Initialize-Ews
    $masterResult = Sync-MasterPublicFolder -AddressList $addressList -SyncState $syncState
    if ($script:UsedPublicFolderEntryIdFallback) {
        Write-Log "[PF] Master sync used EntryId fallback. For Outlook/EWS clients, assign DefaultPublicFolderMailbox:" "Yellow"
        Write-Log ('  Set-Mailbox <user> -DefaultPublicFolderMailbox ' + $Config.PublicFolderMailboxName) "Yellow"
    }
    Write-Log "[MASTER] Created=$($masterResult.Stats.Created) Updated=$($masterResult.Stats.Updated) Deleted=$($masterResult.Stats.Deleted) Items=$($masterResult.MasterItemIds.Count)" "Green"

    $changedKeys = @()
    if ($Config.SyncMode -eq 'Incremental') {
        $changedKeys = @($masterResult.ChangedKeys)
        Write-Log "[INFO] Incremental mailbox delta keys: $($changedKeys.Count)" "Cyan"
    }

    $mailboxStats = @{ Success = 0; Failed = 0; Skipped = 0; CopyBatches = 0; Copied = 0 }
    $userIndex = 0
    foreach ($user in $targetUsers) {
        $userIndex++
        try {
            Write-Log ("[MAILBOX] ($userIndex/$($targetUsers.Count)) $($user.DisplayName) " + $user.PrimarySmtpAddress) "Cyan"
            $mbxResult = Copy-MasterItemsToMailbox `
                -TargetSmtp $user.PrimarySmtpAddress `
                -MasterItemIds $masterResult.MasterItemIds `
                -SyncState $syncState `
                -ChangedKeys $changedKeys `
                -MasterContactsByKey $syncState.Master.Contacts `
                -AddressList $addressList `
                -DeletedSnapshots $masterResult.DeletedSnapshots `
                -MasterWasReset:($masterResult.MasterWasReset)

            if ($mbxResult.Skipped) {
                $mailboxStats.Skipped++
                Write-Log "  Skipped (no changes)" "DarkGray"
            }
            else {
                $mailboxStats.Success++
                $mailboxStats.CopyBatches += $mbxResult.CopyBatches
                $mailboxStats.Copied += $mbxResult.Copied
                Write-Log "  CopyBatches=$($mbxResult.CopyBatches) Copied=$($mbxResult.Copied) Deleted=$($mbxResult.Deleted)" "Green"
            }
            Save-SyncState -State $syncState
        }
        catch {
            $mailboxStats.Failed++
            Write-Log "  Failed: $($_.Exception.Message)" "Red"
        }
    }

    Save-SyncState -State $syncState

    Write-Log "`n=== EWS Statistics ===" "Cyan"
    Write-Log "TotalEwsRequests (main thread): $($script:EwsStats.TotalRequests)" "White"
    foreach ($op in ($script:EwsStats.ByOperation.GetEnumerator() | Sort-Object Name)) {
        Write-Log "  $($op.Key): $($op.Value)" "Gray"
    }
    Write-Log "Mailbox distribution: Success=$($mailboxStats.Success) Skipped=$($mailboxStats.Skipped) Failed=$($mailboxStats.Failed) CopyBatches=$($mailboxStats.CopyBatches) ItemsCopied=$($mailboxStats.Copied)" "Cyan"

    $n = $addressList.Count
    $m = $targetUsers.Count
    $v3Estimate = $m * $n
    $v4Estimate = [math]::Ceiling($n / $Config.BatchSize) + ($m * [math]::Ceiling($n / $Config.BatchSize))
    Write-Log "Estimated heavy ops v3 ~ $v3Estimate creates | v4 ~ $v4Estimate (master batches + copy batches)" "Yellow"
    Write-Log "`nScript completed successfully." "Green"
}
catch {
    Write-Log "Script failed: $($_.Exception.Message)" "Red"
    Write-Log $_.ScriptStackTrace "Red"
    throw
}
finally {
    $duration = (Get-Date) - $startTime
    Write-Log "Duration: $($duration.ToString('hh\:mm\:ss')) | Log: $logFile" "White"
}
