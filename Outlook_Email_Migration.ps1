#Requires -Version 5.1
<#
.SYNOPSIS
    M365 Email to OneDrive Migration Script - v1.9.4
    Migrates emails from Exchange mailboxes (standard and in-place archive) to OneDrive in .eml format
    with a detailed folder structure: Email Archive > [Folder] > [Year] > [Month] > subject_date.eml

.DESCRIPTION
    This script connects to Exchange Online and Microsoft Graph to migrate emails from user mailboxes
    to their OneDrive storage. It supports both standard and in-place archive mailboxes with
    intelligent fallback mechanisms, resumable operations, and robust error handling.
    This version creates a nested folder structure based on the email's received date.
    It now includes options to filter emails by a 'From' and 'To' date, which are input by the user.
    Crucially, this version also includes a resume capability to prevent re-copying emails
    that have already been migrated in previous runs. The processed email IDs are now tracked
    and saved to a 'resumestate.json' file directly in your OneDrive under 'Email Archive/Logs/'.

    This updated version also generates a CSV migration report for each run and uploads it
    directly to the OneDrive 'Email Archive/Logs/' folder.

    NEW in v1.9.4:
    - NEW: Added Estimated Time Remaining (ETR) to the progress bar for both deletion processes (copied and skipped emails).
    - FIX: Corrected a bug where the migration report could show "N/A" for a deleted email's status. The report update logic is now more robust.
    - Maintained user input for email address and ETR for the copy process from previous versions.

.AUTHOR
    Email Migration Tool v1.9.4 - With Deletion ETR and Report Fix

.REQUIREMENTS
    - PowerShell 5.1 or higher
    - Exchange Online PowerShell Module v3.0+
    - Microsoft Graph PowerShell Module
    - Global Admin or appropriate permissions
    - App Registration (will guide through setup)
#>

# ============================================================================
# CONFIGURATION SECTION - MODIFY THESE VALUES FOR TESTING
# ============================================================================

# === AZURE APP REGISTRATION DETAILS ===
$Script:TenantId = ""                    # Replace with your tenant ID
$Script:ClientId = ""                    # Replace with your app registration client ID
$Script:ClientSecret = ""            # Replace with your app registration secret
$Script:CertificateThumbprint = ""                          # Optional: Use certificate instead of client secret

# === PROCESSING MODE ===
$Script:TestMode = $false                                   # Enable/disable test mode
$Script:TestModeLimit = 100                                 # Number of emails to process in test mode
$Script:TempDirectory = "$env:TEMP\EmailMigrationTemp"      # Temporary storage for email exports (still local)

# === AUTHENTICATION METHOD ===
$Script:UseInteractiveAuth = $true                         # Using interactive auth for initial testing
$Script:UseCertificateAuth = $false                        # Disable certificate auth

# === TARGET USER CONFIGURATION ===
$Script:TargetUserEmail = ""           # Enter email address here or leave blank for user input at runtime.
$Script:OneDriveRootFolder = "Email Archive"                # Root folder name in OneDrive for email content
$Script:OneDriveLogFolderName = "Logs"                      # Subfolder name in OneDriveRootFolder for logs/resume state
$Script:ResumeStateFileName = "resumestate.json"            # Name of the resume state file in OneDrive

# === DATE FILTERING (WILL BE USER INPUT) ===
# These variables will be populated by user input during script execution.
$Script:MigrationStartDate = $null
$Script:MigrationEndDate = $null

# === PROCESSING CONFIGURATION ===
$Script:BatchSize = 50                                       # Number of emails to process per batch
$Script:MaxParallelJobs = 3                                 # Maximum parallel processing jobs
$Script:ThrottleDelayMs = 1000                              # Base throttle delay in milliseconds

# === LOCAL FILE PATHS (for script's own logs only) ===
$Script:LogDirectory = "$env:USERPROFILE\EmailMigrationLogs" # Local log directory for script's execution logs

# ============================================================================
# GLOBAL VARIABLES AND MODULES
# ============================================================================

$Global:LogFile = ""
$Global:ProcessingStats = @{
    TotalEmails = 0
    ProcessedEmails = 0
    SkippedEmails = 0
    ErrorEmails = 0
    StartTime = Get-Date
}

# This HashSet will store the IDs of emails that have been successfully processed across all runs.
# Using a HashSet provides efficient O(1) average time complexity for adding and checking for existence.
$Global:ProcessedEmailIds = New-Object System.Collections.Generic.HashSet[string]

# This List will store the IDs of emails successfully copied *only in the current run*.
$Global:CopiedInThisRunEmailIds = New-Object System.Collections.Generic.List[string]

# This List will store IDs of emails skipped by the resume file in the current run.
$Global:SkippedInThisRunEmailIds = New-Object System.Collections.Generic.List[string]

# OneDrive IDs that will be determined during runtime
$Global:OneDriveRootFolderId = $null
$Global:OneDriveLogsFolderId = $null
$Global:UserDriveId = $null # New: Store the user's root drive ID here

# New: Global variable to store migration report entries
$Global:MigrationReportEntries = @()

# Required modules
$RequiredModules = @(
    @{ Name = "ExchangeOnlineManagement"; MinVersion = "3.0.0" },
    @{ Name = "Microsoft.Graph.Authentication"; MinVersion = "1.0.0" },
    @{ Name = "Microsoft.Graph.Files"; MinVersion = "1.0.0" },
    @{ Name = "Microsoft.Graph.Users"; MinVersion = "1.0.0" }
)

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

function Write-LogMessage {
    param(
        [string]$Message,
        [ValidateSet("Info", "Warning", "Error", "Success")]
        [string]$Level = "Info",
        [switch]$NoConsole
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "[$timestamp] [$Level] $Message"

    # Write to log file
    if ($Global:LogFile) {
        $logEntry | Out-File -FilePath $Global:LogFile -Append -Encoding UTF8
    }

    # Write to console with colors
    if (-not $NoConsole) {
        switch ($Level) {
            "Info" { Write-Host $logEntry -ForegroundColor White }
            "Warning" { Write-Host $logEntry -ForegroundColor Yellow }
            "Error" { Write-Host $logEntry -ForegroundColor Red }
            "Success" { Write-Host $logEntry -ForegroundColor Green }
        }
    }
}

function Initialize-LogDirectory {
    if (-not (Test-Path $Script:LogDirectory)) {
        New-Item -Path $Script:LogDirectory -ItemType Directory -Force | Out-Null
        Write-LogMessage "Created local log directory: $Script:LogDirectory" -Level "Info"
    }

    $Global:LogFile = Join-Path $Script:LogDirectory "EmailMigration_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
    Write-LogMessage "Email Migration Script Started (local log)" -Level "Info"
    Write-LogMessage "Local log file: $Global:LogFile" -Level "Info"
}

function Test-RequiredModules {
    Write-Host "Checking required PowerShell modules..." -ForegroundColor Cyan

    foreach ($module in $RequiredModules) {
        $installedModule = Get-Module -ListAvailable -Name $module.Name |
                          Where-Object { $_.Version -ge [version]$module.MinVersion } |
                          Sort-Object Version -Descending |
                          Select-Object -First 1

        if (-not $installedModule) {
            Write-LogMessage "Installing module: $($module.Name)" -Level "Warning"
            try {
                Install-Module -Name $module.Name -MinimumVersion $module.MinVersion -Force -AllowClobber -Scope CurrentUser
                Write-LogMessage "Successfully installed $($module.Name)" -Level "Success"
            }
            catch {
                Write-LogMessage "Failed to install $($module.Name): $($_.Exception.Message)" -Level "Error"
                return $false
            }
        }
        else {
            Write-LogMessage "Module $($module.Name) version $($installedModule.Version) is available" -Level "Success"
        }
    }
    return $true
}

function Connect-ToServices {
    Write-Host "Connecting to Microsoft 365 services..." -ForegroundColor Cyan

    try {
        # First, connect to Microsoft Graph
        Write-LogMessage "Connecting to Microsoft Graph..." -Level "Info"

        $body = @{
            client_id = $Script:ClientId
            client_secret = $Script:ClientSecret
            scope = "https://graph.microsoft.com/.default"
            grant_type = "client_credentials"
        }

        $tokenResponse = Invoke-RestMethod -Uri "https://login.microsoftonline.com/$Script:TenantId/oauth2/v2.0/token" -Method Post -Body $body
        $Global:GraphAccessToken = $tokenResponse.access_token
        $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }

        # Test Graph connection and get user's drive ID
        $driveInfo = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$Script:TargetUserEmail/drive" -Headers $headers -ErrorAction Stop
        $Global:UserDriveId = $driveInfo.id # Store the user's root drive ID
        Write-LogMessage "Successfully connected to Microsoft Graph. User's Drive ID: $($Global:UserDriveId)" -Level "Success"

        # Connect to Exchange Online
        Write-LogMessage "Connecting to Exchange Online..." -Level "Info"

        if ($Script:UseInteractiveAuth) {
            Write-Host "Using interactive authentication..." -ForegroundColor Yellow
            Connect-ExchangeOnline -ShowProgress $false -ErrorAction Stop
            Write-LogMessage "Successfully connected to Exchange Online using interactive authentication" -Level "Success"
        }

        return $true
    }
    catch {
        Write-LogMessage "Failed to connect to services: $($_.Exception.Message)" -Level "Error"
        return $false
    }
}

function Get-UserMailboxes {
    param([string]$UserEmail)

    Write-LogMessage "Discovering mailboxes for user: $UserEmail" -Level "Info"

    try {
        # Get primary mailbox
        $primaryMailbox = Get-Mailbox -Identity $UserEmail -ErrorAction Stop
        Write-LogMessage "Found primary mailbox: $($primaryMailbox.DisplayName)" -Level "Success"

        $mailboxes = @{
            Primary = $primaryMailbox
            Archive = $null
        }

        # Try to get archive mailbox
        try {
            $archiveMailbox = Get-Mailbox -Identity $UserEmail -Archive -ErrorAction Stop
            if ($archiveMailbox.ArchiveStatus -eq "Active") {
                $mailboxes.Archive = $archiveMailbox
                Write-LogMessage "Found active archive mailbox" -Level "Success"
            }
            else {
                Write-LogMessage "Archive mailbox exists but is not active" -Level "Warning"
            }
        }
        catch {
            Write-LogMessage "No archive mailbox found" -Level "Warning"
        }

        return $mailboxes
    }
    catch {
        Write-LogMessage "Failed to get mailboxes: $($_.Exception.Message)" -Level "Error"
        return $null
    }
}

function Get-MailboxFolders {
    param(
        [string]$UserEmail,
        [string]$MailboxType = "Primary"
    )

    Write-LogMessage "Getting folders from $MailboxType mailbox" -Level "Info"

    try {
        if ($MailboxType -eq "Archive") {
            $folders = Get-MailboxFolderStatistics -Identity $UserEmail -Archive |
                      Where-Object { $_.ItemsInFolder -gt 0 } |
                      Sort-Object Name
        }
        else {
            $folders = Get-MailboxFolderStatistics -Identity $UserEmail |
                      Where-Object { $_.ItemsInFolder -gt 0 } |
                      Sort-Object Name
        }

        Write-LogMessage "Found $($folders.Count) folders with items in $MailboxType mailbox" -Level "Success"
        return $folders
    }
    catch {
        Write-LogMessage "Failed to get folders from $MailboxType mailbox: $($_.Exception.Message)" -Level "Error"
        return @()
    }
}

function Show-FolderSelectionMenu {
    param(
        [array]$PrimaryFolders,
        [array]$ArchiveFolders
    )

    Write-Host "`n" + "="*80 -ForegroundColor Cyan
    Write-Host "MAILBOX FOLDER SELECTION" -ForegroundColor Cyan
    Write-Host "="*80 -ForegroundColor Cyan

    $allFolders = @()
    $index = 1

    if ($PrimaryFolders.Count -gt 0) {
        Write-Host "`nPRIMARY MAILBOX FOLDERS:" -ForegroundColor Green
        foreach ($folder in $PrimaryFolders) {
            Write-Host "[$index] $($folder.Name) ($($folder.ItemsInFolder) items, $($folder.FolderSize))" -ForegroundColor White
            $allFolders += @{
                Index = $index
                Name = $folder.Name
                Type = "Primary"
                ItemCount = $folder.ItemsInFolder
                FolderPath = $folder.FolderPath
                Identity = $folder.Identity
            }
            $index++
        }
    }

    if ($ArchiveFolders.Count -gt 0) {
        Write-Host "`nARCHIVE MAILBOX FOLDERS:" -ForegroundColor Green
        foreach ($folder in $ArchiveFolders) {
            Write-Host "[$index] $($folder.Name) (Archive) ($($folder.ItemsInFolder) items, $($folder.FolderSize))" -ForegroundColor White
            $allFolders += @{
                Index = $index
                Name = $folder.Name
                Type = "Archive"
                ItemCount = $folder.ItemsInFolder
                FolderPath = $folder.FolderPath
                Identity = $folder.Identity
            }
            $index++
        }
    }

    Write-Host "`nSelection Options:" -ForegroundColor Yellow
    Write-Host "- Enter folder numbers separated by commas (e.g., 1,3,5)" -ForegroundColor White
    Write-Host "- Enter 'all' to select all folders" -ForegroundColor White
    Write-Host "- Enter 'primary' to select all primary mailbox folders" -ForegroundColor White
    Write-Host "- Enter 'archive' to select all archive mailbox folders" -ForegroundColor White

    $selection = Read-Host "`nEnter your selection"

    $selectedFolders = @()

    switch ($selection.ToLower()) {
        "all" {
            $selectedFolders = $allFolders
        }
        "primary" {
            $selectedFolders = $allFolders | Where-Object { $_.Type -eq "Primary" }
        }
        "archive" {
            $selectedFolders = $allFolders | Where-Object { $_.Type -eq "Archive" }
        }
        default {
            $indices = $selection -split "," | ForEach-Object { $_.Trim() }
            foreach ($idx in $indices) {
                if ($idx -match "^\d+$" -and [int]$idx -le $allFolders.Count) {
                    $selectedFolders += $allFolders | Where-Object { $_.Index -eq [int]$idx }
                }
            }
        }
    }

    if ($selectedFolders.Count -eq 0) {
        Write-LogMessage "No valid folders selected" -Level "Warning"
        return $null
    }

    Write-Host "`nSelected folders:" -ForegroundColor Green
    foreach ($folder in $selectedFolders) {
        Write-Host "- $($folder.Name) ($($folder.Type)) - $($folder.ItemCount) items" -ForegroundColor White
    }

    $confirm = Read-Host "`nProceed with migration? (y/n)"
    if ($confirm -eq 'y' -or $confirm -eq 'Y') {
        return $selectedFolders
    }

    return $null
}

function Initialize-OneDriveStructure {
    param([string]$UserEmail)
    
    Write-LogMessage "Initializing OneDrive folder structure for root: $Script:OneDriveRootFolder" -Level "Info"
    
    try {
        if (-not $Global:UserDriveId) {
            Write-LogMessage "User's OneDrive drive ID not available. Cannot initialize structure." -Level "Error"
            return $null
        }

        $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }
        $rootItemInfo = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$UserEmail/drive/root" -Headers $headers
        $driveRootItemId = $rootItemInfo.id

        # Ensure the main OneDrive root folder for emails exists
        $rootFolder = Get-OrCreateDriveItem -ParentItemId $driveRootItemId -ItemName $Script:OneDriveRootFolder -IsFolder $true
        if (-not $rootFolder) {
            Write-LogMessage "Failed to ensure main OneDrive root folder: $Script:OneDriveRootFolder" -Level "Error"
            return $null
        }
        $Global:OneDriveRootFolderId = $rootFolder.id
        Write-LogMessage "Ensured OneDrive root folder: $Script:OneDriveRootFolder (ID: $($Global:OneDriveRootFolderId))" -Level "Success"

        # Ensure the Logs subfolder exists within the main root folder
        $logsFolder = Get-OrCreateDriveItem -ParentItemId $Global:OneDriveRootFolderId -ItemName $Script:OneDriveLogFolderName -IsFolder $true
        if (-not $logsFolder) {
            Write-LogMessage "Failed to ensure OneDrive Logs subfolder: $Script:OneDriveLogFolderName" -Level "Error"
            return $null
        }
        $Global:OneDriveLogsFolderId = $logsFolder.id
        Write-LogMessage "Ensured OneDrive Logs folder: $Script:OneDriveLogFolderName (ID: $($Global:OneDriveLogsFolderId))" -Level "Success"
        
        return $true
    }
    catch {
        Write-LogMessage "Failed to initialize overall OneDrive structure: $($_.Exception.Message)" -Level "Error"
        return $null
    }
}


function Get-EmailsFromFolder {
    param(
        [string]$UserEmail,
        [string]$FolderPath,
        [string]$MailboxType,
        [string]$FolderIdentity
    )

    Write-LogMessage "Getting emails from folder: $FolderPath ($MailboxType)" -Level "Info"

    try {
        $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }
        $folderId = Get-GraphMailFolderId -UserEmail $UserEmail -FolderPath $FolderPath -MailboxType $MailboxType

        if (-not $folderId) {
            Write-LogMessage "Could not find folder ID for path: $FolderPath" -Level "Error"
            return @()
        }

        $filter = ""
        if ($Script:MigrationStartDate) {
            $startDateUtc = ($Script:MigrationStartDate).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
            $filter += "receivedDateTime ge $startDateUtc"
        }
        if ($Script:MigrationEndDate) {
            $endDateUtc = ($Script:MigrationEndDate).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
            if ($filter) { $filter += " and " }
            $filter += "receivedDateTime le $endDateUtc"
        }

        $messages = @()
        $selectProperties = "id,subject,receivedDateTime,hasAttachments,internetMessageId"
        $uri = "https://graph.microsoft.com/v1.0/users/$UserEmail/mailFolders/$folderId/messages?`$select=$selectProperties&`$top=250"

        if ($filter) {
            $uri += "&`$filter=" + [uri]::EscapeDataString($filter)
            Write-LogMessage "Applying date filter: '$filter'" -Level "Info"
        }
		
		$nextLink = $uri

        do {
            try {
                $response = Invoke-RestMethod -Uri $nextLink -Headers $headers -Method Get
                $messages += $response.value
                $nextLink = $response.'@odata.nextLink'
                Write-LogMessage "Retrieved $($messages.Count) emails so far..." -Level "Info" -NoConsole

                if ($Script:TestMode -and $messages.Count -ge $Script:TestModeLimit) {
                    $messages = $messages | Select-Object -First $Script:TestModeLimit
                    Write-LogMessage "Test mode - limited to $Script:TestModeLimit emails" -Level "Info"
                    break
                }
                Start-Sleep -Milliseconds 100
            }
            catch {
                Write-LogMessage "Error getting messages page: $($_.Exception.Message)" -Level "Error"
                break
            }
        } while ($nextLink)

        $Global:ProcessingStats.TotalEmails += $messages.Count
        Write-LogMessage "Successfully retrieved $($messages.Count) total emails from Graph API for folder '$FolderPath'" -Level "Success"
        return $messages
    }
    catch {
        Write-LogMessage "Failed to get emails from folder '$FolderPath' using Graph API: $($_.Exception.Message)" -Level "Error"
        return @()
    }
}

function Get-GraphMailFolderId {
    param(
        [string]$UserEmail,
        [string]$FolderPath,
        [string]$MailboxType
    )

    Write-LogMessage "Attempting to find Graph folder ID for path: '$FolderPath' (MailboxType: $MailboxType)" -Level "Info"

    try {
        $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }
        $wellKnownFoldersUri = "https://graph.microsoft.com/v1.0/users/$UserEmail/mailFolders?`$top=250"
        $topLevelFoldersResponse = Invoke-RestMethod -Uri $wellKnownFoldersUri -Headers $headers
        $allMailFolders = $topLevelFoldersResponse.value
        $folderName = ($FolderPath -split '/')[-1]

        if ($MailboxType -eq "Archive") {
            $folder = $allMailFolders | Where-Object { $_.DisplayName -eq $folderName -and $_.ParentFolderId }
        } else {
            $folder = $allMailFolders | Where-Object { $_.DisplayName -eq $folderName }
        }

        if ($folder) {
            $foundFolder = $folder | Select-Object -First 1
            Write-LogMessage "Found Graph folder ID '$($foundFolder.id)' for folder '$folderName'" -Level "Success"
            return $foundFolder.id
        } else {
            Write-LogMessage "Could not find a matching Graph folder for path '$FolderPath'" -Level "Error"
            return $null
        }
    }
    catch {
        Write-LogMessage "Error finding Graph folder ID for path '$FolderPath': $($_.Exception.Message)" -Level "Error"
        return $null
    }
}

function Load-ResumeState {
    Write-LogMessage "Attempting to load resume state from OneDrive file: $Script:ResumeStateFileName in folder ID $($Global:OneDriveLogsFolderId)" -Level "Info"
    $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }
    
    $resumeFileItem = Get-OrCreateDriveItem -ParentItemId $Global:OneDriveLogsFolderId -ItemName $Script:ResumeStateFileName -IsFolder $false

    if ($resumeFileItem) {
        Write-LogMessage "Resume state file found in OneDrive. Downloading content..." -Level "Info"
        $contentUrl = "https://graph.microsoft.com/v1.0/users/$Script:TargetUserEmail/drive/items/$($resumeFileItem.id)/content"
        try {
            $response = Invoke-WebRequest -Uri $contentUrl -Headers $headers -Method Get -ErrorAction Stop
            $content = $response.Content

            if (-not ([string]::IsNullOrWhiteSpace($content))) {
                $ids = $content | ConvertFrom-Json -ErrorAction Stop
                foreach ($id in $ids) {
                    [void]$Global:ProcessedEmailIds.Add($id)
                }
                Write-LogMessage "Loaded $($Global:ProcessedEmailIds.Count) previously processed email IDs from OneDrive." -Level "Success"
            } else {
                Write-LogMessage "Resume state file in OneDrive is empty." -Level "Warning"
            }
        } catch {
            Write-LogMessage "Error downloading or parsing content of resume state file from OneDrive: $($_.Exception.Message). Starting fresh." -Level "Error"
            $Global:ProcessedEmailIds.Clear()
        }
    } else {
        Write-LogMessage "No existing resume state file found in OneDrive or path could not be resolved. Starting fresh." -Level "Info"
    }
}

function Save-ResumeState {
    if (-not $Global:OneDriveLogsFolderId) {
        Write-LogMessage "OneDrive Logs folder ID not available. Cannot save resume state to OneDrive." -Level "Error"
        return
    }

    Write-LogMessage "Saving current resume state to OneDrive file: $Script:ResumeStateFileName in folder ID $($Global:OneDriveLogsFolderId)" -Level "Info" -NoConsole
    
    try {
        $jsonContent = @($Global:ProcessedEmailIds) | ConvertTo-Json -Depth 100 -Compress
        Upload-FileContentToOneDrive -Content $jsonContent -FileName $Script:ResumeStateFileName -FolderId $Global:OneDriveLogsFolderId -UserEmail $Script:TargetUserEmail -ContentType "application/json"
        Write-LogMessage "Resume state saved to OneDrive. Total unique IDs: $($Global:ProcessedEmailIds.Count)" -Level "Success" -NoConsole
    }
    catch {
        Write-LogMessage "Error saving resume state to OneDrive: $($_.Exception.Message)" -Level "Error"
    }
}

function Upload-FileContentToOneDrive {
    param(
        [string]$Content,
        [string]$FileName,
        [string]$FolderId,
        [string]$UserEmail,
        [string]$ContentType
    )

    Write-LogMessage "Attempting to upload file '$FileName' to OneDrive folder ID '$FolderId' with content type '$ContentType'." -Level "Info" -NoConsole

    try {
        $encodedFileName = [uri]::EscapeDataString($FileName)
        $headers = @{
            Authorization = "Bearer $Global:GraphAccessToken"
            'Content-Type' = $ContentType
        }
        $uploadUrl = "https://graph.microsoft.com/v1.0/users/$UserEmail/drive/items/$FolderId/children/$encodedFileName/content"
        Invoke-RestMethod -Uri $uploadUrl -Method Put -Body $Content -Headers $headers -ErrorAction Stop
        Write-LogMessage "Successfully uploaded '$FileName' to OneDrive." -Level "Success" -NoConsole
        return $true # Return true on success
    }
    catch {
        Write-LogMessage "Failed to upload file '$FileName' to OneDrive: $($_.Exception.Message)" -Level "Error"
        # The exception will be caught by the calling function (Invoke-EmailBatch)
        throw
    }
}

function Write-MigrationReport {
    if (-not $Global:OneDriveLogsFolderId) {
        Write-LogMessage "OneDrive Logs folder ID not available. Cannot save migration report to OneDrive." -Level "Error"
        return
    }

    Write-LogMessage "Generating migration report for upload to OneDrive." -Level "Info"

    try {
        if ($Global:MigrationReportEntries.Count -gt 0) {
            # Add 'sep=,' for better Excel compatibility and join into a single string.
            # This ensures Excel (including Excel Online) correctly interprets the comma delimiter.
            $csvContentArray = $Global:MigrationReportEntries | Select-Object "Email ID", "Email Subject", "Email Date", "Copied Status", "Delete Status" | ConvertTo-Csv -NoTypeInformation -Delimiter ','
            $csvContent = '"sep=,"' + [System.Environment]::NewLine + ($csvContentArray -join [System.Environment]::NewLine)
            
            $reportFileName = "Migration Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
            Upload-FileContentToOneDrive -Content $csvContent -FileName $reportFileName -FolderId $Global:OneDriveLogsFolderId -UserEmail $Script:TargetUserEmail -ContentType "text/csv"
            Write-LogMessage "Migration report '$reportFileName' uploaded successfully with $($Global:MigrationReportEntries.Count) entries." -Level "Success"
        } else {
            Write-LogMessage "No migration report entries to save. Report file will not be created." -Level "Warning"
        }
    }
    catch {
        Write-LogMessage "Error generating or uploading migration report: $($_.Exception.Message)" -Level "Error"
    }
}

function Start-EmailMigration {
    param(
        [array]$SelectedFolders,
        [string]$UserEmail
    )

    Write-LogMessage "Starting email migration for user: $UserEmail" -Level "Info"
    
    foreach ($folder in $SelectedFolders) {
        $cleanFolderName = $folder.Name -replace '[\\/:"*?<>|]+', ''
        Write-LogMessage "Processing folder: $cleanFolderName ($($folder.Type))" -Level "Info"

        try {
            $emails = Get-EmailsFromFolder -UserEmail $UserEmail -FolderPath $folder.FolderPath -MailboxType $folder.Type -FolderIdentity $folder.Identity

            if ($emails.Count -eq 0) {
                Write-LogMessage "No emails found in folder $cleanFolderName" -Level "Warning"
                continue
            }

            Write-LogMessage "Found $($emails.Count) emails in folder $cleanFolderName" -Level "Info"
            $batches = [Math]::Ceiling($emails.Count / $Script:BatchSize)
            
            # ETR: Record the start time for processing this specific folder
            $folderProcessingStartTime = Get-Date

            for ($batchNum = 1; $batchNum -le $batches; $batchNum++) {
                $startIndex = ($batchNum - 1) * $Script:BatchSize
                $endIndex = [Math]::Min($startIndex + $Script:BatchSize - 1, $emails.Count - 1)
                $batch = $emails[$startIndex..$endIndex]

                # Pass all necessary info to the batch processing function, including the start time
                Invoke-EmailBatch -Emails $batch `
                                  -FolderName $cleanFolderName `
                                  -UserEmail $UserEmail `
                                  -OneDriveRootId $Global:OneDriveRootFolderId `
                                  -TotalEmailsInFolder $emails.Count `
                                  -BatchNumber $batchNum `
                                  -BatchStartIndex $startIndex `
                                  -FolderStartTime $folderProcessingStartTime # ETR: Pass start time
                
                Start-Sleep -Milliseconds $Script:ThrottleDelayMs
                Save-ResumeState
            }

            Write-Progress -Activity "Processing $cleanFolderName" -Completed
        }
        catch {
            Write-LogMessage "Error processing folder ${$cleanFolderName}: $($_.Exception.Message)" -Level "Error"
        }
    }

    # Final statistics
    Write-Host "`n" + "="*80 -ForegroundColor Green
    Write-Host "MIGRATION COMPLETED" -ForegroundColor Green
    Write-Host "="*80 -ForegroundColor Green
    Write-Host "Total Emails Found: $($Global:ProcessingStats.TotalEmails)" -ForegroundColor White
    Write-Host "Copied This Run: $($Global:ProcessingStats.ProcessedEmails)" -ForegroundColor Green
    Write-Host "Skipped (already migrated): $($Global:ProcessingStats.SkippedEmails)" -ForegroundColor Yellow
    Write-Host "Errors: $($Global:ProcessingStats.ErrorEmails)" -ForegroundColor Red
    Write-Host "Duration: $((Get-Date) - $Global:ProcessingStats.StartTime)" -ForegroundColor White
    Write-Host "="*80 -ForegroundColor Green
}

function Invoke-EmailBatch {
    param(
        [array]$Emails,
        [string]$FolderName,
        [string]$UserEmail,
        [string]$OneDriveRootId,
        [int]$TotalEmailsInFolder,
        [int]$BatchNumber,
        [int]$BatchStartIndex,
        [datetime]$FolderStartTime # ETR: New parameter for folder start time
    )

    Write-LogMessage "Processing batch of $($Emails.Count) emails from original folder: $FolderName" -Level "Info" -NoConsole
    $destinationFolderCache = @{}
    
    $emailCounterInBatch = 0
    foreach ($email in $Emails) {
        $emailCounterInBatch++
        $currentEmailNumber = $BatchStartIndex + $emailCounterInBatch

        # --- ETR CALCULATION ---
        $secondsRemaining = -1 # Default value for Write-Progress if ETR can't be calculated
        $etrString = "Calculating..."

        # Start calculating after a few emails for a more stable average
        if ($currentEmailNumber -gt 5) { 
            $elapsed = (Get-Date) - $FolderStartTime
            if ($elapsed.TotalSeconds -gt 0) {
                $avgSecondsPerEmail = $elapsed.TotalSeconds / $currentEmailNumber
                $remainingEmails = $TotalEmailsInFolder - $currentEmailNumber
                $secondsRemaining = [int]($avgSecondsPerEmail * $remainingEmails)
                
                if ($secondsRemaining -gt 0) {
                    $etrTimeSpan = [TimeSpan]::FromSeconds($secondsRemaining)
                    $etrString = "ETR: $($etrTimeSpan.ToString('hh\:mm\:ss'))"
                } else {
                    $etrString = "ETR: < 1 sec"
                }
            }
        }
        # --- END ETR CALCULATION ---

        # Per-email progress bar with ETR
        $activityMessage = "Processing folder: $FolderName"
        $statusMessage = "Email $currentEmailNumber of $TotalEmailsInFolder | $etrString"
        $percentComplete = ($currentEmailNumber / $TotalEmailsInFolder) * 100
        Write-Progress -Activity $activityMessage -Status $statusMessage -PercentComplete $percentComplete -SecondsRemaining $secondsRemaining

        $reportEntry = [PSCustomObject]@{
            "Email ID"       = $email.id
            "Email Subject"  = $email.subject
            "Email Date"     = ($email.receivedDateTime | Get-Date -Format "yyyy-MM-dd HH:mm:ss")
            "Copied Status"  = ""
            "Delete Status"  = "N/A" # Default status, will be updated post-migration if user chooses to delete.
        }

        if ($Global:ProcessedEmailIds.Contains($email.id)) {
            Write-LogMessage "Skipping already processed email: $($email.subject) (ID: $($email.id))" -Level "Info" -NoConsole
            $Global:ProcessingStats.SkippedEmails++
            $reportEntry."Copied Status" = "skipped (by resume file)"
            [void]$Global:SkippedInThisRunEmailIds.Add($email.id) # Track for potential deletion
            $Global:MigrationReportEntries += $reportEntry
            continue
        }

        try {
            if (-not ($email.receivedDateTime)) {
                Write-LogMessage "Skipping email with no ReceivedDateTime: $($email.subject)" -Level "Warning"
                $Global:ProcessingStats.SkippedEmails++
                $reportEntry."Copied Status" = "skipped (no date)"
                $Global:MigrationReportEntries += $reportEntry
                continue
            }
            $receivedDate = Get-Date($email.receivedDateTime)
            $year = $receivedDate.Year
            $monthNum = "{0:D2}" -f $receivedDate.Month
            $monthName = $receivedDate.ToString("MMM", [System.Globalization.CultureInfo]::InvariantCulture)
            $dateString = $receivedDate.ToString("yyyyMMdd")

            $nestedPath = "$FolderName/$year/$($monthNum) - $monthName"
            $destinationFolderId = $null

            if ($destinationFolderCache.ContainsKey($nestedPath)) {
                $destinationFolderId = $destinationFolderCache[$nestedPath]
            } else {
                $parentFolderId = $OneDriveRootId
                $pathSegments = $nestedPath -split '/'

                foreach ($segment in $pathSegments) {
                    $folderObject = Get-OrCreateDriveItem -ParentItemId $parentFolderId -ItemName $segment -IsFolder $true
                    if ($folderObject) {
                        $parentFolderId = $folderObject.id
                    } else {
                        Write-LogMessage "Could not create or find path segment '$segment' in '$nestedPath'. Skipping email '$($email.subject)'." -Level "Error"
                        $parentFolderId = $null
                        break
                    }
                }
                
                if($parentFolderId) {
                    $destinationFolderId = $parentFolderId
                    $destinationFolderCache[$nestedPath] = $destinationFolderId
                } else {
                    $Global:ProcessingStats.ErrorEmails++
                    $reportEntry."Copied Status" = "error (folder creation)"
                    $Global:MigrationReportEntries += $reportEntry
                    continue
                }
            }

            $emailContent = Get-EmailContent -MessageId $email.id -UserEmail $UserEmail
            if (-not $emailContent) {
                $Global:ProcessingStats.SkippedEmails++
                Write-LogMessage "Skipped (no content): $($email.subject)" -Level "Warning"
                $reportEntry."Copied Status" = "skipped (no content)"
                $Global:MigrationReportEntries += $reportEntry
                continue
            }

            # More robust sanitization for file names.
            $invalidChars = '[~#%&*{}\\:<>?\/|"''\(\)\[\]]'
            $sanitizedSubject = $email.subject -replace $invalidChars, '' -replace '\s+', '_'
            if ($sanitizedSubject.Length -gt 150) {
                $sanitizedSubject = $sanitizedSubject.Substring(0, 150)
            }
            if ([string]::IsNullOrWhiteSpace($sanitizedSubject)) {
                $sanitizedSubject = "No_Subject"
            }
            # Remove any leading or trailing dots and spaces, which are also invalid in filenames.
            $sanitizedSubject = $sanitizedSubject.Trim('. ')

            $baseFileName = "${sanitizedSubject}_${dateString}"
            $finalFileName = "${baseFileName}.eml"
            $counter = 1

            $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }
            $checkUrl = "https://graph.microsoft.com/v1.0/users/$UserEmail/drive/items/$destinationFolderId/children"
            $existingChildren = (Invoke-RestMethod -Uri $checkUrl -Headers $headers -ErrorAction SilentlyContinue).value | Select-Object -ExpandProperty Name

            while ($existingChildren -and ($existingChildren -contains $finalFileName)) {
                $finalFileName = "${baseFileName}_${counter}.eml"
                $counter++
            }

            # The Upload function will now throw an exception on failure, which will be caught below.
            Upload-FileContentToOneDrive -Content $emailContent -FileName $finalFileName -FolderId $destinationFolderId -UserEmail $UserEmail -ContentType "message/rfc822"

            # Only if the upload succeeds, we update the stats and lists for deletion.
            [void]$Global:ProcessedEmailIds.Add($email.id)
            [void]$Global:CopiedInThisRunEmailIds.Add($email.id)
            $Global:ProcessingStats.ProcessedEmails++
            $reportEntry."Copied Status" = "copied"
            Write-LogMessage "Processed and uploaded to '$nestedPath': $finalFileName (ID: $($email.id))" -Level "Info" -NoConsole
        }
        catch {
            # This block now catches errors from folder creation, content fetch, AND upload.
            Write-LogMessage "Error processing email $($email.subject) (ID: $($email.id)): $($_.Exception.Message)" -Level "Error"
            $Global:ProcessingStats.ErrorEmails++
            $reportEntry."Copied Status" = "error during copy"
        }
        # The report entry is always added, whether it succeeded or failed.
        $Global:MigrationReportEntries += $reportEntry
    }
}

function Get-OrCreateDriveItem {
    param(
        [string]$ParentItemId,
        [string]$ItemName,
        [boolean]$IsFolder = $true
    )

    Write-LogMessage "Attempting to get or create item '$ItemName' under parent ID '$ParentItemId' (IsFolder: $IsFolder)" -Level "Info" -NoConsole
    $headers = @{
        Authorization = "Bearer $Global:GraphAccessToken"
        'Content-Type' = 'application/json'
    }
    $childrenUrl = "https://graph.microsoft.com/v1.0/users/$Script:TargetUserEmail/drive/items/$ParentItemId/children"
    
    try {
        Write-LogMessage "Getting children for parent item: $ParentItemId" -Level "Info" -NoConsole
        $childrenResponse = Invoke-RestMethod -Uri $childrenUrl -Headers $headers -Method Get -ErrorAction Stop

        $foundItem = $null
        if ($null -ne $childrenResponse.value) {
            $foundItem = $childrenResponse.value | Where-Object { $_.name -eq $ItemName } | Select-Object -First 1
        }

        if ($foundItem) {
            Write-LogMessage "Found existing item '$ItemName' (ID: $($foundItem.id))" -Level "Success" -NoConsole
            return $foundItem
        } else {
            if (-not $IsFolder) {
                Write-LogMessage "File '$ItemName' not found. It will be created on first save/upload." -Level "Info"
                return $null
            }
            
            Write-LogMessage "Folder '$ItemName' not found. Attempting to create..." -Level "Info"
            $folderData = @{
                name = $ItemName
                folder = @{}
                '@microsoft.graph.conflictBehavior' = 'fail'
            } | ConvertTo-Json

            try {
                $newItem = Invoke-RestMethod -Uri $childrenUrl -Method Post -Body $folderData -Headers $headers -ContentType "application/json" -ErrorAction Stop
                Write-LogMessage "Created folder '$ItemName' (ID: $($newItem.id))" -Level "Success"
                return $newItem
            }
            catch {
                $errorDetail = $_.ErrorDetails.Message | ConvertFrom-Json
                Write-LogMessage "Error creating folder '$ItemName': $($errorDetail.error.message)" -Level "Error"
                return $null
            }
        }
    }
    catch {
        Write-LogMessage "Unhandled error in Get-OrCreateDriveItem for '$ItemName': $($_.Exception.Message)" -Level "Error"
        return $null
    }
}

function Get-EmailContent {
    param(
        [string]$MessageId,
        [string]$UserEmail
    )

    try {
        $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }
        $emailContent = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$UserEmail/messages/$MessageId/`$value" -Headers $headers
        return $emailContent
    }
    catch {
        Write-LogMessage "Failed to get email content for message $MessageId : $($_.Exception.Message)" -Level "Error"
        return $null
    }
}

function Remove-EmailFromMailbox {
    param(
        [string]$MessageId,
        [string]$UserEmail
    )

    Write-LogMessage "Attempting to delete email with ID: $MessageId" -Level "Info" -NoConsole

    try {
        $headers = @{ Authorization = "Bearer $Global:GraphAccessToken" }
        $deleteUrl = "https://graph.microsoft.com/v1.0/users/$UserEmail/messages/$MessageId"
        
        # A successful DELETE returns a 204 No Content response, so we don't expect command output.
        Invoke-RestMethod -Uri $deleteUrl -Method Delete -Headers $headers -ErrorAction Stop

        Write-LogMessage "Successfully deleted email with ID: $MessageId" -Level "Success" -NoConsole
        return $true
    }
    catch {
        Write-LogMessage "Failed to delete email with ID ${MessageId}: $($_.Exception.Message)" -Level "Error"
        return $false
    }
}

# ============================================================================
# MAIN EXECUTION
# ============================================================================

function Do-MigrationLoop {
    # Reset stats and current run email IDs for each new migration loop iteration
    $Global:ProcessingStats.TotalEmails = 0
    $Global:ProcessingStats.ProcessedEmails = 0
    $Global:ProcessingStats.SkippedEmails = 0
    $Global:ProcessingStats.ErrorEmails = 0
    $Global:ProcessingStats.StartTime = Get-Date # Reset start time for current run
    $Global:CopiedInThisRunEmailIds.Clear()
    $Global:SkippedInThisRunEmailIds.Clear()
    $Global:MigrationReportEntries.Clear() # Clear report entries for the new run

    # Explicitly reset script-scoped date variables for each new migration session
    $Script:MigrationStartDate = $null
    $Script:MigrationEndDate = $null

    Write-Host "`n" + "="*80 -ForegroundColor Cyan
    Write-Host "EMAIL DATE FILTERING" -ForegroundColor Cyan
    Write-Host "="*80 -ForegroundColor Cyan
    Write-Host "Enter the date range for emails to migrate (optional)." -ForegroundColor White
    Write-Host "Leave blank and press Enter for no date filter." -ForegroundColor Gray
    Write-Host "Date format:YYYY-MM-DD (e.g., 2023-01-01)" -ForegroundColor Yellow

    $startDateInput = Read-Host "Enter 'From' date (YYYY-MM-DD)"
    if (-not ([string]::IsNullOrEmpty($startDateInput))) {
        try {
            $Script:MigrationStartDate = [DateTime]::Parse($startDateInput)
            Write-LogMessage "Migration 'From' date set to: $($Script:MigrationStartDate.ToShortDateString())" -Level "Info"
        }
        catch {
            Write-LogMessage "Invalid 'From' date format. Skipping 'From' date filter. Error: $($_.Exception.Message)" -Level "Warning"
            $Script:MigrationStartDate = $null
        }
    } else {
        Write-LogMessage "No 'From' date specified. No lower bound on date filter." -Level "Info"
    }

    $endDateInput = Read-Host "Enter 'To' date (YYYY-MM-DD)"
    if (-not ([string]::IsNullOrEmpty($endDateInput))) {
        try {
            $Script:MigrationEndDate = [DateTime]::Parse($endDateInput).AddDays(1).AddTicks(-1)
            Write-LogMessage "Migration 'To' date set to: $($Script:MigrationEndDate.ToShortDateString()) (effectively end of day)" -Level "Info"
        }
        catch {
            Write-LogMessage "Invalid 'To' date format. Skipping 'To' date filter. Error: $($_.Exception.Message)" -Level "Warning"
            $Script:MigrationEndDate = $null
        }
    } else {
        Write-LogMessage "No 'To' date specified. No upper bound on date filter." -Level "Info"
    }

    if ($Script:MigrationStartDate -and $Script:MigrationEndDate -and ($Script:MigrationStartDate -gt $Script:MigrationEndDate)) {
        Write-LogMessage "'From' date cannot be after 'To' date. Date filters will be ignored." -Level "Error"
        $Script:MigrationStartDate = $null
        $Script:MigrationEndDate = $null
    }

    $mailboxes = Get-UserMailboxes -UserEmail $Script:TargetUserEmail
    if (-not $mailboxes) {
        Write-LogMessage "Failed to get user mailboxes" -Level "Error"
        return $false # Indicate failure to the calling loop
    }

    $primaryFolders = @()
    $archiveFolders = @()
    if ($mailboxes.Primary) { $primaryFolders = Get-MailboxFolders -UserEmail $Script:TargetUserEmail -MailboxType "Primary" }
    if ($mailboxes.Archive) { $archiveFolders = Get-MailboxFolders -UserEmail $Script:TargetUserEmail -MailboxType "Archive" }

    if ($primaryFolders.Count -eq 0 -and $archiveFolders.Count -eq 0) {
        Write-LogMessage "No folders with emails found" -Level "Warning"
        return $false # Indicate failure
    }

    $selectedFolders = Show-FolderSelectionMenu -PrimaryFolders $primaryFolders -ArchiveFolders $archiveFolders
    if (-not $selectedFolders) {
        Write-LogMessage "No folders selected for migration" -Level "Warning"
        return $false # Indicate failure
    }

    Start-EmailMigration -SelectedFolders $selectedFolders -UserEmail $Script:TargetUserEmail
    return $true # Indicate success
}


function Start-Main {
    try {
        Initialize-LogDirectory

        Write-Host "=== M365 Email to OneDrive Migration Tool - v1.9.4 ===" -ForegroundColor Cyan
        Write-Host "FIX: Report Accuracy | NEW: Deletion ETR - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Gray

        # --- Get Target Email from User (runs only once) ---
        while ([string]::IsNullOrWhiteSpace($Script:TargetUserEmail)) {
            $Script:TargetUserEmail = Read-Host -Prompt "Please enter the target user's email address to migrate"
            if ([string]::IsNullOrWhiteSpace($Script:TargetUserEmail)) {
                Write-Host "Email address cannot be empty. Please try again." -ForegroundColor Red
            }
        }
        Write-LogMessage "Target user email set to: $($Script:TargetUserEmail)" -Level "Info"


        if (-not (Test-RequiredModules)) {
            Write-LogMessage "Failed to install required modules" -Level "Error"
            return
        }

        if (-not (Connect-ToServices)) {
            Write-LogMessage "Failed to connect to services" -Level "Error"
            return
        }
        
        if (-not (Initialize-OneDriveStructure -UserEmail $Script:TargetUserEmail)) {
            Write-LogMessage "Critical: Could not initialize OneDrive folder structure. Exiting." -Level "Error"
            return
        }

        # Load resume state once at the beginning of the script execution
        Load-ResumeState

        $continueMigration = $true
        while ($continueMigration) {
            Write-Host "`n" + "="*80 -ForegroundColor Magenta
            Write-Host "STARTING NEW MIGRATION SESSION for $($Script:TargetUserEmail)" -ForegroundColor Magenta
            Write-Host "="*80 -ForegroundColor Magenta

            # Execute the core migration logic
            $migrationSuccessful = Do-MigrationLoop
            
            # Post-migration deletion logic for COPIED emails
            if ($Global:CopiedInThisRunEmailIds.Count -gt 0) {
                Write-Host "`n" + "="*80 -ForegroundColor Yellow
                Write-Host "POST-MIGRATION DELETION (OPTIONAL)" -ForegroundColor Yellow
                Write-Host "="*80 -ForegroundColor Yellow
                Write-Host "$($Global:CopiedInThisRunEmailIds.Count) emails were successfully copied in this session." -ForegroundColor White
                
                $deleteChoice = Read-Host "Do you want to permanently delete these COPIED emails from the source mailbox? Enter 'YES' to confirm"
                
                if ($deleteChoice -eq 'YES') {
                    Write-LogMessage "User confirmed deletion. Proceeding to delete $($Global:CopiedInThisRunEmailIds.Count) emails." -Level "Warning"
                    $deletedCount = 0
                    $totalToDelete = $Global:CopiedInThisRunEmailIds.Count
                    $deleteCounter = 0
                    $deleteStartTime = Get-Date # ETR: Start time
                    
                    foreach ($emailId in $Global:CopiedInThisRunEmailIds) {
                        $deleteCounter++

                        # --- ETR CALCULATION for Deletion ---
                        $secondsRemaining = -1
                        $etrString = "Calculating..."
                        if ($deleteCounter -gt 2) {
                            $elapsed = (Get-Date) - $deleteStartTime
                            if ($elapsed.TotalSeconds -gt 0) {
                                $avgSecondsPerItem = $elapsed.TotalSeconds / $deleteCounter
                                $remainingItems = $totalToDelete - $deleteCounter
                                $secondsRemaining = [int]($avgSecondsPerItem * $remainingItems)
                                if ($secondsRemaining -ge 0) {
                                    $etrTimeSpan = [TimeSpan]::FromSeconds($secondsRemaining)
                                    $etrString = "ETR: $($etrTimeSpan.ToString('hh\:mm\:ss'))"
                                }
                            }
                        }
                        # --- END ETR CALCULATION ---

                        $activity = "Deleting copied emails from source mailbox"
                        $status = "Deleting email $deleteCounter of $totalToDelete | $etrString"
                        $percent = ($deleteCounter / $totalToDelete) * 100
                        Write-Progress -Activity $activity -Status $status -PercentComplete $percent -SecondsRemaining $secondsRemaining

                        $reportEntryToUpdate = $Global:MigrationReportEntries | Where-Object { $_."Email ID" -eq $emailId } | Select-Object -First 1
                        
                        if (Remove-EmailFromMailbox -MessageId $emailId -UserEmail $Script:TargetUserEmail) {
                            $deletedCount++
                            if ($reportEntryToUpdate) { $reportEntryToUpdate."Delete Status" = "Deleted" }
                            else { Write-LogMessage "Report Fix: Could not find report entry for a deleted email (ID: $emailId)." -Level "Warning" }
                        } else {
                            if ($reportEntryToUpdate) { $reportEntryToUpdate."Delete Status" = "Deletion Failed" }
                            else { Write-LogMessage "Report Fix: Could not find report entry for a failed-to-delete email (ID: $emailId)." -Level "Warning" }
                        }
                    }
                    Write-Progress -Activity "Deleting copied emails from source mailbox" -Completed
                    Write-LogMessage "Deletion process completed. Successfully deleted $deletedCount of $totalToDelete emails." -Level "Success"
                } else {
                    Write-LogMessage "User chose not to delete COPIED emails. Updating report accordingly." -Level "Info"
                    foreach ($emailId in $Global:CopiedInThisRunEmailIds) {
                        $reportEntryToUpdate = $Global:MigrationReportEntries | Where-Object { $_."Email ID" -eq $emailId } | Select-Object -First 1
                        if ($reportEntryToUpdate) { $reportEntryToUpdate."Delete Status" = "Not Deleted (User Choice)" }
                    }
                }
            }

            # POST-MIGRATION DELETION LOGIC FOR SKIPPED EMAILS
            if ($Global:SkippedInThisRunEmailIds.Count -gt 0) {
                Write-Host "`n" + "="*80 -ForegroundColor Yellow
                Write-Host "DELETION FOR SKIPPED EMAILS (OPTIONAL)" -ForegroundColor Yellow
                Write-Host "="*80 -ForegroundColor Yellow
                Write-Host "$($Global:SkippedInThisRunEmailIds.Count) emails were skipped because they were already migrated in a previous session." -ForegroundColor White
                
                $deleteSkippedChoice = Read-Host "Do you want to delete the skipped emails by the resume file: Enter 'YES' to confirm"
                
                if ($deleteSkippedChoice -eq 'YES') {
                    Write-LogMessage "User confirmed deletion for SKIPPED emails. Proceeding to delete $($Global:SkippedInThisRunEmailIds.Count) emails." -Level "Warning"
                    $deletedSkippedCount = 0
                    $totalSkippedToDelete = $Global:SkippedInThisRunEmailIds.Count
                    $deleteSkippedCounter = 0
                    $deleteSkippedStartTime = Get-Date # ETR: Start time
                    
                    foreach ($emailId in $Global:SkippedInThisRunEmailIds) {
                        $deleteSkippedCounter++
                        
                        # --- ETR CALCULATION for Deletion ---
                        $secondsRemaining = -1
                        $etrString = "Calculating..."
                        if ($deleteSkippedCounter -gt 2) {
                            $elapsed = (Get-Date) - $deleteSkippedStartTime
                            if ($elapsed.TotalSeconds -gt 0) {
                                $avgSecondsPerItem = $elapsed.TotalSeconds / $deleteSkippedCounter
                                $remainingItems = $totalSkippedToDelete - $deleteSkippedCounter
                                $secondsRemaining = [int]($avgSecondsPerItem * $remainingItems)
                                if ($secondsRemaining -ge 0) {
                                    $etrTimeSpan = [TimeSpan]::FromSeconds($secondsRemaining)
                                    $etrString = "ETR: $($etrTimeSpan.ToString('hh\:mm\:ss'))"
                                }
                            }
                        }
                        # --- END ETR CALCULATION ---

                        $activity = "Deleting skipped emails from source mailbox"
                        $status = "Deleting email $deleteSkippedCounter of $totalSkippedToDelete | $etrString"
                        $percent = ($deleteSkippedCounter / $totalSkippedToDelete) * 100
                        Write-Progress -Activity $activity -Status $status -PercentComplete $percent -SecondsRemaining $secondsRemaining

                        $reportEntryToUpdate = $Global:MigrationReportEntries | Where-Object { $_."Email ID" -eq $emailId } | Select-Object -First 1
                        
                        if (Remove-EmailFromMailbox -MessageId $emailId -UserEmail $Script:TargetUserEmail) {
                            $deletedSkippedCount++
                            if ($reportEntryToUpdate) { $reportEntryToUpdate."Delete Status" = "Deleted (from Skipped)" }
                            else { Write-LogMessage "Report Fix: Could not find report entry for a deleted (skipped) email (ID: $emailId)." -Level "Warning" }
                        } else {
                            if ($reportEntryToUpdate) { $reportEntryToUpdate."Delete Status" = "Deletion Failed (from Skipped)" }
                            else { Write-LogMessage "Report Fix: Could not find report entry for a failed-to-delete (skipped) email (ID: $emailId)." -Level "Warning" }
                        }
                    }
                    Write-Progress -Activity "Deleting skipped emails from source mailbox" -Completed
                    Write-LogMessage "Deletion process for SKIPPED emails completed. Successfully deleted $deletedSkippedCount of $totalSkippedToDelete emails." -Level "Success"
                } else {
                    Write-LogMessage "User chose not to delete SKIPPED emails. Updating report accordingly." -Level "Info"
                    foreach ($emailId in $Global:SkippedInThisRunEmailIds) {
                        $reportEntryToUpdate = $Global:MigrationReportEntries | Where-Object { $_."Email ID" -eq $emailId } | Select-Object -First 1
                        if ($reportEntryToUpdate) { 
                            $reportEntryToUpdate."Delete Status" = "Not Deleted (User Choice)" 
                        }
                    }
                }
            }

            if($Global:OneDriveLogsFolderId) {
                Save-ResumeState
            }
            
            # Save and upload the migration report, which now contains the delete status
            Write-MigrationReport

            # Ask the user if they want to copy more emails
            $copyMore = Read-Host "`nDo you want to copy more emails? (y/n)"
            if ($copyMore -ne 'y' -and $copyMore -ne 'Y') {
                $continueMigration = $false
            }
        } # End of while loop

    }
    catch {
        Write-LogMessage "Critical error in main execution: $($_.Exception.Message)" -Level "Error"
        Write-LogMessage "Stack trace: $($_.ScriptStackTrace)" -Level "Error"
    }
    finally {
        try {
            # Disconnect only when the user chooses to stop
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
            Write-LogMessage "Disconnected from Exchange Online" -Level "Info"
        }
        catch {
            # Ignore disconnection errors during cleanup
        }
    }
}

# Start the script
Start-Main
