<#
.SYNOPSIS
    Bulk updates a single attribute for users in Entra ID (Azure AD) from a CSV file.

.DESCRIPTION
    Reads a CSV file containing user identifiers and a value to set, then updates each
    user's chosen attribute in Entra ID using Microsoft Graph PowerShell SDK.

    The attribute being updated is controlled by the -Attribute parameter, so the same
    script can update PostalCode, JobTitle, Department, OfficeLocation, etc.

.PARAMETER CsvPath
    Path to the CSV file containing user data.

.PARAMETER Attribute
    The Entra user attribute to update. This must match a parameter name on Update-MgUser.
    Common values: PostalCode, JobTitle, Department, OfficeLocation, City, State,
    Country, StreetAddress, CompanyName, EmployeeId, MobilePhone, GivenName, Surname,
    DisplayName, UsageLocation.

    Full list:
    https://learn.microsoft.com/powershell/module/microsoft.graph.users/update-mguser

.PARAMETER LogPath
    Path where the results log will be saved. Defaults to a timestamped file in the
    current directory.

.PARAMETER WhatIf
    Run the script without making actual changes (dry run).

.NOTES
    REQUIREMENTS:
        - Microsoft.Graph PowerShell module (Install-Module Microsoft.Graph -Scope CurrentUser)
        - Permissions: User.ReadWrite.All (delegated or application)
        - An account with rights to update user attributes (e.g., User Administrator)

    CSV FORMAT (header row required):
        The CSV must contain a user identifier column AND a 'Value' column.

        Identifier column: either 'UserPrincipalName' or 'UserId' (object ID).
        Value column:      must be named 'Value' regardless of which attribute you target.

        Example (updating postal codes):
            UserPrincipalName,Value
            jdoe@contoso.com,90210
            asmith@contoso.com,10001

        Example (updating job titles):
            UserPrincipalName,Value
            jdoe@contoso.com,Senior Engineer
            asmith@contoso.com,Director of Sales

    NOTES ON NON-STRING ATTRIBUTES:
        Most user attributes are strings, but a few aren't:
          - AccountEnabled  -> boolean ($true / $false)
          - BusinessPhones  -> string array
        For these, you'll need to add casting/parsing logic (see the section marked
        "VALUE COERCION" below).

.EXAMPLE
    .\Update-EntraUserAttribute.ps1 -CsvPath .\users.csv -Attribute PostalCode

.EXAMPLE
    .\Update-EntraUserAttribute.ps1 -CsvPath .\titles.csv -Attribute JobTitle -WhatIf
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path $_ -PathType Leaf })]
    [string]$CsvPath,

    [Parameter(Mandatory = $true)]
    [string]$Attribute,

    [Parameter(Mandatory = $false)]
    [string]$LogPath = ".\AttributeUpdate_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
)

# ---------------------------------------------------------
# Ensure Microsoft.Graph module is available
# ---------------------------------------------------------
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
    Write-Host "Microsoft.Graph.Users module not found. Installing..." -ForegroundColor Yellow
    try {
        Install-Module Microsoft.Graph -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    }
    catch {
        Write-Error "Failed to install Microsoft.Graph module: $_"
        exit 1
    }
}

Import-Module Microsoft.Graph.Users -ErrorAction Stop

# ---------------------------------------------------------
# Validate that -Attribute corresponds to a real Update-MgUser parameter
# ---------------------------------------------------------
$validParams = (Get-Command Update-MgUser).Parameters.Keys
if ($Attribute -notin $validParams) {
    Write-Error "'$Attribute' is not a valid parameter on Update-MgUser. Run 'Get-Help Update-MgUser -Full' to see valid attributes."
    exit 1
}

# ---------------------------------------------------------
# Connect to Microsoft Graph
# ---------------------------------------------------------
try {
    $context = Get-MgContext
    if (-not $context) {
        Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Cyan
        Connect-MgGraph -Scopes "User.ReadWrite.All" -ErrorAction Stop
    }
    else {
        Write-Host "Already connected as: $($context.Account)" -ForegroundColor Green
    }
}
catch {
    Write-Error "Failed to connect to Microsoft Graph: $_"
    exit 1
}

# ---------------------------------------------------------
# Import and validate CSV
# ---------------------------------------------------------
try {
    $users = Import-Csv -Path $CsvPath -ErrorAction Stop
}
catch {
    Write-Error "Failed to import CSV: $_"
    exit 1
}

if ($users.Count -eq 0) {
    Write-Warning "CSV file is empty. Exiting."
    exit 0
}

# Detect identifier column (UserPrincipalName or UserId)
$columns = $users[0].PSObject.Properties.Name
$identifierColumn = $null
if ($columns -contains 'UserPrincipalName') { $identifierColumn = 'UserPrincipalName' }
elseif ($columns -contains 'UserId')        { $identifierColumn = 'UserId' }
else {
    Write-Error "CSV must contain either 'UserPrincipalName' or 'UserId' column."
    exit 1
}

if ($columns -notcontains 'Value') {
    Write-Error "CSV must contain a 'Value' column holding the new value to assign."
    exit 1
}

Write-Host "`nFound $($users.Count) user(s) in CSV." -ForegroundColor Cyan
Write-Host "Identifier column : $identifierColumn"
Write-Host "Attribute to set  : $Attribute`n"

# ---------------------------------------------------------
# Process each user
# ---------------------------------------------------------
$results = New-Object System.Collections.Generic.List[object]
$successCount = 0
$failureCount = 0
$counter = 0

foreach ($row in $users) {
    $counter++
    $userIdentifier = $row.$identifierColumn
    $rawValue       = $row.Value

    Write-Progress -Activity "Updating Entra users" `
                   -Status "Processing $userIdentifier ($counter of $($users.Count))" `
                   -PercentComplete (($counter / $users.Count) * 100)

    # Skip blank rows
    if ([string]::IsNullOrWhiteSpace($userIdentifier)) {
        Write-Warning "Row $counter`: missing identifier. Skipping."
        $results.Add([pscustomobject]@{
            User      = $userIdentifier
            Attribute = $Attribute
            Value     = $rawValue
            Status    = "Skipped"
            Message   = "Missing identifier"
            Timestamp = (Get-Date).ToString('s')
        })
        $failureCount++
        continue
    }

    if ([string]::IsNullOrWhiteSpace($rawValue)) {
        Write-Warning "Row $counter ($userIdentifier): missing Value. Skipping."
        $results.Add([pscustomobject]@{
            User      = $userIdentifier
            Attribute = $Attribute
            Value     = $rawValue
            Status    = "Skipped"
            Message   = "Missing Value"
            Timestamp = (Get-Date).ToString('s')
        })
        $failureCount++
        continue
    }

    # ---------------------------------------------------------
    # VALUE COERCION
    # CSV values are always strings. Most user attributes accept strings, but a few
    # need conversion. Add cases here as needed.
    # ---------------------------------------------------------
    $value = switch ($Attribute) {
        'AccountEnabled' { [bool]::Parse($rawValue) }
        'BusinessPhones' { @($rawValue -split '\s*;\s*') }   # semicolon-separated list
        default          { $rawValue }
    }

    try {
        if ($PSCmdlet.ShouldProcess($userIdentifier, "Set $Attribute to '$rawValue'")) {

            # Build the parameters dynamically so -Attribute drives which one is set.
            $params = @{
                UserId      = $userIdentifier
                $Attribute  = $value
                ErrorAction = 'Stop'
            }
            Update-MgUser @params

            Write-Host "[OK]    $userIdentifier  ->  $rawValue" -ForegroundColor Green
            $successCount++
            $results.Add([pscustomobject]@{
                User      = $userIdentifier
                Attribute = $Attribute
                Value     = $rawValue
                Status    = "Success"
                Message   = "Updated"
                Timestamp = (Get-Date).ToString('s')
            })
        }
        else {
            $results.Add([pscustomobject]@{
                User      = $userIdentifier
                Attribute = $Attribute
                Value     = $rawValue
                Status    = "WhatIf"
                Message   = "Would update"
                Timestamp = (Get-Date).ToString('s')
            })
        }
    }
    catch {
        Write-Host "[FAIL]  $userIdentifier  ->  $($_.Exception.Message)" -ForegroundColor Red
        $failureCount++
        $results.Add([pscustomobject]@{
            User      = $userIdentifier
            Attribute = $Attribute
            Value     = $rawValue
            Status    = "Failed"
            Message   = $_.Exception.Message
            Timestamp = (Get-Date).ToString('s')
        })
    }
}

Write-Progress -Activity "Updating Entra users" -Completed

# ---------------------------------------------------------
# Save log and summary
# ---------------------------------------------------------
try {
    $results | Export-Csv -Path $LogPath -NoTypeInformation -Encoding UTF8
    Write-Host "`nLog file saved to: $LogPath" -ForegroundColor Cyan
}
catch {
    Write-Warning "Failed to save log file: $_"
}

Write-Host "`n=========== Summary ===========" -ForegroundColor Cyan
Write-Host "Attribute       : $Attribute"
Write-Host "Total processed : $($users.Count)"
Write-Host "Successful      : $successCount" -ForegroundColor Green
Write-Host "Failed/Skipped  : $failureCount" -ForegroundColor $(if ($failureCount -gt 0) { 'Red' } else { 'Gray' })
Write-Host "===============================`n" -ForegroundColor Cyan