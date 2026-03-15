param(
    [Parameter(Mandatory = $true)]
    [string]$CsvPath,

    [Parameter(Mandatory = $true)]
    [string]$TemplatePath,

    [Parameter(Mandatory = $false)]
    [string]$FromAccount = "<account>",

    [Parameter(Mandatory = $false)]
    [string]$DraftCategory = "",

    [Parameter(Mandatory = $false)]
    [switch]$PreviewOnly,

    [Parameter(Mandatory = $false)]
    [switch]$SkipBlankEmail = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Normalize-String {
    param(
        [AllowNull()]
        [object]$Value
    )

    if ($null -eq $Value) { return "" }
    return ([string]$Value).Trim()
}

function Get-Delimiter {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $firstLine = Get-Content -Path $Path -TotalCount 1

    if ($firstLine -match "`t") { return "`t" }
    if ($firstLine -match ";")  { return ";" }
    return ","
}

function Replace-Placeholders {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Text,

        [Parameter(Mandatory = $true)]
        [pscustomobject]$Row
    )

    $result = $Text

    foreach ($prop in $Row.PSObject.Properties) {
        $name = $prop.Name
        $value = if ($null -eq $prop.Value) { "" } else { [string]$prop.Value }
        $token = "{{${name}}}"
        $result = $result.Replace($token, $value)
    }

    return $result
}

function Parse-Template {
    param(
        [Parameter(Mandatory = $true)]
        [string]$TemplateRaw
    )

    $normalized = $TemplateRaw -replace "`r`n", "`n"
    $parts = $normalized -split "`n", 2

    if ($parts.Count -lt 2) {
        throw "Template must start with a first line like: Subject: Your subject here"
    }

    $subjectLine = $parts[0].Trim()
    $body = $parts[1]

    if (-not $subjectLine.StartsWith("Subject:", [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "First line of template must start with 'Subject:'"
    }

    $subjectTemplate = $subjectLine.Substring(8).Trim()

    return [pscustomobject]@{
        SubjectTemplate = $subjectTemplate
        BodyTemplate    = $body
    }
}

function Get-OutlookAccount {
    param(
        [Parameter(Mandatory = $true)]
        $OutlookApp,

        [Parameter(Mandatory = $true)]
        [string]$SmtpAddress
    )

    $session = $OutlookApp.Session

    foreach ($account in $session.Accounts) {
        try {
            if ($account.SmtpAddress -and $account.SmtpAddress.Trim().ToLowerInvariant() -eq $SmtpAddress.Trim().ToLowerInvariant()) {
                return $account
            }
        }
        catch {
            # ignore account inspection errors
        }
    }

    return $null
}

function New-DraftMailItem {
    param(
        [Parameter(Mandatory = $true)]
        $OutlookApp,

        [Parameter(Mandatory = $true)]
        [string]$To,

        [Parameter(Mandatory = $true)]
        [string]$Subject,

        [Parameter(Mandatory = $true)]
        [string]$HtmlBody,

        [Parameter(Mandatory = $false)]
        $SendUsingAccount,

        [Parameter(Mandatory = $false)]
        [string]$Category = ""
    )

    $olMailItem = 0
    $mail = $OutlookApp.CreateItem($olMailItem)

    if ($SendUsingAccount) {
        try {
            $mail.SendUsingAccount = $SendUsingAccount
        }
        catch {
            Write-Warning "Could not set SendUsingAccount. Draft will use Outlook's default account behavior."
        }
    }

    $mail.To = $To
    $mail.Subject = $Subject
    $mail.HTMLBody = $HtmlBody

    if (-not [string]::IsNullOrWhiteSpace($Category)) {
        try {
            $mail.Categories = $Category
        }
        catch {
            Write-Warning "Could not set category '$Category' on draft to $To"
        }
    }

    $mail.Save()
    return $mail
}

if (-not (Test-Path -LiteralPath $CsvPath)) {
    throw "CSV file not found: $CsvPath"
}

if (-not (Test-Path -LiteralPath $TemplatePath)) {
    throw "Template file not found: $TemplatePath"
}

$delimiter = Get-Delimiter -Path $CsvPath
$rows = Import-Csv -Path $CsvPath -Delimiter $delimiter

if (-not $rows -or $rows.Count -eq 0) {
    throw "No rows found in CSV: $CsvPath"
}

$templateRaw = Get-Content -Path $TemplatePath -Raw -Encoding UTF8
$template = Parse-Template -TemplateRaw $templateRaw

try {
    $outlook = New-Object -ComObject Outlook.Application
}
catch {
    throw "Could not start Outlook. Make sure Outlook Desktop is installed and configured."
}

$targetAccount = Get-OutlookAccount -OutlookApp $outlook -SmtpAddress $FromAccount

if (-not $targetAccount) {
    Write-Warning "Outlook account '$FromAccount' was not found in the current profile."
    Write-Warning "Drafts will still be created, but Outlook may use the default sending account."
}
else {
    Write-Host "Using Outlook account: $($targetAccount.SmtpAddress)"
}

$created = 0
$skipped = 0
$errors = New-Object System.Collections.Generic.List[object]

foreach ($row in $rows) {
    $email = Normalize-String $row.Email
    $person = Normalize-String $row.Person

    if ($SkipBlankEmail -and [string]::IsNullOrWhiteSpace($email)) {
        $skipped++
        Write-Warning "Skipping row with blank Email for Person='$person'"
        continue
    }

    try {
        $subject = Replace-Placeholders -Text $template.SubjectTemplate -Row $row
        $body    = Replace-Placeholders -Text $template.BodyTemplate -Row $row

        if ($PreviewOnly) {
            Write-Host "----------------------------------------"
            Write-Host "TO: $email"
            Write-Host "SUBJECT: $subject"
            Write-Host "BODY PREVIEW:"
            Write-Host ($body -replace '<br\s*/?>', [Environment]::NewLine -replace '<[^>]+>', '')
        }
        else {
            $mail = New-DraftMailItem `
                -OutlookApp $outlook `
                -To $email `
                -Subject $subject `
                -HtmlBody $body `
                -SendUsingAccount $targetAccount `
                -Category $DraftCategory

            $created++
            Write-Host "Draft created for $email"
        }
    }
    catch {
        $errors.Add([pscustomobject]@{
            Email   = $email
            Person  = $person
            Error   = $_.Exception.Message
        })
        Write-Warning "Failed for $email : $($_.Exception.Message)"
    }
}

Write-Host ""
Write-Host "Done."
Write-Host "Drafts created: $created"
Write-Host "Rows skipped:   $skipped"
Write-Host "Errors:         $($errors.Count)"

if ($errors.Count -gt 0) {
    $errorPath = Join-Path -Path (Split-Path -Parent $CsvPath) -ChildPath "Create-OutlookDrafts.errors.csv"
    $errors | Export-Csv -Path $errorPath -NoTypeInformation -Encoding UTF8
    Write-Host "Error report written to: $errorPath"
}
