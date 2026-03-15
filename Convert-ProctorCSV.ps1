param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [Parameter(Mandatory = $true)]
    [string]$OutputPath,

    # Use "Html" if your email template expects <br> between sessions.
    # Use "Text" if you want plain text with newlines.
    [ValidateSet("Html", "Text")]
    [string]$SessionListFormat = "Html",

    # If set, rows with blank Email will be skipped.
    [switch]$SkipBlankEmail = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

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

function Normalize-String {
    param(
        [AllowNull()]
        [string]$Value
    )

    if ($null -eq $Value) { return "" }
    return $Value.Trim()
}

function Normalize-Phone {
    param(
        [AllowNull()]
        [string]$Phone
    )

    $p = Normalize-String $Phone

    if ([string]::IsNullOrWhiteSpace($p)) { return "" }
    if ($p -ieq "None") { return "" }

    # If Excel converted to scientific notation, try to recover digits.
    # This only works if the source still preserves enough precision.
    if ($p -match '^[+-]?\d+(\.\d+)?E[+-]?\d+$') {
        try {
            $num = [decimal]::Parse($p, [System.Globalization.NumberStyles]::Float)
            $p = [string]([int64]$num)
        }
        catch {
            # Leave as-is if parsing fails.
        }
    }

    # Strip common formatting noise.
    $digits = ($p -replace '[^\d]', '')

    if ($digits.Length -eq 10) {
        return $digits
    }

    if ($digits.Length -eq 11 -and $digits.StartsWith("1")) {
        return $digits.Substring(1)
    }

    # If it is not a normal US phone shape, keep original trimmed value.
    return $p
}

function Choose-BestValue {
    param(
        [string[]]$Values
    )

    if (-not $Values) { return "" }

    $clean = $Values |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

    if (-not $clean) { return "" }

    return ($clean | Sort-Object Length -Descending | Select-Object -First 1)
}

function Build-SessionLine {
    param(
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Row
    )

    $date = Normalize-String $Row.Date
    $session = Normalize-String $Row.Session

    if ([string]::IsNullOrWhiteSpace($date) -and [string]::IsNullOrWhiteSpace($session)) {
        return ""
    }

    if ([string]::IsNullOrWhiteSpace($date)) {
        return $session
    }

    if ([string]::IsNullOrWhiteSpace($session)) {
        return $date
    }

    return "$date - $session"
}

if (-not (Test-Path -LiteralPath $InputPath)) {
    throw "Input file not found: $InputPath"
}

$delimiter = Get-Delimiter -Path $InputPath

$rows = Import-Csv -Path $InputPath -Delimiter $delimiter

if (-not $rows -or $rows.Count -eq 0) {
    throw "No data rows found in input file."
}

$skippedRows = New-Object System.Collections.Generic.List[object]

# Filter obvious junk rows and normalize into a simpler intermediate structure.
$normalizedRows = foreach ($row in $rows) {
    $date    = Normalize-String $row.Date
    $session = Normalize-String $row.Session
    $person  = Normalize-String $row.Person
    $email   = Normalize-String $row.Email
    $phone   = Normalize-Phone  $row.Phone

    # Skip totally empty rows.
    if (
        [string]::IsNullOrWhiteSpace($date) -and
        [string]::IsNullOrWhiteSpace($session) -and
        [string]::IsNullOrWhiteSpace($person) -and
        [string]::IsNullOrWhiteSpace($email) -and
        [string]::IsNullOrWhiteSpace($phone)
    ) {
        continue
    }

    if ($SkipBlankEmail -and [string]::IsNullOrWhiteSpace($email)) {
        $skippedRows.Add([pscustomobject]@{
            Reason  = "Blank Email"
            Date    = $date
            Session = $session
            Person  = $person
            Email   = $email
            Phone   = $phone
        })
        continue
    }

    [pscustomobject]@{
        Date        = $date
        Session     = $session
        Person      = $person
        Email       = $email.ToLowerInvariant()
        Phone       = $phone
        SessionLine = Build-SessionLine -Row $row
    }
}

# Group primarily by Email. If email is blank and SkipBlankEmail is off,
# fall back to Person so the row still lands somewhere.
$grouped = $normalizedRows | Group-Object {
    if (-not [string]::IsNullOrWhiteSpace($_.Email)) {
        "EMAIL::$($_.Email)"
    }
    else {
        "PERSON::$($_.Person)"
    }
}

$outputRows = foreach ($group in $grouped) {
    $items = $group.Group

    $person = Choose-BestValue -Values @($items.Person)
    $email  = Choose-BestValue -Values @($items.Email)
    $phone  = Choose-BestValue -Values @($items.Phone)

    $sessionLines =
        $items |
        ForEach-Object { $_.SessionLine } |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
        Sort-Object -Unique

    $sessionList =
        if ($SessionListFormat -eq "Html") {
            ($sessionLines -join "<br>")
        }
        else {
            ($sessionLines -join [Environment]::NewLine)
        }

    [pscustomobject]@{
        Email       = $email
        Person      = $person
        Phone       = $phone
        SessionList = $sessionList
    }
}

# Sort for stable output.
$outputRows =
    $outputRows |
    Sort-Object Person, Email

$outputRows | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

Write-Host "Wrote consolidated file: $OutputPath"
Write-Host "Input rows:  $($rows.Count)"
Write-Host "Output rows: $($outputRows.Count)"
Write-Host "Skipped rows with blank email: $($skippedRows.Count)"

if ($skippedRows.Count -gt 0) {
    $skippedPath = [System.IO.Path]::ChangeExtension($OutputPath, ".skipped.csv")
    $skippedRows | Export-Csv -Path $skippedPath -NoTypeInformation -Encoding UTF8
    Write-Host "Skipped-row report: $skippedPath"
}
