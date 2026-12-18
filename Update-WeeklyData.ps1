param(
    [Parameter(Mandatory = $true)]
    [string]$Path
)

$ErrorActionPreference = 'Stop'
$text = Get-Content -LiteralPath $Path -Raw -Encoding UTF8
# The export contains consecutive top-level JSON objects, one per month.
$json = '[' + [regex]::Replace($text.Trim(), '(?m)^}\s*(?=^\{)', '},') + ']'
$sheets = ConvertFrom-Json -InputObject $json
$rows = @(
    foreach ($sheet in $sheets) {
        $headers = @($sheet.colHead | ForEach-Object { $_[2] })
        $columns = @{}
        foreach ($name in @('Support Ticket ID', 'Ticket Created Time', 'Support Developer Module', 'Developers')) {
            $index = [array]::IndexOf($headers, $name)
            if ($index -lt 0) { throw "Missing required column: $name" }
            $columns[$name] = $index
        }
        foreach ($row in $sheet.dataText) {
            $id = ([string]$row[$columns['Support Ticket ID']][0]).Trim()
            $created = ([string]$row[$columns['Ticket Created Time']][0]).Trim()
            if (!$id -or $created -notmatch '^\d{2} (Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d{4} ') {
                throw "Invalid ticket ID or created date in weekly export: $id"
            }
            $month = $Matches[1]
            $developers = @(
                ([string]$row[$columns['Developers']][0]).Split(';') |
                    ForEach-Object { $_.Trim() } |
                    Where-Object { $_ -and $_ -notin @('Support', 'Unassigned') }
            )
            $modules = @(
                ([string]$row[$columns['Support Developer Module']][0]).Split(';') |
                    ForEach-Object { $_.Trim() }
            )
            [ordered]@{
                month = $month
                ticketId = $id
                created = $created
                modules = $modules
                developers = $developers
            }
        }
    }
)
if (!$rows.Count) { throw 'No ticket rows found. Existing shared data was not changed.' }
$output = ConvertTo-Json -InputObject $rows -Depth 8 -Compress
$output = $output.Replace('<', '\u003c').Replace('>', '\u003e').Replace('&', '\u0026')
$destination = Join-Path $PSScriptRoot 'weekly-data.js'
[System.IO.File]::WriteAllText($destination, "const SHARED_DATA = $output;`n", (New-Object System.Text.UTF8Encoding($false)))
$unique = @($rows.ticketId | Select-Object -Unique).Count
Write-Output "Generated weekly-data.js: $($rows.Count) rows, $unique unique tickets. Commit and push to publish."
