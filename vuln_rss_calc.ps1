# ============================
# Resource Protection Calculator
# ============================

# Silence verbose/debug output
$VerbosePreference = 'SilentlyContinue'
$DebugPreference   = 'SilentlyContinue'

# Map resource names to display colors
$resourceColors = @{
    "Food"  = "Yellow"
    "Wood"  = "DarkYellow"
    "Stone" = "Gray"
    "Iron"  = "DarkGray"
}

# Function to get input in decimals and convert to full number
function Get-DecimalInput($resource, $type) {
    $value = Read-Host "$type $resource (in millions, e.g., 30.7)"
    return [double]$value * 1000000
}

# Main input collection
$resources = @("Food","Wood","Stone","Iron")
$resultList = @()

foreach ($res in $resources) {
    $total     = Get-DecimalInput $res "Total on hand"
    $shielded  = Get-DecimalInput $res "Shielded"
    $protected = Get-DecimalInput $res "Protected (buildings/research)"

    $totalProtected = $shielded + $protected
    $vulnerable = $total - $totalProtected

    $resultList += [PSCustomObject]@{
        Resource       = $res
        TotalOnHand    = $total
        Shielded       = $shielded
        Protected      = $protected
        TotalProtected = $totalProtected
        Vulnerable     = $vulnerable
    }
}

# Print colored table
Write-Host "`n=== Resource Protection Results ===`n"
foreach ($res in $resultList) {
    # Resource name in its color
    Write-Host -NoNewline ($res.Resource.PadRight(8)) -ForegroundColor $resourceColors[$res.Resource]

    # Numeric columns in default color
    Write-Host -NoNewline (" | Total: {0,12:N0}" -f $res.TotalOnHand)
    Write-Host -NoNewline (" | Shielded: {0,12:N0}" -f $res.Shielded)
    Write-Host -NoNewline (" | Protected: {0,12:N0}" -f $res.Protected)
    Write-Host -NoNewline (" | Total Protected: {0,12:N0}" -f $res.TotalProtected)

    # Vulnerable column with conditional color
    $vColor = if ($res.Vulnerable -gt 0) { "Red" } else { "Green" }
    Write-Host (" | Vulnerable: {0,12:N0}" -f $res.Vulnerable) -ForegroundColor $vColor
}

# Optional: Excel export (requires Excel installed)
<#
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Add()
$sheet = $workbook.Sheets.Item(1)
$sheet.Name = "Resource Protection"

# Headers
$headers = "Resource","Total On Hand","Shielded","Protected (Buildings/Research)","Total Protected","Vulnerable"
for ($i=0; $i -lt $headers.Count; $i++) {
    $sheet.Cells.Item(1, $i+1).Value2 = $headers[$i]
    $sheet.Cells.Item(1, $i+1).Font.Bold = $true
}

# Populate data
$row = 2
foreach ($res in $resultList) {
    $sheet.Cells.Item($row, 1).Value2 = $res.Resource
    $sheet.Cells.Item($row, 2).Value2 = $res.TotalOnHand
    $sheet.Cells.Item($row, 3).Value2 = $res.Shielded
    $sheet.Cells.Item($row, 4).Value2 = $res.Protected
    $sheet.Cells.Item($row, 5).Value2 = $res.TotalProtected
    $sheet.Cells.Item($row, 6).Value2 = $res.Vulnerable
    $row++
}

$savePath = "$PSScriptRoot\resource_protection.xlsx"
$workbook.SaveAs($savePath)
$excel.Quit()
Write-Host "`nExcel file saved to $savePath"
#>
