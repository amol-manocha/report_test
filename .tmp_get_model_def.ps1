$ws = "9e818cab-e3c8-481c-bf38-1793992f9777"
$item = "15d41ed3-bee4-4f14-a898-b36ab248bc92"
$token = (az account get-access-token --resource "https://api.fabric.microsoft.com" --query accessToken -o tsv)
$headers = @{ Authorization = "Bearer $token"; "Content-Type" = "application/json" }

# Initiate getDefinition
$initUrl = "https://api.fabric.microsoft.com/v1/workspaces/$ws/items/$item/getDefinition?format=TMDL"
$resp = Invoke-WebRequest -Uri $initUrl -Method POST -Headers $headers -Body '{}' -UseBasicParsing
$pollUrl = $resp.Headers['Location'] | Select-Object -First 1

# Poll until complete
do {
    Start-Sleep -Seconds 2
    $poll = Invoke-RestMethod -Uri $pollUrl -Method GET -Headers $headers
} while ($poll.status -notin @('Succeeded', 'Failed'))

if ($poll.status -eq 'Failed') {
    Write-Error "getDefinition failed"
    exit 1
}

# Extract definition parts
$defParts = $poll.definition.parts
$outDir = "C:\code\report_test\.tmp_model_def"
if (Test-Path $outDir) { Remove-Item $outDir -Recurse -Force }
New-Item -ItemType Directory -Path $outDir | Out-Null

foreach ($part in $defParts) {
    $path = Join-Path $outDir $part.path
    $dir = Split-Path $path -Parent
    if ($dir -and !(Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($part.payload)) | Set-Content $path -Encoding UTF8
}

Write-Output "Model definition extracted to: $outDir"
