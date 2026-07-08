# ---------------------------------------------------------------
# Script setup
# ---------------------------------------------------------------
# ClientName is a label that identifies your tool to Power BI Desktop.
# Use -Silent to print the manifest and exit without prompting.

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'ClientName')]
[CmdletBinding()]
param(
    [string]$ClientName = "Test-DesktopBridge.ps1",
    [switch]$Silent
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------
# Message framing functions
# ---------------------------------------------------------------
# The bridge uses header-delimited framing (Content-Length + body)
# to send and receive JSON-RPC messages over the named pipe.

function Write-Frame {
    param(
        [Parameter(Mandatory)] [System.IO.Stream]$Stream,
        [Parameter(Mandatory)] $Payload
    )

    $json = $Payload | ConvertTo-Json -Depth 10 -Compress
    $bodyBytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $headerBytes = [System.Text.Encoding]::ASCII.GetBytes(
        "Content-Length: $($bodyBytes.Length)`r`n`r`n"
    )

    $Stream.Write($headerBytes, 0, $headerBytes.Length)
    $Stream.Write($bodyBytes, 0, $bodyBytes.Length)
    $Stream.Flush()

    Write-Host ">>> $json" -ForegroundColor DarkGray
}

function Read-Frame {
    param([Parameter(Mandatory)] [System.IO.Stream]$Stream)

    $header = ""
    while (-not $header.EndsWith("`r`n`r`n")) {
        $b = $Stream.ReadByte()
        if ($b -eq -1) { throw "Connection closed before headers were read." }
        $header += [char]$b
    }
    if ($header -notmatch "Content-Length:\s*(\d+)") {
        throw "Response is missing the Content-Length header."
    }
    $contentLength = [int]$Matches[1]

    $bodyBytes = New-Object byte[] $contentLength
    $offset = 0
    while ($offset -lt $contentLength) {
        $read = $Stream.Read($bodyBytes, $offset, $contentLength - $offset)
        if ($read -eq 0) {
            throw "Connection closed before the response body was fully read."
        }
        $offset += $read
    }

    $json = [System.Text.Encoding]::UTF8.GetString($bodyBytes)
    Write-Host "<<< $json" -ForegroundColor DarkGray
    return $json
}

# ---------------------------------------------------------------
# Method call helper
# ---------------------------------------------------------------
# Invoke-BridgeMethod builds a JSON-RPC 2.0 request, sends it,
# and prints the result. Each call gets a unique id.

$script:nextRequestId = 0
function Invoke-BridgeMethod {
    param(
        [Parameter(Mandatory)] [System.IO.Stream]$Pipe,
        [Parameter(Mandatory)] [string]$Method,
        [hashtable]$Arguments = @{}
    )

    $script:nextRequestId++
    $request = @{
        jsonrpc = "2.0"
        id      = $script:nextRequestId
        method  = $Method
        params  = @{
            args = $Arguments
        }
    }

    Write-Frame -Stream $Pipe -Payload $request
    $responseJson = Read-Frame -Stream $Pipe
    $response = $responseJson | ConvertFrom-Json

    Write-Host ""
    if ($response.PSObject.Properties.Name -contains "error") {
        Write-Host "ERROR [$($response.error.code)]: $($response.error.message)" -ForegroundColor Red
    }
    else {
        Write-Host "SUCCESS:" -ForegroundColor Green
        $response.result | ConvertTo-Json -Depth 10
    }
    Write-Host ""
}

# ---------------------------------------------------------------
# Argument conversion helper
# ---------------------------------------------------------------
# ConvertTo-HashtableTree converts JSON input (parsed by
# ConvertFrom-Json as PSCustomObject) into nested hashtables
# that Invoke-BridgeMethod can use.

function ConvertTo-HashtableTree {
    param($Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [System.Collections.IDictionary]) {
        $result = @{}
        foreach ($key in $Value.Keys) { $result[$key] = ConvertTo-HashtableTree -Value $Value[$key] }
        return $result
    }
    if ($Value -is [System.Management.Automation.PSCustomObject]) {
        $result = @{}
        foreach ($p in $Value.PSObject.Properties) { $result[$p.Name] = ConvertTo-HashtableTree -Value $p.Value }
        return $result
    }
    if ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string])) {
        return @($Value | ForEach-Object { ConvertTo-HashtableTree -Value $_ })
    }
    return $Value
}

# ---------------------------------------------------------------
# Find Power BI Desktop and connect to the pipe
# ---------------------------------------------------------------
# Each Desktop window creates its own bridge pipe. The pipe name
# includes the process ID so the script can find the right one.
# If multiple windows are open, this connects to the first one.

$desktop = Get-Process -Name "PBIDesktop" -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $desktop) {
    Write-Error "Power BI Desktop is not running. Start it before running this script."
    return
}

$pipeName = "pbi-desktop-bridge-$($desktop.Id)"

if (-not (Test-Path "\\.\pipe\$pipeName")) {
    Write-Error "Bridge pipe '$pipeName' was not found. Make sure the preview feature is enabled in Power BI Desktop options."
    return
}

Write-Host "Connecting to \\.\pipe\$pipeName (PID $($desktop.Id))" -ForegroundColor Cyan

# ---------------------------------------------------------------
# Call bridge.manifest and start the interactive loop
# ---------------------------------------------------------------
# The connection is wrapped in try/catch/finally so the pipe
# is always closed, even if an error occurs.

$pipe = $null
try {
    $pipe = New-Object System.IO.Pipes.NamedPipeClientStream(".", $pipeName, [System.IO.Pipes.PipeDirection]::InOut)
    $pipe.Connect(5000)
    Write-Host "Connected." -ForegroundColor Green
    Write-Host ""

    # Always start with bridge.manifest to discover available operations.
    Invoke-BridgeMethod -Pipe $pipe -Method "bridge.manifest"

    # Unless -Silent was passed, keep the pipe open and prompt for more calls.
    if (-not $Silent) {
        while ($true) {
            $method = Read-Host "Method (blank to quit)"
            if ([string]::IsNullOrWhiteSpace($method)) { break }

            $argsInput = Read-Host "Args JSON (blank for {})"
            $methodArgs = if ([string]::IsNullOrWhiteSpace($argsInput)) {
                @{}
            }
            else {
                ConvertTo-HashtableTree -Value ($argsInput | ConvertFrom-Json)
            }

            Invoke-BridgeMethod -Pipe $pipe -Method $method -Arguments $methodArgs
        }
    }
}
catch {
    Write-Error "Bridge call failed: $($_.Exception.Message)"
}
finally {
    if ($pipe) {
        try { $pipe.Dispose() } catch { Write-Verbose "Pipe dispose failed: $($_.Exception.Message)" }
    }
}
