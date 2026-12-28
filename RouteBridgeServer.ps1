param(
    [Parameter(Mandatory=$true)][string]$WorkbookPath,
    [Parameter(Mandatory=$true)][string]$HtmlPath,
    [Parameter(Mandatory=$true)][string]$Token,
    [Parameter(Mandatory=$true)][int]$Port
)
$ErrorActionPreference = 'Stop'
$listener = $null
$lastActivity = Get-Date
$logPath = Join-Path (Split-Path -Parent $HtmlPath) 'RouteBridgeLog.txt'
function Write-BridgeLog([string]$message) {
    try { Add-Content -LiteralPath $logPath -Value ("{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $message) -Encoding UTF8 } catch {}
}
Write-BridgeLog ("Bridge starting; Port={0}; Workbook={1}" -f $Port, $WorkbookPath)

function Send-HttpResponse($stream, [int]$status, [string]$contentType, [string]$body) {
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)
    $statusText = if ($status -eq 200) { 'OK' } elseif ($status -eq 400) { 'Bad Request' } elseif ($status -eq 403) { 'Forbidden' } elseif ($status -eq 404) { 'Not Found' } else { 'Internal Server Error' }
    $head = "HTTP/1.1 $status $statusText`r`nContent-Type: $contentType`r`nContent-Length: $($bytes.Length)`r`nCache-Control: no-store`r`nConnection: close`r`n`r`n"
    $headBytes = [System.Text.Encoding]::ASCII.GetBytes($head)
    $stream.Write($headBytes, 0, $headBytes.Length)
    if ($bytes.Length -gt 0) { $stream.Write($bytes, 0, $bytes.Length) }
    $stream.Flush()
}

function Read-HttpRequest($stream) {
    $header = New-Object 'System.Collections.Generic.List[byte]'
    while ($true) {
        $b = $stream.ReadByte()
        if ($b -lt 0) { throw 'Connection closed before headers.' }
        $header.Add([byte]$b)
        $n = $header.Count
        if ($n -ge 4 -and $header[$n-4] -eq 13 -and $header[$n-3] -eq 10 -and $header[$n-2] -eq 13 -and $header[$n-1] -eq 10) { break }
        if ($n -gt 16384) { throw 'HTTP headers too large.' }
    }
    $headerText = [System.Text.Encoding]::ASCII.GetString($header.ToArray())
    $lines = $headerText -split "`r`n"
    $first = $lines[0] -split ' '
    if ($first.Count -lt 2) { throw 'Invalid HTTP request line.' }
    $length = 0
    foreach ($line in $lines) {
        if ($line -match '^Content-Length:\s*(\d+)') { $length = [int]$Matches[1] }
    }
    if ($length -gt 1048576) { throw 'Request body too large.' }
    $bodyBytes = New-Object byte[] $length
    $offset = 0
    while ($offset -lt $length) {
        $read = $stream.Read($bodyBytes, $offset, $length - $offset)
        if ($read -le 0) { throw 'Incomplete HTTP body.' }
        $offset += $read
    }
    return @{ Method = $first[0]; Path = $first[1]; Body = [System.Text.Encoding]::UTF8.GetString($bodyBytes) }
}

function Get-WorkbookObject {
    $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
    foreach ($book in $excel.Workbooks) {
        if ([string]::Equals([string]$book.FullName, $WorkbookPath, [System.StringComparison]::OrdinalIgnoreCase)) { return $book }
    }
    throw 'The requested Excel workbook is not open or is unavailable.'
}

try {
    $listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, $Port)
    $listener.Start()
    Write-BridgeLog 'Local bridge server is ready.'
    while ($true) {
        if (-not $listener.Pending()) {
            if (((Get-Date) - $lastActivity).TotalMinutes -gt 45) { break }
            Start-Sleep -Milliseconds 100
            continue
        }
        $client = $listener.AcceptTcpClient()
        try {
            $stream = $client.GetStream()
            $request = Read-HttpRequest $stream
            $lastActivity = Get-Date
            $path = $request.Path.Split('?')[0]

            if ($request.Method -eq 'GET' -and $path -eq '/health' -and $request.Path -eq "/health?token=$Token") {
                Send-HttpResponse $stream 200 'text/plain; charset=utf-8' 'OK'
                continue
            }
            if ($request.Method -eq 'GET' -and ($path -eq '/' -or $path -eq '/map')) {
                if (-not (Test-Path -LiteralPath $HtmlPath)) { Send-HttpResponse $stream 404 'text/plain; charset=utf-8' 'Map file was not found.'; continue }
                $page = [System.IO.File]::ReadAllText($HtmlPath, [System.Text.Encoding]::UTF8)
                Send-HttpResponse $stream 200 'text/html; charset=utf-8' $page
                continue
            }
            if ($request.Method -ne 'POST' -or -not $path.StartsWith('/api/')) {
                Send-HttpResponse $stream 404 'text/plain; charset=utf-8' 'Not found'
                continue
            }

            $data = $request.Body | ConvertFrom-Json
            if ([string]$data.token -ne $Token) { Send-HttpResponse $stream 403 'application/json; charset=utf-8' '{"ok":false,"message":"Invalid bridge token."}'; continue }
            Write-BridgeLog ("Request {0}; body={1}" -f $path, $request.Body)
            Write-BridgeLog 'Checkpoint: before Get-WorkbookObject'
            $book = Get-WorkbookObject
            Write-BridgeLog 'Checkpoint: workbook object acquired'

            switch ($path) {
                '/api/project' {
                    Write-BridgeLog ("Checkpoint: project values; latType={0}; lonType={1}" -f $data.lat.GetType().FullName, $data.lon.GetType().FullName)
                    $lat = [double]$data.lat; $lon = [double]$data.lon
                    Write-BridgeLog 'Checkpoint: project coordinates converted'
                    if ($lat -lt -90 -or $lat -gt 90 -or $lon -lt -180 -or $lon -gt 180) { throw 'Invalid project coordinates.' }
                    $newPoint = ('{0},{1}' -f $lat.ToString('0.000000',[Globalization.CultureInfo]::InvariantCulture), $lon.ToString('0.000000',[Globalization.CultureInfo]::InvariantCulture))
                    Write-BridgeLog ("Checkpoint: project point formatted as {0}" -f $newPoint)
                    $dataSheet = $book.Worksheets.Item('DATA')
                    Write-BridgeLog 'Checkpoint: DATA worksheet acquired'
                    $baseCell = $dataSheet.Range('B8')
                    Write-BridgeLog 'Checkpoint: DATA!B8 range acquired'
                    $oldValue = $baseCell.Value2
                    Write-BridgeLog ("Checkpoint: DATA!B8 current value type={0}" -f $(if ($null -eq $oldValue) { 'null' } else { $oldValue.GetType().FullName }))
                    if ([string]$oldValue -ne $newPoint) {
                        $baseCell.Formula = "'" + $newPoint
                        Write-BridgeLog 'Checkpoint: DATA!B8 updated'
                        $frmSheet = $book.Worksheets.Item('FRM')
                        $frmSheet.Range('C2:C15').ClearContents()
                        Write-BridgeLog 'Checkpoint: old route distances cleared'
                    }
                }
                '/api/target' {
                    $row = [int]$data.row; $lat = [double]$data.lat; $lon = [double]$data.lon
                    if ($row -lt 2 -or $row -gt 15) { throw 'Invalid target row.' }
                    if ($lat -lt -90 -or $lat -gt 90 -or $lon -lt -180 -or $lon -gt 180) { throw 'Invalid target coordinates.' }
                    $ws = $book.Worksheets.Item('FRM')
                    $newPoint = ('{0},{1}' -f $lat.ToString('0.000000',[Globalization.CultureInfo]::InvariantCulture), $lon.ToString('0.000000',[Globalization.CultureInfo]::InvariantCulture))
                    if ([string]$ws.Cells.Item($row, 2).Value2 -ne $newPoint -or [string]$ws.Cells.Item($row, 4).Value2 -ne [string]$data.name) {
                        $ws.Cells.Item($row, 3).ClearContents()
                    }
                    $ws.Cells.Item($row, 2).Formula = "'" + $newPoint
                    $ws.Cells.Item($row, 4).Value2 = [string]$data.name
                }
                '/api/route' {
                    $row = [int]$data.row; $km = [double]$data.distanceKm
                    if ($row -lt 2 -or $row -gt 15 -or $km -le 0 -or $km -gt 50000) { throw 'Invalid route distance.' }
                    $cell = $book.Worksheets.Item('FRM').Cells.Item($row, 3)
                    $cell.Value2 = $km
                    $cell.NumberFormat = '0.00'
                }
                '/api/delete-target' {
                    $row = [int]$data.row
                    if ($row -lt 2 -or $row -gt 15) { throw 'Invalid target row.' }
                    $ws = $book.Worksheets.Item('FRM')
                    $ws.Cells.Item($row, 2).ClearContents()
                    $ws.Cells.Item($row, 3).ClearContents()
                    $ws.Cells.Item($row, 4).ClearContents()
                }
                default { Send-HttpResponse $stream 404 'application/json; charset=utf-8' '{"ok":false,"message":"API not found."}'; continue }
            }
            Send-HttpResponse $stream 200 'application/json; charset=utf-8' '{"ok":true,"message":"Saved to Excel."}'
        }
        catch {
            $msg = [string]$_.Exception.Message
            Write-BridgeLog ("Request error {0}: {1}" -f $request.Path, $msg)
            Write-BridgeLog ("Exception type: {0}; HRESULT: {1}" -f $_.Exception.GetType().FullName, $_.Exception.HResult)
            if ($_.Exception.InnerException) { Write-BridgeLog ("Inner exception: {0}: {1}" -f $_.Exception.InnerException.GetType().FullName, $_.Exception.InnerException.Message) }
            if ($_.ScriptStackTrace) { Write-BridgeLog ("Script stack: {0}" -f $_.ScriptStackTrace.Replace("`r",' ').Replace("`n",' | ')) }
            if ($_.InvocationInfo -and $_.InvocationInfo.PositionMessage) { Write-BridgeLog ("Error position: {0}" -f $_.InvocationInfo.PositionMessage.Replace("`r",' ').Replace("`n",' | ')) }
            $safe = $msg.Replace('\','\\').Replace('"','\"').Replace("`r",' ').Replace("`n",' ')
            try { Send-HttpResponse $stream 500 'application/json; charset=utf-8' ('{"ok":false,"message":"' + $safe + '"}') } catch {}
        }
        finally {
            if ($stream) { $stream.Dispose() }
            $client.Close()
        }
    }
} catch {
    Write-BridgeLog ("Bridge startup/runtime error: " + $_.Exception.Message)
    throw
}
finally {
    Write-BridgeLog 'Bridge server stopped.'
    if ($listener) { $listener.Stop() }
}
