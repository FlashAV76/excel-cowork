param()

$ErrorActionPreference = "Stop"
$stdout = [Console]::OpenStandardOutput()

function Write-JsonResponse($json) {
    $bytes = [Text.Encoding]::UTF8.GetBytes($json + "`n")
    $stdout.Write($bytes, 0, $bytes.Length)
    $stdout.Flush()
}

while ($true) {
    try {
        $line = [Console]::In.ReadLine()
        if ($line -eq $null) { break }

        $url = "http://localhost:52000/mcp"
        $response = Invoke-RestMethod -Uri $url -Method Post -Body $line -ContentType "application/json" -TimeoutSec 10
        $json = $response | ConvertTo-Json -Compress -Depth 10
        Write-JsonResponse $json
    }
    catch {
        $err = @{ jsonrpc = "2.0"; id = $null; error = @{ code = -32603; message = $_.Exception.Message } }
        $json = $err | ConvertTo-Json -Compress
        Write-JsonResponse $json
    }
}

$stdout.Close()
