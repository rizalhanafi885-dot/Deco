param(
    [string]$DocumentsRoot
)

$ProjectRoot = (Resolve-Path $PSScriptRoot).Path

if ([string]::IsNullOrWhiteSpace($DocumentsRoot)) {
    $DocumentsRoot = Join-Path $env:USERPROFILE "Documents"
}

$DocumentsRoot = [System.IO.Path]::GetFullPath($DocumentsRoot)
if (-not (Test-Path -LiteralPath $DocumentsRoot -PathType Container)) {
    New-Item -ItemType Directory -Path $DocumentsRoot -Force | Out-Null
}

$TemplatePath = Join-Path $ProjectRoot "opencode.example.json"
$ConfigDirectory = Join-Path $env:USERPROFILE ".config\opencode"
$ConfigPath = Join-Path $ConfigDirectory "opencode.json"

New-Item -ItemType Directory -Path $ConfigDirectory -Force | Out-Null

$Config = Get-Content -LiteralPath $TemplatePath -Raw | ConvertFrom-Json
$WordProjectRoot = Join-Path $ProjectRoot "Office-Word-MCP-Server"
$Config.mcp.servers.'word-document-server'.command[5] = $WordProjectRoot
$Config.mcp.servers.kitchensink4word.environment.KS4W_ALLOWED_ROOTS =
    "$ProjectRoot;$DocumentsRoot"

$Json = $Config | ConvertTo-Json -Depth 10
[System.IO.File]::WriteAllText(
    $ConfigPath,
    $Json,
    [System.Text.UTF8Encoding]::new($false)
)

Write-Host "OpenCode configuration created:"
Write-Host $ConfigPath
Write-Host "Allowed folders:"
Write-Host "- $ProjectRoot"
Write-Host "- $DocumentsRoot"
