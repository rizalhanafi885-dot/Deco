param(
    [string]$DocumentsRoot
)

$ProjectRoot = (Resolve-Path $PSScriptRoot).Path
Set-Location $ProjectRoot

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

$RequiredCommands = @("uv", "uvx")
foreach ($CommandName in $RequiredCommands) {
    if (-not (Get-Command $CommandName -ErrorAction SilentlyContinue)) {
        Write-Error "Required command '$CommandName' was not found. Install uv: winget install --id=astral-sh.uv -e"
        exit 1
    }
}

if (Test-Path -LiteralPath $ConfigPath) {
    $Config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
} else {
    $Config = [pscustomobject]@{}
}

if (-not $Config.mcp) {
    $Config | Add-Member -NotePropertyName "mcp" -NotePropertyValue ([pscustomobject]@{})
}
if (-not $Config.mcp.servers) {
    $Config.mcp | Add-Member -NotePropertyName "servers" -NotePropertyValue ([pscustomobject]@{})
}

$Template = Get-Content -LiteralPath $TemplatePath -Raw | ConvertFrom-Json
$WordProjectRoot = Join-Path $ProjectRoot "Office-Word-MCP-Server"
$WordServer = $Template.mcp.servers.'word-document-server'
$WordServer.command[5] = $WordProjectRoot
$SinkServer = $Template.mcp.servers.kitchensink4word
$SinkServer.environment.KS4W_ALLOWED_ROOTS = "$ProjectRoot;$DocumentsRoot"

if ($Config.mcp.servers.PSObject.Properties.Name -contains "word-document-server") {
    $Config.mcp.servers.'word-document-server' = $WordServer
} else {
    $Config.mcp.servers | Add-Member -NotePropertyName "word-document-server" -NotePropertyValue $WordServer
}
if ($Config.mcp.servers.PSObject.Properties.Name -contains "kitchensink4word") {
    $Config.mcp.servers.kitchensink4word = $SinkServer
} else {
    $Config.mcp.servers | Add-Member -NotePropertyName "kitchensink4word" -NotePropertyValue $SinkServer
}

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
