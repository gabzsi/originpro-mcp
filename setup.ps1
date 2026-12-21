[CmdletBinding()]
param(
    [switch]$UseSystemPython,
    [string]$PythonExe = "",
    [switch]$SkipKnowledge
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $RepoRoot

function Resolve-BasePython {
    param([string]$Requested)
    if ($Requested) {
        return $Requested
    }
    if (Get-Command py -ErrorAction SilentlyContinue) {
        return "py"
    }
    if (Get-Command python -ErrorAction SilentlyContinue) {
        return "python"
    }
    throw "Python 3.10+ was not found on PATH. Install Python or pass -PythonExe."
}

$BasePython = Resolve-BasePython -Requested $PythonExe
$TargetPython = $null

if ($UseSystemPython) {
    if ($BasePython -eq "py") {
        $TargetPython = (& py -3 -c "import sys; print(sys.executable)").Trim()
    } else {
        $TargetPython = (Get-Command $BasePython).Source
    }
} else {
    $VenvDir = Join-Path $RepoRoot ".venv"
    $VenvPython = Join-Path $VenvDir "Scripts\python.exe"
    if (-not (Test-Path $VenvPython)) {
        Write-Host "Creating virtual environment in $VenvDir..."
        if ($BasePython -eq "py") {
            & py -3 -m venv $VenvDir
        } else {
            & $BasePython -m venv $VenvDir
        }
        if ($LASTEXITCODE -ne 0) {
            throw "Failed to create virtual environment."
        }
    }
    $TargetPython = $VenvPython
}

Write-Host "Using Python: $TargetPython"
& $TargetPython -c "import sys; assert sys.version_info >= (3, 10), f'Python 3.10+ required, got {sys.version}'"
if ($LASTEXITCODE -ne 0) {
    throw "Python 3.10+ is required."
}

Write-Host "Installing originpro-mcp in editable mode..."
& $TargetPython -m pip install --upgrade pip
if ($LASTEXITCODE -ne 0) {
    throw "Failed to upgrade pip."
}
& $TargetPython -m pip install -e $RepoRoot
if ($LASTEXITCODE -ne 0) {
    throw "Failed to install originpro-mcp."
}

$KnowledgeScript = Join-Path $RepoRoot "scripts\update_knowledge.py"
if ($SkipKnowledge) {
    Write-Host "Skipping local knowledge corpus update (-SkipKnowledge)."
} else {
    if (Test-Path $KnowledgeScript) {
        Write-Host "Updating local knowledge corpus..."
        & $TargetPython -B $KnowledgeScript
        if ($LASTEXITCODE -ne 0) {
            Write-Warning "Knowledge bundle build reported an error, but setup will continue."
        }
    }
}

function ConvertTo-TomlString {
    param([Parameter(Mandatory = $true)][string]$Value)

    $escaped = $Value.Replace('\', '\\').Replace('"', '\"')
    return '"' + $escaped + '"'
}

$LocalDir = Join-Path $RepoRoot ".local"
if (-not (Test-Path $LocalDir)) {
    New-Item -ItemType Directory -Path $LocalDir | Out-Null
}

$Utf8NoBom = [System.Text.UTF8Encoding]::new($false)
$ExampleConfigPath = Join-Path $LocalDir "mcp-config.example.json"
$CodexConfigPath = Join-Path $LocalDir "mcp-config.codex.toml"

$ConfigObj = [ordered]@{
    mcpServers = [ordered]@{
        originpro = [ordered]@{
            command = $TargetPython
            args = @("-B", "-m", "originpro_mcp")
            cwd = $RepoRoot
            env = [ordered]@{
                PYTHONDONTWRITEBYTECODE = "1"
                ORIGIN_TOOL_PROFILE = "analyze"
                ORIGIN_STRICT_PREFLIGHT = "1"
                # Optional: restrict file access to semicolon-separated folders
                # ORIGIN_ALLOWED_DIRS = "C:\Path\To\Data"
            }
        }
    }
}

$ConfigJson = $ConfigObj | ConvertTo-Json -Depth 6
[System.IO.File]::WriteAllText($ExampleConfigPath, $ConfigJson + "`r`n", $Utf8NoBom)

$TomlCommand = ConvertTo-TomlString -Value $TargetPython
$TomlCwd = ConvertTo-TomlString -Value $RepoRoot
$CodexConfig = @(
    "[mcp_servers.originpro]",
    "command = $TomlCommand",
    'args = ["-B", "-m", "originpro_mcp"]',
    "cwd = $TomlCwd",
    '# Optional: add ORIGIN_ALLOWED_DIRS = "C:\\Path\\To\\Data" (semicolon-separated) to scope file access.',
    'env = { PYTHONDONTWRITEBYTECODE = "1", ORIGIN_TOOL_PROFILE = "analyze", ORIGIN_STRICT_PREFLIGHT = "1" }',
    ""
) -join "`r`n"
[System.IO.File]::WriteAllText($CodexConfigPath, $CodexConfig, $Utf8NoBom)

Write-Host ""
Write-Host "Setup complete. The local MCP configuration examples are:"
Write-Host "  Codex TOML:   $CodexConfigPath"
Write-Host "  Generic JSON: $ExampleConfigPath"
Write-Host "Copy the matching server entry into your MCP host configuration; setup did not edit host settings."
Write-Host "This script did not start OriginPro."
