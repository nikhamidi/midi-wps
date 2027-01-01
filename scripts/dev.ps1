# Input: start parameters and local environment
# Output: dev service start logs and status
# Pos: Windows dev environment start script. If you change this file, update this header and the README in its folder.
# WPS-Claude-Skills dev environment start script (Windows PowerShell)
# Original author: Laowang
# Starts the MCP Server and the WPS add-in dev service together
# Usage: .\scripts\dev.ps1

#Requires -Version 5.1

param(
    [switch]$McpOnly,      # start only the MCP Server
    [switch]$AddonOnly,    # start only the WPS add-in
    [switch]$Watch,        # enable watch mode
    [int]$McpPort = 0,     # MCP Server port (0 = use stdio)
    [int]$AddonPort = 58080 # WPS add-in HTTP port
)

# Colour output
function Write-ColorOutput {
    param([string]$Message, [string]$Color = "White")
    Write-Host $Message -ForegroundColor $Color
}

function Write-Success { Write-ColorOutput $args[0] "Green" }
function Write-Warning { Write-ColorOutput $args[0] "Yellow" }
function Write-Error { Write-ColorOutput $args[0] "Red" }
function Write-Info { Write-ColorOutput $args[0] "Cyan" }
function Write-Mcp { Write-ColorOutput "[MCP] $($args[0])" "Magenta" }
function Write-Addon { Write-ColorOutput "[ADDON] $($args[0])" "Blue" }

# Print the Banner
function Show-Banner {
    Write-Host ""
    Write-Host "╔═══════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
    Write-Host "║         WPS-Claude-Skills Dev Environment                        ║" -ForegroundColor Cyan
    Write-Host "╚═══════════════════════════════════════════════════════════╝" -ForegroundColor Cyan
    Write-Host ""
}

# Get the project root
function Get-ProjectRoot {
    $scriptPath = $PSScriptRoot
    return (Get-Item $scriptPath).Parent.FullName
}

$ProjectRoot = Get-ProjectRoot

# Check whether a process uses the port
function Test-PortInUse {
    param([int]$Port)

    $connection = Get-NetTCPConnection -LocalPort $Port -ErrorAction SilentlyContinue
    return $null -ne $connection
}

# Stop running processes
function Stop-ExistingProcesses {
    Write-Info "Checking for running processes..."

    # Check MCP Server
    $nodeProcesses = Get-Process -Name "node" -ErrorAction SilentlyContinue
    foreach ($proc in $nodeProcesses) {
        try {
            $cmdLine = (Get-CimInstance Win32_Process -Filter "ProcessId = $($proc.Id)").CommandLine
            if ($cmdLine -match "wps-office-mcp") {
                Write-Warning "MCP Server already running (PID: $($proc.Id)), stopping it..."
                Stop-Process -Id $proc.Id -Force
            }
        }
        catch {}
    }

    # Check whether the port is in use
    if (Test-PortInUse -Port $AddonPort) {
        Write-Warning "Port $AddonPort is in use"
        Write-Info "Trying to free the port..."

        $connection = Get-NetTCPConnection -LocalPort $AddonPort -ErrorAction SilentlyContinue
        if ($connection) {
            $proc = Get-Process -Id $connection.OwningProcess -ErrorAction SilentlyContinue
            if ($proc) {
                Write-Warning "Stopping the process that uses the port: $($proc.Name) (PID: $($proc.Id))"
                Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
                Start-Sleep -Seconds 1
            }
        }
    }
}

# Start the MCP Server
function Start-McpServer {
    $mcpPath = Join-Path $ProjectRoot "wps-office-mcp"

    if (-not (Test-Path $mcpPath)) {
        Write-Error "MCP Server folder does not exist: $mcpPath"
        return $null
    }

    $packageJson = Join-Path $mcpPath "package.json"
    if (-not (Test-Path $packageJson)) {
        Write-Error "MCP Server package.json does not exist"
        return $null
    }

    Write-Mcp "Start the MCP Server..."
    Write-Mcp "Folder: $mcpPath"

    # Set environment variables
    $env:WPS_ADDON_PORT = $AddonPort
    $env:NODE_ENV = "development"

    # Start command
    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = "cmd.exe"
    $startInfo.WorkingDirectory = $mcpPath

    if ($Watch) {
        $startInfo.Arguments = "/c npm run dev"
        Write-Mcp "Mode: watch (npm run dev)"
    }
    else {
        $startInfo.Arguments = "/c npm start"
        Write-Mcp "Mode: normal (npm start)"
    }

    $startInfo.UseShellExecute = $true
    $startInfo.CreateNoWindow = $false

    try {
        $process = [System.Diagnostics.Process]::Start($startInfo)
        Write-Success "MCP Server started (PID: $($process.Id))"
        return $process
    }
    catch {
        Write-Error "MCP Server failed to start: $_"
        return $null
    }
}

# Start the WPS add-in dev server
function Start-WpsAddon {
    $addonPath = Join-Path $ProjectRoot "wps-claude-addon"

    if (-not (Test-Path $addonPath)) {
        Write-Warning "WPS add-in folder does not exist: $addonPath"
        Write-Warning "Skipping the add-in. Make sure it is loaded in WPS"
        return $null
    }

    Write-Addon "WPS add-in configuration..."
    Write-Addon "Folder: $addonPath"
    Write-Addon "HTTP port: $AddonPort"

    # Check for a dev server script
    $packageJson = Join-Path $addonPath "package.json"
    if (Test-Path $packageJson) {
        $startInfo = New-Object System.Diagnostics.ProcessStartInfo
        $startInfo.FileName = "cmd.exe"
        $startInfo.WorkingDirectory = $addonPath
        $startInfo.Arguments = "/c npm run dev"
        $startInfo.UseShellExecute = $true
        $startInfo.CreateNoWindow = $false

        try {
            $process = [System.Diagnostics.Process]::Start($startInfo)
            Write-Success "WPS add-in dev server started (PID: $($process.Id))"
            return $process
        }
        catch {
            Write-Warning "WPS add-in dev server failed to start: $_"
        }
    }
    else {
        Write-Info "WPS add-in has no separate dev server"
        Write-Info "Load the add-in manually in WPS"
    }

    return $null
}

# Show help
function Show-Help {
    Write-Host ""
    Write-Info "Help:"
    Write-Host ""
    Write-Host "  Common commands:" -ForegroundColor White
    Write-Host "    .\scripts\dev.ps1              # start the full dev environment"
    Write-Host "    .\scripts\dev.ps1 -McpOnly     # start only the MCP Server"
    Write-Host "    .\scripts\dev.ps1 -Watch       # enable watch mode"
    Write-Host ""
    Write-Host "  Test the connection:" -ForegroundColor White
    Write-Host "    curl http://localhost:$AddonPort/ping"
    Write-Host ""
    Write-Host "  View logs:" -ForegroundColor White
    Write-Host "    # MCP Server logs are printed to the console"
    Write-Host "    # WPS add-in logs: %APPDATA%\kingsoft\wps\jsaddins\logs\"
    Write-Host ""
    Write-Host "  Stop the services:" -ForegroundColor White
    Write-Host "    Ctrl+C or close the console window"
    Write-Host ""
}

# Main function
function Start-DevEnvironment {
    Show-Banner

    # Stop running processes
    Stop-ExistingProcesses

    Write-Host ""
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan
    Write-Info "Starting the dev environment..."
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan
    Write-Host ""

    $processes = @()

    # Start the MCP Server
    if (-not $AddonOnly) {
        $mcpProcess = Start-McpServer
        if ($mcpProcess) {
            $processes += $mcpProcess
        }
    }

    # Start the WPS add-in
    if (-not $McpOnly) {
        Start-Sleep -Seconds 1  # wait for the MCP Server to start
        $addonProcess = Start-WpsAddon
        if ($addonProcess) {
            $processes += $addonProcess
        }
    }

    Write-Host ""
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan
    Write-Success "Dev environment started!"
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan

    Show-Help

    Write-Host ""
    Write-Warning "Press Ctrl+C to stop all services..."
    Write-Host ""

    # Keep the script running and watch the child processes
    try {
        while ($true) {
            Start-Sleep -Seconds 5

            # Check process status
            foreach ($proc in $processes) {
                if ($proc -and $proc.HasExited) {
                    Write-Warning "Process $($proc.Id) exited (exit code: $($proc.ExitCode))"
                }
            }
        }
    }
    catch {
        Write-Info "Stop signal received..."
    }
    finally {
        Write-Info "Stopping all services..."
        foreach ($proc in $processes) {
            if ($proc -and -not $proc.HasExited) {
                Write-Info "Stopping process $($proc.Id)..."
                Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            }
        }
        Write-Success "Dev environment stopped"
    }
}

# Run
Start-DevEnvironment
