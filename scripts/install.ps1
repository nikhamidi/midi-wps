# Input: The user runs the install command
# Output: WPS Claude add-in installed + MCP Server built
# Pos: Windows manual installer entry script
# If you change this file, update this header and the README in its folder.
# ============================================================================
# WPS-Claude-Skills install script (Windows PowerShell)
# ============================================================================
# Original author: Laowang and team)
#
# Sets up the whole project environment
# Checks Node.js and npm, compiles TypeScript and copies the add-in to the WPS folder
#
# Usage: run PowerShell as administrator, then run .\scripts\install.ps1
#
# Parameters:
#   -SkipNodeCheck  skip the Node.js version check
#   -SkipWpsCheck   skip the WPS installation check
#   -Dev            development mode (create symlinks instead of copying files)
# ============================================================================

#Requires -Version 5.1

param(
    [switch]$SkipNodeCheck,
    [switch]$SkipWpsCheck,
    [switch]$Dev
)

# ============================================================================
# Colour output functions
# Windows console colours need explicit handling
# ============================================================================
function Write-ColorOutput {
    param(
        [string]$Message,
        [string]$Color = "White"
    )
    Write-Host $Message -ForegroundColor $Color
}

function Write-Success { Write-ColorOutput $args[0] "Green" }
function Write-Warn { Write-ColorOutput $args[0] "Yellow" }  # renamed to avoid a clash with the system name
function Write-Err { Write-ColorOutput $args[0] "Red" }       # renamed to avoid a clash with the system name
function Write-Info { Write-ColorOutput $args[0] "Cyan" }

# ============================================================================
# Print the Banner
# Shown at the start of the installation
# ============================================================================
function Show-Banner {
    Write-Host ""
    Write-Host "╔═══════════════════════════════════════════════════════════╗" -ForegroundColor Cyan
    Write-Host "║                                                           ║" -ForegroundColor Cyan
    Write-Host "║         WPS-Claude-Skills Installer v1.0                   ║" -ForegroundColor Cyan
    Write-Host "║                                                           ║" -ForegroundColor Cyan
    Write-Host "║         Natural-language assistant for WPS Office                    ║" -ForegroundColor Cyan
    Write-Host "║         ( based on wps-skills by lc2panda)                  ║" -ForegroundColor Cyan
    Write-Host "║                                                           ║" -ForegroundColor Cyan
    Write-Host "╚═══════════════════════════════════════════════════════════╝" -ForegroundColor Cyan
    Write-Host ""
}

# ============================================================================
# Get the project root
# Finds the project root. Do not change the paths here
# ============================================================================
function Get-ProjectRoot {
    $scriptPath = $PSScriptRoot
    return (Get-Item $scriptPath).Parent.FullName
}

# ============================================================================
# Check the Node.js version
# Node.js >= 18.0.0 is required
# ============================================================================
function Test-NodeVersion {
    Write-Info ">>> Check the Node.js version..."

    try {
        $nodeVersion = node --version 2>$null
        if (-not $nodeVersion) {
            throw "Node.js is not installed"
        }

        # Get the version number (without the v prefix)
        $version = $nodeVersion.TrimStart('v')
        $majorVersion = [int]($version.Split('.')[0])

        if ($majorVersion -lt 18) {
            Write-Err "✗ Node.js version is too old: $nodeVersion"
            Write-Err "  Node.js >= 18.0.0 is required, please upgrade"
            Write-Info "  Download: https://nodejs.org"
            return $false
        }

        Write-Success "✓ Node.js version: $nodeVersion (OK)"
        return $true
    }
    catch {
        Write-Err "✗ Node.js is not installed or cannot be reached"
        Write-Info "  Please install Node.js 18+ from https://nodejs.org"
        Write-Info "  Node.js is needed to compile TypeScript"
        return $false
    }
}

# ============================================================================
# Check whether npm is available
# npm is missing, so the Node.js installation is incomplete
# ============================================================================
function Test-NpmAvailable {
    Write-Info ">>> Check whether npm is available..."

    try {
        $npmVersion = npm --version 2>$null
        if (-not $npmVersion) {
            throw "npm is not installed"
        }

        Write-Success "✓ npm version: $npmVersion"
        return $true
    }
    catch {
        Write-Err "✗ npm is not installed or cannot be reached"
        Write-Err "  npm was not found, check your Node.js installation"
        return $false
    }
}

# ============================================================================
# Check whether WPS Office is installed
# The add-in needs WPS to work
# ============================================================================
function Test-WpsInstallation {
    Write-Info ">>> Checking for WPS Office..."

    # WPS possible install paths, all of them are checked
    $wpsPaths = @(
        "${env:ProgramFiles}\Kingsoft\WPS Office\ksolaunch.exe",
        "${env:ProgramFiles(x86)}\Kingsoft\WPS Office\ksolaunch.exe",
        "${env:LOCALAPPDATA}\Kingsoft\WPS Office\ksolaunch.exe",
        # Newer WPS versions may use these paths
        "${env:ProgramFiles}\Kingsoft\WPS Office\office6\wps.exe",
        "${env:ProgramFiles(x86)}\Kingsoft\WPS Office\office6\wps.exe"
    )

    foreach ($path in $wpsPaths) {
        if (Test-Path $path) {
            Write-Success "✓ WPS Office is installed: $path"
            return $true
        }
    }

    # Also try the registry
    try {
        $regPaths = @(
            "HKLM:\SOFTWARE\Kingsoft\Office",
            "HKLM:\SOFTWARE\WOW6432Node\Kingsoft\Office",
            "HKCU:\SOFTWARE\Kingsoft\Office"
        )

        foreach ($regPath in $regPaths) {
            $regValue = Get-ItemProperty -Path $regPath -ErrorAction SilentlyContinue
            if ($regValue -and $regValue.InstallRoot) {
                Write-Success "✓ WPS Office is installed: $($regValue.InstallRoot)"
                return $true
            }
        }
    }
    catch {}

    Write-Warn "⚠ WPS Office was not found"
    Write-Warn "  Make sure WPS Office 2019 or later is installed"
    Write-Info "  Download: https://www.wps.cn"
    Write-Warn "  The add-in needs WPS Office to work"
    return $false
}

# ============================================================================
# Install the MCP Server dependencies and compile TypeScript
# This is the key step
# ============================================================================
function Install-McpServerDependencies {
    $projectRoot = Get-ProjectRoot
    $mcpPath = Join-Path $projectRoot "wps-office-mcp"

    Write-Info ">>> Installing MCP Server dependencies..."

    if (-not (Test-Path $mcpPath)) {
        Write-Err "✗ MCP Server folder does not exist: $mcpPath"
        Write-Err "  The project files are missing"
        return $false
    }

    Push-Location $mcpPath
    try {
        # Step 1: npm install
        Write-Info "  Run npm install..."
        $result = npm install 2>&1
        if ($LASTEXITCODE -ne 0) {
            Write-Err "✗ npm install failed, there is a dependency problem"
            Write-Err $result
            return $false
        }
        Write-Success "✓ MCP Server dependencies installed"

        # Step 2: compile TypeScript
        Write-Info "  Compiling TypeScript..."
        $result = npm run build 2>&1
        if ($LASTEXITCODE -ne 0) {
            Write-Err "✗ TypeScript compilation failed"
            Write-Err "  Fix the compile errors above and try again"
            Write-Err $result
            return $false
        }
        Write-Success "✓ TypeScript compiled"

        return $true
    }
    catch {
        Write-Err "✗ Error during installation: $_"
        Write-Err "  Unexpected error"
        return $false
    }
    finally {
        Pop-Location
    }
}

# ============================================================================
# Copy the WPS add-in to the WPS add-in folder and create publish.xml
# Windows path: %APPDATA%\kingsoft\wps\jsaddons\wps-claude-addon_\
# ============================================================================
function Copy-WpsAddon {
    $projectRoot = Get-ProjectRoot
    $addonSource = Join-Path $projectRoot "wps-claude-addon"

    Write-Info ">>> Copying the WPS add-in to the WPS folder..."

    if (-not (Test-Path $addonSource)) {
        Write-Err "✗ WPS add-in source folder does not exist: $addonSource"
        Write-Err "  The add-in folder is missing from the project"
        return $false
    }

    # WPS add-in target folder (Windows)
    # This path comes from the WPS documentation
    $wpsAddonsPath = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
    $addonTarget = Join-Path $wpsAddonsPath "wps-claude-addon_"

    # Create the target folder if it does not exist
    if (-not (Test-Path $wpsAddonsPath)) {
        Write-Info "  Creating the WPS add-in folder: $wpsAddonsPath"
        New-Item -ItemType Directory -Path $wpsAddonsPath -Force | Out-Null
    }

    # Remove an existing target first, so no old files are left
    if (Test-Path $addonTarget) {
        Write-Info "  Removing the old add-in..."
        Remove-Item -Path $addonTarget -Recurse -Force
    }

    try {
        if ($Dev) {
            # Development mode: create a symlink (source changes take effect at once)
            Write-Info "  Development mode: creating a symlink..."
            # Windows needs administrator rights to create a directory symlink
            $null = cmd /c mklink /D "`"$addonTarget`"" "`"$addonSource`"" 2>&1
            if ($LASTEXITCODE -ne 0) {
                Write-Warn "  Could not create the symlink, administrator rights may be needed"
                Write-Info "  Falling back to copy mode..."
                Copy-Item -Path $addonSource -Destination $addonTarget -Recurse -Force
            } else {
                Write-Success "✓ Symlink created: $addonTarget -> $addonSource"
            }
        }
        else {
            # Normal mode: copy the whole folder
            Write-Info "  Copying add-in files..."
            Copy-Item -Path $addonSource -Destination $addonTarget -Recurse -Force
            Write-Success "✓ WPS add-in copied to: $addonTarget"
        }

        # Show how many files were copied
        $fileCount = (Get-ChildItem -Path $addonTarget -Recurse -File).Count
        Write-Info "  $fileCount files copied"

        # Create or update publish.xml (Issue #9)
        # WPS JS add-in loader uses this file to find and load add-ins
        $publishXmlPath = Join-Path $wpsAddonsPath "publish.xml"
        $publishContent = @'
<?xml version="1.0" encoding="UTF-8"?>
<jsplugins>
  <jsplugin name="wps-claude-addon" type="wps,et,wpp" url="wps-claude-addon_/" enable="enable_dev"/>
</jsplugins>
'@
        $publishContent | Out-File -FilePath $publishXmlPath -Encoding utf8
        Write-Success "✓ publish.xml created: $publishXmlPath"

        return $true
    }
    catch {
        Write-Err "✗ Failed to copy the add-in: $_"
        Write-Err "  The files could not be copied"
        return $false
    }
}

# ============================================================================
# Generate an example Claude Code MCP configuration
# Tells the user how to configure Claude Code
# ============================================================================
function New-ClaudeConfig {
    $projectRoot = Get-ProjectRoot
    $mcpDistPath = Join-Path $projectRoot "wps-office-mcp\dist\index.js"

    Write-Info ">>> Generating the Claude Code configuration..."

    # Convert the Windows path to forward slashes for Claude Code
    $mcpDistPathFormatted = $mcpDistPath.Replace('\', '/')

    $claudeConfig = @{
        mcpServers = @{
            "wps-office" = @{
                command = "node"
                args = @($mcpDistPathFormatted)
                env = @{
                    WPS_ADDON_PORT = "58080"
                }
            }
        }
    }

    $configJson = $claudeConfig | ConvertTo-Json -Depth 4

    Write-Host ""
    Write-Success "✓ Claude Code MCP example configuration:"
    Write-Host ""
    Write-Host $configJson -ForegroundColor Yellow
    Write-Host ""
    Write-Info "  Add the configuration above to the project root .mcp.json"
    Write-Info "  See README.md for configuration help"

    return $true
}

# ============================================================================
# Show the completion message and usage
# Tells the user what to do next
# ============================================================================
function Show-CompletionMessage {
    Write-Host ""
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Green
    Write-Success "   Installation complete!"
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Green
    Write-Host ""

    Write-Info "Next steps:"
    Write-Host "  1. Restart WPS Office (required to load the new add-in)" -ForegroundColor White
    Write-Host "  2. Configure Claude Code (see the example above)" -ForegroundColor White
    Write-Host "  3. Start the MCP Server (for development):" -ForegroundColor White
    Write-Host "       cd wps-office-mcp && npm start" -ForegroundColor Yellow
    Write-Host "  4. Use it in Claude Code:" -ForegroundColor White
    Write-Host "       /wps-excel write me a sum formula" -ForegroundColor Yellow
    Write-Host ""

    Write-Info "Having problems?"
    Write-Host "  - Check that WPS is installed correctly and restart it" -ForegroundColor White
    Write-Host "  - Check that the Node.js version is >= 18.0.0" -ForegroundColor White
    Write-Host "  - See the project README.md for more help" -ForegroundColor White
    Write-Host "  - Open an issue in the project repository" -ForegroundColor White
    Write-Host ""
}

# ============================================================================
# Main installation flow
# Runs all the steps above in order
# ============================================================================
function Start-Installation {
    Show-Banner

    $allPassed = $true

    # ========== Step 1: check Node.js and npm ==========
    if (-not $SkipNodeCheck) {
        if (-not (Test-NodeVersion)) {
            $allPassed = $false
        }
        if (-not (Test-NpmAvailable)) {
            $allPassed = $false
        }
    }
    else {
        Write-Warn ">>> Skipping the Node.js check"
    }

    # ========== Step 2: check WPS Office ==========
    if (-not $SkipWpsCheck) {
        if (-not (Test-WpsInstallation)) {
            # WPS check failure only warns, it does not stop the installation
            Write-Warn "  WPS was not found, but the installation will continue"
            Write-Warn "  Install WPS afterwards, the add-in needs it"
        }
    }
    else {
        Write-Warn ">>> Skipping the WPS check"
    }

    # ========== If a basic check failed, ask whether to continue ==========
    if (-not $allPassed) {
        Write-Host ""
        $continue = Read-Host "The environment check did not pass. Continue with the installation? (y/N)"
        if ($continue -ne 'y' -and $continue -ne 'Y') {
            Write-Err "Installation cancelled. Fix the environment and try again"
            exit 1
        }
        Write-Warn "Continuing anyway..."
    }

    Write-Host ""
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan
    Write-Info "Installing dependencies and configuration..."
    Write-Host "═══════════════════════════════════════════════════════════" -ForegroundColor Cyan
    Write-Host ""

    # ========== Step 3: install the MCP Server dependencies and compile ==========
    if (-not (Install-McpServerDependencies)) {
        Write-Err "MCP Server dependency installation or compilation failed"
        Write-Err "Stopping here, later steps depend on this one"
        exit 1
    }

    # ========== Step 4: copy the WPS add-in ==========
    if (-not (Copy-WpsAddon)) {
        Write-Err "WPS add-in copy failed"
        Write-Err "Could not copy the files, check the folder permissions"
        exit 1
    }

    # ========== Step 5: generate an example Claude Code configuration ==========
    New-ClaudeConfig

    # ========== Installation complete ==========
    Show-CompletionMessage
}

# ============================================================================
# Script entry point
# Start the installation. Report problems as an issue
# ============================================================================
Start-Installation
