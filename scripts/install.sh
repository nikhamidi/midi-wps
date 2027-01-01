#!/bin/bash
# Input: user environment and install parameters
# Output: result of the installation
# Pos: macOS/Linux install script. If you change this file, update this header and the README in its folder.
# ============================================================================
# WPS-Claude-Skills install script (macOS/Linux)
# ============================================================================
# Original author: Laowang and team)
#
# Sets up the whole project environment
# Checks Node.js and npm, compiles TypeScript and copies the add-in to the WPS folder
#
# Usage: chmod +x scripts/install.sh && ./scripts/install.sh
#
# Parameters:
#   --skip-node-check  skip the Node.js version check
#   --skip-wps-check   skip the WPS installation check
#   --dev              development mode (create symlinks instead of copying files)
# ============================================================================

set -e  # exit on the first error

# ============================================================================
# Colours
# Console colours
# ============================================================================
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
CYAN='\033[0;36m'
WHITE='\033[1;37m'
NC='\033[0m' # No Color - reset colour

# ============================================================================
# Output functions
# One consistent output format
# ============================================================================
success() { echo -e "${GREEN}✓ $1${NC}"; }
warn() { echo -e "${YELLOW}⚠ $1${NC}"; }
error() { echo -e "${RED}✗ $1${NC}"; }
info() { echo -e "${CYAN}>>> $1${NC}"; }

# ============================================================================
# Argument parsing
# Parse the command-line arguments, see the help for details
# ============================================================================
SKIP_NODE_CHECK=false
SKIP_WPS_CHECK=false
DEV_MODE=false

while [[ $# -gt 0 ]]; do
    case $1 in
        --skip-node-check)
            SKIP_NODE_CHECK=true
            shift
            ;;
        --skip-wps-check)
            SKIP_WPS_CHECK=true
            shift
            ;;
        --dev)
            DEV_MODE=true
            shift
            ;;
        -h|--help)
            echo "Usage: $0 [options]"
            echo ""
            echo "Options:"
            echo "  --skip-node-check  skip the Node.js version check"
            echo "  --skip-wps-check   skip the WPS installation check"
            echo "  --dev              development mode (create symlinks)"
            echo "  -h, --help         Show help"
            exit 0
            ;;
        *)
            warn "Unknown option: $1"
            shift
            ;;
    esac
done

# ============================================================================
# Print the Banner
# Shown at the start of the installation
# ============================================================================
show_banner() {
    echo ""
    echo -e "${CYAN}╔═══════════════════════════════════════════════════════════╗${NC}"
    echo -e "${CYAN}║                                                           ║${NC}"
    echo -e "${CYAN}║         WPS-Claude-Skills Installer v1.0                   ║${NC}"
    echo -e "${CYAN}║                                                           ║${NC}"
    echo -e "${CYAN}║         Natural-language assistant for WPS Office                    ║${NC}"
    echo -e "${CYAN}║         ( based on wps-skills by lc2panda)                  ║${NC}"
    echo -e "${CYAN}║                                                           ║${NC}"
    echo -e "${CYAN}╚═══════════════════════════════════════════════════════════╝${NC}"
    echo ""
}

# ============================================================================
# Get the project root
# Finds the project root. Do not change the paths here
# ============================================================================
get_project_root() {
    local script_dir="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
    echo "$(dirname "$script_dir")"
}

PROJECT_ROOT=$(get_project_root)

# ============================================================================
# Detect the operating system
# The WPS path differs between systems
# ============================================================================
detect_os() {
    case "$(uname -s)" in
        Darwin*)    echo "macos";;
        Linux*)     echo "linux";;
        CYGWIN*|MINGW*|MSYS*) echo "windows";;  # WSL is not supported here
        *)          echo "unknown";;
    esac
}

OS=$(detect_os)
info "Operating system: $OS"

# ============================================================================
# Check the Node.js version
# Node.js >= 18.0.0 is required
# ============================================================================
check_node_version() {
    info "Check the Node.js version..."

    if ! command -v node &> /dev/null; then
        error "Node.js is not installed"
        echo "  Please install Node.js 18+:"
        case $OS in
            macos)
                echo "    brew install node@18"
                echo "    Or download it from https://nodejs.org"
                ;;
            linux)
                echo "    # Ubuntu/Debian:"
                echo "    curl -fsSL https://deb.nodesource.com/setup_18.x | sudo -E bash -"
                echo "    sudo apt-get install -y nodejs"
                echo ""
                echo "    # or use nvm:"
                echo "    curl -o- https://raw.githubusercontent.com/nvm-sh/nvm/v0.39.0/install.sh | bash"
                echo "    nvm install 18"
                ;;
            *)
                echo "    Download it from https://nodejs.org"
                ;;
        esac
        echo "  Node.js is needed to compile TypeScript"
        return 1
    fi

    local node_version=$(node --version | tr -d 'v')
    local major_version=$(echo "$node_version" | cut -d. -f1)

    if [ "$major_version" -lt 18 ]; then
        error "Node.js version is too old: v$node_version"
        echo "  Node.js >= 18.0.0 is required, please upgrade"
        return 1
    fi

    success "Node.js version: v$node_version (OK)"
    return 0
}

# ============================================================================
# Check whether npm is available
# npm is missing, so the Node.js installation is incomplete
# ============================================================================
check_npm_available() {
    info "Check whether npm is available..."

    if ! command -v npm &> /dev/null; then
        error "npm is not installed"
        echo "  npm was not found, check your Node.js installation"
        return 1
    fi

    local npm_version=$(npm --version)
    success "npm version: $npm_version"
    return 0
}

# ============================================================================
# Checking for WPS Office (macOS)
# macOS has consistent WPS paths
# ============================================================================
check_wps_macos() {
    info "Checking for WPS Office..."

    local wps_paths=(
        "/Applications/wpsoffice.app"
        "/Applications/WPS Office.app"
        "$HOME/Applications/wpsoffice.app"
        "$HOME/Applications/WPS Office.app"
    )

    for path in "${wps_paths[@]}"; do
        if [ -d "$path" ]; then
            success "WPS Office is installed: $path"
            return 0
        fi
    done

    warn "WPS Office was not found"
    echo "  Download it from https://mac.wps.cn: WPS Office"
    echo "  The add-in needs WPS Office to work"
    return 1
}

# ============================================================================
# Checking for WPS Office (Linux)
# Linux WPS paths vary, so several places are checked
# ============================================================================
check_wps_linux() {
    info "Checking for WPS Office..."

    # Check for the command first
    if command -v wps &> /dev/null; then
        success "WPS Office is installed (found on the command line)"
        return 0
    fi

    # Check the common install paths
    local wps_paths=(
        "/opt/kingsoft/wps-office"
        "/usr/share/wps-office"
        "/usr/lib/office6"
    )

    for path in "${wps_paths[@]}"; do
        if [ -d "$path" ]; then
            success "WPS Office is installed: $path"
            return 0
        fi
    done

    warn "WPS Office was not found"
    echo "  Download it from https://linux.wps.cn: WPS Office"
    echo "  The add-in needs WPS Office to work"
    return 1
}

# ============================================================================
# Check the WPS installation (single entry point)
# Calls the right check for the operating system
# ============================================================================
check_wps_installation() {
    case $OS in
        macos)
            check_wps_macos
            ;;
        linux)
            check_wps_linux
            ;;
        *)
            warn "The WPS check is not supported on this system"
            return 1
            ;;
    esac
}

# ============================================================================
# Install the MCP Server dependencies and compile TypeScript
# This is the key step
# ============================================================================
install_mcp_server_dependencies() {
    local mcp_path="$PROJECT_ROOT/wps-office-mcp"

    info "Installing MCP Server dependencies..."

    if [ ! -d "$mcp_path" ]; then
        error "MCP Server folder does not exist: $mcp_path"
        echo "  The project files are missing"
        return 1
    fi

    cd "$mcp_path"

    # Step 1: npm install
    echo "  Run npm install..."
    if ! npm install; then
        error "npm install failed, there is a dependency problem"
        return 1
    fi
    success "MCP Server dependencies installed"

    # Step 2: remove old build output, then compile TypeScript (an old dist can register tools twice)
    echo "  Removing old build output..."
    rm -rf dist
    echo "  Compiling TypeScript..."
    if ! npm run build; then
        error "TypeScript compilation failed"
        echo "  Fix the compile errors above and try again"
        return 1
    fi
    success "TypeScript compiled"

    cd "$PROJECT_ROOT"
    return 0
}

# ============================================================================
# Copying the WPS add-in to the WPS folder (macOS)
# macOS path: ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/
# Note: the add-in folder name must end with _, a WPS convention
# ============================================================================
copy_wps_addon_macos() {
    local addon_source="$PROJECT_ROOT/wps-claude-assistant"

    info "Copying the WPS add-in to the WPS folder (macOS)..."

    if [ ! -d "$addon_source" ]; then
        error "WPS add-in source folder does not exist: $addon_source"
        echo "  Check that the project files are complete"
        return 1
    fi

    # WPS add-in target folder (macOS)
    # Correct path: Data/.kingsoft/wps/jsaddons (not Data/Documents/wps/jsaddons)
    local wps_addons_path="$HOME/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons"
    local addon_target="$wps_addons_path/claude-assistant_"

    # Create the target folder if it does not exist
    if [ ! -d "$wps_addons_path" ]; then
        echo "  Creating the WPS add-in folder: $wps_addons_path"
        mkdir -p "$wps_addons_path"
    fi

    # Remove an existing target first, so no old files are left
    if [ -e "$addon_target" ]; then
        echo "  Removing the old add-in..."
        rm -rf "$addon_target"
    fi

    if [ "$DEV_MODE" = true ]; then
        # Development mode: create a symlink (source changes take effect at once)
        echo "  Development mode: creating a symlink..."
        ln -s "$addon_source" "$addon_target"
        success "Symlink created: $addon_target -> $addon_source"
    else
        # Normal mode: copy the whole folder
        echo "  Copying add-in files..."
        cp -R "$addon_source" "$addon_target"
        success "WPS add-in copied to: $addon_target"
    fi

    # Show how many files were copied
    local file_count=$(find "$addon_target" -type f | wc -l | tr -d ' ')
    echo "  $file_count files processed"

    return 0
}

# ============================================================================
# Copying the WPS add-in to the WPS folder (Linux)
# Linux path: ~/.local/share/Kingsoft/wps/jsaddons/
# ============================================================================
copy_wps_addon_linux() {
    local addon_source="$PROJECT_ROOT/wps-claude-assistant"

    info "Copying the WPS add-in to the WPS folder (Linux)..."

    if [ ! -d "$addon_source" ]; then
        error "WPS add-in source folder does not exist: $addon_source"
        echo "  Check that the project files are complete"
        return 1
    fi

    # WPS add-in target folder (Linux)
    # Note: the folder name must end with _, a WPS jsaddons convention
    local wps_addons_path="$HOME/.local/share/Kingsoft/wps/jsaddons"
    local addon_target="$wps_addons_path/claude-assistant_"

    # Create the target folder if it does not exist
    if [ ! -d "$wps_addons_path" ]; then
        echo "  Creating the WPS add-in folder: $wps_addons_path"
        mkdir -p "$wps_addons_path"
    fi

    # Remove an existing target first, so no old files are left
    if [ -e "$addon_target" ]; then
        echo "  Removing the old add-in..."
        rm -rf "$addon_target"
    fi

    if [ "$DEV_MODE" = true ]; then
        # Development mode: create a symlink (source changes take effect at once)
        echo "  Development mode: creating a symlink..."
        ln -s "$addon_source" "$addon_target"
        success "Symlink created: $addon_target -> $addon_source"
    else
        # Normal mode: copy the whole folder
        echo "  Copying add-in files..."
        cp -R "$addon_source" "$addon_target"
        success "WPS add-in copied to: $addon_target"
    fi

    # Show how many files were copied
    local file_count=$(find "$addon_target" -type f | wc -l | tr -d ' ')
    echo "  $file_count files processed"

    return 0
}

# ============================================================================
# Copy the WPS add-in (single entry point)
# Calls the right copy function for the operating system
# ============================================================================
copy_wps_addon() {
    case $OS in
        macos)
            copy_wps_addon_macos
            ;;
        linux)
            copy_wps_addon_linux
            ;;
        *)
            warn "Automatic add-in installation is not supported on this system"
            echo "  Copy the wps-claude-addon folder to the WPS add-in folder manually"
            return 1
            ;;
    esac
}

# ============================================================================
# Generate an example Claude Code MCP configuration
# Tells the user how to configure Claude Code
# ============================================================================
generate_claude_config() {
    local mcp_dist_path="$PROJECT_ROOT/wps-office-mcp/dist/index.js"

    info "Generating the Claude Code configuration..."

    success "Claude Code MCP example configuration:"
    echo ""
    echo -e "${YELLOW}{"
    echo '  "mcpServers": {'
    echo '    "wps-office": {'
    echo '      "command": "node",'
    echo "      \"args\": [\"$mcp_dist_path\"],"
    echo '      "env": {'
    echo '        "WPS_ADDON_PORT": "58080"'
    echo '      }'
    echo '    }'
    echo '  }'
    echo -e "}${NC}"
    echo ""
    echo "  Add the configuration above to the project root .mcp.json"
    echo "  See README.md for configuration help"
}

# ============================================================================
# Show the completion message and usage
# Tells the user what to do next
# ============================================================================
show_completion_message() {
    echo ""
    echo -e "${GREEN}═══════════════════════════════════════════════════════════${NC}"
    success "   Installation complete!"
    echo -e "${GREEN}═══════════════════════════════════════════════════════════${NC}"
    echo ""

    info "Next steps:"
    echo -e "  1. Restart WPS Office (required to load the new add-in)"
    echo -e "  2. Configure Claude Code (see the example above)"
    echo -e "  3. Start the MCP Server (for development):"
    echo -e "       ${YELLOW}cd wps-office-mcp && npm start${NC}"
    echo -e "  4. Use it in Claude Code:"
    echo -e "       ${YELLOW}/wps-excel write me a sum formula ${NC}"
    echo ""

    info "Having problems?"
    echo "  - Check that WPS is installed correctly and restart it"
    echo "  - Check that the Node.js version is >= 18.0.0"
    echo "  - See the project README.md for more help"
    echo "  - Open an issue in the project repository"
    echo ""
}

# ============================================================================
# Main installation flow
# Runs all the steps above in order
# ============================================================================
main() {
    show_banner

    local all_passed=true

    # ========== Step 1: check Node.js and npm ==========
    if [ "$SKIP_NODE_CHECK" = false ]; then
        if ! check_node_version; then
            all_passed=false
        fi
        if ! check_npm_available; then
            all_passed=false
        fi
    else
        warn ">>> Skipping the Node.js check"
    fi

    # ========== Step 2: check WPS Office ==========
    if [ "$SKIP_WPS_CHECK" = false ]; then
        if ! check_wps_installation; then
            # WPS check failure only warns, it does not stop the installation
            warn "  WPS was not found, but the installation will continue"
            warn "  Install WPS afterwards, the add-in needs it"
        fi
    else
        warn ">>> Skipping the WPS check"
    fi

    # ========== If a basic check failed, ask whether to continue ==========
    if [ "$all_passed" = false ]; then
        echo ""
        read -p "The environment check did not pass. Continue with the installation? (y/N) " -n 1 -r
        echo
        if [[ ! $REPLY =~ ^[Yy]$ ]]; then
            error "Installation cancelled. Fix the environment and try again"
            exit 1
        fi
        warn "Continuing anyway..."
    fi

    echo ""
    echo -e "${CYAN}═══════════════════════════════════════════════════════════${NC}"
    info "Installing dependencies and configuration..."
    echo -e "${CYAN}═══════════════════════════════════════════════════════════${NC}"
    echo ""

    # ========== Step 3: install the MCP Server dependencies and compile ==========
    if ! install_mcp_server_dependencies; then
        error "MCP Server dependency installation or compilation failed"
        error "Stopping here, later steps depend on this one"
        exit 1
    fi

    # ========== Step 4: copy the WPS add-in ==========
    if ! copy_wps_addon; then
        error "WPS add-in copy failed"
        error "Could not copy the files, check the folder permissions"
        exit 1
    fi

    # ========== Step 5: generate an example Claude Code configuration ==========
    generate_claude_config

    # ========== Installation complete ==========
    # ========== Step 6: update publish.xml ==========
    update_publish_xml

    show_completion_message
}

# ============================================================================
# Update publish.xml (macOS)
# Register the add-in in the WPS add-in list
# ============================================================================
update_publish_xml() {
    info "Updating publish.xml..."

    local wps_addons_path=""
    case $OS in
        macos)
            wps_addons_path="$HOME/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons"
            ;;
        linux)
            wps_addons_path="$HOME/.local/share/Kingsoft/wps/jsaddons"
            ;;
        *)
            warn "Automatic publish.xml updates are not supported on this system"
            return 0
            ;;
    esac

    local publish_xml="$wps_addons_path/publish.xml"

    if [ ! -d "$wps_addons_path" ]; then
        warn "WPS add-in folder does not exist, skipping the publish.xml update"
        return 0
    fi

    cat > "$publish_xml" << 'XMLEOF'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<jsplugins>
  <jsplugin name="claude-assistant" type="wps,et,wpp" url="claude-assistant_/" enable="enable_dev"/>
</jsplugins>
XMLEOF

    success "publish.xml configured"
    return 0
}

# ============================================================================
# Script entry point
# Start the installation. Report problems as an Issue
# ============================================================================
main "$@"
