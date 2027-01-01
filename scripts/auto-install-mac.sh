#!/bin/bash
# Input: The user runs the install command
# Output: WPS Claude add-in installed + MCP server built + skills configured
# Pos: macOS automatic installer entry script
# If you change this file, update this header and the README in its folder.
# WPS Skills Mac one-click install script (reverse polling architecture)
# @author Laowang
# @date 2026-01-27
#
# Architecture:
# - MCP Server starts an HTTP service (port 58891)
# - WPS add-in polls it as a client to fetch commands
# - Switches the WPS app automatically based on the command type

set -e

echo "================================================"
echo "   WPS Skills Mac One-Click Installer)"
echo "   Version: 2.0.0 (reverse polling architecture)"
echo "================================================"
echo ""

# Colours
RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
NC='\033[0m' # No Color

# Get the folder this script is in
SCRIPT_DIR="$( cd "$( dirname "${BASH_SOURCE[0]}" )" && pwd )"
PROJECT_DIR="$( cd "$SCRIPT_DIR/.." && pwd )"

# Add-in source folder (wps-claude-assistant)
ADDON_SOURCE="$PROJECT_DIR/wps-claude-assistant"

# WPS add-in folder (the folder name must end with _)
WPS_ADDON_DIR="$HOME/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons"
ADDON_TARGET="$WPS_ADDON_DIR/claude-assistant_"

echo "Project folder: $PROJECT_DIR"
echo ""

# ========== Check prerequisites ==========
check_prerequisites() {
    echo "========== [1/5] Check prerequisites =========="

    # Check the operating system
    if [[ "$(uname)" != "Darwin" ]]; then
        echo -e "${RED}❌ Error: this script only supports macOS${NC}"
        exit 1
    fi
    echo -e "${GREEN}✓ Operating system: macOS $(sw_vers -productVersion)${NC}"

    # Check WPS Office
    if [ ! -d "/Applications/wpsoffice.app" ] && [ ! -d "/Applications/WPS Office.app" ]; then
        echo -e "${RED}❌ Error: could not find WPS Office${NC}"
        echo "Please install WPS Office for Mac: https://www.wps.cn/product/wpsmac"
        exit 1
    fi
    echo -e "${GREEN}✓ WPS Office is installed ${NC}"

    # Check Node.js
    if ! command -v node &> /dev/null; then
        echo -e "${RED}❌ Error: could not find Node.js${NC}"
        echo "Please install Node.js: https://nodejs.org/"
        exit 1
    fi
    NODE_VERSION=$(node -v | sed 's/v//' | cut -d. -f1)
    if [[ $NODE_VERSION -lt 18 ]]; then
        echo -e "${RED}❌ Error: Node.js version is too old (needs >= 18.0.0)${NC}"
        exit 1
    fi
    echo -e "${GREEN}✓ Node.js $(node -v)${NC}"

    echo ""
}

# ========== Check the add-in folder ==========
check_addon_dir() {
    echo "========== [2/5] Check the add-in folder =========="

    if [ -d "$WPS_ADDON_DIR" ]; then
        echo -e "${GREEN}✓ Add-in folder exists ${NC}"
    else
        echo "Creating the add-in folder..."
        mkdir -p "$WPS_ADDON_DIR"
        echo -e "${GREEN}✓ Add-in folder created ${NC}"
    fi
    echo ""
}

# ========== Install the add-in ==========
install_addon() {
    echo "========== [3/5] Installing the WPS Claude Assistant add-in =========="

    # Check the source folder
    if [ ! -d "$ADDON_SOURCE" ]; then
        echo -e "${RED}❌ Add-in source files not found: $ADDON_SOURCE${NC}"
        exit 1
    fi

    # Remove the old version
    if [ -d "$ADDON_TARGET" ]; then
        echo "Remove the old version..."
        rm -rf "$ADDON_TARGET"
    fi

    # Copy the new version
    cp -r "$ADDON_SOURCE" "$ADDON_TARGET"

    # Make sure the scripts are executable
    chmod +x "$ADDON_TARGET/wps-auto.sh" 2>/dev/null || true

    echo -e "${GREEN}✓ Add-in installed to: $ADDON_TARGET${NC}"
    echo ""
}

# ========== Update publish.xml ==========
update_publish_xml() {
    echo "========== [4/5] Updating the add-in configuration =========="

    PUBLISH_XML="$WPS_ADDON_DIR/publish.xml"

    # Create or update publish.xml
    cat > "$PUBLISH_XML" << 'EOF'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<jsplugins>
  <jsplugin name="claude-assistant" type="wps,et,wpp" url="claude-assistant_/" enable="enable_dev"/>
</jsplugins>
EOF

    echo -e "${GREEN}✓ publish.xml configured ${NC}"
    echo ""
}

# ========== Build the MCP Server ==========
build_mcp_server() {
    echo "========== [5/5] Build the MCP Server =========="

    MCP_DIR="$PROJECT_DIR/wps-office-mcp"

    if [ -d "$MCP_DIR" ]; then
        cd "$MCP_DIR"

        # Check for node_modules
        if [ ! -d "node_modules" ]; then
            echo "Installing dependencies..."
            npm install
        fi

        echo "Removing old build output..."
        rm -rf dist
        echo "Building the project..."
        npm run build

        if [ -f "dist/index.js" ]; then
            echo -e "${GREEN}✓ MCP Server built ${NC}"
        else
            echo -e "${RED}❌ MCP Server build failed ${NC}"
            exit 1
        fi
    else
        echo -e "${RED}❌ MCP Server folder not found: $MCP_DIR${NC}"
        exit 1
    fi
    echo ""
}

# ========== configuration Claude Code ==========
configure_claude_code() {
    echo "========== [+] Configuring Claude Code MCP =========="

    MCP_INDEX_PATH="$PROJECT_DIR/wps-office-mcp/dist/index.js"

    # Check whether the claude command exists
    if ! command -v claude &> /dev/null; then
        echo -e "${YELLOW}⚠ claude command not found, skipping automatic configuration ${NC}"
        echo ""
        echo "Please configure the MCP Server manually:"
        echo "  claude mcp add wps-office node $MCP_INDEX_PATH"
        echo ""
        return
    fi

    # Check whether it is already configured: wps-office MCP
    if claude mcp list 2>/dev/null | grep -q "wps-office"; then
        echo -e "${YELLOW}⚠ wps-office MCP is already configured, skipping ${NC}"
    else
        echo "Register the WPS Office MCP Server..."
        # Register with claude mcp add (the correct way)
        # Note: editing settings.json directly has no effect, this command is required
        claude mcp add wps-office node "$MCP_INDEX_PATH" --scope user 2>/dev/null || \
        claude mcp add wps-office node "$MCP_INDEX_PATH" 2>/dev/null

        if [ $? -eq 0 ]; then
            echo -e "${GREEN}✓ Claude Code MCP configured ${NC}"
        else
            echo -e "${YELLOW}⚠ Automatic configuration failed, please run this manually:${NC}"
            echo "  claude mcp add wps-office node $MCP_INDEX_PATH"
        fi
    fi
    echo ""
}

# ========== Register the skills (global) ==========
install_skills() {
    echo "========== [+] Registering WPS Skills (global) =========="

    SKILLS_DIR="$HOME/.claude/skills"

    # Create the global skills folder
    mkdir -p "$SKILLS_DIR"

    # Create symlinks (-sf overwrites existing links)
    ln -sf "$PROJECT_DIR/skills/wps-excel" "$SKILLS_DIR/wps-excel"
    ln -sf "$PROJECT_DIR/skills/wps-word" "$SKILLS_DIR/wps-word"
    ln -sf "$PROJECT_DIR/skills/wps-ppt" "$SKILLS_DIR/wps-ppt"
    ln -sf "$PROJECT_DIR/skills/wps-office" "$SKILLS_DIR/wps-office"

    echo -e "${GREEN}✓ Skills registered in: $SKILLS_DIR${NC}"
    echo "  - wps-excel"
    echo "  - wps-word"
    echo "  - wps-ppt"
    echo "  - wps-office"
    echo ""
}

# ========== Detect running WPS and ask the user to quit ==========
prompt_quit_wps() {
    if pgrep -f "wpsoffice" > /dev/null 2>&1; then
        echo ""
        echo -e "${YELLOW}⚠ WPS Office is running ${NC}"
        echo -e "  Press ${RED}⌘Q${NC} to quit WPS Office completely, then open it again"
        echo -e "  ${RED}Closing the window (⌘W) is not enough, the add-in will not reload ${NC}"
        echo ""
        read -p "Press Enter once you have quit WPS..." < /dev/tty
    fi
}

# ========== Show completion message ==========
show_complete() {
    echo "================================================"
    echo -e "${GREEN}   ✅ Installation complete!${NC}"
    echo "================================================"
    echo ""
    echo "Done automatically:"
    echo "  ✓ WPS add-in installed"
    echo "  ✓ MCP Server built and registered"
    echo "  ✓ Skills registered globally"
    echo ""
    echo "Next steps:"
    echo "  1. Restart Claude Code"
    echo -e "  2. ${YELLOW}Quit WPS Office completely (⌘Q)${NC}, then open it again"
    echo -e "     ${RED}⚠ Note: closing the window (⌘W) does not reload the add-in, you must quit with ⌘Q ${NC}"
    echo "  3. Open an Excel/Word/PPT document"
    echo "  4. Find the 'Claude Assistant' tab and check that the status is 'Polling''"
    echo ""
    echo "Architecture (MCP + Skills, two layers):"
    echo "  ┌─────────────┐      ┌─────────────┐      ┌─────────────┐"
    echo "  │   Skills    │ ──── │ MCP Server  │ ←─── │ WPS add-in  │"
    echo "  │ (guidance)  │      │ (HTTP:58891)│      │ (poll client)│"
    echo "  └─────────────┘      └─────────────┘      └─────────────┘"
    echo ""
    echo "Verify the installation:"
    echo "  ls $ADDON_TARGET"
    echo "  claude mcp list"
    echo "  ls ~/.claude/skills/"
    echo ""
    echo "================================================"
}

# ========== Main flow ==========
main() {
    check_prerequisites
    check_addon_dir
    install_addon
    update_publish_xml
    build_mcp_server
    configure_claude_code
    install_skills
    prompt_quit_wps
    show_complete
}

main "$@"
