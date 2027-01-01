# WPS Skills Installation Guide

> **This file is written for AI coding assistants** (Claude Code, Cursor and others). After reading it you should understand the installation fully and be able to carry out every step. Follow the steps in order and do not skip any.

---

## Check whether it is already installed

Before installing, check whether it was installed before. Run these checks in order:

```bash
# 1. Check whether the MCP server is registered
claude mcp list 2>/dev/null | grep -i wps

# 2. Check whether the skills are registered
ls ~/.claude/skills/wps-excel/SKILL.md 2>/dev/null

# 3. Check whether the build output exists
ls wps-office-mcp/dist/index.js 2>/dev/null
```

**How to decide**:
- All three exist → already installed, nothing to do. Tell the user "WPS Skills is installed. Restart Claude Code and WPS Office to use it"
- Some exist → install from the first missing step
- None exist → run the full installation

---

## macOS installation

### Step 1: Check the prerequisites

```bash
# Check the operating system (must be Darwin)
uname -s

# Check whether WPS Office is installed
ls /Applications/wpsoffice.app

# Check the Node.js version (must be >= 18.0.0)
node -v
```

**If a prerequisite is missing**:
- WPS Office missing → ask the user to install it: https://www.wps.cn/product/wpsmac
- Node.js missing or version < 18 → ask the user to install it: https://nodejs.org/
- If a prerequisite is not met, stop here and do not continue

### Step 2: Run the one-click install script

```bash
# Go to the project root (the folder that contains this file)
cd <project root>

# Make it executable and run it
chmod +x scripts/auto-install-mac.sh
./scripts/auto-install-mac.sh
```

The script does all of this automatically:
- Checks the prerequisites again (macOS, WPS Office, Node.js 18+)
- Creates the WPS add-in folder if it does not exist
- Installs the add-in files to `~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/claude-assistant_/` (the trailing `_` in the folder name is required)
- Updates publish.xml to register the add-in
- Runs `npm install` to install dependencies
- Runs `npm run build` to compile TypeScript
- Runs `claude mcp add wps-office` to register the MCP Server
- Creates symlinks to register the skills in `~/.claude/skills/`

### Step 3: Verify the installation

Run each check below. All of them must pass:

```bash
# 1. MCP Server is registered (the output should include wps-office)
claude mcp list

# 2. Skills are registered (should list four folders or links: wps-excel, wps-word, wps-ppt, wps-office)
ls ~/.claude/skills/

# 3. The build output exists
ls wps-office-mcp/dist/index.js

# 4. WPS add-in is installed (the folder name ends with _)
ls ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/claude-assistant_/

# 5. publish.xml has the add-in registered (the output should include claude-assistant)
grep "claude-assistant" ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/publish.xml
```

### Step 4: Tell the user

After installing, always tell the user to do the following:
1. **Restart Claude Code** (required, skills load only at startup)
2. Restart WPS Office
3. Open any Excel, Word or PPT document
4. Find the "Claude Assistant" tab at the top of WPS and check that the status shows "Polling""

### ⚠️ Known issue

**macOS sandbox folder permission prompt**
- What happens: the first time a check reads `~/Library/Containers/com.kingsoft.wpsoffice.mac/...`, macOS asks for file access permission
- What to do: click "Allow". It will not ask again
- Impact: none. This is normal macOS sandbox behaviour

---

## Linux installation

### Step 1: Check the prerequisites

```bash
# Check the operating system (must be Linux)
uname -s

# Check whether WPS Office is installed
which wps || ls /opt/kingsoft/wps-office

# Check the Node.js version (must be >= 18.0.0)
node -v
```

**If a prerequisite is missing**:
- WPS Office missing -> ask the user to install it: https://linux.wps.cn
- Node.js missing or version < 18 -> ask the user to install it: https://nodejs.org/

### Step 2: Manual installation

```bash
# Go to the project root
cd <project root>

# Install dependencies and build
cd wps-office-mcp
npm install
rm -rf dist
npm run build
cd ..

# Copy the add-in to the WPS folder (the folder name must end with _)
mkdir -p ~/.local/share/Kingsoft/wps/jsaddons
cp -R wps-claude-assistant ~/.local/share/Kingsoft/wps/jsaddons/claude-assistant_

# Create publish.xml
# Note: enable="enable_dev" is development mode (default). If loading fails, try enable="true" (release mode)
cat > ~/.local/share/Kingsoft/wps/jsaddons/publish.xml << 'EOF'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<jsplugins>
  <jsplugin name="claude-assistant" type="wps,et,wpp" url="claude-assistant_/" enable="enable_dev"/>
</jsplugins>
EOF

# Register the MCP Server
claude mcp add wps-office node $(pwd)/wps-office-mcp/dist/index.js

# Register the Skills
mkdir -p ~/.claude/skills
ln -sf $(pwd)/skills/wps-excel ~/.claude/skills/wps-excel
ln -sf $(pwd)/skills/wps-word ~/.claude/skills/wps-word
ln -sf $(pwd)/skills/wps-ppt ~/.claude/skills/wps-ppt
ln -sf $(pwd)/skills/wps-office ~/.claude/skills/wps-office
```

### Step 3: Verify the installation

```bash
# 1. MCP Server is registered
claude mcp list

# 2. Skills is registered
ls ~/.claude/skills/

# 3. The build output exists
ls wps-office-mcp/dist/index.js

# 4. WPS add-in is installed (the folder name ends with _)
ls ~/.local/share/Kingsoft/wps/jsaddons/claude-assistant_/

# 5. publish.xml is registered
grep "claude-assistant" ~/.local/share/Kingsoft/wps/jsaddons/publish.xml
```

### Step 4: Tell the user

1. **Restart Claude Code** (required)
2. Restart WPS Office
3. Open any document and look for the "Claude Assistant" tab

### ⚠️ Linux startup order (important)

Issue #17 report: on Kylin Linux and similar distributions, WPS may exit unexpectedly if Claude Code (MCP server) starts while WPS is already running.

**Correct startup order**:
1. Start **Claude Code** first (this starts the MCP server)
2. Then start **WPS Office** (the add-in polls over HTTP and finds port 58891 ready)
3. Use the WPS MCP tools

If WPS is already running, save your work and close WPS, then restart in the order above.

### Linux key paths

| Item | Path |
|------|------|
| WPS add-in base folder | `~/.local/share/Kingsoft/wps/jsaddons/` |
| Add-in install folder | `<base folder>/claude-assistant_/` (trailing `_` required) |
| publish.xml | `<base folder>/publish.xml` |

---

## Windows installation

### Step 1: Check the prerequisites

```powershell
# Check whether the WPS Office add-in folder exists
Test-Path "$env:APPDATA\kingsoft\wps\jsaddons"

# Check the Node.js version (must be >= 18.0.0)
node -v
```

**If a prerequisite is missing**:
- WPS add-in folder missing → ask the user to install WPS Office: https://www.wps.cn/
- Node.js missing or version < 18 → ask the user to install it: https://nodejs.org/
- If a prerequisite is not met, stop here and do not continue

### Step 2: Run the one-click install script

```powershell
# Go to the project root
cd <project root>

# Run the install script
powershell -ExecutionPolicy Bypass -File scripts/auto-install.ps1
```

The script does all of this automatically:
- Checks for Node.js 18+
- Runs `npm install` to install dependencies
- Runs `npm run build` to compile TypeScript
- Registers the MCP server with Claude Code (`claude mcp add`)
- Copies the skills to `%USERPROFILE%\.claude\skills\`
- Installs the WPS add-in to `%APPDATA%\kingsoft\wps\jsaddons\wps-claude-addon_\` (the trailing `_` in the folder name is required)
- Updates publish.xml to register the add-in

### Step 3: Verify the installation

```powershell
# 1. MCP Server is registered
claude mcp list

# 2. Skills are registered (should list wps-excel, wps-word, wps-ppt, wps-office)
Get-ChildItem "$env:USERPROFILE\.claude\skills"

# 3. The build output exists
Test-Path "wps-office-mcp\dist\index.js"

# 4. WPS add-in is installed
Test-Path "$env:APPDATA\kingsoft\wps\jsaddons\wps-claude-addon_"

# 5. publish.xml has the add-in registered
Select-String -Path "$env:APPDATA\kingsoft\wps\jsaddons\publish.xml" -Pattern "wps-claude-addon"
```

### Step 4: Tell the user

After installing, always tell the user:
1. **Restart Claude Code** (required)
2. Restart WPS Office
3. Look for the "Claude Assistant" tab

---

## key paths

### macOS

| Item | Path |
|------|------|
| WPS add-in base folder | `~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/` |
| Add-in install folder | `<base folder>/claude-assistant_/` (trailing `_` required) |
| publish.xml | `<base folder>/publish.xml` |
| Skills folder | `~/.claude/skills/` (4 symlinks) |
| MCP Server entry point | `<project root>/wps-office-mcp/dist/index.js` |
| HTTP polling port | `58891` |

### Windows

| Item | Path |
|------|------|
| WPS add-in base folder | `%APPDATA%\kingsoft\wps\jsaddons\` |
| Add-in install folder | `<base folder>\wps-claude-addon_\` (trailing `_` required) |
| publish.xml | `<base folder>\publish.xml` |
| Skills folder | `%USERPROFILE%\.claude\skills\` (copied, not symlinked) |
| MCP Server configuration | registered with `claude mcp add --scope user` (stored by Claude Code) |

---

## Error handling

If installation fails, use the guide below:

### npm install fails

```bash
# Clear the cache and try again
cd wps-office-mcp
rm -rf node_modules package-lock.json
npm install
```

If it still fails, check the Node.js version:
```bash
node -v
# Must be >= 18.0.0, otherwise upgrade Node.js
```

### npm run build (TypeScript build) fails

```bash
cd wps-office-mcp
rm -rf dist node_modules
npm install
npm run build
```

If you see `tsc: command not found`, typescript is not installed. Check that it is listed under devDependencies in package.json.

### MCP Server registration fails

Register manually:
```bash
claude mcp add wps-office node <absolute path to project root>/wps-office-mcp/dist/index.js
```

Note: replace `<absolute path to project root>` with the real path. Do not use a relative path or a variable.

### Skills symlink creation fails

```bash
PROJECT_DIR=<absolute path to project root>
mkdir -p ~/.claude/skills
ln -sf "$PROJECT_DIR/skills/wps-excel" ~/.claude/skills/wps-excel
ln -sf "$PROJECT_DIR/skills/wps-word" ~/.claude/skills/wps-word
ln -sf "$PROJECT_DIR/skills/wps-ppt" ~/.claude/skills/wps-ppt
ln -sf "$PROJECT_DIR/skills/wps-office" ~/.claude/skills/wps-office
```

Verify:
```bash
ls -la ~/.claude/skills/
# You should see 4 symlinks pointing to the skills/ subfolders in the project
```

### WPS does not show the "Claude Assistant" tab

1. Check that the add-in folder was copied and that its name ends with `_`:
```bash
# macOS
ls ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/claude-assistant_/
# Should contain main.js, manifest.xml, ribbon.xml and others
```

2. Check that publish.xml has the entry:
```bash
# macOS
cat ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/publish.xml
# Should contain a <jsplugin name="claude-assistant" .../> entry
```

3. Save your work, then force quit and restart WPS:
```bash
# macOS
pkill -f wpsoffice
sleep 2
open /Applications/wpsoffice.app
```

### HTTP polling port 58891 is in use (macOS)

```bash
# See what is using the port
lsof -i :58891

# Stop that process
kill <PID>
```

### macOS add-in folder permission denied

```bash
# Create the folder manually
mkdir -p ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons

# Fix the permissions
chmod -R 755 ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons
```

---

## Known issues and troubleshooting (upstream GitHub issues)

### Issue #6: MCP connection fails ("Failed to connect")

**Symptom**: `claude mcp list` shows `wps-office: Failed to connect`.

**Cause**: the build output in dist is out of date and registers duplicate tool names, so the MCP server crashes at startup.

**Fix**:
```bash
cd wps-office-mcp
# Remove the old build output and rebuild (key step)
rm -rf dist
npm run build
# Check that it starts (you should see "Server started successfully")
node dist/index.js 2>&1 | head -5
# Ctrl+C to exit
```

If it still fails, do a full rebuild:
```bash
cd wps-office-mcp
rm -rf dist node_modules
npm install
npm run build
```

Then register the MCP server again:
```bash
claude mcp remove wps-office
claude mcp add wps-office node <absolute path to project>/wps-office-mcp/dist/index.js
```

### Issue #5: Linux WPS cannot find the add-in

**Symptom**: on Linux (such as Arch Linux) the install succeeds, but the Claude Assistant tab does not appear in WPS.

**Cause**: the install script left the trailing `_` off the Linux add-in folder name and did not update publish.xml. WPS only recognises jsaddons folders whose names end with `_`.

**Fix**:
```bash
# 1. Check the current install path (the old, wrong path)
ls ~/.local/share/Kingsoft/wps/jsaddons/wps-claude-addon 2>/dev/null

# 2. If the old folder exists, delete it and reinstall
rm -rf ~/.local/share/Kingsoft/wps/jsaddons/wps-claude-addon

# 3. Copy manually to the correct path (the folder name must end with _)
cp -R <project root>/wps-claude-assistant ~/.local/share/Kingsoft/wps/jsaddons/claude-assistant_

# 4. Create publish.xml (also needed on Linux)
cat > ~/.local/share/Kingsoft/wps/jsaddons/publish.xml << 'EOF'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<jsplugins>
  <jsplugin name="claude-assistant" type="wps,et,wpp" url="claude-assistant_/" enable="enable_dev"/>
</jsplugins>
EOF

# 5. Restart WPS
pkill -f wps
# Then reopen WPS
```

**Note**: the WPS add-in folder can differ between Linux distributions. Known paths:
- Common: `~/.local/share/Kingsoft/wps/jsaddons/`
- Some distributions: `~/.kingsoft/wps/jsaddons/`

If none of these paths work, search for it like this:
```bash
find / -path "*/Kingsoft/wps/jsaddons" -type d 2>/dev/null
find / -path "*kingsoft/wps/jsaddons" -type d 2>/dev/null
```

### Issue #4: WPS add-in fails at startup with "arguments error"

**Symptom**: WPS shows `ERROR: arguments error at <anonymous>:1:89`.

**Cause**: manifest.xml has no `<ribbon>` and `<scripts>` tags, so WPS cannot find the add-in entry point.

**Fix**:

This is fixed in `wps-claude-assistant/manifest.xml`, which now declares both. If you still see the error:

```bash
# 1. Check that manifest.xml declares ribbon and scripts
grep -E "ribbon|scripts" <add-in install folder>/manifest.xml
# You should see something like:
#   <ribbon src="ribbon.xml"/>
#   <script src="main.js"/>

# 2. Check that ribbon.xml and main.js exist
ls <add-in install folder>/ribbon.xml
ls <add-in install folder>/main.js

# 3. Copy the add-in again (use the latest version)
# macOS:
rm -rf ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/claude-assistant_
cp -R <project root>/wps-claude-assistant ~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons/claude-assistant_

# 4. Restart WPS
pkill -f wpsoffice
sleep 2
open /Applications/wpsoffice.app
```
