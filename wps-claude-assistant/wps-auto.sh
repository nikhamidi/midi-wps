#!/bin/bash
# Input: target app type (et/wps/wpp) and local environment
# Output: WPS app start, switch and wait results (includes the Issue #17 start order check)
# Pos: macOS/Linux automatic start script, called by switchApp() in mac-poll-server.ts
# If you change this file, update this header and the README in its folder.
# WPS automatic start script - Mac
# Starts a WPS app and waits for the add-in to connect
# @author Laowang

SERVER_URL="http://127.0.0.1:58891"
POLL_TIMEOUT=30
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"

# Create a blank file
create_blank_file() {
    local file_type=$1
    local file_path="/tmp/wps_auto_blank"

    case $file_type in
        "xlsx")
            python3 -c "
import zipfile
with zipfile.ZipFile('${file_path}.xlsx', 'w') as zf:
    zf.writestr('[Content_Types].xml', '<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/></Types>')
    zf.writestr('_rels/.rels', '<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>')
    zf.writestr('xl/workbook.xml', '<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/></sheets></workbook>')
    zf.writestr('xl/_rels/workbook.xml.rels', '<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>')
    zf.writestr('xl/worksheets/sheet1.xml', '<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/></worksheet>')
" 2>/dev/null
            echo "${file_path}.xlsx"
            ;;
        "docx")
            python3 -c "
import zipfile
with zipfile.ZipFile('${file_path}.docx', 'w') as zf:
    zf.writestr('[Content_Types].xml', '<?xml version=\"1.0\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>')
    zf.writestr('_rels/.rels', '<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>')
    zf.writestr('word/document.xml', '<?xml version=\"1.0\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t></w:t></w:r></w:p></w:body></w:document>')
" 2>/dev/null
            echo "${file_path}.docx"
            ;;
        "pptx")
            # Use python-pptx to create a valid pptx
            python3 -c "
from pptx import Presentation
p = Presentation()
p.slides.add_slide(p.slide_layouts[6])  # blank layout
p.save('${file_path}.pptx')
" 2>/dev/null
            echo "${file_path}.pptx"
            ;;
    esac
}

# Start a WPS app
start_app() {
    local app_type=$1
    local file_path=""

    case $app_type in
        "et"|"excel")
            echo "[WPS-Auto] Start the Excel..."
            file_path=$(create_blank_file "xlsx")
            ;;
        "wps"|"word")
            echo "[WPS-Auto] Start the Word..."
            file_path=$(create_blank_file "docx")
            ;;
        "wpp"|"ppt")
            echo "[WPS-Auto] Start the PPT..."
            file_path=$(create_blank_file "pptx")
            ;;
        *)
            echo "[WPS-Auto] Unknown app type: $app_type"
            return 1
            ;;
    esac

    open "$file_path" 2>/dev/null
    return 0
}

# Close all WPS apps
close_all() {
    echo "[WPS-Auto] Close all WPS apps..."
    pkill -f "wpsoffice" 2>/dev/null
    sleep 2
}

# Wait for the add-in to connect
wait_connection() {
    local expected=$1
    local timeout=${2:-$POLL_TIMEOUT}
    local elapsed=0

    echo "[WPS-Auto] Waiting for $expected to connect..."

    while [ $elapsed -lt $timeout ]; do
        result=$(curl -s -X POST "$SERVER_URL/send" -H "Content-Type: application/json" -d '{"action":"getAppInfo"}' 2>/dev/null)

        if [ $? -eq 0 ]; then
            sleep 2
            app_name=$(cat /tmp/server.log 2>/dev/null | grep "收到结果" | tail -1 | grep -o '"appName":"[^"]*"' | cut -d'"' -f4)

            case $expected in
                "et"|"excel")
                    if echo "$app_name" | grep -qi "Excel"; then
                        echo "[WPS-Auto] ✅ Excel connected!"
                        return 0
                    fi
                    ;;
                "wps"|"word")
                    if echo "$app_name" | grep -qi "Word"; then
                        echo "[WPS-Auto] ✅ Word connected!"
                        return 0
                    fi
                    ;;
                "wpp"|"ppt")
                    if echo "$app_name" | grep -qi "PowerPoint"; then
                        echo "[WPS-Auto] ✅ PPT connected!"
                        return 0
                    fi
                    ;;
            esac
        fi

        sleep 1
        elapsed=$((elapsed + 3))
    done

    echo "[WPS-Auto] ❌ Connection timed out"
    return 1
}

# Switch app (core feature)
switch_to() {
    local target=$1

    # Issue #17: Check whether WPS is already running, so pkill does not kill an existing process
    if pgrep -f "wpsoffice" >/dev/null 2>&1; then
        echo "[WPS-Auto] WPS is already running, skipping restart"
        # Still wait for the connection
        wait_connection "$target"
        return $?
    fi

    close_all
    sleep 2
    start_app "$target"
    sleep 3
    wait_connection "$target"
}

# Get the connected app
get_current() {
    curl -s -X POST "$SERVER_URL/send" -H "Content-Type: application/json" -d '{"action":"getAppInfo"}' >/dev/null 2>&1
    sleep 2
    cat /tmp/server.log 2>/dev/null | grep "收到结果" | tail -1 | grep -o '"appName":"[^"]*"' | cut -d'"' -f4
}

# Main entry point
case $1 in
    "start")
        start_app "$2"
        ;;
    "stop"|"close")
        close_all
        ;;
    "switch")
        switch_to "$2"
        ;;
    "wait")
        wait_connection "$2" "$3"
        ;;
    "current")
        echo "Current connection: $(get_current)"
        ;;
    *)
        echo "WPS automation script - Mac)"
        echo ""
        echo "Usage:"
        echo "  $0 start <app>    start a WPS app"
        echo "  $0 stop           close all WPS"
        echo "  $0 switch <app>   switch to an app"
        echo "  $0 wait <app>     wait for an app to connect"
        echo "  $0 current        show the current connection"
        echo ""
        echo "App: et/excel, wps/word, wpp/ppt"
        ;;
esac
