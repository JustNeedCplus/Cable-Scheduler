#!/bin/bash
# Build Cable Schedule Builder macOS .app bundle

APP_NAME="Cable Schedule Builder"
APP_DIR="/Applications/${APP_NAME}.app"
SRC_DIR="$(cd "$(dirname "$0")" && pwd)"

echo "Building ${APP_NAME}..."
echo "Source: ${SRC_DIR}"

# Create .venv if needed
if [ ! -d "${SRC_DIR}/.venv" ]; then
    echo "Creating virtual environment..."
    python3 -m venv "${SRC_DIR}/.venv"
    source "${SRC_DIR}/.venv/bin/activate"
    pip install -r "${SRC_DIR}/requirements.txt"
else
    source "${SRC_DIR}/.venv/bin/activate"
fi

# Remove old app
rm -rf "${APP_DIR}"

# Create app bundle structure
mkdir -p "${APP_DIR}/Contents/MacOS"
mkdir -p "${APP_DIR}/Contents/Resources"

# Info.plist
cat > "${APP_DIR}/Contents/Info.plist" << 'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleName</key>
    <string>Cable Schedule Builder</string>
    <key>CFBundleDisplayName</key>
    <string>Cable Schedule Builder</string>
    <key>CFBundleIdentifier</key>
    <string>com.cableschedulebuilder.app</string>
    <key>CFBundleVersion</key>
    <string>1.0.0</string>
    <key>CFBundleShortVersionString</key>
    <string>1.0.0</string>
    <key>CFBundleExecutable</key>
    <string>CableScheduleBuilder</string>
    <key>CFBundlePackageType</key>
    <string>APPL</string>
    <key>LSMinimumSystemVersion</key>
    <string>10.15</string>
    <key>NSHighResolutionCapable</key>
    <true/>
</dict>
</plist>
PLIST

# Launcher script
cat > "${APP_DIR}/Contents/MacOS/CableScheduleBuilder" << LAUNCHER
#!/bin/bash
cd "${SRC_DIR}"
source "${SRC_DIR}/.venv/bin/activate"
python "${SRC_DIR}/main.py" "\$@"
LAUNCHER

chmod +x "${APP_DIR}/Contents/MacOS/CableScheduleBuilder"

echo ""
echo "Built: ${APP_DIR}"
echo "   Source code changes take effect immediately."
echo "   Only re-run this script to change app version or icon."
