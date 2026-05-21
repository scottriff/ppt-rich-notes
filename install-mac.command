#!/bin/bash
# install-mac.command
#
# One-click installer for the Rich Notes PowerPoint add-in (macOS).
# Double-click in Finder; restart PowerPoint; the Rich Notes button appears
# on the Home ribbon.
#
# How it works:
#   1. Downloads the latest manifest.xml from GitHub Pages
#   2. Drops it into PowerPoint's WEF folder, which Office scans on launch:
#        ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/
#   3. PowerPoint auto-loads the manifest on next launch.
#
# Note: if you've never sideloaded an Office add-in before on this Mac,
# the wef/ folder may not exist yet. The script creates it.

set -e

MANIFEST_URL="https://scottriff.github.io/ppt-rich-notes/manifest.xml"
WEF_DIR="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
MANIFEST_PATH="$WEF_DIR/ppt-rich-notes.manifest.xml"

echo ""
echo "======================================================"
echo "  Rich Notes PowerPoint Add-in - Installing..."
echo "======================================================"
echo ""

# Step 1 - ensure WEF folder exists
if [ ! -d "$WEF_DIR" ]; then
  echo "  Creating wef folder: $WEF_DIR"
  mkdir -p "$WEF_DIR"
fi

# Step 2 - download manifest
echo "  Downloading manifest..."
if ! curl -fsSL "$MANIFEST_URL" -o "$MANIFEST_PATH"; then
  echo ""
  echo "  Manifest download failed." >&2
  echo "  URL: $MANIFEST_URL" >&2
  echo "" >&2
  echo "  Likely causes:" >&2
  echo "    - No internet connection" >&2
  echo "    - GitHub Pages not yet enabled on the repo" >&2
  echo "    - Corporate firewall blocking github.io" >&2
  echo "" >&2
  read -p "Press Enter to close"
  exit 1
fi
echo "  Manifest saved."

echo ""
echo "======================================================"
echo "  Install complete."
echo ""
echo "  NEXT STEPS:"
echo "    1. Quit PowerPoint completely (Cmd-Q)."
echo "    2. Reopen PowerPoint with any deck."
echo "    3. The Rich Notes button appears on the Home tab,"
echo "       in a group on the right side of the ribbon."
echo "======================================================"
echo ""
echo "  To update the add-in later: just re-run this installer."
echo "  To uninstall: rm \"$MANIFEST_PATH\""
echo ""
read -p "Press Enter to close"
