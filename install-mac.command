#!/bin/bash
# install-mac.command
#
# One-click installer for the Rich Notes PowerPoint add-in (macOS).
# Double-click in Finder; restart PowerPoint; the Rich Notes button appears
# on the Home ribbon.
#
# How it works:
#   1. Downloads the latest manifest.xml from GitHub Pages
#   2. Parses the manifest's <Id> GUID to use as a stable filename
#   3. Cleans up any prior ppt-rich-notes manifest files in the wef/ folder
#   4. Drops the manifest into PowerPoint's WEF folder, which Office scans
#      on launch: ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/
#   5. Detects running PowerPoint and offers to quit it (Office only re-scans
#      the wef/ folder at process startup — leaving PPT open silently breaks
#      the install)
#
# Note: if you've never sideloaded an Office add-in before on this Mac,
# the wef/ folder may not exist yet. The script creates it.

set -e

MANIFEST_URL="https://scottriff.github.io/ppt-rich-notes/manifest.xml"
WEF_DIR="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
TMP_MANIFEST="$(mktemp -t ppt-rich-notes.XXXXXX.xml)"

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

# Step 2 - download manifest to a temp path first; only move into place after
# we've parsed it and confirmed it's valid.
echo "  Downloading manifest..."
if ! curl -fsSL "$MANIFEST_URL" -o "$TMP_MANIFEST"; then
  echo ""
  echo "  Manifest download failed." >&2
  echo "  URL: $MANIFEST_URL" >&2
  echo "" >&2
  echo "  Likely causes:" >&2
  echo "    - No internet connection" >&2
  echo "    - GitHub Pages unreachable" >&2
  echo "    - Corporate firewall blocking github.io" >&2
  echo "" >&2
  rm -f "$TMP_MANIFEST"
  read -p "Press Enter to close"
  exit 1
fi

# Step 3 - parse manifest <Id> to derive stable filename.
# Using sed instead of xmllint for max portability across macOS versions.
MANIFEST_ID=$(sed -n 's|.*<Id>\([^<]*\)</Id>.*|\1|p' "$TMP_MANIFEST" | head -1 | tr -d '[:space:]')
if [ -z "$MANIFEST_ID" ]; then
  echo "" >&2
  echo "  Could not read <Id> from the downloaded manifest." >&2
  echo "  The manifest may be malformed or the download may have been truncated." >&2
  echo "" >&2
  rm -f "$TMP_MANIFEST"
  read -p "Press Enter to close"
  exit 1
fi
echo "  Manifest Id: $MANIFEST_ID"

# Use the manifest GUID as the filename for cross-platform consistency
# with the Windows installer (which uses the GUID as the registry value name).
# Stable filename also means re-runs overwrite cleanly.
MANIFEST_PATH="$WEF_DIR/${MANIFEST_ID}.manifest.xml"

# Step 4 - aggressive cleanup of any prior ppt-rich-notes manifests in wef/.
# Handles upgrades from earlier installer versions that used a fixed filename
# (ppt-rich-notes.manifest.xml) or manually-placed files. We only remove
# files whose name OR contents reference this add-in, so other sideloaded
# add-ins are left alone.
if [ -d "$WEF_DIR" ]; then
  for f in "$WEF_DIR"/*.xml "$WEF_DIR"/*.manifest.xml; do
    [ -f "$f" ] || continue
    fname=$(basename "$f")
    # Match by filename pattern OR by manifest <Id> match
    if [[ "$fname" == *"ppt-rich-notes"* ]] || [[ "$fname" == "${MANIFEST_ID}"* ]]; then
      echo "  Removing prior manifest: $fname"
      rm -f "$f"
      continue
    fi
    # Match by contents (manifest <Id> equals ours)
    other_id=$(sed -n 's|.*<Id>\([^<]*\)</Id>.*|\1|p' "$f" 2>/dev/null | head -1 | tr -d '[:space:]')
    if [ "$other_id" = "$MANIFEST_ID" ]; then
      echo "  Removing prior manifest (matched by Id): $fname"
      rm -f "$f"
    fi
  done
fi

# Step 5 - move the validated manifest into place
mv "$TMP_MANIFEST" "$MANIFEST_PATH"
echo "  Manifest installed: $MANIFEST_PATH"

# Step 6 - PowerPoint must be fully quit to pick up the new manifest.
# Office for Mac scans the wef/ folder only at app launch. Any already-
# running PowerPoint process will miss the new add-in.
if pgrep -x "Microsoft PowerPoint" > /dev/null 2>&1; then
  echo ""
  echo "  PowerPoint is currently running."
  echo "  The add-in will NOT appear on the ribbon until you fully quit + reopen PowerPoint."
  echo ""
  read -p "  Quit PowerPoint now? (saves your work first — same as Cmd-Q) [y/N] " resp
  if [[ "$resp" =~ ^[Yy]$ ]]; then
    # Use AppleScript for a graceful quit (lets user save unsaved decks)
    osascript -e 'tell application "Microsoft PowerPoint" to quit' 2>/dev/null || true
    sleep 1
    # If still running after the polite quit (user cancelled the save dialog,
    # or PPT is hung), offer force-kill
    if pgrep -x "Microsoft PowerPoint" > /dev/null 2>&1; then
      echo "  PowerPoint did not quit gracefully (you may have cancelled the save dialog)."
      read -p "  Force-quit it now? [y/N] " resp2
      if [[ "$resp2" =~ ^[Yy]$ ]]; then
        pkill -x "Microsoft PowerPoint" 2>/dev/null || true
        sleep 1
        if pgrep -x "Microsoft PowerPoint" > /dev/null 2>&1; then
          echo "  Could not force-quit PowerPoint. Close it manually via Activity Monitor."
        else
          echo "  PowerPoint force-quit."
        fi
      fi
    else
      echo "  PowerPoint quit."
    fi
  else
    echo "  OK — quit PowerPoint yourself before testing the add-in."
  fi
fi

echo ""
echo "======================================================"
echo "  Install complete."
echo ""
echo "  NEXT STEPS:"
echo "    1. (If PowerPoint is still running) Quit it (Cmd-Q)."
echo "    2. Reopen PowerPoint with any deck."
echo "    3. The Rich Notes button appears on the Home tab,"
echo "       in a group on the right side of the ribbon."
echo "======================================================"
echo ""
echo "  To update the add-in later: just re-run this installer."
echo "  To uninstall: rm \"$MANIFEST_PATH\""
echo ""
read -p "Press Enter to close"
