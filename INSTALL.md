# Rich Notes — Install Guide

PowerPoint add-in that attaches **rich notes** (formatted text, images, tables) to each slide. Survives across saves; persists inside the .pptx.

## Windows

1. Right-click [install-windows.bat](install-windows.bat) → **Save link as…** → save anywhere
2. Double-click the file you just saved
3. Wait for "Install complete." then close the window
4. **Quit PowerPoint completely**, then reopen
5. Click any slide → look on the **Home** ribbon (right side) for a **Rich Notes** group → click the button

## Mac

1. Right-click [install-mac.command](install-mac.command) → **Save link as…** → save to Downloads
2. Open **Terminal**, run:
   ```bash
   chmod +x ~/Downloads/install-mac.command
   ```
   (one-time — makes the installer executable; macOS strips the executable bit from downloaded files)
3. Double-click the file in Finder
4. Wait for "Install complete." then close the Terminal window
5. **Quit PowerPoint completely (Cmd-Q)**, then reopen
6. Click any slide → look on the **Home** ribbon (right side) for a **Rich Notes** group → click the button

## Using it

- Click any slide → task pane on the right shows that slide's notes
- Type, paste images, paste tables — auto-saves ~1 second after you stop
- Click another slide → that slide's notes load
- Save the .pptx (Ctrl+S / Cmd+S) — rich notes are stored inside the file
- Click **▶ Open Presenter** in the task pane footer to launch a dark-themed window that mirrors the active slide's notes in real time. Drag it to your second monitor for Teams presentations.

## Updating

Re-run the same installer — it downloads the latest version. Restart PowerPoint to pick it up.

## Uninstall

**Windows:** Open PowerShell and run:
```powershell
Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer' -Name 'PptRichNotes'
```

**Mac:** Open Terminal and run:
```bash
rm ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/ppt-rich-notes.manifest.xml
```

Then restart PowerPoint.

## Troubleshooting

| Symptom | Fix |
|---------|-----|
| "Sorry, we can't load the add-in" | Check internet — the add-in fetches its bundle from `scottriff.github.io`. Corporate firewalls may need to whitelist that domain. |
| Button doesn't appear after restart | Open Insert → Get Add-ins → My Add-ins → click "Rich Notes" to load it manually. If not listed, re-run the installer. |
| Installer fails to download manifest | GitHub Pages may not be enabled yet (ask Scott). Or your firewall blocks `github.io`. |
