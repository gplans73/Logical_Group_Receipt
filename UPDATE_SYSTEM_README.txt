Cloudflare update system setup

The app checks this URL when the user clicks "Check for Updates":

https://lgreceiptupdate.gplans.ca/latest.json

Required files in the web folder:
- latest.json
- Logical_Group_Receipt_Processor_Setup.exe
- Logical_Group_Receipt_Processor_Mac_Installer.dmg

Recommended latest.json for v5.8.26:

{
  "latest_version": "5.8.26",
  "windows_installer_url": "https://lgreceiptupdate.gplans.ca/Logical_Group_Receipt_Processor_Setup.exe",
  "mac_dmg_url": "https://lgreceiptupdate.gplans.ca/Logical_Group_Receipt_Processor_Mac_Installer.dmg",
  "release_notes": "Robust update fetch with urllib, TLS fallback, PowerShell fallback, curl fallback, and visible update error details."
}

v5.8.26 changes:
- Uses non-www update URL.
- If Python HTTPS fails inside the packaged app, it tries:
  1. normal urllib
  2. urllib SSL fallback
  3. Windows PowerShell Invoke-WebRequest
  4. curl
- If all fail, the UI shows the real last error instead of just "latest.json not found."
