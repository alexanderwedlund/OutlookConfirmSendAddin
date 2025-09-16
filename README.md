# Outlook Confirm Send Add-in (VSTO)

**What it does**  
Shows a confirmation dialog (in **Swedish**) before sending an email.  
It lists all recipients and marks them **(intern)** or **(extern)** by comparing their domain with the sender’s domain.

**Compatibility**  
- **Works:** Classic Outlook for Windows (COM/VSTO add-ins).  
- **Not supported:** New Outlook for Windows.

**Requirements**  
- Windows + Classic Outlook for Windows  
- .NET Framework 4.7.2 or later

## Install
1. Close Outlook.  
2. Run **`setup.exe`**

## Use
- Compose an email and click **Send**.  
- A Swedish prompt appears: confirm to send, or cancel to stop.

## Uninstall
1. Close Outlook.  
2. On Windows, open **Settings → Apps & Features (eller Control Panel → Programs and Features)**.
3. Find *Outlook Confirm Send Add-in* in the list and choose **Uninstall** or **Remove**.
4. After uninstall, start Outlook → go to **File** → **Options** → **Add-Ins** → **Manage: COM Add-ins** and check that the add-in is no longer listed/enabled.

## License
MIT
