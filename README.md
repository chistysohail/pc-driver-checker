# Windows Driver Manager & Hardware ID Lookup

A lightweight, native Python desktop application for Windows that audits installed PnP drivers, checks Microsoft's official Windows Update service for pending driver updates, looks up drivers safely by Hardware ID, and installs extracted `.inf` driver packages.

---

## Key Features & Functionality

### 1. Scanning & Update Detection
* **Scan Drivers & Check Updates (Blue Button):**
  * Queries Windows Management Instrumentation (`Win32_PnPSignedDriver`) in a background thread so the interface never freezes.
  * Lists every signed device driver along with its **Device Name**, **Driver Version**, **Driver Date**, **Provider**, and **Primary Hardware ID**.
  * Queries the native Windows Update Agent (`Microsoft.Update.Session`) for any uninstalled updates classified under `Type='Driver'` and displays the results in the bottom status box.

### 2. Filtering & Sorting
* **Real-Time Filter Box (Top Right):** Instantly filters the driver table as you type, matching against **Device Name**, **Provider**, or **Hardware ID**.
* **Hide Built-In Windows Inbox Drivers Checkbox:** Enabled by default. Hides generic Microsoft system drivers intentionally backdated to `2006-06-21` (which Microsoft uses for driver ranking), narrowing hundreds of system entries down to actual third-party hardware.
* **Sortable Columns:** Click any column header (**Device Name**, **Driver Version**, **Driver Date**, **Provider**, or **Primary Hardware ID**) to toggle ascending or descending sort order.

### 3. Driver Lookup & Research Tools
* **Search MS Update Catalog (Green Button):**
  * Automatically strips device-specific suffixes (`&SUBSYS_...`, `&REV_...`, and `&MI_...`) to extract the universal Vendor/Device ID (e.g., `PCI\VEN_8086&DEV_A13A`).
  * Opens the official Microsoft Update Catalog directly in your browser to check for WHQL-certified `.cab` driver packages.
* **Search Web (Purple Button):**
  * Runs a targeted web search combining the cleaned Hardware ID and Device Name to help locate official OEM support pages (Lenovo, Intel, Realtek, NVIDIA, etc.).
* **Copy Hardware ID (Gray Button):**
  * Copies the full, unmodified Primary Hardware ID of the selected device to your Windows clipboard for quick pasting into support forums or manufacturer search bars.

### 4. Backup & Installation Utilities
* **Export CSV (Dark Blue Button):**
  * Exports your complete list of installed drivers (including version numbers, dates, providers, and Hardware IDs) to a `.csv` spreadsheet as a backup snapshot.
* **Install Driver (.inf)... (Orange Button):**
  * Lets you browse for an extracted `.inf` setup file (such as one unpacked from a Microsoft Update Catalog `.cab` download).
  * Prompts for confirmation and launches Windows' built-in `pnputil.exe /add-driver "<file>" /install` with Administrator elevation (UAC) to install the driver cleanly without navigating Device Manager.

---

## Prerequisites & Setup

1. **Operating System:** Windows 10 or Windows 11.
2. **Python:** Python 3.8 or higher (with `tkinter` included).
3. **Dependencies:** Install `pywin32` to enable WMI and Windows Update COM communication:
   ```bash
   pip install pywin32
   ```

## How to Run

Open a terminal in the project directory and run:
```bash
python driver_checker.py
```

---

## Best Practices for Updating Drivers
* **Verify OS Compatibility:** When downloading drivers from the Microsoft Update Catalog, always check the **Products** column to ensure the package supports your exact OS version (e.g., Windows 10 vs. Windows 11 25H2).
* **Stick to Trusted Sources:** Only install `.inf` or `.exe` drivers downloaded from `https://microsoft.com` or your official hardware manufacturer (Lenovo, Intel, NVIDIA, AMD, Realtek).
