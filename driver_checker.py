import csv
import ctypes
import re
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import urllib.parse
import webbrowser
import win32com.client


class DriverCheckerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Windows Driver Manager & Hardware ID Lookup")
        self.root.geometry("1020x660")
        self.all_drivers = []
        self.sort_reverse = False

        top_frame = tk.Frame(root, pady=10)
        top_frame.pack(fill=tk.X, padx=10)

        self.scan_btn = tk.Button(
            top_frame, text="Scan Drivers & Check Updates",
            command=self.start_scan, bg="#0078D7", fg="white",
            font=("Segoe UI", 10, "bold"), padx=15, pady=5
        )
        self.scan_btn.pack(side=tk.LEFT)

        self.status_label = tk.Label(top_frame, text="Ready to scan.", font=("Segoe UI", 10))
        self.status_label.pack(side=tk.LEFT, padx=15)

        search_frame = tk.Frame(top_frame)
        search_frame.pack(side=tk.RIGHT)
        tk.Label(search_frame, text="Filter:", font=("Segoe UI", 10)).pack(side=tk.LEFT, padx=5)
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", self.apply_filters)
        self.search_entry = tk.Entry(search_frame, textvariable=self.search_var, font=("Segoe UI", 10), width=24)
        self.search_entry.pack(side=tk.LEFT)

        filter_bar = tk.Frame(root)
        filter_bar.pack(fill=tk.X, padx=10, pady=(0, 5))

        tk.Label(
            filter_bar,
            text="Installed Drivers (Click headers to sort, select a row for actions):",
            font=("Segoe UI", 10, "bold")
        ).pack(side=tk.LEFT)

        self.hide_ms_var = tk.BooleanVar(value=True)
        self.hide_ms_chk = tk.Checkbutton(
            filter_bar, text="Hide built-in Windows inbox drivers (2006-06-21)",
            variable=self.hide_ms_var, command=self.apply_filters, font=("Segoe UI", 9)
        )
        self.hide_ms_chk.pack(side=tk.RIGHT)

        tree_frame = tk.Frame(root)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=2)

        columns = ("device", "version", "date", "provider", "hwid")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=14)

        headers = {
            "device": ("Device Name", 300),
            "version": ("Driver Version", 120),
            "date": ("Driver Date", 95),
            "provider": ("Provider", 140),
            "hwid": ("Primary Hardware ID", 320),
        }
        for col, (text, width) in headers.items():
            self.tree.heading(col, text=text, command=lambda c=col: self.sort_column(c))
            self.tree.column(col, width=width)

        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        action_frame = tk.Frame(root, pady=8)
        action_frame.pack(fill=tk.X, padx=10)

        tk.Button(
            action_frame, text="Search MS Update Catalog",
            command=self.search_ms_catalog, bg="#107C10", fg="white",
            font=("Segoe UI", 9, "bold"), padx=10, pady=4
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            action_frame, text="Search Web",
            command=self.search_web, bg="#5C2D91", fg="white",
            font=("Segoe UI", 9, "bold"), padx=10, pady=4
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            action_frame, text="Copy Hardware ID",
            command=self.copy_hwid, bg="#4A4A4A", fg="white",
            font=("Segoe UI", 9), padx=10, pady=4
        ).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(
            action_frame, text="Install Driver (.inf)...",
            command=self.install_inf_driver, bg="#D83B01", fg="white",
            font=("Segoe UI", 9, "bold"), padx=10, pady=4
        ).pack(side=tk.RIGHT)

        tk.Button(
            action_frame, text="Export CSV",
            command=self.export_csv, bg="#2B579A", fg="white",
            font=("Segoe UI", 9), padx=10, pady=4
        ).pack(side=tk.RIGHT, padx=(0, 6))

        tk.Label(root, text="Windows Update Driver Results:", font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=10, pady=(4, 0))
        self.update_box = tk.Text(root, height=4, font=("Segoe UI", 9), state=tk.DISABLED, bg="#F4F4F4")
        self.update_box.pack(fill=tk.X, padx=10, pady=(4, 10))

    def start_scan(self):
        self.scan_btn.config(state=tk.DISABLED)
        self.status_label.config(text="Scanning installed drivers...")
        self.all_drivers.clear()
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.set_update_text("Waiting for scan...")
        threading.Thread(target=self.run_checks, daemon=True).start()

    def run_checks(self):
        import pythoncom
        pythoncom.CoInitialize()
        try:
            wmi = win32com.client.GetObject("winmgmts:")
            drivers = wmi.ExecQuery(
                "SELECT DeviceName, DriverVersion, DriverDate, DriverProviderName, HardwareID FROM Win32_PnPSignedDriver"
            )
            driver_list = []
            for d in drivers:
                if d.DeviceName:
                    raw_date = str(d.DriverDate)[:8] if d.DriverDate else ""
                    formatted_date = f"{raw_date[:4]}-{raw_date[4:6]}-{raw_date[6:8]}" if len(raw_date) == 8 else "Unknown"
                    if isinstance(d.HardwareID, (tuple, list)) and len(d.HardwareID) > 0:
                        hwid = str(d.HardwareID[0])
                    elif isinstance(d.HardwareID, str) and d.HardwareID.strip():
                        hwid = d.HardwareID.strip()
                    else:
                        hwid = "N/A"
                    provider = d.DriverProviderName or "Unknown"
                    driver_list.append((d.DeviceName, d.DriverVersion or "N/A", formatted_date, provider, hwid))

            driver_list.sort(key=lambda x: x[0].lower())
            self.all_drivers = driver_list
            self.root.after(0, self.apply_filters)
            self.root.after(0, lambda: self.status_label.config(text="Querying Windows Update (this may take a minute)..."))

            update_session = win32com.client.Dispatch("Microsoft.Update.Session")
            update_searcher = update_session.CreateUpdateSearcher()
            search_result = update_searcher.Search("IsInstalled=0 and Type='Driver'")
            if search_result.Updates.Count == 0:
                msg = "All drivers checked against Windows Update are up to date!"
            else:
                updates = [f"• {u.Title}" for u in search_result.Updates]
                msg = f"Found {len(updates)} driver update(s) available:\n" + "\n".join(updates)
            self.root.after(0, self.set_update_text, msg)
        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("Error", f"An error occurred:\n{str(e)}"))
            self.root.after(0, lambda: self.status_label.config(text="Scan failed."))
        finally:
            pythoncom.CoUninitialize()
            self.root.after(0, lambda: self.scan_btn.config(state=tk.NORMAL))

    def apply_filters(self, *args):
        query = self.search_var.get().lower()
        hide_ms = self.hide_ms_var.get()
        filtered = []
        for d in self.all_drivers:
            if hide_ms and d[2] == "2006-06-21" and d[3].lower() == "microsoft":
                continue
            if query and not (query in d[0].lower() or query in d[3].lower() or query in d[4].lower()):
                continue
            filtered.append(d)
        self.populate_tree(filtered)
        if self.all_drivers:
            self.status_label.config(text=f"Showing {len(filtered)} of {len(self.all_drivers)} drivers.")

    def populate_tree(self, driver_list):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for item in driver_list:
            self.tree.insert("", tk.END, values=item)

    def sort_column(self, col):
        col_index = {"device": 0, "version": 1, "date": 2, "provider": 3, "hwid": 4}[col]
        self.sort_reverse = not self.sort_reverse
        self.all_drivers.sort(key=lambda x: str(x[col_index]).lower(), reverse=self.sort_reverse)
        self.apply_filters()

    def get_selected_driver(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("No Selection", "Please click on a driver in the list first.")
            return None
        return self.tree.item(selected[0])["values"]

    def get_base_hwid(self, hwid):
        return re.split(r"&(?:SUBSYS|REV|MI)_", str(hwid), flags=re.IGNORECASE)[0]

    def search_ms_catalog(self):
        driver = self.get_selected_driver()
        if not driver:
            return
        hwid = str(driver[4])
        if hwid == "N/A":
            messagebox.showwarning("No Hardware ID", "This virtual device does not have a valid Hardware ID.")
            return
        base_hwid = self.get_base_hwid(hwid)
        params = urllib.parse.urlencode({"q": base_hwid})
        host = "www." + "catalog.update." + "microsoft.com"
        url = urllib.parse.urlunparse(("https", host, "/Search.aspx", "", params, ""))
        webbrowser.open(url)

    def search_web(self):
        driver = self.get_selected_driver()
        if not driver:
            return
        device_name, _, _, _, hwid = driver
        hwid = str(hwid)
        if hwid != "N/A":
            base_hwid = self.get_base_hwid(hwid)
            query = f'"{base_hwid}" "{device_name}" driver'
        else:
            query = f'"{device_name}" driver'
        params = urllib.parse.urlencode({"q": query})
        host = "www." + "bing" + ".com"
        url = urllib.parse.urlunparse(("https", host, "/search", "", params, ""))
        webbrowser.open(url)

    def copy_hwid(self):
        driver = self.get_selected_driver()
        if not driver:
            return
        hwid = str(driver[4])
        self.root.clipboard_clear()
        self.root.clipboard_append(hwid)
        self.status_label.config(text=f"Copied to clipboard: {hwid}")

    def export_csv(self):
        if not self.all_drivers:
            messagebox.showinfo("No Data", "Run a scan first before exporting.")
            return
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialfile="installed_drivers_backup.csv"
        )
        if not file_path:
            return
        try:
            with open(file_path, mode="w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(["Device Name", "Driver Version", "Driver Date", "Provider", "Hardware ID"])
                writer.writerows(self.all_drivers)
            messagebox.showinfo("Export Complete", f"Driver list saved to:\n{file_path}")
        except Exception as e:
            messagebox.showerror("Export Failed", str(e))

    def install_inf_driver(self):
        inf_path = filedialog.askopenfilename(
            title="Select Extracted Driver INF File",
            filetypes=[("Driver Setup Information", "*.inf")]
        )
        if not inf_path:
            return
        confirm = messagebox.askyesno(
            "Confirm Driver Installation",
            f"Install this driver package via Windows PnPUtil?\n\n{inf_path}\n\nNote: Only install drivers verified for Windows 10."
        )
        if confirm:
            ctypes.windll.shell32.ShellExecuteW(
                None, "runas", "pnputil.exe", f'/add-driver "{inf_path}" /install', None, 1
            )

    def set_update_text(self, text):
        self.update_box.config(state=tk.NORMAL)
        self.update_box.delete(1.0, tk.END)
        self.update_box.insert(tk.END, text)
        self.update_box.config(state=tk.DISABLED)


if __name__ == "__main__":
    root = tk.Tk()
    app = DriverCheckerApp(root)
    root.mainloop()

