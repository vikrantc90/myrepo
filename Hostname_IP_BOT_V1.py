import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import subprocess
import re
import threading
import ipaddress
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


class NslookupBotApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Hostname / IP Resolver Bot")
        self.root.geometry("1180x760")
        self.root.minsize(1000, 650)
        self.root.configure(bg="#f4f7fb")

        self.results = []

        self.brand_primary = "#461E96"
        self.brand_secondary = "#00B4E6"
        self.success_color = "#00DC8C"
        self.error_color = "#E6008C"
        self.light_bg = "#f4f7fb"
        self.card_bg = "#ffffff"
        self.table_alt = "#F3EEFF"

        self.setup_styles()
        self.build_ui()

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "Title.TLabel",
            font=("Arial", 22, "bold"),
            foreground=self.brand_primary,
            background=self.light_bg
        )

        style.configure(
            "Subtitle.TLabel",
            font=("Arial", 10),
            foreground="#4F4F4F",
            background=self.light_bg
        )

        style.configure(
            "Custom.TButton",
            font=("Arial", 10, "bold"),
            padding=10
        )

        style.map(
            "Custom.TButton",
            background=[("active", "#EDE7FA")]
        )

        style.configure(
            "Treeview",
            font=("Arial", 10),
            rowheight=28,
            fieldbackground="white",
            background="white"
        )

        style.configure(
            "Treeview.Heading",
            font=("Arial", 10, "bold"),
            background=self.brand_primary,
            foreground="white"
        )

    def build_ui(self):
        main = tk.Frame(self.root, bg=self.light_bg)
        main.pack(fill="both", expand=True, padx=18, pady=18)

        header = tk.Frame(main, bg=self.light_bg)
        header.pack(fill="x", pady=(0, 12))

        ttk.Label(header, text="Hostname / IP Resolver Bot", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Enter one hostname or IP per line. Uses nslookup from CMD, shows unresolved rows in red, and exports to Excel.",
            style="Subtitle.TLabel"
        ).pack(anchor="w", pady=(4, 0))

        input_card = tk.Frame(main, bg=self.card_bg, bd=1, relief="solid")
        input_card.pack(fill="x", pady=(0, 12))

        tk.Label(
            input_card,
            text="Input List (Hostnames and/or IP addresses, one per line)",
            font=("Arial", 11, "bold"),
            bg=self.card_bg,
            fg="#1f1f1f"
        ).pack(anchor="w", padx=14, pady=(14, 8))

        self.input_text = tk.Text(
            input_card,
            height=10,
            font=("Consolas", 10),
            wrap="none",
            bd=1,
            relief="solid"
        )
        self.input_text.pack(fill="x", padx=14, pady=(0, 14))

        button_bar = tk.Frame(main, bg=self.light_bg)
        button_bar.pack(fill="x", pady=(0, 12))

        ttk.Button(button_bar, text="Resolve", style="Custom.TButton", command=self.resolve_threaded).pack(side="left", padx=(0, 10))
        ttk.Button(button_bar, text="Export to Excel", style="Custom.TButton", command=self.export_to_excel).pack(side="left", padx=(0, 10))
        ttk.Button(button_bar, text="Clear", style="Custom.TButton", command=self.clear_all).pack(side="left", padx=(0, 10))

        self.progress_label = tk.Label(
            button_bar,
            text="Ready",
            font=("Arial", 10, "bold"),
            bg=self.light_bg,
            fg=self.brand_primary
        )
        self.progress_label.pack(side="right")

        result_card = tk.Frame(main, bg=self.card_bg, bd=1, relief="solid")
        result_card.pack(fill="both", expand=True)

        tk.Label(
            result_card,
            text="Results",
            font=("Arial", 11, "bold"),
            bg=self.card_bg,
            fg="#1f1f1f"
        ).pack(anchor="w", padx=14, pady=(14, 8))

        table_frame = tk.Frame(result_card, bg=self.card_bg)
        table_frame.pack(fill="both", expand=True, padx=14, pady=(0, 14))

        columns = ("input_value", "input_type", "hostname", "ip_address", "status")

        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        self.tree.heading("input_value", text="Input")
        self.tree.heading("input_type", text="Input Type")
        self.tree.heading("hostname", text="Hostname")
        self.tree.heading("ip_address", text="IP Address")
        self.tree.heading("status", text="Status")

        self.tree.column("input_value", width=220, anchor="w")
        self.tree.column("input_type", width=120, anchor="center")
        self.tree.column("hostname", width=260, anchor="w")
        self.tree.column("ip_address", width=180, anchor="center")
        self.tree.column("status", width=150, anchor="center")

        yscroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        xscroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)

        self.tree.pack(side="left", fill="both", expand=True)
        yscroll.pack(side="right", fill="y")
        xscroll.pack(side="bottom", fill="x")

        self.tree.tag_configure("resolved", background="white", foreground="black")
        self.tree.tag_configure("not_resolved", background="#FFE5EC", foreground="red")
        self.tree.tag_configure("alternate", background=self.table_alt, foreground="black")
        self.tree.tag_configure("alternate_not_resolved", background="#FFD8E2", foreground="red")

    def clear_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

    def clear_all(self):
        self.input_text.delete("1.0", tk.END)
        self.clear_table()
        self.results = []
        self.progress_label.config(text="Cleared")

    def resolve_threaded(self):
        thread = threading.Thread(target=self.resolve_inputs, daemon=True)
        thread.start()

    def is_ip(self, value):
        try:
            ipaddress.ip_address(value.strip())
            return True
        except ValueError:
            return False

    def parse_nslookup(self, query, output, input_type):
        lower_output = output.lower()

        if "infoblox.amerisourcebergen.com can't find" in lower_output:
            return {
                "input_value": query,
                "input_type": input_type,
                "hostname": query if input_type == "Hostname" else "",
                "ip_address": query if input_type == "IP" else "",
                "status": "Not Resolved"
            }

        if "***" in output and "can't find" in lower_output:
            return {
                "input_value": query,
                "input_type": input_type,
                "hostname": query if input_type == "Hostname" else "",
                "ip_address": query if input_type == "IP" else "",
                "status": "Not Resolved"
            }

        if input_type == "Hostname":
            ip_matches = re.findall(r"Address:\s*([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)", output)
            if ip_matches:
                resolved_ip = ip_matches[-1]
                return {
                    "input_value": query,
                    "input_type": input_type,
                    "hostname": query,
                    "ip_address": resolved_ip,
                    "status": "Resolved"
                }

        if input_type == "IP":
            name_match = re.search(r"name\s*=\s*([^\s]+)", output, re.IGNORECASE)
            if name_match:
                resolved_host = name_match.group(1).strip()
                return {
                    "input_value": query,
                    "input_type": input_type,
                    "hostname": resolved_host,
                    "ip_address": query,
                    "status": "Resolved"
                }

            ptr_match = re.search(r"Name:\s*([^\s]+)", output, re.IGNORECASE)
            if ptr_match:
                resolved_host = ptr_match.group(1).strip()
                return {
                    "input_value": query,
                    "input_type": input_type,
                    "hostname": resolved_host,
                    "ip_address": query,
                    "status": "Resolved"
                }

        return {
            "input_value": query,
            "input_type": input_type,
            "hostname": query if input_type == "Hostname" else "",
            "ip_address": query if input_type == "IP" else "",
            "status": "Not Resolved"
        }

    def run_nslookup(self, query):
        try:
            completed = subprocess.run(
                ["nslookup", query],
                capture_output=True,
                text=True,
                shell=False,
                timeout=15
            )
            return (completed.stdout or "") + "\n" + (completed.stderr or "")
        except subprocess.TimeoutExpired:
            return "ERROR: nslookup command timed out"
        except Exception as e:
            return f"ERROR: {str(e)}"

    def resolve_inputs(self):
        raw = self.input_text.get("1.0", tk.END).strip()

        if not raw:
            messagebox.showwarning("Input Required", "Please enter at least one hostname or IP address.")
            return

        entries = [line.strip() for line in raw.splitlines() if line.strip()]
        self.results = []
        self.clear_table()

        total = len(entries)

        for idx, entry in enumerate(entries, start=1):
            self.progress_label.config(text=f"Resolving {idx}/{total}: {entry}")
            self.root.update_idletasks()

            input_type = "IP" if self.is_ip(entry) else "Hostname"
            output = self.run_nslookup(entry)
            row = self.parse_nslookup(entry, output, input_type)
            self.results.append(row)

            is_alt = (idx % 2 == 0)
            if row["status"] == "Not Resolved":
                tag = "alternate_not_resolved" if is_alt else "not_resolved"
            else:
                tag = "alternate" if is_alt else "resolved"

            self.tree.insert(
                "",
                tk.END,
                values=(
                    row["input_value"],
                    row["input_type"],
                    row["hostname"],
                    row["ip_address"],
                    row["status"]
                ),
                tags=(tag,)
            )

        self.progress_label.config(text=f"Completed: {total} item(s) processed")
        messagebox.showinfo("Done", f"Processed {total} item(s).")

    def export_to_excel(self):
        if not self.results:
            messagebox.showwarning("No Data", "There are no results to export.")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            title="Save Results As"
        )

        if not file_path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Resolution Results"

            headers = ["Input", "Input Type", "Hostname", "IP Address", "Status", "Exported At"]
            ws.append(headers)

            header_fill = PatternFill("solid", fgColor="461E96")
            header_font = Font(name="Arial", bold=True, color="FFFFFF")
            center = Alignment(horizontal="center", vertical="center")

            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center

            export_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            red_fill = PatternFill("solid", fgColor="FED0E2")
            red_font = Font(name="Arial", color="9C0006", bold=False)
            normal_font = Font(name="Arial", color="000000")

            for row in self.results:
                ws.append([
                    row["input_value"],
                    row["input_type"],
                    row["hostname"],
                    row["ip_address"],
                    row["status"],
                    export_time
                ])

            for r in range(2, ws.max_row + 1):
                status_value = ws[f"E{r}"].value
                for c in range(1, 7):
                    ws.cell(r, c).alignment = Alignment(horizontal="left", vertical="center")
                    if status_value == "Not Resolved":
                        ws.cell(r, c).fill = red_fill
                        ws.cell(r, c).font = red_font
                    else:
                        ws.cell(r, c).font = normal_font

            widths = {
                "A": 28,
                "B": 14,
                "C": 36,
                "D": 20,
                "E": 16,
                "F": 22
            }

            for col, width in widths.items():
                ws.column_dimensions[col].width = width

            wb.save(file_path)
            messagebox.showinfo("Success", f"Excel exported successfully:\n{file_path}")

        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export Excel.\n\nError: {str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = NslookupBotApp(root)
    root.mainloop()
