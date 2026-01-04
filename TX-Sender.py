import customtkinter as ctk
import threading
import getpass
import socket
import json
import time
import os
from tkinter import messagebox
from openpyxl import Workbook, load_workbook

# ==============================================================================
# CONFIGURATION - Edit these values to match your deployment environment
# ==============================================================================

# --- Network Settings ---
# IP address of the receiver machine. Change this to the receiver's static IP.
# For local testing, use "127.0.0.1". For office use, set to receiver's LAN IP.
RECEIVER_IP = "127.0.0.1"

# TCP port for communication. Must match the receiver's TCP_PORT.
TCP_PORT = 65432

# Connection timeout in seconds for sending data.
NETWORK_TIMEOUT = 3.0

# How often to check if receiver is online (milliseconds).
LIVENESS_CHECK_INTERVAL = 8000

# --- File Settings ---
# Excel file to log sent transactions locally.
SENDER_EXCEL = "Sent_Transactions.xlsx"

# JSON file to store local history for quick access.
HISTORY_FILE = "Sender_History.json"

# Maximum number of history entries to keep.
MAX_HISTORY_ITEMS = 10

# --- App Settings ---
# Number of item rows in the transaction form.
NUM_ITEM_ROWS = 5


# ==================== THEME ====================
class Theme:
    PRIMARY = "#1976D2"
    PRIMARY_HOVER = "#1565C0"
    BACKGROUND = "#1A1A1A"
    SURFACE = "#242424"
    SURFACE_VARIANT = "#2D2D2D"
    
    TEXT_PRIMARY = "#FFFFFF"
    TEXT_SECONDARY = "#B0B0B0"
    TEXT_DISABLED = "#666666"
    
    SUCCESS = "#2E7D32"
    ERROR = "#C62828"
    ONLINE = "#2E7D32"
    OFFLINE = "#C62828"
    
    FONT_FAMILY = "Segoe UI"
    FONT_HEADING = (FONT_FAMILY, 12, "bold")
    FONT_BODY = (FONT_FAMILY, 12)
    FONT_SMALL = (FONT_FAMILY, 10)
    FONT_DISPLAY = (FONT_FAMILY, 28, "bold")
    FONT_AMOUNT = (FONT_FAMILY, 15, "bold")
    
    PAD = 8
    RADIUS = 8

# ==================== LANGUAGE & STRINGS ====================
class Strings:
    APP_TITLE = "📟 Accruals"
    TAB_TRANSACTION = "📝 Transaction"
    TAB_HISTORY = "📜 History"
    BTN_SEND = "📤 SEND"
    BTN_SENDING = "📡 Sending..."
    BTN_CLEAR = "🗑 CLEAR"
    PLACEHOLDER_COMPANY = "🏢 Company Name"
    PLACEHOLDER_AMOUNT = "0.00"
    PLACEHOLDER_DESC = "Description..."
    LBL_TOTAL_DEFAULT = "0.00 $"
    MSG_EMPTY_AMOUNT_TITLE = "Empty"
    MSG_EMPTY_AMOUNT = "Please enter at least one amount."
    MSG_ERROR_TITLE = "Error"
    MSG_ERROR_SEND_FAIL = "Send Failed:\n{e}"
    MSG_SEND_SUCCESS_TITLE = "✅ Success"
    MSG_SEND_SUCCESS = "Transaction sent successfully."
    MSG_CLEAR_HISTORY_TITLE = "Confirm"
    MSG_CLEAR_HISTORY = "Clear history?"
    EXCEL_HEADERS = ["DATE", "TIME", "USER", "COMPANY", "TRANSACTION", "AMOUNT"]
    DEFAULT_DESC = "Transaction"
    LBL_CURRENCY = "$"

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

# ==================== SENDER APP ====================
class SenderApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(Strings.APP_TITLE)
        self.geometry("420x550")
        self.resizable(False, False)
        self.configure(fg_color=Theme.BACKGROUND)
        
        # State & Data
        self.history_data = self.load_history()
        self.target_ip = RECEIVER_IP
        self.is_target_online = False
        
        # Identity
        self.hostname = socket.gethostname()
        self.local_ip = self._get_local_ip()
        
        # Build UI
        self.setup_ui()
        self.setup_excel()
        
        # Connection Monitoring
        self.after(500, self.check_liveness_loop)

    def _get_local_ip(self):
        """Retrieves the local network IP address."""
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.connect(("8.8.8.8", 80))
            ip = s.getsockname()[0]
            s.close()
            return ip
        except:
            return "127.0.0.1"

    # ==================== UI SETUP ====================
    def setup_ui(self):
        """Standardized header and tab layout."""
        header = ctk.CTkFrame(self, fg_color=Theme.SURFACE, height=48, corner_radius=0)
        header.pack(fill="x")
        header.pack_propagate(False)
        
        content_header = ctk.CTkFrame(header, fg_color="transparent")
        content_header.pack(expand=True)
        
        # Target Server Status (Primary Position)
        self.status_box = ctk.CTkFrame(content_header, fg_color=Theme.SURFACE_VARIANT, corner_radius=Theme.RADIUS)
        self.status_box.pack(side="left", padx=(0, 16))
        
        self.lbl_status = ctk.CTkLabel(
            self.status_box,
            text=f"{self.target_ip}",
            font=(Theme.FONT_FAMILY, 10, "bold"),
            text_color=Theme.TEXT_PRIMARY
        )
        self.lbl_status.pack(padx=8, pady=4)

        # User Host Info
        host_box = ctk.CTkFrame(content_header, fg_color=Theme.SURFACE_VARIANT, corner_radius=Theme.RADIUS)
        host_box.pack(side="left", padx=(0, 16))
        
        ctk.CTkLabel(
            host_box,
            text=f"👤 {self.hostname} • {self.local_ip}",
            font=(Theme.FONT_FAMILY, 10, "bold"),
            text_color=Theme.TEXT_SECONDARY
        ).pack(padx=8, pady=4)

        # Navigation Tabs
        self.seg_nav = ctk.CTkSegmentedButton(
            content_header,
            values=[Strings.TAB_TRANSACTION, Strings.TAB_HISTORY],
            command=self.switch_tab,
            height=32,
            font=(Theme.FONT_FAMILY, 12, "bold")
        )
        self.seg_nav.pack(side="right")
        self.seg_nav.set(Strings.TAB_TRANSACTION)
        
        # Tabs Container
        self.main_area = ctk.CTkFrame(self, fg_color="transparent")
        self.main_area.pack(fill="both", expand=True)
        
        self.frame_input = ctk.CTkFrame(self.main_area, fg_color="transparent")
        self.frame_history = ctk.CTkFrame(self.main_area, fg_color="transparent")
        
        self.setup_input_tab()
        self.setup_history_tab()
        self.frame_input.pack(fill="both", expand=True)

    def switch_tab(self, view):
        """Toggles between transaction input and history."""
        if view == Strings.TAB_TRANSACTION:
            self.frame_history.pack_forget()
            self.frame_input.pack(fill="both", expand=True)
        else:
            self.frame_input.pack_forget()
            self.frame_history.pack(fill="both", expand=True)

    def setup_input_tab(self):
        """Constructs the transaction entry form."""
        container = ctk.CTkFrame(self.frame_input, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=Theme.PAD, pady=Theme.PAD)
        
        self.btn_send = ctk.CTkButton(container, text=Strings.BTN_SEND, height=40, fg_color=Theme.SUCCESS, hover_color="#1B5E20", font=Theme.FONT_HEADING, command=self.send_data, state="disabled")
        self.btn_send.pack(fill="x", side="bottom")

        # Total Amount Display
        total_card = ctk.CTkFrame(container, fg_color=Theme.PRIMARY, corner_radius=Theme.RADIUS, height=48)
        total_card.pack(fill="x", pady=(0, Theme.PAD), side="bottom")
        total_card.pack_propagate(False)
        
        self.lbl_total = ctk.CTkLabel(
            total_card, 
            text=Strings.LBL_TOTAL_DEFAULT, 
            font=Theme.FONT_DISPLAY, 
            text_color=Theme.TEXT_PRIMARY,
            fg_color="transparent"
        )
        self.lbl_total.pack(expand=True)

        # Centered Company Entry
        cf = ctk.CTkFrame(container, fg_color="transparent")
        cf.pack(fill="x", pady=(Theme.PAD, Theme.PAD))
        self.entry_company = ctk.CTkEntry(cf, placeholder_text=Strings.PLACEHOLDER_COMPANY, width=320, height=38, font=(Theme.FONT_FAMILY, 12, "bold"), fg_color=Theme.SURFACE, border_width=0, justify="center")
        self.entry_company.pack(pady=4)
        
        # Scrollable Item Rows
        self.items_scroll = ctk.CTkScrollableFrame(container, fg_color="transparent", scrollbar_button_color=Theme.BACKGROUND, scrollbar_button_hover_color=Theme.BACKGROUND)
        self.items_scroll.pack(fill="both", expand=True, pady=(0, Theme.PAD))

        self.cost_entries = []
        for _ in range(NUM_ITEM_ROWS):
            row = ctk.CTkFrame(self.items_scroll, fg_color=Theme.SURFACE, corner_radius=Theme.RADIUS)
            row.pack(fill="x", pady=3)
            rc = ctk.CTkFrame(row, fg_color="transparent"); rc.pack(fill="x", padx=Theme.PAD, pady=4)
            
            af = ctk.CTkFrame(rc, fg_color="transparent"); af.pack(side="left", padx=(0, Theme.PAD))
            ctk.CTkLabel(af, text="$", font=Theme.FONT_AMOUNT, text_color=Theme.TEXT_SECONDARY, width=16).pack(side="left")
            ec = ctk.CTkEntry(af, placeholder_text=Strings.PLACEHOLDER_AMOUNT, width=90, height=32, font=Theme.FONT_AMOUNT, justify="right", fg_color=Theme.SURFACE_VARIANT, border_width=0, text_color=Theme.SUCCESS)
            ec.pack(side="left"); ec.bind("<KeyRelease>", self.update_total)
            
            ed = ctk.CTkEntry(rc, placeholder_text=Strings.PLACEHOLDER_DESC, height=32, font=Theme.FONT_BODY, fg_color=Theme.SURFACE_VARIANT, border_width=0)
            ed.pack(side="left", fill="x", expand=True)
            self.cost_entries.append((ed, ec))
            
        self._bind_mouse_wheel(self.items_scroll, self._scroll_items)

    def setup_history_tab(self):
        """Constructs the past transmissions list."""
        container = ctk.CTkFrame(self.frame_history, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=Theme.PAD, pady=Theme.PAD)
        
        self.history_scroll = ctk.CTkScrollableFrame(container, fg_color="transparent", scrollbar_button_color=Theme.BACKGROUND, scrollbar_button_hover_color=Theme.BACKGROUND)
        self.history_scroll.pack(fill="both", expand=True, pady=(0, Theme.PAD))
        
        ctk.CTkButton(container, text=Strings.BTN_CLEAR, height=32, fg_color=Theme.SURFACE_VARIANT, hover_color=Theme.ERROR, font=Theme.FONT_HEADING, command=self.clear_history).pack(fill="x")
        self.render_history()

    # ==================== NETWORKING ====================
    def check_liveness_loop(self):
        """Periodically checks if receiver is reachable."""
        threading.Thread(target=self._ping, daemon=True).start()
        self.after(LIVENESS_CHECK_INTERVAL, self.check_liveness_loop)

    def _ping(self):
        online = False
        try:
            with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
                s.settimeout(1.0)
                online = (s.connect_ex((self.target_ip, TCP_PORT)) == 0)
        except: pass
        self.after(0, lambda: self.update_status_ui(online))

    def update_status_ui(self, online):
        """Updates the status box based on connectivity."""
        self.is_target_online = online
        color = Theme.ONLINE if online else Theme.OFFLINE
        self.status_box.configure(fg_color=color)
        self.lbl_status.configure(text=self.target_ip)
        self.btn_send.configure(state="normal" if online else "disabled")

    def send_data(self):
        """Validates and transmits the transaction via TCP."""
        company = self.entry_company.get().strip()
        if not company:
            self.entry_company.configure(border_color=Theme.ERROR, border_width=2)
            self.after(1000, lambda: self.entry_company.configure(border_width=0))
            return
        
        items = []
        sum_total = 0.0
        for d_ent, c_ent in self.cost_entries:
            cost_str = c_ent.get().strip().replace(',', '.')
            if cost_str:
                try:
                    val = float(cost_str)
                    if val > 0:
                        items.append({"desc": d_ent.get().strip() or Strings.DEFAULT_DESC, "cost": val})
                        sum_total += val
                except: pass
        
        if not items:
            messagebox.showwarning(Strings.MSG_EMPTY_AMOUNT_TITLE, Strings.MSG_EMPTY_AMOUNT)
            return
        
        self.btn_send.configure(state="disabled", text=Strings.BTN_SENDING)
        def _exec():
            success = False
            try:
                payload = {"sender": getpass.getuser(), "company": company, "items": items, "total_sum": sum_total}
                with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
                    s.settimeout(NETWORK_TIMEOUT)
                    s.connect((self.target_ip, TCP_PORT))
                    s.sendall(json.dumps(payload, ensure_ascii=False).encode('utf-8'))
                    success = True
            except Exception as e:
                self.after(0, lambda: messagebox.showerror(Strings.MSG_ERROR_TITLE, Strings.MSG_ERROR_SEND_FAIL.format(e=e)))
            
            self.after(0, lambda: self.on_post_send(success, payload if success else None))
        threading.Thread(target=_exec, daemon=True).start()

    def on_post_send(self, success, payload):
        self.btn_send.configure(state="normal", text=Strings.BTN_SEND)
        if success:
            self._reset_entries()
            messagebox.showinfo(Strings.MSG_SEND_SUCCESS_TITLE, Strings.MSG_SEND_SUCCESS)
            self.save_to_local(payload)
            self.render_history()
            self.append_to_excel(payload)

    # ==================== DATA & UI HELPERS ====================
    def _reset_entries(self):
        self.entry_company.delete(0, 'end')
        for d, c in self.cost_entries: d.delete(0, 'end'); c.delete(0, 'end')
        self.update_total(None)

    def update_total(self, _):
        t = 0.0
        for _, c in self.cost_entries:
            try: t += float(c.get().strip().replace(',', '.'))
            except: pass
        self.lbl_total.configure(text=f"{t:,.2f} {Strings.LBL_CURRENCY}")

    def load_history(self):
        if not os.path.exists(HISTORY_FILE): return []
        try:
            with open(HISTORY_FILE, 'r', encoding='utf-8') as f: return json.load(f)
        except: return []

    def save_to_local(self, payload):
        entry = {"timestamp": time.strftime("%d.%m.%Y %H:%M"), "company": payload["company"], "total": payload["total_sum"], "items": payload["items"]}
        self.history_data.insert(0, entry)
        self.history_data = self.history_data[:MAX_HISTORY_ITEMS]
        try:
            with open(HISTORY_FILE, 'w', encoding='utf-8') as f: json.dump(self.history_data, f, ensure_ascii=False)
        except: pass

    def render_history(self):
        for w in self.history_scroll.winfo_children(): w.destroy()
        if not self.history_data:
            lbl = ctk.CTkLabel(self.history_scroll, text="...", font=Theme.FONT_BODY, text_color=Theme.TEXT_DISABLED)
            lbl.pack(pady=20); return
        
        cur_date = ""
        for item in self.history_data:
            ts = item["timestamp"]
            date_part = ts.split(" ")[0]
            if date_part != cur_date:
                dh = ctk.CTkFrame(self.history_scroll, fg_color=Theme.PRIMARY, corner_radius=Theme.RADIUS, height=28)
                dh.pack(fill="x", pady=(Theme.PAD if cur_date else 0, 6)); dh.pack_propagate(False)
                ctk.CTkLabel(dh, text=f"📅 {date_part}", font=Theme.FONT_HEADING, text_color=Theme.TEXT_PRIMARY).pack(expand=True)
                self._bind_mouse_wheel(dh, self._scroll_history)
                cur_date = date_part
            
            # Card UI
            card = ctk.CTkFrame(self.history_scroll, fg_color=Theme.SURFACE, corner_radius=Theme.RADIUS)
            card.pack(fill="x", pady=4)
            h = ctk.CTkFrame(card, fg_color="transparent"); h.pack(fill="x", padx=Theme.PAD, pady=(4, 2))
            l = ctk.CTkFrame(h, fg_color="transparent"); l.pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(l, text=item["company"], font=(Theme.FONT_FAMILY, 15, "bold"), text_color=Theme.TEXT_PRIMARY, anchor="w").pack(anchor="w")
            ctk.CTkLabel(l, text=f"⏰ {ts.split(' ')[1]}", font=(Theme.FONT_FAMILY, 11, "bold"), text_color=Theme.TEXT_DISABLED, anchor="w").pack(anchor="w")
            
            r = ctk.CTkFrame(h, fg_color="transparent"); r.pack(side="right")
            ctk.CTkLabel(r, text=f"{item['total']:,.2f} {Strings.LBL_CURRENCY}", font=(Theme.FONT_FAMILY, 16, "bold"), text_color=Theme.SUCCESS).pack(side="left", padx=(0, 8))
            ctk.CTkButton(r, text="↺", width=24, height=24, corner_radius=Theme.RADIUS, fg_color=Theme.SURFACE_VARIANT, hover_color=Theme.PRIMARY, font=(Theme.FONT_FAMILY, 12, "bold"), command=lambda i=item: self.load_draft(i)).pack(side="right")
            
            # Sub-items
            if item["items"]:
                ctk.CTkFrame(card, fg_color=Theme.SURFACE_VARIANT, height=1).pack(fill="x", padx=Theme.PAD, pady=1)
                ib = ctk.CTkFrame(card, fg_color="transparent"); ib.pack(fill="x", padx=Theme.PAD, pady=(2, 4))
                for si in item["items"]:
                    row = ctk.CTkFrame(ib, fg_color="transparent"); row.pack(fill="x", pady=0)
                    ctk.CTkLabel(row, text=f"→ {si.get('desc', Strings.DEFAULT_DESC)}", font=(Theme.FONT_FAMILY, 11, "bold"), text_color=Theme.TEXT_SECONDARY, anchor="w").pack(side="left", fill="x", expand=True)
                    ctk.CTkLabel(row, text=f"{si.get('cost', 0):,.2f} {Strings.LBL_CURRENCY}", font=Theme.FONT_SMALL, text_color=Theme.TEXT_PRIMARY).pack(side="right")
            
            self._bind_mouse_wheel(card, self._scroll_history)

    def load_draft(self, item):
        self.seg_nav.set(Strings.TAB_TRANSACTION); self.switch_tab(Strings.TAB_TRANSACTION)
        self.entry_company.delete(0, 'end'); self.entry_company.insert(0, item["company"])
        for d, c in self.cost_entries: d.delete(0, 'end'); c.delete(0, 'end')
        for i, row in enumerate(item["items"]):
            if i < len(self.cost_entries): self.cost_entries[i][0].insert(0, row["desc"]); self.cost_entries[i][1].insert(0, str(row["cost"]))
        self.update_total(None)

    def clear_history(self):
        if self.history_data and messagebox.askyesno(Strings.MSG_CLEAR_HISTORY_TITLE, Strings.MSG_CLEAR_HISTORY):
            self.history_data = []; self._save_full_history(); self.render_history()

    def _save_full_history(self):
        try:
            with open(HISTORY_FILE, 'w', encoding='utf-8') as f: json.dump(self.history_data, f, ensure_ascii=False)
        except: pass

    def setup_excel(self):
        if not os.path.exists(SENDER_EXCEL):
            wb = Workbook(); ws = wb.active; ws.append(Strings.EXCEL_HEADERS); wb.save(SENDER_EXCEL)
    
    def append_to_excel(self, payload):
        try:
            wb = load_workbook(SENDER_EXCEL); ws = wb.active
            d, t = time.strftime("%Y-%m-%d"), time.strftime("%H:%M")
            for i in payload["items"]: ws.append([d, t, payload["sender"], payload["company"], i['desc'], i['cost']])
            wb.save(SENDER_EXCEL)
        except: pass

    # ==================== HELPERS ====================
    def _bind_mouse_wheel(self, w, f):
        w.bind("<Button-4>", lambda e: f(e, -1)); w.bind("<Button-5>", lambda e: f(e, 1))
        w.bind("<MouseWheel>", lambda e: f(e, -1 if e.delta > 0 else 1))
        for c in w.winfo_children(): self._bind_mouse_wheel(c, f)

    def _scroll_items(self, _, d):
        if self.items_scroll._parent_canvas.yview() != (0.0, 1.0): self.items_scroll._parent_canvas.yview_scroll(d, "units")
    def _scroll_history(self, _, d):
        if self.history_scroll._parent_canvas.yview() != (0.0, 1.0): self.history_scroll._parent_canvas.yview_scroll(d, "units")

if __name__ == "__main__":
    SenderApp().mainloop()