import customtkinter as ctk
import threading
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
# Address to bind the server. Use "0.0.0.0" to accept connections from any IP.
BIND_ADDRESS = "0.0.0.0"

# TCP port for communication. Must match the sender's TCP_PORT.
TCP_PORT = 65432

# --- File Settings ---
# Excel file to log received transactions.
RECEIVER_EXCEL = "Received_Transactions.xlsx"

# JSON file to store history for quick access.
HISTORY_FILE = "Receiver_History.json"

# Maximum number of history entries to keep.
MAX_HISTORY_ITEMS = 100


# ==================== THEME ====================
class Theme:
    PRIMARY = "#2E7D32"
    PRIMARY_HOVER = "#1B5E20"
    BACKGROUND = "#1A1A1A"
    SURFACE = "#242424"
    SURFACE_VARIANT = "#2D2D2D"
    
    TEXT_PRIMARY = "#FFFFFF"
    TEXT_SECONDARY = "#B0B0B0"
    TEXT_DISABLED = "#666666"
    
    SUCCESS = "#2E7D32"
    ERROR = "#C62828"
    
    FONT_FAMILY = "Segoe UI"
    FONT_HEADING = (FONT_FAMILY, 12, "bold")
    FONT_BODY = (FONT_FAMILY, 12)
    FONT_SMALL = (FONT_FAMILY, 10)
    FONT_DISPLAY = (FONT_FAMILY, 28, "bold")
    
    PAD = 8
    RADIUS = 8

# ==================== LANGUAGE & STRINGS ====================
class Strings:
    APP_TITLE = "📟 Collections"
    TAB_MONITOR = "📊 Transaction"
    TAB_HISTORY = "📜 History"
    LBL_WAITING = "..."
    BTN_CLEAR = "🗑 CLEAR"
    MSG_ERROR_TITLE = "Error"
    MSG_ERROR_START_SERVER = "Server could not be started:\n{err}"
    MSG_CLEAR_HISTORY_TITLE = "Confirm"
    MSG_CLEAR_HISTORY = "Do you want to delete the entire history?"
    EXCEL_HEADERS = ["DATE", "TIME", "SENDER", "COMPANY", "DESCRIPTION", "AMOUNT"]
    DEFAULT_DESC = "Transaction"
    LBL_CURRENCY = "$"

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("green")

# ==================== RECEIVER APP ====================
class ReceiverApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(Strings.APP_TITLE)
        self.geometry("420x550")
        self.resizable(False, False)
        self.configure(fg_color=Theme.BACKGROUND)
        
        # State & Data
        self.running = True
        self.tcp_server = None
        self.history_data = self.load_history()
        self.monitor_cards = []
        self.history_needs_rebuild = False
        self.history_card_widgets = [] # Tracks UI widgets for smooth deletion
        
        # Local Identity
        self.hostname = socket.gethostname()
        self.local_ip = self._get_local_ip()
        
        # Initialization
        self.setup_ui()
        self.setup_excel()
        self.start_server()
    
    def _get_local_ip(self):
        """Retrieves the local IP address for networking."""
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
        """Builds the main application layout."""
        # Top Header (Host Info & Tabs)
        header = ctk.CTkFrame(self, fg_color=Theme.SURFACE, height=48, corner_radius=0)
        header.pack(fill="x")
        header.pack_propagate(False)
        
        header_content = ctk.CTkFrame(header, fg_color="transparent")
        header_content.pack(expand=True)
        
        # Host Identity
        host_info = ctk.CTkFrame(header_content, fg_color=Theme.SURFACE_VARIANT, corner_radius=Theme.RADIUS)
        host_info.pack(side="left", padx=(0, 16))
        
        ctk.CTkLabel(
            host_info,
            text=f"👤 {self.hostname} • {self.local_ip}",
            font=(Theme.FONT_FAMILY, 10, "bold"),
            text_color=Theme.TEXT_SECONDARY
        ).pack(padx=8, pady=4)

        # Segmented Tab Navigation
        self.seg_nav = ctk.CTkSegmentedButton(
            header_content,
            values=[Strings.TAB_MONITOR, Strings.TAB_HISTORY],
            command=self.switch_tab,
            height=32,
            font=(Theme.FONT_FAMILY, 12, "bold")
        )
        self.seg_nav.pack(side="right")
        self.seg_nav.set(Strings.TAB_MONITOR)

        # Content Area
        self.content_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.content_frame.pack(fill="both", expand=True)
        
        self.frame_monitor = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        self.frame_history = ctk.CTkFrame(self.content_frame, fg_color="transparent")
        
        self.setup_monitor_tab()
        self.setup_history_tab()
        
        self.frame_monitor.pack(fill="both", expand=True)

    def switch_tab(self, value):
        """Switches between Monitor and History views."""
        if value == Strings.TAB_MONITOR:
            self.frame_history.pack_forget()
            self.frame_monitor.pack(fill="both", expand=True)
        else:
            self.frame_monitor.pack_forget()
            if self.history_needs_rebuild:
                self.render_history()
                self.history_needs_rebuild = False
            self.frame_history.pack(fill="both", expand=True)
    def setup_monitor_tab(self):
        """Builds the real-time monitoring view."""
        container = ctk.CTkFrame(self.frame_monitor, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=Theme.PAD, pady=Theme.PAD)
        
        # Last Transaction Summary - Centered Layout
        total_card = ctk.CTkFrame(container, fg_color=Theme.PRIMARY, corner_radius=Theme.RADIUS, height=130)
        total_card.pack(fill="x", pady=(Theme.PAD, Theme.PAD))
        total_card.pack_propagate(False)
        
        # Inner frame for centering content
        inner = ctk.CTkFrame(total_card, fg_color="transparent")
        inner.pack(expand=True, pady=Theme.PAD)
        
        self.lbl_last_company = ctk.CTkLabel(inner, text=Strings.LBL_WAITING, font=ctk.CTkFont(family=Theme.FONT_FAMILY, size=18, weight="bold", underline=True), text_color="#A5D6A7", fg_color="transparent")
        self.lbl_last_company.pack()
        
        self.lbl_last_amt = ctk.CTkLabel(inner, text=f"0.00 {Strings.LBL_CURRENCY}", font=Theme.FONT_DISPLAY, text_color=Theme.TEXT_PRIMARY, fg_color="transparent")
        self.lbl_last_amt.pack()
        
        # Real-time card list
        self.monitor_scroll = ctk.CTkScrollableFrame(
            container,
            fg_color="transparent",
            scrollbar_button_color=Theme.BACKGROUND,
            scrollbar_button_hover_color=Theme.BACKGROUND
        )
        self.monitor_scroll.pack(fill="both", expand=True, pady=(0, Theme.PAD))
        
        ctk.CTkButton(
            container,
            text=Strings.BTN_CLEAR,
            height=32,
            fg_color=Theme.SURFACE_VARIANT,
            hover_color=Theme.ERROR,
            font=Theme.FONT_HEADING,
            command=self.clear_session
        ).pack(fill="x")
    
    def setup_history_tab(self):
        """Builds the searchable history view."""
        container = ctk.CTkFrame(self.frame_history, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=Theme.PAD, pady=Theme.PAD)
        
        self.history_scroll = ctk.CTkScrollableFrame(
            container,
            fg_color="transparent",
            scrollbar_button_color=Theme.BACKGROUND,
            scrollbar_button_hover_color=Theme.BACKGROUND
        )
        self.history_scroll.pack(fill="both", expand=True, pady=(0, Theme.PAD))
        
        ctk.CTkButton(
            container,
            text=Strings.BTN_CLEAR,
            height=32,
            fg_color=Theme.SURFACE_VARIANT,
            hover_color=Theme.ERROR,
            font=Theme.FONT_HEADING,
            command=self.clear_all_history
        ).pack(fill="x")
        
        self.render_history()

    # ==================== SERVER LOGIC ====================
    def start_server(self):
        """Starts the TCP server thread."""
        def _start():
            try:
                self.tcp_server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                self.tcp_server.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
                self.tcp_server.bind((BIND_ADDRESS, TCP_PORT))
                self.tcp_server.listen(5)
                threading.Thread(target=self.listen_tcp, daemon=True).start()
            except Exception as e:
                err = str(e)
                self.after(0, lambda: messagebox.showerror(Strings.MSG_ERROR_TITLE, Strings.MSG_ERROR_START_SERVER.format(err=err)))
        
        threading.Thread(target=_start, daemon=True).start()

    def listen_tcp(self):
        """Background loop accepting incoming client connections."""
        while self.running and self.tcp_server:
            try:
                self.tcp_server.settimeout(1.0)
                try:
                    conn, addr = self.tcp_server.accept()
                    threading.Thread(target=self.handle_connection, args=(conn,), daemon=True).start()
                except socket.timeout:
                    continue
            except:
                pass

    def handle_connection(self, conn):
        """Manages data reception from an individual sender."""
        try:
            conn.settimeout(5.0)
            buffer = b""
            while True:
                chunk = conn.recv(4096)
                if not chunk: break
                buffer += chunk
                if len(chunk) < 4096: break
            
            if buffer:
                payload = json.loads(buffer.decode('utf-8'))
                self.after(0, lambda p=payload: self.on_receive(p))
        except:
            pass
        finally:
            try: conn.close()
            except: pass

    def on_receive(self, payload):
        """Updates UI and stores data when a packet arrives."""
        items = payload.get("items", [])
        total = sum(float(i.get("cost", 0)) for i in items)
        
        # Update summary labels FIRST (lightweight operation)
        self.lbl_last_company.configure(text=payload.get("company", Strings.LBL_WAITING))
        self.lbl_last_amt.configure(text=f"{total:,.2f} {Strings.LBL_CURRENCY}")
        self.update_idletasks()  # Force immediate redraw
        
        # Then do the heavy operations (card rendering, file I/O)
        t_str = time.strftime("%H:%M")
        self.render_grouped_card(
            t_str,
            payload.get("sender", "-"),
            payload.get("company", "-"),
            items,
            total
        )
        
        # Run File I/O in background to prevent UI freeze
        def _bg_save():
            self.append_to_excel(payload)
            self.save_to_history(payload)
        threading.Thread(target=_bg_save, daemon=True).start()
        
        self.history_needs_rebuild = True

    # ==================== DATA RENDERING ====================
    def render_grouped_card(self, time_str, sender, company, items, total):
        """Creates a styled card for a new transaction in the Monitor."""
        card = ctk.CTkFrame(self.monitor_scroll, fg_color=Theme.SURFACE, corner_radius=Theme.RADIUS)
        
        # Newest at the top
        if self.monitor_cards and self.monitor_cards[0].winfo_exists():
            try:
                card.pack(fill="x", pady=4, before=self.monitor_cards[0])
            except:
                card.pack(fill="x", pady=4, anchor="n")
        else:
            card.pack(fill="x", pady=4, anchor="n")
            
        self.monitor_cards.insert(0, card)
        
        # Header (Company, Sender, Total)
        header = ctk.CTkFrame(card, fg_color="transparent")
        header.pack(fill="x", padx=Theme.PAD, pady=(4, 2))
        
        left = ctk.CTkFrame(header, fg_color="transparent")
        left.pack(side="left", fill="x", expand=True)
        
        ctk.CTkLabel(left, text=company, font=(Theme.FONT_FAMILY, 15, "bold"), text_color=Theme.TEXT_PRIMARY, anchor="w").pack(anchor="w")
        ctk.CTkLabel(left, text=f"👤 {sender} • {time_str}", font=(Theme.FONT_FAMILY, 11, "bold"), text_color=Theme.TEXT_DISABLED, anchor="w").pack(anchor="w")
        
        ctk.CTkLabel(header, text=f"{total:,.2f} {Strings.LBL_CURRENCY}", font=(Theme.FONT_FAMILY, 16, "bold"), text_color=Theme.SUCCESS).pack(side="right", padx=4)
        
        # Items Detail
        divider = ctk.CTkFrame(card, fg_color=Theme.SURFACE_VARIANT, height=1)
        divider.pack(fill="x", padx=Theme.PAD, pady=1)
        
        items_box = ctk.CTkFrame(card, fg_color="transparent")
        items_box.pack(fill="x", padx=Theme.PAD, pady=(2, 4))
        
        for item in items:
            row = ctk.CTkFrame(items_box, fg_color="transparent")
            row.pack(fill="x", pady=0)
            
            ctk.CTkLabel(row, text=f"→ {item.get('desc', Strings.DEFAULT_DESC)}", font=(Theme.FONT_FAMILY, 12, "bold"), text_color=Theme.TEXT_SECONDARY, anchor="w").pack(side="left")
            ctk.CTkLabel(row, text=f"{item.get('cost', 0):,.2f} {Strings.LBL_CURRENCY}", font=Theme.FONT_BODY, text_color=Theme.TEXT_PRIMARY).pack(side="right")
            
        self._bind_mouse_wheel(card, self._scroll_monitor)

    def render_history(self):
        """Populates the History tab with saved transactions."""
        for w in self.history_scroll.winfo_children(): w.destroy()
        self.history_card_widgets = []
        
        if not self.history_data:
            lbl = ctk.CTkLabel(self.history_scroll, text="...", font=Theme.FONT_BODY, text_color=Theme.TEXT_DISABLED)
            lbl.pack(pady=20)
            self._bind_mouse_wheel(lbl, self._scroll_history)
            return
        
        current_date = ""
        for idx, item in enumerate(self.history_data):
            date_part = item.get('date', '')
            
            # Grouping header
            if date_part != current_date:
                gh = ctk.CTkFrame(self.history_scroll, fg_color=Theme.PRIMARY, corner_radius=Theme.RADIUS, height=28)
                gh.pack(fill="x", pady=(Theme.PAD if current_date else 0, 6))
                gh.pack_propagate(False)
                ctk.CTkLabel(gh, text=f"📅 {date_part}", font=Theme.FONT_HEADING, text_color=Theme.TEXT_PRIMARY).pack(expand=True)
                self._bind_mouse_wheel(gh, self._scroll_history)
                current_date = date_part
            
            # Transaction Card
            items = item.get('items', [])
            total = sum(float(i.get('cost', 0)) for i in items)
            
            card = ctk.CTkFrame(self.history_scroll, fg_color=Theme.SURFACE, corner_radius=Theme.RADIUS)
            card.pack(fill="x", pady=4)
            
            header = ctk.CTkFrame(card, fg_color="transparent")
            header.pack(fill="x", padx=Theme.PAD, pady=(4, 2))
            
            left = ctk.CTkFrame(header, fg_color="transparent")
            left.pack(side="left", fill="x", expand=True)
            
            ctk.CTkLabel(left, text=item.get('company', 'N/A'), font=(Theme.FONT_FAMILY, 15, "bold"), text_color=Theme.TEXT_PRIMARY, anchor="w").pack(anchor="w")
            ctk.CTkLabel(left, text=f"👤 {item.get('sender', '-')} • {item.get('timestamp', '')}", font=(Theme.FONT_FAMILY, 11, "bold"), text_color=Theme.TEXT_DISABLED, anchor="w").pack(anchor="w")
            
            right = ctk.CTkFrame(header, fg_color="transparent")
            right.pack(side="right")
            
            ctk.CTkLabel(right, text=f"{total:,.2f} {Strings.LBL_CURRENCY}", font=(Theme.FONT_FAMILY, 16, "bold"), text_color=Theme.SUCCESS).pack(side="left", padx=(0, 8))
            
            # Use a closure-safe way to pass item for deletion
            btn_del = ctk.CTkButton(right, text="✖", width=24, height=24, hover_color=Theme.ERROR, fg_color=Theme.SURFACE_VARIANT, font=(Theme.FONT_FAMILY, 10, "bold"))
            btn_del.configure(command=lambda c=card, it=item: self.delete_history_item(it, c))
            btn_del.pack(side="right")
            
            self.history_card_widgets.append(card)
            
            if items:
                divider = ctk.CTkFrame(card, fg_color=Theme.SURFACE_VARIANT, height=1); divider.pack(fill="x", padx=Theme.PAD, pady=1)
                ibox = ctk.CTkFrame(card, fg_color="transparent"); ibox.pack(fill="x", padx=Theme.PAD, pady=(2, 4))
                for si in items:
                    row = ctk.CTkFrame(ibox, fg_color="transparent"); row.pack(fill="x", pady=0)
                    ctk.CTkLabel(row, text=f"→ {si.get('desc', Strings.DEFAULT_DESC)}", font=(Theme.FONT_FAMILY, 11, "bold"), text_color=Theme.TEXT_SECONDARY, anchor="w").pack(side="left", fill="x", expand=True)
                    ctk.CTkLabel(row, text=f"{si.get('cost', 0):,.2f} {Strings.LBL_CURRENCY}", font=Theme.FONT_SMALL, text_color=Theme.TEXT_PRIMARY).pack(side="right")
            
            self._bind_mouse_wheel(card, self._scroll_history)

    # ==================== DATA ACTIONS ====================
    def load_history(self):
        if not os.path.exists(HISTORY_FILE): return []
        try:
            with open(HISTORY_FILE, 'r', encoding='utf-8') as f: return json.load(f)
        except: return []

    def save_to_history(self, payload):
        payload["timestamp"] = time.strftime("%H:%M")
        payload["date"] = time.strftime("%d.%m.%Y")
        self.history_data.insert(0, payload)
        self.history_data = self.history_data[:MAX_HISTORY_ITEMS]
        try:
            with open(HISTORY_FILE, 'w', encoding='utf-8') as f: json.dump(self.history_data, f, ensure_ascii=False)
        except: pass

    def delete_history_item(self, item_obj, widget):
        """Removes a specific history item with minimal UI disruption."""
        if item_obj in self.history_data:
            self.history_data.remove(item_obj)
            self._save_full_history()
            
            # Destroy the specific widget
            widget.destroy()
            
            if not self.history_data:
                self.render_history()
            else:
                self.history_needs_rebuild = True

    def _save_full_history(self):
        try:
            with open(HISTORY_FILE, 'w', encoding='utf-8') as f: json.dump(self.history_data, f, ensure_ascii=False)
        except: pass

    def clear_session(self):
        for w in self.monitor_scroll.winfo_children(): w.destroy()
        self.monitor_cards = []
        self.lbl_last_company.configure(text=Strings.LBL_WAITING)
        self.lbl_last_amt.configure(text=f"0.00 {Strings.LBL_CURRENCY}")

    def clear_all_history(self):
        if messagebox.askyesno(Strings.MSG_CLEAR_HISTORY_TITLE, Strings.MSG_CLEAR_HISTORY):
            self.history_data = []
            if os.path.exists(HISTORY_FILE): os.remove(HISTORY_FILE)
            self.render_history()

    # ==================== EXCEL EXPORT ====================
    def setup_excel(self):
        if not os.path.exists(RECEIVER_EXCEL):
            wb = Workbook()
            ws = wb.active
            ws.append(Strings.EXCEL_HEADERS)
            wb.save(RECEIVER_EXCEL)

    def append_to_excel(self, payload):
        try:
            wb = load_workbook(RECEIVER_EXCEL)
            ws = wb.active
            d, t = time.strftime("%d.%m.%Y"), time.strftime("%H:%M")
            for item in payload.get("items", []):
                ws.append([d, t, payload.get("sender"), payload.get("company"), item["desc"], item["cost"]])
            wb.save(RECEIVER_EXCEL)
        except: pass

    # ==================== HELPERS ====================
    def _bind_mouse_wheel(self, widget, scroll_func):
        """Recursively binds mouse wheel events for Linux compatibility."""
        widget.bind("<Button-4>", lambda e: scroll_func(e, -1))
        widget.bind("<Button-5>", lambda e: scroll_func(e, 1))
        widget.bind("<MouseWheel>", lambda e: scroll_func(e, -1 if e.delta > 0 else 1))
        for child in widget.winfo_children():
            self._bind_mouse_wheel(child, scroll_func)

    def _scroll_monitor(self, event, direction):
        if self.monitor_scroll._parent_canvas.yview() != (0.0, 1.0):
            self.monitor_scroll._parent_canvas.yview_scroll(direction, "units")
            
    def _scroll_history(self, event, direction):
        if self.history_scroll._parent_canvas.yview() != (0.0, 1.0):
            self.history_scroll._parent_canvas.yview_scroll(direction, "units")

    def on_closing(self):
        self.running = False
        if self.tcp_server:
            try: self.tcp_server.close()
            except: pass
        self.destroy()

if __name__ == "__main__":
    app = ReceiverApp()
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    app.mainloop()