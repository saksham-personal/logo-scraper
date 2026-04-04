"""
CustomTkinter GUI for Logo Scraper.
Paste company names from Excel, scrape logos interactively, export to Excel.

Features:
  - Real-time subprocess log streaming via Popen
  - Color-coded log console (INFO/DEBUG/ERROR)
  - Collapsible log drawer
  - Drag-to-reorder vertical query list
  - Error summary display

Run with: python gui.py
"""

import json
import os
import subprocess
import sys
import threading
import queue
import datetime
import re
from tkinter import filedialog

import customtkinter as ctk

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
SELECTIONS_FILE = os.path.join(PROJECT_DIR, "selections.json")

# ── Color Palette ──────────────────────────────────────────────────────────────
DARK_NAVY    = "#041E42"   # Root background
BROWN_PRI    = "#936946"   # Primary accent (buttons)
BROWN_WARM   = "#B75530"   # Warm brown gradient stop
BLUE_ACCENT  = "#1E7C99"   # Secondary accent
ORANGE_ACC   = "#DF6F26"   # Highlight / pills
PURPLE_ACC   = "#9B57A3"   # Alternate pill color
CARD_BG      = "#0A2A50"   # Card / section background
CARD_BORDER  = "#153260"   # Subtle card border color
TEXT_PRIMARY  = "#F0EDE8"   # Main text
TEXT_MUTED    = "#8A9BB5"   # Muted labels
LOG_BG       = "#050F1E"   # Console background

# Log tag colors
LOG_INFO_FG  = "#5EB5D9"   # Info = light blue
LOG_DEBUG_FG = "#4CAF50"   # Debug = green
LOG_ERROR_FG = "#E74C3C"   # Error = red
LOG_WARN_FG  = "#F39C12"   # Warning = orange

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("green")

# Pill color cycle for query visualization
PILL_COLORS = [BROWN_PRI, BLUE_ACCENT, ORANGE_ACC, PURPLE_ACC, BROWN_WARM]


class DraggableQueryList(ctk.CTkFrame):
    """Vertical list of query items that can be drag-reordered."""

    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color="transparent", **kwargs)
        self._items = []        # list of query strings
        self._widgets = []      # list of row frames
        self._drag_idx = None   # index being dragged
        self._drag_widget = None

    def set_queries(self, queries):
        self._items = list(queries)
        self._rebuild()

    def get_queries(self):
        return list(self._items)

    def _rebuild(self):
        for w in self._widgets:
            w.destroy()
        self._widgets = []

        for i, q in enumerate(self._items):
            color = PILL_COLORS[i % len(PILL_COLORS)]
            row = ctk.CTkFrame(self, fg_color=color, corner_radius=8, height=34)
            row.pack(fill="x", pady=2, padx=2)
            row.pack_propagate(False)

            # Drag handle
            handle = ctk.CTkLabel(
                row, text="⠿", width=24, cursor="fleur",
                font=ctk.CTkFont(size=14), text_color="#999999",
            )
            handle.pack(side="left", padx=(8, 4))

            # Number badge
            ctk.CTkLabel(
                row, text=f"{i+1}.", width=22,
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color="white",
            ).pack(side="left", padx=(0, 4))

            # Query text
            ctk.CTkLabel(
                row, text=q,
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color="white", anchor="w",
            ).pack(side="left", fill="x", expand=True)

            # Delete button
            del_btn = ctk.CTkLabel(
                row, text="✕", width=24, cursor="hand2",
                font=ctk.CTkFont(size=13, weight="bold"),
                text_color="white",
            )
            del_btn.pack(side="right", padx=(4, 8))
            del_btn.bind("<Button-1>", lambda e, idx=i: self._delete_item(idx))

            # Drag bindings on handle
            handle.bind("<Button-1>", lambda e, idx=i: self._drag_start(e, idx))
            handle.bind("<B1-Motion>", self._drag_motion)
            handle.bind("<ButtonRelease-1>", self._drag_end)

            self._widgets.append(row)

    def _delete_item(self, idx):
        if 0 <= idx < len(self._items):
            self._items.pop(idx)
            self._rebuild()

    def _drag_start(self, event, idx):
        self._drag_idx = idx
        self._drag_widget = self._widgets[idx]
        self._drag_widget.configure(border_width=2, border_color="#4CAF50")

    def _drag_motion(self, event):
        if self._drag_idx is None:
            return
        # Calculate which position the cursor is over
        y = event.widget.winfo_rooty() + event.y
        for i, w in enumerate(self._widgets):
            wy = w.winfo_rooty()
            wh = w.winfo_height()
            if wy <= y <= wy + wh and i != self._drag_idx:
                # Swap items
                self._items[self._drag_idx], self._items[i] = self._items[i], self._items[self._drag_idx]
                self._drag_idx = i
                self._rebuild()
                # Re-highlight the dragged item
                if i < len(self._widgets):
                    self._widgets[i].configure(border_width=2, border_color="#4CAF50")
                    self._drag_widget = self._widgets[i]
                break

    def _drag_end(self, event):
        if self._drag_widget and self._drag_widget.winfo_exists():
            self._drag_widget.configure(border_width=0)
        self._drag_idx = None
        self._drag_widget = None


class LogoScraperApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Logo Scraper")
        self.geometry("580x560")
        self.minsize(580, 560)
        self.configure(fg_color=DARK_NAVY)

        self._logs_visible = False
        self._log_queue = queue.Queue()
        
        self.suffix_var = ctk.StringVar(value="logo")
        self.bg_tol_var = ctk.StringVar(value="18")
        import os
        self.workers_var = ctk.StringVar(value=str(os.cpu_count() or 12))
        self.settings_window = None

        self._build_ui()
        self._poll_log_queue()

    # ── Build UI ───────────────────────────────────────────────────────────────
    def _build_ui(self):
        # Header
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=24, pady=(20, 0))

        ctk.CTkLabel(
            header, text="🖼️  Logo Scraper",
            font=ctk.CTkFont(family="Segoe UI", size=24, weight="bold"),
            text_color=TEXT_PRIMARY,
        ).pack(side="left")

        ctk.CTkLabel(
            header, text="v2.1",
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MUTED,
        ).pack(side="left", padx=(8, 0), anchor="s", pady=(0, 3))

        ctk.CTkButton(
            header, text="↺ Reset", width=60, height=28, corner_radius=6,
            fg_color=CARD_BG, hover_color=CARD_BORDER, text_color=TEXT_PRIMARY,
            command=self._hard_reset
        ).pack(side="right")

        # Subtitle
        ctk.CTkLabel(
            self,
            text="Paste company names below — one per line or comma-separated",
            font=ctk.CTkFont(size=12),
            text_color=TEXT_MUTED,
        ).pack(anchor="w", padx=26, pady=(6, 8))

        # ── Input card ─────────────────────────────────────────────────────────
        input_card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=12,
                                  border_width=1, border_color=CARD_BORDER)
        input_card.pack(fill="x", padx=24, pady=(0, 10))

        self.input_box = ctk.CTkTextbox(
            input_card, height=100,
            font=ctk.CTkFont(family="Consolas", size=13),
            fg_color=CARD_BG, text_color=TEXT_PRIMARY,
            border_width=0, corner_radius=8,
        )
        self.input_box.pack(fill="x", padx=10, pady=10)



        # ── Query list container (hidden until start) ──────────────────────────
        self.query_list_frame = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=12,
                                             border_width=1, border_color=CARD_BORDER)

        query_header = ctk.CTkFrame(self.query_list_frame, fg_color="transparent")
        query_header.pack(fill="x", padx=10, pady=(8, 4))

        ctk.CTkLabel(
            query_header, text="📋 Queries — drag ⠿ to reorder, ✕ to remove",
            font=ctk.CTkFont(size=11), text_color=TEXT_MUTED,
        ).pack(side="left")

        # Scrollable area for the actual list
        self.query_scroll_frame = ctk.CTkScrollableFrame(
            self.query_list_frame, height=200, fg_color="transparent",
            scrollbar_button_color=BROWN_PRI,
            scrollbar_button_hover_color=BROWN_WARM
        )
        self.query_scroll_frame.pack(fill="x", padx=4, pady=(0, 8))

        self.query_list = DraggableQueryList(self.query_scroll_frame)
        self.query_list.pack(fill="x", expand=True)

        # ── Controls row ───────────────────────────────────────────────────────
        ctrl_row = ctk.CTkFrame(self, fg_color="transparent")
        ctrl_row.pack(fill="x", padx=24, pady=(4, 4))
        
        self.export_var = ctk.StringVar(value="Excel Only")
        self.export_combo = ctk.CTkOptionMenu(
            ctrl_row, values=["Excel Only", "ZIP Only", "Excel + ZIP"],
            variable=self.export_var,
            width=120, height=42, corner_radius=10,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=DARK_NAVY, button_color=CARD_BG, button_hover_color=CARD_BORDER
        )
        self.export_combo.pack(side="left", padx=(0, 6))

        self.start_btn = ctk.CTkButton(
            ctrl_row, text="▶  Start Scraping",
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color=BROWN_PRI, hover_color=BROWN_WARM,
            text_color="white", corner_radius=10,
            height=42, command=self._on_start,
        )
        self.start_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.settings_btn = ctk.CTkButton(
            ctrl_row, text="⚙️", width=42, height=42, corner_radius=10,
            fg_color=BLUE_ACCENT, hover_color="#166A85",
            command=self._open_settings,
        )
        self.settings_btn.pack(side="right", padx=(0, 6))

        self.log_toggle_btn = ctk.CTkButton(
            ctrl_row, text="📋 Logs ▾",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=BLUE_ACCENT, hover_color="#166A85",
            text_color="white", corner_radius=10,
            width=100, height=42,
            command=self._toggle_logs,
        )
        self.log_toggle_btn.pack(side="right")

        # ── Status + Progress ──────────────────────────────────────────────────
        status_row = ctk.CTkFrame(self, fg_color="transparent")
        status_row.pack(fill="x", padx=26, pady=(6, 2))

        self.status_label = ctk.CTkLabel(
            status_row, text="Ready",
            font=ctk.CTkFont(size=12), text_color=TEXT_MUTED, anchor="w",
        )
        self.status_label.pack(side="left", fill="x", expand=True)

        self.progress = ctk.CTkProgressBar(
            self, width=460, height=6,
            progress_color=BROWN_PRI, fg_color=CARD_BG,
            corner_radius=3,
        )
        self.progress.pack(padx=26, pady=(0, 8))
        self.progress.set(0)

        # ── Summary card (hidden until export completes) ───────────────────────
        self.summary_frame = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=12,
                                          border_width=1, border_color=CARD_BORDER)
        self.summary_label = ctk.CTkLabel(
            self.summary_frame, text="",
            font=ctk.CTkFont(size=12), text_color=TEXT_PRIMARY,
            justify="left", anchor="w",
        )
        self.summary_label.pack(fill="x", padx=14, pady=10)

        # ── Log console (hidden by default) ────────────────────────────────────
        self.log_frame = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=12,
                                      border_width=1, border_color=CARD_BORDER)

        self.log_console = ctk.CTkTextbox(
            self.log_frame, height=200,
            font=ctk.CTkFont(family="Consolas", size=11),
            fg_color=LOG_BG, text_color=TEXT_MUTED,
            border_width=0, corner_radius=8,
            state="disabled",
            wrap="word",
        )
        self.log_console.pack(fill="both", expand=True, padx=8, pady=8)

        # Configure color tags on the underlying Tk text widget
        tk_text = self.log_console._textbox
        tk_text.tag_config("INFO",  foreground=LOG_INFO_FG)
        tk_text.tag_config("DEBUG", foreground=LOG_DEBUG_FG)
        tk_text.tag_config("ERROR", foreground=LOG_ERROR_FG)
        tk_text.tag_config("WARN",  foreground=LOG_WARN_FG)
        tk_text.tag_config("TIMESTAMP", foreground="#555E6E")
        tk_text.tag_config("DEFAULT", foreground=TEXT_MUTED)

    # ── Log drawer toggle ──────────────────────────────────────────────────────
    def _toggle_logs(self):
        self._logs_visible = not self._logs_visible
        if self._logs_visible:
            self.log_frame.pack(fill="both", expand=True, padx=24, pady=(0, 14))
            self.log_toggle_btn.configure(text="📋 Logs ▴")
            w = self.winfo_width()
            self.geometry(f"{w}x820")
        else:
            self.log_frame.pack_forget()
            self.log_toggle_btn.configure(text="📋 Logs ▾")
            w = self.winfo_width()
            self.geometry(f"{w}x560")

    # ── Log helpers ────────────────────────────────────────────────────────────
    def _append_log(self, line):
        """Queue a log line for main-thread rendering."""
        self._log_queue.put(line)

    def _poll_log_queue(self):
        """Drain the queue and render log lines. Runs on main thread."""
        while True:
            try:
                line = self._log_queue.get_nowait()
            except queue.Empty:
                break
            self._render_log_line(line)
        self.after(80, self._poll_log_queue)

    def _render_log_line(self, line):
        """Insert a single log line with color tags into the console."""
        self.log_console.configure(state="normal")
        tk_text = self.log_console._textbox

        ts = datetime.datetime.now().strftime("%H:%M:%S")

        # Determine tag
        tag = "DEFAULT"
        if "[INFO]" in line:
            tag = "INFO"
        elif "[DEBUG]" in line:
            tag = "DEBUG"
        elif "[ERROR]" in line:
            tag = "ERROR"
        elif "[WARN]" in line:
            tag = "WARN"

        tk_text.insert("end", f"[{ts}] ", "TIMESTAMP")
        tk_text.insert("end", line.rstrip() + "\n", tag)
        tk_text.see("end")

        self.log_console.configure(state="disabled")

    # ── Parse queries ──────────────────────────────────────────────────────────
    def _parse_queries(self):
        raw = self.input_box.get("0.0", "end").strip()
        if not raw:
            return []
        items = raw.replace("\t", "\n").replace(",", "\n").split("\n")
        return [q.strip() for q in items if q.strip()]

    def _set_status(self, text):
        self.status_label.configure(text=text)

    # ── Start pipeline ─────────────────────────────────────────────────────────
    def _on_start(self):
        queries = self._parse_queries()
        if not queries:
            self._set_status("⚠  Enter at least one company name.")
            return

        # Show the draggable query list for reordering
        self.query_list.set_queries(queries)
        self.query_list_frame.pack(fill="x", padx=24, pady=(0, 8))

        # Switch button to "confirm" mode
        self.start_btn.configure(
            text="✅  Confirm & Scrape",
            fg_color="#4CAF50", hover_color="#388E3C",
            command=self._on_confirm,
        )
        self._set_status(f"Review & reorder {len(queries)} queries, then confirm.")

    def _on_confirm(self):
        """User confirmed the query order — start scraping."""
        queries = self.query_list.get_queries()
        if not queries:
            self._set_status("⚠  No queries left. Add some back.")
            return

        self.start_btn.configure(state="disabled", text="⏳ Scraping...")
        self._set_status(f"Opening browser for {len(queries)} queries...")
        self.progress.set(0)

        # Hide the reorder list & summary
        self.summary_frame.pack_forget()

        # Clear old logs
        self.log_console.configure(state="normal")
        self.log_console._textbox.delete("1.0", "end")
        self.log_console.configure(state="disabled")
        self._append_log(f"[INFO] Pipeline started with {len(queries)} queries")

        # Clean stale selections
        if os.path.exists(SELECTIONS_FILE):
            try:
                os.remove(SELECTIONS_FILE)
            except OSError:
                pass

        export_choice = self.export_var.get()
        export_formats = []
        if "Excel" in export_choice: export_formats.append("excel")
        if "ZIP" in export_choice: export_formats.append("zip")

        suffix = self.suffix_var.get().strip() or "logo"
        bg_tol = self.bg_tol_var.get().strip() or "18"
        workers = self.workers_var.get().strip() or "12"

        thread = threading.Thread(target=self._run_pipeline, args=(queries, suffix, bg_tol, workers, export_formats), daemon=True)
        thread.start()

    # ── Pipeline (runs in background thread) ───────────────────────────────────
    def _run_pipeline(self, queries, suffix, bg_tol, workers, export_formats):
        queries_str = "\n".join(queries)

        self.after(0, lambda: self._set_status(
            f"Browser open — select logos for {len(queries)} queries"
        ))
        self._append_log(f"[INFO] Launching scraper subprocess...")

        # ── Step 1: Scraper via Popen (real-time stdout) ───────────────────────
        proc = subprocess.Popen(
            [sys.executable, "scraper.py", queries_str, suffix],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            cwd=PROJECT_DIR,
            bufsize=1,
        )

        # Stream stdout line-by-line into log queue
        for line in proc.stdout:
            self._append_log(line)
        proc.wait()

        returncode = proc.returncode
        self._append_log(f"[DEBUG] Scraper subprocess exited with code {returncode}")

        # ── Step 2: Check selections ───────────────────────────────────────────
        if not os.path.exists(SELECTIONS_FILE):
            if returncode != 0:
                self._append_log("[ERROR] Scraping failed or cancelled. No selections file found.")
                self.after(0, lambda: self._set_status("Scraping failed or cancelled. Nothing saved."))
            else:
                self._append_log("[WARN] No selections were saved.")
                self.after(0, lambda: self._set_status("No selections saved."))
            self._reset_ui()
            return

        if returncode != 0:
            self._append_log("[WARN] Browser closed early! Salvaging partial selections...")
            self.after(0, lambda: self._set_status("Browser closed early! Salvaging saved images..."))
        else:
            self._append_log("[INFO] Scraping complete. Loading selections...")
            self.after(0, lambda: self._set_status("Scraping complete! Preparing export..."))

        with open(SELECTIONS_FILE, "r", encoding="utf-8") as f:
            selections = json.load(f)

        total = sum(len(imgs) for imgs in selections.values())
        if total == 0:
            self._append_log("[WARN] selections.json exists but contains 0 images.")
            self.after(0, lambda: self._set_status("No images selected. Try again."))
            self._reset_ui()
            return

        self._append_log(f"[INFO] {total} images selected across {len(selections)} queries")

        # ── Step 3: Save dialog ────────────────────────────────────────────────
        self.after(0, lambda: self._set_status(f"{total} images selected. Choose save location..."))

        save_path = [None]
        event = threading.Event()

        timestamp = datetime.datetime.now().strftime("%m%d%Y_%H%M%S")
        safe_query = re.sub(r'[^a-zA-Z0-9_\-]', '_', queries[0])[:30]
        
        is_zip_only = (export_formats == ["zip"])
        ext = ".zip" if is_zip_only else ".xlsx"
        default_filename = f"{safe_query}_LOGO_{timestamp}{ext}"

        def ask_save():
            path = filedialog.asksaveasfilename(
                title="Save Logos",
                defaultextension=ext,
                filetypes=[("ZIP Archive", "*.zip")] if is_zip_only else [("Excel files", "*.xlsx")],
                initialfile=default_filename,
            )
            save_path[0] = path
            event.set()

        self.after(0, ask_save)
        event.wait(timeout=300)

        if not save_path[0]:
            self._append_log("[WARN] Export cancelled by user.")
            self.after(0, lambda: self._set_status("Export cancelled."))
            self._reset_ui()
            return

        # ── Step 4: Export ─────────────────────────────────────────────────────
        self._append_log(f"[INFO] Exporting to {os.path.basename(save_path[0])}...")
        self.after(0, lambda: self._set_status("Downloading images and generating Excel..."))

        def on_progress(done, tot, query):
            self.after(0, lambda d=done, t=tot, q=query: (
                self.progress.set(d / t),
                self._set_status(f"[{d}/{t}] Downloading: {q}")
            ))

        from exporter import export_with_images
        try:
            result = export_with_images(
                selections, 
                filename=save_path[0], 
                progress_cb=on_progress, 
                export_formats=export_formats,
                max_workers=workers,
                bg_tolerance=bg_tol
            )
            # Handle both old (str) and new (str, dict) return formats
            if isinstance(result, tuple):
                _, stats = result
            else:
                stats = {"success": 0, "thumb_fallback": 0, "errors": 0, "failed_queries": []}
            self._append_log(f"[INFO] ✅ Excel saved: {save_path[0]}")
        except Exception as e:
            self._append_log(f"[ERROR] Export failed: {e}")
            self.after(0, lambda: self._set_status(f"Export failed: {e}"))
            self._reset_ui()
            return

        self.after(0, lambda: self.progress.set(1))
        self.after(0, lambda: self._set_status(f"✅ Done! Saved to {os.path.basename(save_path[0])}"))

        # Show summary card
        self.after(0, lambda: self._show_summary(stats, save_path[0]))
        self._reset_ui()

        # Open folder
        folder = os.path.dirname(os.path.abspath(save_path[0]))
        try:
            os.startfile(folder)
        except Exception:
            pass

    def _show_summary(self, stats, filepath):
        """Display a summary card after export."""
        parts = []
        parts.append(f"✅  {stats['success']} succeeded")
        if stats['thumb_fallback']:
            parts.append(f"⚠️  {stats['thumb_fallback']} used thumbnail fallback (yellow in Excel)")
        if stats['errors']:
            failed = ", ".join(stats['failed_queries'][:5])
            if len(stats['failed_queries']) > 5:
                failed += f" +{len(stats['failed_queries'])-5} more"
            parts.append(f"❌  {stats['errors']} failed ({failed})")

        summary_text = "\n".join(parts) + f"\n\n📁 {os.path.basename(filepath)}"
        self.summary_label.configure(text=summary_text)
        self.summary_frame.pack(fill="x", padx=24, pady=(0, 8))

    def _reset_ui(self):
        self.after(0, lambda: self.start_btn.configure(
            state="normal", text="▶  Start Scraping",
            fg_color=BROWN_PRI, hover_color=BROWN_WARM,
            command=self._on_start,
        ))
        # Hide query list
        self.after(0, lambda: self.query_list_frame.pack_forget())

    def _hard_reset(self):
        """Reset the app entirely, clearing all inputs and states."""
        self.input_box.delete("1.0", "end")
        
        self.query_list.set_queries([])
        self.query_list_frame.pack_forget()
        
        self.summary_frame.pack_forget()
        self.progress.set(0)
        self.status_label.configure(text="Ready")
        
        self.log_console.configure(state="normal")
        self.log_console._textbox.delete("1.0", "end")
        self.log_console.configure(state="disabled")
        
        self._reset_ui()


    def _open_settings(self):
        if self.settings_window is None or not self.settings_window.winfo_exists():
            self.settings_window = ctk.CTkToplevel(self)
            self.settings_window.title("⚙️ Settings")
            self.settings_window.geometry("380x350")
            self.settings_window.configure(fg_color=DARK_NAVY)
            self.settings_window.attributes("-topmost", True)
            
            # Suffix Suffix
            ctk.CTkLabel(self.settings_window, text="Global Query Suffix:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=20, pady=(20, 5))
            ctk.CTkEntry(self.settings_window, textvariable=self.suffix_var, fg_color=CARD_BG).pack(fill="x", padx=20)
            ctk.CTkLabel(self.settings_window, text="Added to every scrape query (e.g. 'logo hd'). Default is 'logo'.", font=ctk.CTkFont(size=11), text_color=TEXT_MUTED).pack(anchor="w", padx=20)

            # BG Tolerance
            ctk.CTkLabel(self.settings_window, text="Background Removal Tolerance:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=20, pady=(15, 5))
            ctk.CTkEntry(self.settings_window, textvariable=self.bg_tol_var, fg_color=CARD_BG).pack(fill="x", padx=20)
            ctk.CTkLabel(self.settings_window, text="Higher = removes more background. Default is 18.", font=ctk.CTkFont(size=11), text_color=TEXT_MUTED).pack(anchor="w", padx=20)

            # Workers
            ctk.CTkLabel(self.settings_window, text="Parallel Downloads (Workers):", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=20, pady=(15, 5))
            ctk.CTkEntry(self.settings_window, textvariable=self.workers_var, fg_color=CARD_BG).pack(fill="x", padx=20)
            ctk.CTkLabel(self.settings_window, text="How many images to download concurrently. Default is CPU core count.", font=ctk.CTkFont(size=11), text_color=TEXT_MUTED).pack(anchor="w", padx=20)

            ctk.CTkButton(self.settings_window, text="Done", width=100, fg_color=BROWN_PRI, hover_color=BROWN_WARM, command=self.settings_window.destroy).pack(pady=20)
        
        self.settings_window.focus()

if __name__ == "__main__":
    app = LogoScraperApp()
    app.mainloop()
