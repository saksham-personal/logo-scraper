"""
CustomTkinter GUI for Logo Scraper.
Paste company names from Excel, scrape logos interactively, export to Excel.

Features:
  - Real-time subprocess log streaming via Popen
  - Color-coded log console (INFO/DEBUG/ERROR)
  - Collapsible log drawer
  - Query pill visualization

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


class LogoScraperApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Logo Scraper")
        self.geometry("580x520")
        self.minsize(580, 520)
        self.configure(fg_color=DARK_NAVY)

        self._logs_visible = False
        self._log_queue = queue.Queue()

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
            header, text="v2.0",
            font=ctk.CTkFont(size=11),
            text_color=TEXT_MUTED,
        ).pack(side="left", padx=(8, 0), anchor="s", pady=(0, 3))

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
            input_card, height=120,
            font=ctk.CTkFont(family="Consolas", size=13),
            fg_color=CARD_BG, text_color=TEXT_PRIMARY,
            border_width=0, corner_radius=8,
        )
        self.input_box.pack(fill="x", padx=10, pady=10)

        # ── Query pills container (hidden until start) ─────────────────────────
        self.pills_frame = ctk.CTkFrame(self, fg_color="transparent", height=0)
        self.pills_frame.pack(fill="x", padx=24)
        self.pills_frame.pack_forget()

        # ── Controls row ───────────────────────────────────────────────────────
        ctrl_row = ctk.CTkFrame(self, fg_color="transparent")
        ctrl_row.pack(fill="x", padx=24, pady=(4, 4))

        self.start_btn = ctk.CTkButton(
            ctrl_row, text="▶  Start Scraping",
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color=BROWN_PRI, hover_color=BROWN_WARM,
            text_color="white", corner_radius=10,
            height=42, command=self._on_start,
        )
        self.start_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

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

        # ── Log console (hidden by default) ────────────────────────────────────
        self.log_frame = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=12,
                                      border_width=1, border_color=CARD_BORDER)

        self.log_console = ctk.CTkTextbox(
            self.log_frame, height=220,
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

    # ── Query pills ────────────────────────────────────────────────────────────
    def _show_query_pills(self, queries):
        # Clear previous pills
        for w in self.pills_frame.winfo_children():
            w.destroy()

        label = ctk.CTkLabel(
            self.pills_frame, text="Queries:",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=TEXT_MUTED,
        )
        label.pack(anchor="w", pady=(4, 4))

        row = ctk.CTkFrame(self.pills_frame, fg_color="transparent")
        row.pack(fill="x")

        for i, q in enumerate(queries):
            color = PILL_COLORS[i % len(PILL_COLORS)]
            pill = ctk.CTkLabel(
                row, text=f"  {q}  ",
                font=ctk.CTkFont(size=11, weight="bold"),
                fg_color=color, text_color="white",
                corner_radius=14, height=26,
            )
            pill.pack(side="left", padx=(0, 6), pady=2)

        self.pills_frame.pack(fill="x", padx=24, pady=(0, 6))

    # ── Log drawer toggle ──────────────────────────────────────────────────────
    def _toggle_logs(self):
        self._logs_visible = not self._logs_visible
        if self._logs_visible:
            self.log_frame.pack(fill="both", expand=True, padx=24, pady=(0, 14))
            self.log_toggle_btn.configure(text="📋 Logs ▴")
            # Grow window
            w = self.winfo_width()
            self.geometry(f"{w}x780")
        else:
            self.log_frame.pack_forget()
            self.log_toggle_btn.configure(text="📋 Logs ▾")
            w = self.winfo_width()
            self.geometry(f"{w}x520")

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

        self.start_btn.configure(state="disabled", text="⏳ Scraping...")
        self._set_status(f"Opening browser for {len(queries)} queries...")
        self.progress.set(0)

        # Show query pills
        self._show_query_pills(queries)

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

        thread = threading.Thread(target=self._run_pipeline, args=(queries,), daemon=True)
        thread.start()

    # ── Pipeline (runs in background thread) ───────────────────────────────────
    def _run_pipeline(self, queries):
        queries_str = "\n".join(queries)

        self.after(0, lambda: self._set_status(
            f"Browser open — select logos for {len(queries)} queries"
        ))
        self._append_log(f"[INFO] Launching scraper subprocess...")

        # ── Step 1: Scraper via Popen (real-time stdout) ───────────────────────
        proc = subprocess.Popen(
            [sys.executable, "scraper.py", queries_str],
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
        default_filename = f"{safe_query}_LOGO_{timestamp}.xlsx"

        def ask_save():
            path = filedialog.asksaveasfilename(
                title="Save Logos Excel",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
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
            self._append_log(f"[DEBUG]   [{done}/{tot}] Processed '{query}'")
            self.after(0, lambda d=done, t=tot, q=query: (
                self.progress.set(d / t),
                self._set_status(f"[{d}/{t}] Downloading: {q}")
            ))

        from exporter import export_with_images
        try:
            export_with_images(selections, filename=save_path[0], progress_cb=on_progress)
            self._append_log(f"[INFO] ✅ Excel saved: {save_path[0]}")
        except Exception as e:
            self._append_log(f"[ERROR] Export failed: {e}")
            self.after(0, lambda: self._set_status(f"Export failed: {e}"))
            self._reset_ui()
            return

        self.after(0, lambda: self.progress.set(1))
        self.after(0, lambda: self._set_status(f"✅ Done! Saved to {os.path.basename(save_path[0])}"))
        self._reset_ui()

        # Open folder
        folder = os.path.dirname(os.path.abspath(save_path[0]))
        try:
            os.startfile(folder)
        except Exception:
            pass

    def _reset_ui(self):
        self.after(0, lambda: self.start_btn.configure(state="normal", text="▶  Start Scraping"))


if __name__ == "__main__":
    app = LogoScraperApp()
    app.mainloop()
