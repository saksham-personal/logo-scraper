"""
CustomTkinter GUI for Logo Scraper.
Paste company names from Excel, scrape logos interactively, export to Excel.

Run with: python gui.py
"""

import json
import os
import subprocess
import sys
import threading
from tkinter import filedialog

import customtkinter as ctk

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
SELECTIONS_FILE = os.path.join(PROJECT_DIR, "selections.json")

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("green")


class LogoScraperApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Logo Scraper")
        self.geometry("520x420")
        self.resizable(False, False)

        # --- Header ---
        ctk.CTkLabel(
            self, text="Logo Scraper", font=ctk.CTkFont(size=22, weight="bold")
        ).pack(pady=(20, 5))

        ctk.CTkLabel(
            self,
            text="Paste company names below (one per line)",
            font=ctk.CTkFont(size=12),
            text_color="gray",
        ).pack(pady=(0, 10))

        # --- Input textbox ---
        self.input_box = ctk.CTkTextbox(self, width=460, height=160, font=ctk.CTkFont(size=13))
        self.input_box.pack(pady=5)
        self.input_box.insert("0.0", "")

        # --- Start button ---
        self.start_btn = ctk.CTkButton(
            self,
            text="Start Scraping",
            font=ctk.CTkFont(size=14, weight="bold"),
            width=200,
            height=40,
            command=self._on_start,
        )
        self.start_btn.pack(pady=15)

        # --- Status label ---
        self.status_label = ctk.CTkLabel(
            self, text="", font=ctk.CTkFont(size=12), text_color="gray"
        )
        self.status_label.pack(pady=5)

        # --- Progress bar ---
        self.progress = ctk.CTkProgressBar(self, width=460)
        self.progress.pack(pady=5)
        self.progress.set(0)

    def _parse_queries(self):
        """Parse input text into a list of company names (one per line)."""
        raw = self.input_box.get("0.0", "end").strip()
        if not raw:
            return []

        # Split on newlines (handles Excel column paste and manual entry)
        # Also handle tab-separated (Excel row paste) by replacing tabs with newlines
        items = raw.replace("\t", "\n").split("\n")

        return [q.strip() for q in items if q.strip()]

    def _set_status(self, text):
        self.status_label.configure(text=text)

    def _on_start(self):
        queries = self._parse_queries()
        if not queries:
            self._set_status("Enter at least one company name.")
            return

        self.start_btn.configure(state="disabled", text="Scraping...")
        self._set_status(f"Opening browser for {len(queries)} queries...")
        self.progress.set(0)

        # Run scraping in a background thread so GUI stays responsive
        thread = threading.Thread(target=self._run_pipeline, args=(queries,), daemon=True)
        thread.start()

    def _run_pipeline(self, queries):
        queries_str = "\n".join(queries)

        # Step 1: Run the interactive scraper as a subprocess
        self.after(0, lambda: self._set_status(
            f"Browser open — select logos and click DONE for each query ({len(queries)} total)"
        ))

        result = subprocess.run(
            [sys.executable, "scraper.py", queries_str],
            capture_output=True,
            text=True,
            cwd=PROJECT_DIR,
            timeout=600,
        )

        if result.returncode != 0 or not os.path.exists(SELECTIONS_FILE):
            self.after(0, lambda: self._set_status("Scraping failed or cancelled."))
            self.after(0, lambda: self.start_btn.configure(state="normal", text="Start Scraping"))
            return

        # Step 2: Load selections
        with open(SELECTIONS_FILE, "r", encoding="utf-8") as f:
            selections = json.load(f)

        total = sum(len(imgs) for imgs in selections.values())
        if total == 0:
            self.after(0, lambda: self._set_status("No images selected. Try again."))
            self.after(0, lambda: self.start_btn.configure(state="normal", text="Start Scraping"))
            return

        # Step 3: Ask user where to save
        self.after(0, lambda: self._set_status(f"{total} images selected. Choose save location..."))
        save_path = [None]

        def ask_save():
            path = filedialog.asksaveasfilename(
                title="Save Logos Excel",
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile="logos.xlsx",
            )
            save_path[0] = path

        # filedialog must run on main thread
        self.after(0, ask_save)
        # Wait for the dialog to complete
        import time
        while save_path[0] is None:
            time.sleep(0.1)

        if not save_path[0]:
            self.after(0, lambda: self._set_status("Export cancelled."))
            self.after(0, lambda: self.start_btn.configure(state="normal", text="Start Scraping"))
            return

        # Step 4: Export with progress
        self.after(0, lambda: self._set_status("Downloading images and generating Excel..."))

        def on_progress(done, tot, query):
            self.after(0, lambda d=done, t=tot, q=query: (
                self.progress.set(d / t),
                self._set_status(f"[{d}/{t}] Downloading: {q}")
            ))

        from exporter import export_with_images
        export_with_images(selections, filename=save_path[0], progress_cb=on_progress)

        self.after(0, lambda: self.progress.set(1))
        self.after(0, lambda: self._set_status(f"Done! Saved to {os.path.basename(save_path[0])}"))
        self.after(0, lambda: self.start_btn.configure(state="normal", text="Start Scraping"))

        # Open the folder containing the saved file
        folder = os.path.dirname(os.path.abspath(save_path[0]))
        os.startfile(folder)


if __name__ == "__main__":
    app = LogoScraperApp()
    app.mainloop()
