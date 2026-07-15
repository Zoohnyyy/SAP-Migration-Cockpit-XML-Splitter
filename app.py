"""SAP Migration Cockpit File Splitter - desktop GUI."""
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

from splitter import detect_sheet_names, split_by_size
from xml_splitter import split_by_size as xml_split_by_size

APP_NAME = "SAP Migration Cockpit File Splitter"
APP_VERSION = "1.3.0"

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("green")

# --- Palette: jade / sage green accent -------------------------------------
ACCENT = "#2AA37A"           # jade - primary action color
ACCENT_HOVER = "#249069"
ACCENT_PRESSED = "#1C7554"
ACCENT_SOFT = ("#EAF4EF", "#26332E")    # sage tint for outline-button hover
ACCENT_SOFT_PRESSED = ("#DCEDE4", "#2E403A")
OUTLINE_BORDER = ("#C3CFC9", "#3F4A45")  # sage-gray border for secondary buttons
CARD_BORDER = ("#E3E7E5", "#2E3330")     # hairline border around cards
MUTED = ("gray35", "gray65")             # secondary text (light mode, dark mode)
ERROR = ("#C0392B", "#E5776A")


def resource_path(*parts):
    """Resolve a bundled resource both in dev and inside the PyInstaller exe."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *parts)


def add_press_effect(button, normal_color, pressed_color):
    """Give a button tactile feedback: darken while the mouse is held down."""
    def on_press(_event):
        if button.cget("state") != "disabled":
            button.configure(fg_color=pressed_color)

    def on_release(_event):
        if button.cget("state") != "disabled":
            button.configure(fg_color=normal_color)

    button.bind("<ButtonPress-1>", on_press, add=True)
    button.bind("<ButtonRelease-1>", on_release, add=True)


def add_focus_ring(entry):
    """Highlight an input's border in the accent color while it has focus."""
    normal = entry.cget("border_color")
    entry.bind("<FocusIn>", lambda e: entry.configure(border_color=ACCENT))
    entry.bind("<FocusOut>", lambda e: entry.configure(border_color=normal))


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry("680x760")
        self.minsize(640, 700)

        try:
            self.iconbitmap(resource_path("assets", "icon.ico"))
        except Exception:
            pass

        self.file_path = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.sheet_name = tk.StringVar()
        self.header_rows = tk.StringVar(value="4")
        self.max_size_mb = tk.StringVar(value="100")

        self._last_output_dir = None
        self._build_ui()

    # ---------- UI construction ----------

    def _section_label(self, parent, text):
        return ctk.CTkLabel(
            parent, text=text.upper(),
            font=ctk.CTkFont(size=11, weight="bold"), text_color=MUTED,
        )

    def _card(self, row, expand=False):
        card = ctk.CTkFrame(self, corner_radius=16, border_width=1,
                            border_color=CARD_BORDER)
        card.grid(row=row, column=0, sticky="nsew" if expand else "ew",
                  padx=24, pady=6)
        card.grid_columnconfigure(0, weight=1)
        return card

    def _outline_button(self, parent, text, command, width=100, height=36):
        btn = ctk.CTkButton(
            parent, text=text, command=command, width=width, height=height,
            corner_radius=9, fg_color="transparent", border_width=1,
            border_color=OUTLINE_BORDER, hover_color=ACCENT_SOFT,
            text_color=("gray20", "gray82"),
        )
        add_press_effect(btn, "transparent", ACCENT_SOFT_PRESSED)
        return btn

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(4, weight=1)

        # --- Header ---
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=24, pady=(20, 10))
        header.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(header, text=APP_NAME,
                     font=ctk.CTkFont(size=20, weight="bold")).grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(header,
                     text="Split oversized migration templates into upload-ready parts",
                     font=ctk.CTkFont(size=12), text_color=MUTED).grid(row=1, column=0, sticky="w")
        self.appearance = ctk.CTkSegmentedButton(
            header, values=["Light", "Dark", "System"],
            command=ctk.set_appearance_mode, height=28,
            font=ctk.CTkFont(size=11), corner_radius=8,
            selected_color=ACCENT, selected_hover_color=ACCENT_HOVER,
        )
        self.appearance.set("System")
        self.appearance.grid(row=0, column=1, rowspan=2, sticky="e")

        # --- Source card ---
        src = self._card(row=1)

        self._section_label(src, "Source file").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=18, pady=(14, 6))
        self.file_entry = ctk.CTkEntry(src, textvariable=self.file_path, height=36,
                                       corner_radius=9,
                                       placeholder_text="Select a .xml or .xlsx migration template...")
        self.file_entry.grid(row=1, column=0, sticky="ew", padx=(18, 8))
        add_focus_ring(self.file_entry)
        self.browse_file_btn = self._outline_button(src, "Browse...", self._browse_file)
        self.browse_file_btn.grid(row=1, column=1, padx=(0, 18))

        self.file_info = ctk.CTkLabel(src, text="No file selected",
                                      font=ctk.CTkFont(size=12), text_color=MUTED, anchor="w")
        self.file_info.grid(row=2, column=0, columnspan=2, sticky="ew", padx=18, pady=(6, 14))

        # Sheet selector row - only shown for .xlsx sources
        self.sheet_row = ctk.CTkFrame(src, fg_color="transparent")
        self.sheet_row.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(self.sheet_row, text="Data sheet:",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=0, padx=(0, 8))
        self.sheet_combo = ctk.CTkComboBox(self.sheet_row, variable=self.sheet_name,
                                           values=[], height=34, corner_radius=9,
                                           button_color=ACCENT, button_hover_color=ACCENT_HOVER)
        self.sheet_combo.grid(row=0, column=1, sticky="ew")
        self.detect_btn = self._outline_button(self.sheet_row, "Detect sheets",
                                               self._detect_sheets, width=110, height=34)
        self.detect_btn.grid(row=0, column=2, padx=(8, 0))
        self.sheet_row_grid = dict(row=3, column=0, columnspan=2, sticky="ew",
                                   padx=18, pady=(0, 16))

        # --- Output card ---
        out = self._card(row=2)

        self._section_label(out, "Output").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=18, pady=(14, 6))
        self.out_entry = ctk.CTkEntry(out, textvariable=self.output_dir, height=36,
                                      corner_radius=9,
                                      placeholder_text="Folder where the split files will be saved...")
        self.out_entry.grid(row=1, column=0, sticky="ew", padx=(18, 8))
        add_focus_ring(self.out_entry)
        self.browse_out_btn = self._outline_button(out, "Browse...", self._browse_output_dir)
        self.browse_out_btn.grid(row=1, column=1, padx=(0, 18))

        opts = ctk.CTkFrame(out, fg_color="transparent")
        opts.grid(row=2, column=0, columnspan=2, sticky="ew", padx=18, pady=(10, 16))
        ctk.CTkLabel(opts, text="Max file size (MB):",
                     font=ctk.CTkFont(size=12)).grid(row=0, column=0, padx=(0, 8))
        self.size_entry = ctk.CTkEntry(opts, textvariable=self.max_size_mb, width=80,
                                       height=34, corner_radius=9)
        self.size_entry.grid(row=0, column=1)
        add_focus_ring(self.size_entry)
        self.header_lbl = ctk.CTkLabel(opts, text="Header rows:", font=ctk.CTkFont(size=12))
        self.header_entry = ctk.CTkEntry(opts, textvariable=self.header_rows, width=60,
                                         height=34, corner_radius=9)
        add_focus_ring(self.header_entry)
        self.header_lbl_grid = dict(row=0, column=2, padx=(24, 8))
        self.header_entry_grid = dict(row=0, column=3)

        # --- Split button (primary action, jade) ---
        self.split_btn = ctk.CTkButton(
            self, text="Split File", height=46, corner_radius=12,
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color=ACCENT, hover_color=ACCENT_HOVER,
            command=self._start_split,
        )
        add_press_effect(self.split_btn, ACCENT, ACCENT_PRESSED)
        self.split_btn.grid(row=3, column=0, sticky="ew", padx=24, pady=(12, 6))

        # --- Progress card ---
        prog = self._card(row=4, expand=True)
        prog.grid_rowconfigure(2, weight=1)

        self._section_label(prog, "Progress").grid(row=0, column=0, sticky="w",
                                                   padx=18, pady=(14, 6))
        self.open_btn = self._outline_button(prog, "Open output folder",
                                             self._open_output_folder, width=150, height=30)
        self.open_btn.configure(text_color=(ACCENT_PRESSED, ACCENT))
        self.open_btn_grid = dict(row=0, column=1, sticky="e", padx=18, pady=(14, 6))

        self.progress = ctk.CTkProgressBar(prog, height=8, corner_radius=4,
                                           progress_color=ACCENT)
        self.progress.set(0)
        self.progress.grid(row=1, column=0, columnspan=2, sticky="ew", padx=18, pady=(2, 8))

        self.log_box = ctk.CTkTextbox(prog, font=ctk.CTkFont(family="Consolas", size=12),
                                      wrap="word", corner_radius=10, border_width=1,
                                      border_color=CARD_BORDER)
        self.log_box.grid(row=2, column=0, columnspan=2, sticky="nsew", padx=18, pady=(0, 18))
        self.log_box.configure(state="disabled")

        # --- Status bar ---
        status = ctk.CTkFrame(self, fg_color="transparent", height=24)
        status.grid(row=5, column=0, sticky="ew", padx=24, pady=(0, 10))
        status.grid_columnconfigure(0, weight=1)
        self.status_lbl = ctk.CTkLabel(status, text="Ready", font=ctk.CTkFont(size=11),
                                       text_color=MUTED, anchor="w")
        self.status_lbl.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(status, text=f"v{APP_VERSION}", font=ctk.CTkFont(size=11),
                     text_color=MUTED).grid(row=0, column=1, sticky="e")

        self._inputs = [self.file_entry, self.browse_file_btn, self.out_entry,
                        self.browse_out_btn, self.size_entry, self.header_entry,
                        self.sheet_combo, self.detect_btn, self.split_btn]

    # ---------- helpers ----------

    def _log(self, msg: str):
        def _append():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _append)

    def _set_status(self, text: str, kind: str = "normal"):
        color = {"normal": MUTED, "ok": (ACCENT_PRESSED, ACCENT), "error": ERROR}[kind]
        self.after(0, lambda: self.status_lbl.configure(text=text, text_color=color))

    def _set_inputs_enabled(self, enabled: bool):
        state = "normal" if enabled else "disabled"
        for widget in self._inputs:
            widget.configure(state=state)

    def _is_xml(self, path: str) -> bool:
        return os.path.splitext(path)[1].lower() == ".xml"

    def _open_output_folder(self):
        if self._last_output_dir and os.path.isdir(self._last_output_dir):
            os.startfile(self._last_output_dir)

    # ---------- actions ----------

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="Select SAP Migration Cockpit file",
            filetypes=[("SAP Migration Cockpit files", "*.xlsx *.xml"),
                       ("Excel files", "*.xlsx"), ("XML files", "*.xml")],
        )
        if path:
            self.file_path.set(path)
            if not self.output_dir.get():
                self.output_dir.set(os.path.join(os.path.dirname(path), "split_files"))
            self._update_mode_ui()

    def _browse_output_dir(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self.output_dir.set(path)

    def _update_mode_ui(self):
        path = self.file_path.get()
        try:
            size_mb = os.path.getsize(path) / 1_000_000
            size_text = f"{size_mb:,.1f} MB"
        except OSError:
            size_text = "unknown size"

        if self._is_xml(path):
            self.sheet_row.grid_remove()
            self.header_lbl.grid_remove()
            self.header_entry.grid_remove()
            self.file_info.configure(
                text=f"SpreadsheetML (Excel 2003 XML)  •  {size_text}  •  "
                     "all worksheets preserved automatically")
            self._log("Detected SpreadsheetML (Excel XML) file. All worksheets will be "
                      "preserved in every part; header rows are auto-detected per sheet.")
        else:
            self.file_info.configure(text=f"Excel workbook (.xlsx)  •  {size_text}")
            self.sheet_row.grid(**self.sheet_row_grid)
            self.header_lbl.grid(**self.header_lbl_grid)
            self.header_entry.grid(**self.header_entry_grid)
            self._detect_sheets()

    def _detect_sheets(self):
        path = self.file_path.get()
        if not path or not os.path.isfile(path):
            messagebox.showwarning("No file", "Please select a valid source file first.")
            return
        try:
            names = detect_sheet_names(path)
        except Exception as e:
            messagebox.showerror("Error reading file", str(e))
            return
        self.sheet_combo.configure(values=names)
        if names:
            # Prefer a sheet that isn't an obvious metadata sheet
            preferred = next(
                (n for n in names if n.lower() not in ("introduction", "field list", "fields", "notes")),
                names[0],
            )
            self.sheet_name.set(preferred)
        self._log(f"Detected sheets: {', '.join(names)}")

    def _start_split(self):
        file_path = self.file_path.get()
        output_dir = self.output_dir.get()
        is_xml = self._is_xml(file_path)
        sheet = self.sheet_name.get()

        if not file_path or not os.path.isfile(file_path):
            messagebox.showwarning("Missing file", "Please select a valid source file.")
            return
        if not output_dir:
            messagebox.showwarning("Missing output folder", "Please select an output folder.")
            return
        if not is_xml and not sheet:
            messagebox.showwarning("Missing sheet name", "Please select or enter the data sheet name.")
            return
        try:
            max_size_mb = float(self.max_size_mb.get())
            if max_size_mb <= 0:
                raise ValueError
            header_rows = None
            if not is_xml:
                header_rows = int(self.header_rows.get())
                if header_rows < 0:
                    raise ValueError
        except ValueError:
            messagebox.showwarning("Invalid input", "Header rows must be a non-negative integer and "
                                                      "max size must be a positive number.")
            return

        self._set_inputs_enabled(False)
        self.split_btn.configure(text="Splitting...")
        self.open_btn.grid_remove()
        self._set_status("Splitting...")
        self.progress.configure(mode="indeterminate")
        self.progress.start()
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")
        self._last_output_dir = output_dir

        def finish(success: bool):
            def _apply():
                self.progress.stop()
                self.progress.configure(mode="determinate")
                self.progress.set(1 if success else 0)
                self._set_inputs_enabled(True)
                self.split_btn.configure(text="Split File")
                if success:
                    self.open_btn.grid(**self.open_btn_grid)
            self.after(0, _apply)

        def worker():
            try:
                if is_xml:
                    result = xml_split_by_size(
                        file_path=file_path,
                        output_dir=output_dir,
                        max_size_mb=max_size_mb,
                        progress_cb=self._log,
                    )
                else:
                    result = split_by_size(
                        file_path=file_path,
                        output_dir=output_dir,
                        sheet_name=sheet,
                        header_rows=header_rows,
                        max_size_mb=max_size_mb,
                        progress_cb=self._log,
                    )
                self._log(f"\nDone. {len(result.output_files)} file(s) created "
                           f"from {result.total_data_rows} data rows.")
                self._set_status(f"Completed - {len(result.output_files)} file(s) created", "ok")
                finish(True)
                self.after(0, lambda: messagebox.showinfo(
                    "Split complete",
                    f"Created {len(result.output_files)} file(s) in:\n{output_dir}"
                ))
            except Exception as e:
                self._log(f"\nError: {e}")
                self._set_status("Failed", "error")
                finish(False)
                self.after(0, lambda: messagebox.showerror("Split failed", str(e)))

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()
