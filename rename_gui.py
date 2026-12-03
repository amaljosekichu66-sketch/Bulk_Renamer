"""
Point-and-click front end for rename_folders.py.

Pick the Excel file, the source folder and (optionally) an output folder,
click Preview, check the results, then click Apply.
"""

import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import rename_folders as core

MODE_COPY = "copy"
MODE_RENAME = "rename"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Folder Renamer")
        self.geometry("980x640")
        self.minsize(760, 480)

        self.excel_var = tk.StringVar()
        self.root_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.mode_var = tk.StringVar(value=MODE_COPY)
        self.status_var = tk.StringVar(value="Choose the Excel file and folders, then click Preview.")
        self.log_var = tk.StringVar()

        self.previewed = None  # the inputs of the last preview; Apply only works for these
        self.previewed_count = 0
        self.busy = False
        self.events = queue.Queue()

        self._build()
        for var in (self.excel_var, self.root_var, self.out_var, self.mode_var):
            var.trace_add("write", lambda *_: self._inputs_changed())
        self._inputs_changed()

    # ---------- layout ----------

    def _build(self):
        pad = {"padx": 8, "pady": 4}
        form = ttk.Frame(self, padding=10)
        form.pack(fill="x")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Excel file").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(form, textvariable=self.excel_var).grid(row=0, column=1, sticky="ew", **pad)
        ttk.Button(form, text="Browse…", command=self._pick_excel).grid(row=0, column=2, **pad)

        ttk.Label(form, text="Source folder").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(form, textvariable=self.root_var).grid(row=1, column=1, sticky="ew", **pad)
        ttk.Button(form, text="Browse…", command=lambda: self._pick_dir(self.root_var)).grid(row=1, column=2, **pad)

        modes = ttk.Frame(form)
        modes.grid(row=2, column=1, sticky="w", **pad)
        ttk.Radiobutton(modes, text="Copy renamed folders into an output folder (originals untouched)",
                        variable=self.mode_var, value=MODE_COPY).pack(anchor="w")
        ttk.Radiobutton(modes, text="Rename folders in place (changes the source folder)",
                        variable=self.mode_var, value=MODE_RENAME).pack(anchor="w")

        ttk.Label(form, text="Output folder").grid(row=3, column=0, sticky="w", **pad)
        self.out_entry = ttk.Entry(form, textvariable=self.out_var)
        self.out_entry.grid(row=3, column=1, sticky="ew", **pad)
        self.out_button = ttk.Button(form, text="Browse…", command=lambda: self._pick_dir(self.out_var))
        self.out_button.grid(row=3, column=2, **pad)

        actions = ttk.Frame(self, padding=(10, 0))
        actions.pack(fill="x")
        self.preview_button = ttk.Button(actions, text="Preview", command=self._preview)
        self.preview_button.pack(side="left", padx=(8, 4))
        self.apply_button = ttk.Button(actions, text="Apply", command=self._apply)
        self.apply_button.pack(side="left", padx=4)
        ttk.Label(actions, textvariable=self.status_var).pack(side="left", padx=12)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", padx=18, pady=(8, 4))

        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill="both", expand=True, padx=18, pady=4)
        self.renamed_tree = self._add_table("Will rename", [("old", "Current name", 220), ("new", "New name", 520)])
        self.skipped_tree = self._add_table("Skipped", [("row", "Excel row", 80), ("id", "Column A", 200),
                                                        ("email", "Column B", 240), ("reason", "Reason", 380)])
        self.untouched_tree = self._add_table("No Excel entry", [("name", "Folder", 400)])

        footer = ttk.Frame(self, padding=(18, 4, 18, 10))
        footer.pack(fill="x")
        ttk.Label(footer, text="Log:").pack(side="left")
        ttk.Label(footer, textvariable=self.log_var, foreground="#555").pack(side="left", padx=6)
        ttk.Button(footer, text="Open logs folder", command=self._open_logs).pack(side="right")

    def _add_table(self, title, columns):
        frame = ttk.Frame(self.tabs)
        tree = ttk.Treeview(frame, columns=[c[0] for c in columns], show="headings")
        for key, heading, width in columns:
            tree.heading(key, text=heading)
            tree.column(key, width=width, anchor="w")
        scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tabs.add(frame, text=title)
        return tree

    # ---------- inputs ----------

    def _pick_excel(self):
        path = filedialog.askopenfilename(
            title="Choose the Excel mapping file",
            initialdir=self._start_dir(self.excel_var),
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if path:
            self.excel_var.set(str(Path(path)))

    def _pick_dir(self, var):
        path = filedialog.askdirectory(title="Choose a folder", initialdir=self._start_dir(var), mustexist=True)
        if path:
            var.set(str(Path(path)))

    @staticmethod
    def _start_dir(var):
        current = Path(var.get().strip()) if var.get().strip() else None
        if current and current.is_dir():
            return str(current)
        if current and current.parent.is_dir():
            return str(current.parent)
        return str(Path.home())

    def _inputs(self):
        copying = self.mode_var.get() == MODE_COPY
        return (self.excel_var.get().strip(), self.root_var.get().strip(),
                self.out_var.get().strip() if copying else "")

    def _inputs_changed(self):
        copying = self.mode_var.get() == MODE_COPY
        state = "normal" if copying else "disabled"
        self.out_entry.configure(state=state)
        self.out_button.configure(state=state)
        self._update_buttons()

    def _update_buttons(self):
        can_apply = (not self.busy and self.previewed is not None
                     and self.previewed == self._inputs() and self.previewed_count > 0)
        self.apply_button.configure(state="normal" if can_apply else "disabled")
        self.preview_button.configure(state="disabled" if self.busy else "normal")

    # ---------- actions ----------

    def _preview(self):
        excel, root, out = self._inputs()
        if not excel or not root:
            messagebox.showwarning("Folder Renamer", "Choose the Excel file and the source folder first.")
            return
        if self.mode_var.get() == MODE_COPY and not out:
            messagebox.showwarning("Folder Renamer", "Choose an output folder, or switch to 'Rename in place'.")
            return
        self._start(apply=False)

    def _apply(self):
        excel, root, out = self._inputs()
        n = self.previewed_count
        if out:
            question = (f"Copy {n} folders into\n\n{out}\n\nunder their new names?\n\n"
                        f"The original folders in\n{root}\nwill not be changed.")
            ok = messagebox.askyesno("Confirm copy", question)
        else:
            question = (f"Rename {n} folders in place inside\n\n{root}\n\n"
                        "This changes the original folders. Continue?")
            ok = messagebox.askyesno("Confirm rename", question, icon="warning", default="no")
        if ok:
            self._start(apply=True)

    def _start(self, apply):
        self.busy = True
        self.previewed = None
        self._update_buttons()
        self.progress.configure(value=0, maximum=1)
        self.status_var.set("Copying…" if apply and self._inputs()[2] else
                            "Renaming…" if apply else "Checking…")
        inputs = self._inputs()
        threading.Thread(target=self._work, args=(inputs, apply), daemon=True).start()
        self.after(100, self._poll)

    def _work(self, inputs, apply):
        excel, root, out = inputs
        try:
            result = core.run(excel, root, out or None, apply=apply,
                              progress=lambda done, total: self.events.put(("progress", done, total)))
            self.events.put(("done", inputs, result))
        except ValueError as e:
            self.events.put(("error", "Can't run", str(e)))
        except Exception as e:  # show anything unexpected instead of failing silently
            self.events.put(("error", "Something went wrong", f"{type(e).__name__}: {e}"))

    def _poll(self):
        finished = False
        try:
            while True:
                event = self.events.get_nowait()
                if event[0] == "progress":
                    _, done, total = event
                    self.progress.configure(maximum=max(total, 1), value=done)
                elif event[0] == "done":
                    self._show_result(event[1], event[2])
                    finished = True
                elif event[0] == "error":
                    self.busy = False
                    self.status_var.set("Stopped.")
                    self._update_buttons()
                    messagebox.showerror(event[1], event[2])
                    finished = True
        except queue.Empty:
            pass
        if not finished:
            self.after(100, self._poll)

    def _show_result(self, inputs, result):
        self.busy = False
        copying = result.out_dir is not None
        n = len(result.renamed)

        if result.applied:
            self.previewed = None
            self.previewed_count = 0
            verb = "Copied" if copying else "Renamed"
            self.status_var.set(f"{verb} {n} folders. Skipped {len(result.skipped)} rows.")
            self.tabs.tab(0, text=f"{verb} ({n})")
        else:
            self.previewed = inputs
            self.previewed_count = n
            verb = "copy" if copying else "rename"
            self.status_var.set(f"Preview: would {verb} {n} folders, skip {len(result.skipped)} rows. "
                                "Nothing was changed." + (" Click Apply to continue." if n else ""))
            self.tabs.tab(0, text=f"Will {verb} ({n})")

        self._fill(self.renamed_tree, result.renamed)
        self._fill(self.skipped_tree, result.skipped)
        self._fill(self.untouched_tree, [(name,) for name in result.untouched])
        self.tabs.tab(1, text=f"Skipped ({len(result.skipped)})")
        self.tabs.tab(2, text=f"No Excel entry ({len(result.untouched)})")
        self.log_var.set(str(result.log_path))
        self._update_buttons()

        if result.applied:
            failed = [s for s in result.skipped if "failed" in s[3]]
            if failed:
                messagebox.showwarning("Finished with errors",
                                       f"{len(failed)} folders could not be processed. See the Skipped tab.")
            else:
                messagebox.showinfo("Done", self.status_var.get())

    @staticmethod
    def _fill(tree, rows):
        tree.delete(*tree.get_children())
        for row in rows:
            tree.insert("", "end", values=row)

    def _open_logs(self):
        core.LOG_DIR.mkdir(exist_ok=True)
        os.startfile(core.LOG_DIR)


def main():
    try:  # sharp text on high-DPI Windows screens
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().mainloop()


if __name__ == "__main__":
    main()
