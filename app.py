"""
IEEE Paper Search — Tkinter desktop app.

Usage:
    python app.py

Requirements:
    pip install -r requirements.txt
"""

import os
import re
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from ieee_scraper import search_papers, PDFDownloader
from excel_writer import ExcelWriter


# ── constants ──────────────────────────────────────────────────────────────────

TITLE_MAX_DISPLAY = 70   # chars shown in Title column
DEFAULT_KEYWORD_COUNT = 3
APP_TITLE = "IEEE Paper Search"
IEEE_BLUE = "#00539B"


# ── helpers ────────────────────────────────────────────────────────────────────

def _ellipsis(text: str, max_len: int) -> str:
    return text if len(text) <= max_len else text[: max_len - 1] + "…"


# ── main application ───────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.minsize(900, 600)
        self.configure(bg="#f5f5f5")

        # state
        self._papers: list[dict] = []          # full paper dicts from search
        self._checked: dict[str, bool] = {}    # iid → checked
        self._keywords: list[str] = []         # keywords from last search
        self._downloader: PDFDownloader | None = None
        self._search_thread: threading.Thread | None = None
        self._download_thread: threading.Thread | None = None

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ── UI construction ────────────────────────────────────────────────────────

    def _build_ui(self):
        # ── top: keyword inputs ───────────────────────────────────────────────
        kw_outer = tk.LabelFrame(
            self, text="Keywords", bg="#f5f5f5",
            font=("Helvetica", 11, "bold"), padx=8, pady=6,
        )
        kw_outer.pack(fill="x", padx=12, pady=(10, 4))

        self._kw_frame = tk.Frame(kw_outer, bg="#f5f5f5")
        self._kw_frame.pack(fill="x")

        self._keyword_entries: list[ttk.Entry] = []
        for _ in range(DEFAULT_KEYWORD_COUNT):
            self._add_keyword_entry()

        btn_row = tk.Frame(kw_outer, bg="#f5f5f5")
        btn_row.pack(fill="x", pady=(4, 0))

        ttk.Button(btn_row, text="+ Add Keyword", command=self._add_keyword_entry).pack(
            side="left"
        )
        ttk.Button(btn_row, text="Search", command=self._on_search).pack(
            side="right", padx=(0, 2)
        )

        # ── middle: results table ─────────────────────────────────────────────
        results_frame = tk.LabelFrame(
            self, text="Results", bg="#f5f5f5",
            font=("Helvetica", 11, "bold"), padx=8, pady=6,
        )
        results_frame.pack(fill="both", expand=True, padx=12, pady=4)

        cols = ("check", "title", "year", "authors", "venue")
        self._tree = ttk.Treeview(
            results_frame, columns=cols, show="headings", selectmode="none"
        )
        self._tree.heading("check", text="☐")
        self._tree.heading("title", text="Title")
        self._tree.heading("year", text="Year")
        self._tree.heading("authors", text="Authors")
        self._tree.heading("venue", text="Venue/Journal")

        self._tree.column("check", width=36, minwidth=36, stretch=False, anchor="center")
        self._tree.column("title", width=420, minwidth=200, anchor="w")
        self._tree.column("year", width=58, minwidth=50, stretch=False, anchor="center")
        self._tree.column("authors", width=180, minwidth=100, anchor="w")
        self._tree.column("venue", width=160, minwidth=80, anchor="w")

        vsb = ttk.Scrollbar(results_frame, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        self._tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._tree.bind("<ButtonRelease-1>", self._on_row_click)

        # ── bottom: action bar ────────────────────────────────────────────────
        action_frame = tk.Frame(self, bg="#f5f5f5")
        action_frame.pack(fill="x", padx=12, pady=(2, 6))

        ttk.Button(action_frame, text="Select All", command=self._select_all).pack(
            side="left", padx=(0, 4)
        )
        ttk.Button(action_frame, text="Deselect All", command=self._deselect_all).pack(
            side="left"
        )

        self._download_btn = ttk.Button(
            action_frame, text="Download", command=self._on_download, state="disabled"
        )
        self._download_btn.pack(side="right")

        # ── status bar ────────────────────────────────────────────────────────
        bottom = tk.Frame(self, bg="#f5f5f5")
        bottom.pack(fill="x", padx=12, pady=(0, 8))

        self._status_var = tk.StringVar(value="Enter keywords and click Search.")
        tk.Label(
            bottom, textvariable=self._status_var, bg="#f5f5f5",
            anchor="w", font=("Helvetica", 10),
        ).pack(side="left", fill="x", expand=True)

        self._progress = ttk.Progressbar(bottom, length=200, mode="indeterminate")
        # progress bar is hidden until needed

    def _add_keyword_entry(self):
        idx = len(self._keyword_entries)
        row = idx // 4   # wrap every 4 entries
        col = idx % 4
        entry = ttk.Entry(self._kw_frame, width=22)
        entry.grid(row=row, column=col, padx=4, pady=2, sticky="w")
        self._keyword_entries.append(entry)
        return entry

    # ── search ─────────────────────────────────────────────────────────────────

    def _on_search(self):
        keywords = [e.get().strip() for e in self._keyword_entries if e.get().strip()]
        if not keywords:
            messagebox.showwarning("No keywords", "Please enter at least one keyword.")
            return
        if self._search_thread and self._search_thread.is_alive():
            return  # already searching

        self._papers = []
        self._checked = {}
        for item in self._tree.get_children():
            self._tree.delete(item)
        self._download_btn.config(state="disabled")
        self._set_status("Searching…")
        self._start_progress(indeterminate=True)

        self._keywords = keywords
        self._search_thread = threading.Thread(
            target=self._search_worker, args=(keywords,), daemon=True
        )
        self._search_thread.start()

    def _search_worker(self, keywords):
        try:
            papers, truncated, total = search_papers(keywords)
            self.after(0, lambda: self._on_search_done(papers, truncated, total))
        except Exception as exc:
            self.after(0, lambda: self._on_search_error(str(exc)))

    def _on_search_done(self, papers, truncated, total):
        self._stop_progress()
        self._papers = papers

        if not papers:
            self._set_status("No papers found for these keywords in the past 3 years.")
            return

        for paper in papers:
            iid = str(id(paper))
            self._checked[iid] = False
            authors_short = _ellipsis(paper["authors"], 30)
            venue_short = _ellipsis(paper["venue"], 30)
            self._tree.insert(
                "", "end", iid=iid,
                values=(
                    "☐",
                    _ellipsis(paper["title"], TITLE_MAX_DISPLAY),
                    paper["year"],
                    authors_short,
                    venue_short,
                ),
                tags=("row",),
            )

        self._download_btn.config(state="normal")
        msg = f"Found {len(papers)} paper(s)"
        if truncated:
            msg += f" (showing first {len(papers)} of {total} — refine keywords for more)"
        msg += ". 0 selected."
        self._set_status(msg)

    def _on_search_error(self, msg):
        self._stop_progress()
        messagebox.showerror("Search Error", f"Search failed:\n{msg}")
        self._set_status("Search failed. Check your internet connection.")

    # ── row checkbox toggle ────────────────────────────────────────────────────

    def _on_row_click(self, event):
        region = self._tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            return
        iid = self._tree.identify_row(event.y)
        if not iid:
            return
        self._toggle(iid)

    def _toggle(self, iid):
        self._checked[iid] = not self._checked.get(iid, False)
        mark = "☑" if self._checked[iid] else "☐"
        vals = list(self._tree.item(iid, "values"))
        vals[0] = mark
        self._tree.item(iid, values=vals)
        self._update_selection_status()

    def _select_all(self):
        for iid in self._tree.get_children():
            self._checked[iid] = True
            vals = list(self._tree.item(iid, "values"))
            vals[0] = "☑"
            self._tree.item(iid, values=vals)
        self._update_selection_status()

    def _deselect_all(self):
        for iid in self._tree.get_children():
            self._checked[iid] = False
            vals = list(self._tree.item(iid, "values"))
            vals[0] = "☐"
            self._tree.item(iid, values=vals)
        self._update_selection_status()

    def _update_selection_status(self):
        total = len(self._papers)
        selected = sum(1 for v in self._checked.values() if v)
        self._set_status(f"Found {total} paper(s). {selected} selected.")

    # ── download ───────────────────────────────────────────────────────────────

    def _on_download(self):
        checked_iids = [iid for iid, v in self._checked.items() if v]
        if not checked_iids:
            messagebox.showwarning("Nothing selected", "Please check at least one paper.")
            return
        if self._download_thread and self._download_thread.is_alive():
            return

        parent = filedialog.askdirectory(title="Choose folder to save papers in")
        if not parent:
            return

        # Build root folder name from keywords, e.g. "deep_learning_transformer"
        root_name = "_".join(re.sub(r'[\\/:*?"<>| ]', "_", kw) for kw in self._keywords)
        folder = os.path.join(parent, root_name)
        os.makedirs(folder, exist_ok=True)

        # Map iid → paper dict
        iid_to_paper = {str(id(p)): p for p in self._papers}
        papers_to_dl = [iid_to_paper[iid] for iid in checked_iids if iid in iid_to_paper]

        self._download_btn.config(state="disabled")
        self._set_status(f"Downloading {len(papers_to_dl)} paper(s) → {folder}")
        self._start_progress(indeterminate=False, maximum=len(papers_to_dl))

        self._download_thread = threading.Thread(
            target=self._download_worker,
            args=(papers_to_dl, folder),
            daemon=True,
        )
        self._download_thread.start()

    def _download_worker(self, papers, folder):
        if self._downloader is None:
            self._downloader = PDFDownloader()

        results = []
        for idx, paper in enumerate(papers):
            self.after(
                0,
                lambda i=idx, t=paper["title"]: self._set_status(
                    f"Downloading {i + 1}/{len(papers)}: {_ellipsis(t, 50)}…"
                ),
            )
            local_path, status = self._downloader.download(paper, folder)
            results.append(
                {
                    **paper,
                    "local_path": local_path,
                    "status": status,
                }
            )
            self.after(0, lambda: self._progress.step(1))

        # Write Excel
        excel_path = os.path.join(folder, "papers.xlsx")
        try:
            writer = ExcelWriter(excel_path)
            writer.append_papers(results)
            writer.save()
            excel_ok = True
        except Exception as exc:
            excel_ok = False
            excel_err = str(exc)

        self.after(0, lambda: self._on_download_done(results, excel_path, excel_ok,
                                                     locals().get("excel_err", "")))

    def _on_download_done(self, results, excel_path, excel_ok, excel_err):
        self._stop_progress()
        self._download_btn.config(state="normal")

        ok = [r for r in results if r["status"] == "Downloaded"]
        failed = [r for r in results if r["status"] != "Downloaded"]

        msg = f"Done — {len(ok)} downloaded, {len(failed)} failed."
        if excel_ok:
            msg += f" Excel saved to {excel_path}."
        else:
            msg += f" Excel save failed: {excel_err}"
        self._set_status(msg)

        if failed:
            names = "\n".join(f"• {_ellipsis(r['title'], 60)} ({r['status']})" for r in failed)
            messagebox.showinfo(
                "Download complete",
                f"{len(ok)} paper(s) downloaded.\n\n"
                f"{len(failed)} could not be downloaded (paywall or access denied):\n{names}",
            )

    # ── progress / status helpers ──────────────────────────────────────────────

    def _start_progress(self, indeterminate: bool, maximum: int = 100):
        self._progress.pack(side="right", padx=(8, 0))
        if indeterminate:
            self._progress.config(mode="indeterminate")
            self._progress.start(15)
        else:
            self._progress.config(mode="determinate", maximum=maximum, value=0)

    def _stop_progress(self):
        self._progress.stop()
        self._progress.pack_forget()

    def _set_status(self, msg: str):
        self._status_var.set(msg)

    # ── close ──────────────────────────────────────────────────────────────────

    def _on_close(self):
        if self._downloader:
            self._downloader.close()
        self.destroy()


# ── entry point ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()
