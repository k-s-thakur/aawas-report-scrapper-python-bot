"""Modern Desktop GUI (CustomTkinter) for PMAY-G AwaasPlus 2024 Sanction Report Bot."""

from __future__ import annotations

import contextlib
import io
import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
from dotenv import load_dotenv

from bot import PmaygSanctionBot
from config import BotConfig, DEFAULT_CHECKPOINT_FILE, DEFAULT_COMPLETED_GP_FILE, DEFAULT_OUTPUT_XLSX
from excel_exporter import (
    export_master_workbook,
    export_per_block_workbooks,
    export_per_gp_workbooks,
)
from storage import CheckpointStore

BLOCK_OPTIONS = ["GEEDAM", "DANTEWADA", "KATEKALYAN", "KUWAKONDA"]


class _QueueWriter(io.TextIOBase):
    """Thread-safe stdout/stderr forwarder to the GUI log queue."""

    def __init__(self, log_queue: queue.Queue[str]) -> None:
        self.log_queue = log_queue

    def write(self, text: str) -> int:
        if text:
            self.log_queue.put(text)
        return len(text)

    def flush(self) -> None:
        pass


class SanctionBotGUI(ctk.CTk):
    """Modern CustomTkinter desktop app for PmaygSanctionBot."""

    def __init__(self) -> None:
        super().__init__()
        load_dotenv()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title("Awaas 2.0 Sanction Report Bot — PMAY-G")
        self.geometry("1040x780")
        self.minsize(920, 700)

        self.log_queue: queue.Queue[str] = queue.Queue()
        self.stop_event = threading.Event()
        self.worker_thread: threading.Thread | None = None
        self._show_password = False

        self._init_vars()
        self._build_layout()
        self._refresh_stats_from_disk()
        self._poll_logs()

    # ------------------------------------------------------------------
    # State variables
    # ------------------------------------------------------------------
    def _init_vars(self) -> None:
        self.var_user_id = tk.StringVar(value=os.getenv("PMAYG_USER_ID", ""))
        self.var_password = tk.StringVar(value=os.getenv("PMAYG_PASSWORD", ""))
        self.var_fy = tk.StringVar(value=os.getenv("PMAYG_FINANCIAL_YEAR", "2026-27"))
        self.var_category = tk.StringVar(value=os.getenv("PMAYG_CATEGORIES", "SC/ST"))
        self.var_delay = tk.StringVar(value=os.getenv("PMAYG_ACTION_DELAY", "0.8"))
        self.var_gp = tk.StringVar(value="")
        self.var_output = tk.StringVar(
            value=os.getenv("PMAYG_OUTPUT_XLSX", str(DEFAULT_OUTPUT_XLSX))
        )

        env_blocks = os.getenv("PMAYG_BLOCKS", "ALL").strip().upper()
        env_set = {b.strip() for b in env_blocks.split(",") if b.strip()}
        all_blocks = not env_blocks or env_blocks == "ALL"

        self.var_block_all = tk.BooleanVar(value=all_blocks)
        self.var_blocks_map: dict[str, tk.BooleanVar] = {
            b: tk.BooleanVar(value=(all_blocks or b in env_set)) for b in BLOCK_OPTIONS
        }

        self.var_minimize = tk.BooleanVar(value=True)
        self.var_per_block = tk.BooleanVar(value=True)
        self.var_per_gp = tk.BooleanVar(value=False)
        self.var_force = tk.BooleanVar(value=False)

        self.var_stat_total = tk.StringVar(value="0")
        self.var_stat_red = tk.StringVar(value="0")
        self.var_stat_blocks = tk.StringVar(value="0")
        self.var_stat_current = tk.StringVar(value="Idle")

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------
    def _build_layout(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(4, weight=1)

        # 1. Top Header Bar
        header = ctk.CTkFrame(self, corner_radius=12)
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))
        header.grid_columnconfigure(0, weight=1)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=0, sticky="w", padx=16, pady=12)
        ctk.CTkLabel(
            title_box,
            text="आवास 2.0 स्वीकृति रिपोर्ट बॉट",
            font=ctk.CTkFont(size=20, weight="bold"),
        ).pack(anchor="w")
        ctk.CTkLabel(
            title_box,
            text="PMAY-G AwaasPlus 2024 • Automated Report Exporter (Manual CAPTCHA Login)",
            font=ctk.CTkFont(size=12),
            text_color=("gray40", "gray70"),
        ).pack(anchor="w", pady=(2, 0))

        right_hdr = ctk.CTkFrame(header, fg_color="transparent")
        right_hdr.grid(row=0, column=1, sticky="e", padx=16, pady=12)

        self.status_badge = ctk.CTkLabel(
            right_hdr,
            text="● Ready",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=("#dcfce7", "#14532d"),
            text_color=("#166534", "#86efac"),
            corner_radius=8,
            padx=12,
            pady=5,
        )
        self.status_badge.pack(side="left", padx=(0, 10))

        self.theme_switch = ctk.CTkSegmentedButton(
            right_hdr,
            values=["Dark", "Light"],
            command=lambda m: ctk.set_appearance_mode(m.lower()),
            width=110,
        )
        self.theme_switch.set("Dark")
        self.theme_switch.pack(side="left")

        # 2. Live KPI Stats Row
        stats_row = ctk.CTkFrame(self, fg_color="transparent")
        stats_row.grid(row=1, column=0, sticky="ew", padx=16, pady=4)
        for col in range(4):
            stats_row.grid_columnconfigure(col, weight=1)

        self._make_stat_card(stats_row, 0, "Saved Beneficiaries", self.var_stat_total, "#3b82f6")
        self._make_stat_card(stats_row, 1, "Aadhaar Seeding Pending (Red)", self.var_stat_red, "#ef4444")
        self._make_stat_card(stats_row, 2, "Blocks With Data", self.var_stat_blocks, "#10b981")
        self._make_stat_card(stats_row, 3, "Current Focus", self.var_stat_current, "#a855f7")

        # 3. Two-Column Configuration Cards
        cards = ctk.CTkFrame(self, fg_color="transparent")
        cards.grid(row=2, column=0, sticky="ew", padx=16, pady=6)
        cards.grid_columnconfigure(0, weight=1)
        cards.grid_columnconfigure(1, weight=1)

        self._build_login_card(cards)
        self._build_filter_card(cards)

        # 4. Action Buttons + Progress Bar
        actions = ctk.CTkFrame(self, corner_radius=12)
        actions.grid(row=3, column=0, sticky="ew", padx=16, pady=6)
        actions.grid_columnconfigure(4, weight=1)

        self.btn_start = ctk.CTkButton(
            actions,
            text="▶ Start Bot",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38,
            command=self._start_bot,
        )
        self.btn_start.grid(row=0, column=0, padx=(12, 8), pady=10)

        self.btn_stop = ctk.CTkButton(
            actions,
            text="■ Stop & Save",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#dc2626",
            hover_color="#b91c1c",
            height=38,
            state="disabled",
            command=self._stop_bot,
        )
        self.btn_stop.grid(row=0, column=1, padx=(0, 8), pady=10)

        self.btn_export = ctk.CTkButton(
            actions,
            text="Export Excel Only",
            fg_color=("gray75", "#374151"),
            hover_color=("gray65", "#4b5563"),
            text_color=("black", "white"),
            height=38,
            command=self._export_only,
        )
        self.btn_export.grid(row=0, column=2, padx=(0, 8), pady=10)

        ctk.CTkButton(
            actions,
            text="Open Output Folder",
            fg_color=("gray75", "#374151"),
            hover_color=("gray65", "#4b5563"),
            text_color=("black", "white"),
            height=38,
            command=self._open_output_dir,
        ).grid(row=0, column=3, padx=(0, 8), pady=10)

        self.progress = ctk.CTkProgressBar(actions, mode="indeterminate")
        self.progress.grid(row=0, column=4, sticky="ew", padx=(8, 12), pady=10)
        self.progress.set(0)

        # 5. Live Log Console
        log_card = ctk.CTkFrame(self, corner_radius=12)
        log_card.grid(row=4, column=0, sticky="nsew", padx=16, pady=(4, 14))
        log_card.grid_columnconfigure(0, weight=1)
        log_card.grid_rowconfigure(1, weight=1)

        log_hdr = ctk.CTkFrame(log_card, fg_color="transparent")
        log_hdr.grid(row=0, column=0, sticky="ew", padx=12, pady=(8, 2))
        ctk.CTkLabel(
            log_hdr,
            text="Live Activity Log",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left")
        ctk.CTkButton(
            log_hdr,
            text="Clear",
            width=64,
            height=24,
            fg_color=("gray75", "#374151"),
            hover_color=("gray65", "#4b5563"),
            text_color=("black", "white"),
            command=self._clear_logs,
        ).pack(side="right")

        self.log_box = ctk.CTkTextbox(
            log_card,
            font=ctk.CTkFont(family="Monospace", size=12),
            corner_radius=8,
            wrap="word",
        )
        self.log_box.grid(row=1, column=0, sticky="nsew", padx=12, pady=(2, 12))
        self.log_box.configure(state="disabled")

    def _make_stat_card(
        self,
        parent: ctk.CTkFrame,
        col: int,
        label: str,
        var: tk.StringVar,
        accent: str,
    ) -> None:
        card = ctk.CTkFrame(parent, corner_radius=10)
        card.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 6, 0))
        bar = ctk.CTkFrame(card, width=5, corner_radius=3, fg_color=accent)
        bar.pack(side="left", fill="y", padx=(8, 10), pady=10)
        txt = ctk.CTkFrame(card, fg_color="transparent")
        txt.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 8))
        ctk.CTkLabel(
            txt,
            text=label,
            font=ctk.CTkFont(size=11),
            text_color=("gray40", "gray70"),
        ).pack(anchor="w")
        ctk.CTkLabel(
            txt,
            textvariable=var,
            font=ctk.CTkFont(size=18, weight="bold"),
        ).pack(anchor="w")

    def _build_login_card(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(parent, corner_radius=12)
        card.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            card,
            text="Portal Login & Timing",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=14, pady=(12, 8))

        ctk.CTkLabel(card, text="User ID:").grid(row=1, column=0, sticky="w", padx=14, pady=5)
        ctk.CTkEntry(card, textvariable=self.var_user_id, placeholder_text="Optional (e.g. CH12)").grid(
            row=1, column=1, sticky="ew", padx=(4, 14), pady=5
        )

        ctk.CTkLabel(card, text="Password:").grid(row=2, column=0, sticky="w", padx=14, pady=5)
        pw_row = ctk.CTkFrame(card, fg_color="transparent")
        pw_row.grid(row=2, column=1, sticky="ew", padx=(4, 14), pady=5)
        pw_row.grid_columnconfigure(0, weight=1)
        self.pw_entry = ctk.CTkEntry(
            pw_row, textvariable=self.var_password, show="*", placeholder_text="Optional"
        )
        self.pw_entry.grid(row=0, column=0, sticky="ew")
        self.pw_toggle_btn = ctk.CTkButton(
            pw_row,
            text="Show",
            width=54,
            fg_color=("gray75", "#374151"),
            hover_color=("gray65", "#4b5563"),
            text_color=("black", "white"),
            command=self._toggle_password,
        )
        self.pw_toggle_btn.grid(row=0, column=1, padx=(6, 0))

        ctk.CTkLabel(card, text="Financial Year:").grid(row=3, column=0, sticky="w", padx=14, pady=5)
        ctk.CTkEntry(card, textvariable=self.var_fy).grid(
            row=3, column=1, sticky="ew", padx=(4, 14), pady=5
        )

        ctk.CTkLabel(card, text="Social Category:").grid(row=4, column=0, sticky="w", padx=14, pady=5)
        ctk.CTkComboBox(
            card,
            variable=self.var_category,
            values=["SC/ST", "Others", "ALL"],
        ).grid(row=4, column=1, sticky="ew", padx=(4, 14), pady=5)

        ctk.CTkLabel(card, text="Click Delay (s):").grid(row=5, column=0, sticky="w", padx=14, pady=5)
        ctk.CTkEntry(card, textvariable=self.var_delay).grid(
            row=5, column=1, sticky="ew", padx=(4, 14), pady=5
        )

        ctk.CTkLabel(
            card,
            text="CAPTCHA हमेशा ब्राउज़र विंडो में आपको स्वयं डालना होगा।",
            font=ctk.CTkFont(size=11),
            text_color=("#b45309", "#fbbf24"),
        ).grid(row=6, column=0, columnspan=2, sticky="w", padx=14, pady=(6, 12))

    def _build_filter_card(self, parent: ctk.CTkFrame) -> None:
        card = ctk.CTkFrame(parent, corner_radius=12)
        card.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            card,
            text="Blocks, Gram Panchayat & Export",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=14, pady=(12, 8))

        ctk.CTkLabel(card, text="Blocks:").grid(row=1, column=0, sticky="nw", padx=14, pady=5)
        blk_box = ctk.CTkFrame(card, fg_color="transparent")
        blk_box.grid(row=1, column=1, sticky="ew", padx=(4, 14), pady=4)

        ctk.CTkCheckBox(
            blk_box,
            text="ALL",
            variable=self.var_block_all,
            command=self._on_toggle_all_blocks,
            width=60,
        ).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=2)
        for i, blk in enumerate(BLOCK_OPTIONS, start=1):
            r, c = divmod(i, 3)
            ctk.CTkCheckBox(
                blk_box,
                text=blk.title(),
                variable=self.var_blocks_map[blk],
                command=self._on_toggle_single_block,
                width=105,
            ).grid(row=r, column=c, sticky="w", padx=(0, 8), pady=2)

        ctk.CTkLabel(card, text="Gram Panchayat:").grid(row=2, column=0, sticky="w", padx=14, pady=5)
        ctk.CTkEntry(
            card,
            textvariable=self.var_gp,
            placeholder_text="Leave blank for ALL (or comma-separated)",
        ).grid(row=2, column=1, sticky="ew", padx=(4, 14), pady=5)

        ctk.CTkLabel(card, text="Excel File:").grid(row=3, column=0, sticky="w", padx=14, pady=5)
        out_row = ctk.CTkFrame(card, fg_color="transparent")
        out_row.grid(row=3, column=1, sticky="ew", padx=(4, 14), pady=5)
        out_row.grid_columnconfigure(0, weight=1)
        ctk.CTkEntry(out_row, textvariable=self.var_output).grid(row=0, column=0, sticky="ew")
        ctk.CTkButton(
            out_row,
            text="Browse",
            width=70,
            fg_color=("gray75", "#374151"),
            hover_color=("gray65", "#4b5563"),
            text_color=("black", "white"),
            command=self._browse_output,
        ).grid(row=0, column=1, padx=(6, 0))

        sw_box = ctk.CTkFrame(card, fg_color="transparent")
        sw_box.grid(row=4, column=0, columnspan=2, sticky="ew", padx=14, pady=(6, 12))
        sw_box.grid_columnconfigure(0, weight=1)
        sw_box.grid_columnconfigure(1, weight=1)

        ctk.CTkSwitch(
            sw_box,
            text="Minimize browser after login",
            variable=self.var_minimize,
        ).grid(row=0, column=0, sticky="w", pady=3)
        ctk.CTkSwitch(
            sw_box,
            text="Per-Block Excel files",
            variable=self.var_per_block,
        ).grid(row=0, column=1, sticky="w", pady=3)
        ctk.CTkSwitch(
            sw_box,
            text="Per-GP Excel files",
            variable=self.var_per_gp,
        ).grid(row=1, column=0, sticky="w", pady=3)
        ctk.CTkSwitch(
            sw_box,
            text="Force Re-scrape",
            variable=self.var_force,
        ).grid(row=1, column=1, sticky="w", pady=3)

    # ------------------------------------------------------------------
    # Handlers & helpers
    # ------------------------------------------------------------------
    def _toggle_password(self) -> None:
        self._show_password = not self._show_password
        self.pw_entry.configure(show="" if self._show_password else "*")
        self.pw_toggle_btn.configure(text="Hide" if self._show_password else "Show")

    def _on_toggle_all_blocks(self) -> None:
        val = self.var_block_all.get()
        for var in self.var_blocks_map.values():
            var.set(val)

    def _on_toggle_single_block(self) -> None:
        self.var_block_all.set(all(v.get() for v in self.var_blocks_map.values()))

    def _selected_blocks(self) -> list[str]:
        if self.var_block_all.get():
            return []
        return [blk for blk, var in self.var_blocks_map.items() if var.get()]

    def _browse_output(self) -> None:
        chosen = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile=Path(self.var_output.get()).name,
        )
        if chosen:
            self.var_output.set(chosen)

    def _open_output_dir(self) -> None:
        out_dir = Path(self.var_output.get()).parent
        out_dir.mkdir(parents=True, exist_ok=True)
        if sys.platform.startswith("linux"):
            subprocess.Popen(["xdg-open", str(out_dir)])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(out_dir)])
        else:
            os.startfile(str(out_dir))  # type: ignore[attr-defined]

    def _parse_csv(self, raw: str) -> list[str]:
        if not raw or raw.strip().upper() == "ALL":
            return []
        return [p.strip() for p in raw.split(",") if p.strip()]

    def _build_config(self) -> BotConfig:
        try:
            delay = max(0.2, float(self.var_delay.get().strip() or "0.8"))
        except ValueError:
            delay = 0.8
        return BotConfig(
            user_id=self.var_user_id.get().strip(),
            password=self.var_password.get().strip(),
            financial_year=self.var_fy.get().strip() or "2026-27",
            blocks=self._selected_blocks(),
            gram_panchayats=self._parse_csv(self.var_gp.get()),
            categories=self._parse_csv(self.var_category.get()),
            output_xlsx=Path(self.var_output.get().strip() or str(DEFAULT_OUTPUT_XLSX)),
            action_delay_sec=delay,
            export_by_block=self.var_per_block.get(),
            export_by_gp=self.var_per_gp.get(),
            force_rescrape=self.var_force.get(),
            minimize_after_login=self.var_minimize.get(),
        )

    def _refresh_stats_from_disk(self) -> None:
        store = CheckpointStore(DEFAULT_CHECKPOINT_FILE, DEFAULT_COMPLETED_GP_FILE)
        records = store.all_records()
        self.var_stat_total.set(str(len(records)))
        self.var_stat_red.set(
            str(sum(1 for r in records if r.is_ready_except_aadhaar_seeding()))
        )
        self.var_stat_blocks.set(str(len(store.records_by_block())))

    def _set_status_badge(self, text: str, tone: str) -> None:
        palettes = {
            "ready": (("#dcfce7", "#14532d"), ("#166534", "#86efac")),
            "running": (("#dbeafe", "#1e3a8a"), ("#1d4ed8", "#93c5fd")),
            "warn": (("#fef3c7", "#78350f"), ("#92400e", "#fcd34d")),
            "error": (("#fee2e2", "#7f1d1d"), ("#991b1b", "#fca5a5")),
        }
        fg, tc = palettes.get(tone, palettes["ready"])
        self.status_badge.configure(text=f"● {text}", fg_color=fg, text_color=tc)

    def _append_log(self, text: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

        for line in text.splitlines():
            if "कृपया ब्राउज़र में लॉगिन करें" in line:
                self._set_status_badge("Waiting for CAPTCHA", "warn")
                self.var_stat_current.set("Manual Login")
            elif "[OK] Login detected" in line:
                self._set_status_badge("Running", "running")
            elif "=== BLOCK:" in line:
                m = re.search(r"=== BLOCK:\s*(.+?)\s*===", line)
                if m:
                    self.var_stat_current.set(m.group(1))
            elif "[PAGE " in line:
                parts = [p.strip() for p in line.split("|")]
                if len(parts) >= 2:
                    self.var_stat_current.set(parts[1])
            elif "[+]" in line or "[EXPORT]" in line or "[DONE]" in line:
                self._refresh_stats_from_disk()
                if "[DONE]" in line:
                    self._set_status_badge("Completed", "ready")
                    self.var_stat_current.set("Done")

    def _clear_logs(self) -> None:
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def _poll_logs(self) -> None:
        try:
            while True:
                msg = self.log_queue.get_nowait()
                self._append_log(msg)
        except queue.Empty:
            pass
        self.after(100, self._poll_logs)

    def _set_running(self, running: bool) -> None:
        self.btn_start.configure(state="disabled" if running else "normal")
        self.btn_export.configure(state="disabled" if running else "normal")
        self.btn_stop.configure(state="normal" if running else "disabled")
        if running:
            self.progress.start()
            self._set_status_badge("Starting...", "running")
        else:
            self.progress.stop()
            self.progress.set(0)
            self._refresh_stats_from_disk()

    def _start_bot(self) -> None:
        if self.worker_thread and self.worker_thread.is_alive():
            return
        if not self.var_block_all.get() and not self._selected_blocks():
            messagebox.showwarning("Select Block", "कम से कम एक Block चुनें या ALL सेलेक्ट करें।")
            return

        self.stop_event.clear()
        cfg = self._build_config()
        self._set_running(True)
        self._append_log("\n--- Starting PMAY-G Sanction Bot ---\n")

        def _worker() -> None:
            writer = _QueueWriter(self.log_queue)
            had_error = False
            try:
                with contextlib.redirect_stdout(writer), contextlib.redirect_stderr(writer):
                    bot = PmaygSanctionBot(cfg, stop_event=self.stop_event)
                    bot.run()
            except Exception as exc:  # noqa: BLE001
                had_error = True
                self.log_queue.put(f"\n[ERROR] {exc}\n")
            finally:
                def _finish() -> None:
                    self._set_running(False)
                    if had_error:
                        self._set_status_badge("Error (Check Logs)", "error")
                    else:
                        self._set_status_badge("Ready", "ready")

                self.after(0, _finish)

        self.worker_thread = threading.Thread(target=_worker, daemon=True)
        self.worker_thread.start()

    def _stop_bot(self) -> None:
        self.stop_event.set()
        self._set_status_badge("Stopping...", "warn")
        self._append_log("\n[INFO] Stop requested — saving progress...\n")

    def _export_only(self) -> None:
        cfg = self._build_config()
        store = CheckpointStore(cfg.checkpoint_file, cfg.completed_slices_file)
        grouped = store.records_by_block()
        master = export_master_workbook(grouped, cfg.output_xlsx)
        msg = f"Master Excel exported:\n{master}\n({len(store.all_records())} records)"
        if cfg.export_by_block:
            export_per_block_workbooks(grouped, cfg.output_xlsx.parent / "by_block")
        if cfg.export_by_gp:
            export_per_gp_workbooks(grouped, cfg.output_xlsx.parent / "by_gp")
        self._refresh_stats_from_disk()
        self._append_log(f"\n[EXPORT] {msg.replace(chr(10), ' ')}\n")
        messagebox.showinfo("Export Complete", msg)


def main() -> None:
    app = SanctionBotGUI()
    app.mainloop()


if __name__ == "__main__":
    main()
