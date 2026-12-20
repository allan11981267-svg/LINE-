"""LINE Scheduled Caller - Windows Desktop GUI Application.

Pure Python standard library (tkinter + ctypes Win32 API), zero external dependencies.
"""

from __future__ import annotations

import datetime
import os
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Optional

import line_automator as la
import win32_helper as w32

# Enable Per-Monitor DPI awareness before creating Tk windows
w32.enable_dpi_awareness()

BG_COLOR = "#F4F6F9"
CARD_BG = "#FFFFFF"
BORDER_COLOR = "#DCE3EC"
LINE_GREEN = "#06C755"
LINE_GREEN_HOVER = "#05B34C"
DANGER_RED = "#E53935"
DANGER_RED_HOVER = "#C62828"
TEXT_PRIMARY = "#1E293B"
TEXT_SECONDARY = "#64748B"
WARN_AMBER = "#D97706"
FONT_FAMILY = "Microsoft JhengHei UI"


class CalibrationDialog(tk.Toplevel):
    """Always-on-top wizard to capture LINE button positions relative to the LINE window."""

    ITEMS = [
        (
            "search_box",
            "1. LINE 搜尋框",
            "滑鼠停在 LINE 聊天分頁的「搜尋」輸入框中央（自動搜尋模式用）",
        ),
        (
            "first_result",
            "2. 第一筆搜尋結果",
            "先在 LINE 隨便搜尋一個字，滑鼠停在「聊天室／好友」第一筆結果上",
        ),
        (
            "call_button",
            "3. 電話圖示（必填）",
            "打開任意聊天室，滑鼠停在右上角「電話圖示」上",
        ),
        (
            "voice_call_confirm",
            "4. 「語音通話」選單按鈕",
            "點完捕捉後，去 LINE 點一下 📞 電話圖示，滑鼠移到跳出的「語音通話」上按 F8",
        ),
        (
            "start_call_confirm",
            "5. 最後「開始通話」確認按鈕（若會跳確認視窗）",
            "點完捕捉後，在 LINE 點 📞→「語音通話」，滑鼠移到綠色「開始通話／通話」按鈕按 F8",
        ),
    ]

    def __init__(self, parent: "LineAutoCallerApp") -> None:
        super().__init__(parent.root)
        self.app = parent
        self.title("校準 LINE 按鈕位置（相對於 LINE 視窗）")
        self.configure(bg=BG_COLOR)
        self.resizable(True, True)
        self.attributes("-topmost", True)

        self._capturing_key: Optional[str] = None
        self._poll_job: Optional[str] = None
        self._status_labels: dict[str, tk.Label] = {}
        self._capture_btns: dict[str, tk.Button] = {}
        self._rows_container: Optional[tk.Frame] = None
        self._footer_frame: Optional[tk.Frame] = None

        self._build_ui()
        self._refresh_statuses()
        self._fit_window()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _fit_window(self) -> None:
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(max(self.winfo_reqwidth() + 24, 620), int(sw * 0.9))
        h = min(self.winfo_reqheight() + 20, int(sh * 0.88))
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _dock_for_capture(self) -> None:
        """Shrink dialog to a slim bar at bottom-center so LINE is completely unobstructed."""
        if self._rows_container:
            self._rows_container.pack_forget()
        if self._footer_frame:
            self._footer_frame.pack_forget()
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(680, int(sw * 0.85))
        h = max(self.winfo_reqheight() + 12, 135)
        x = max(0, (sw - w) // 2)
        y = max(0, sh - h - 60)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _restore_from_capture(self) -> None:
        if self._rows_container:
            self._rows_container.pack(fill="both", expand=True)
        if self._footer_frame:
            self._footer_frame.pack(fill="x", pady=(12, 0))
        self._fit_window()

    def _build_ui(self) -> None:
        header = tk.Frame(self, bg=LINE_GREEN, padx=16, pady=12)
        header.pack(fill="x")
        tk.Label(
            header,
            text="LINE 按鈕位置校準精靈",
            font=(FONT_FAMILY, 13, "bold"),
            fg="white",
            bg=LINE_GREEN,
        ).pack(anchor="w")
        tk.Label(
            header,
            text="記錄的是「相對於 LINE 視窗」的座標，之後移動或微調 LINE 視窗位置也有效！",
            font=(FONT_FAMILY, 9),
            fg="#E8FFF1",
            bg=LINE_GREEN,
        ).pack(anchor="w", pady=(2, 0))

        body = tk.Frame(self, bg=BG_COLOR, padx=14, pady=12)
        body.pack(fill="both", expand=True)

        # Live prompt banner
        self.banner_var = tk.StringVar(
            value="請先開啟 LINE 電腦版視窗，再點下方對應項目的「捕捉位置」。"
        )
        self.banner = tk.Label(
            body,
            textvariable=self.banner_var,
            font=(FONT_FAMILY, 10, "bold"),
            fg="#0F5132",
            bg="#D1E7DD",
            padx=12,
            pady=10,
            wraplength=510,
            justify="left",
        )
        self.banner.pack(fill="x", pady=(0, 10))

        self._rows_container = tk.Frame(body, bg=BG_COLOR)
        self._rows_container.pack(fill="both", expand=True)

        for key, title, desc in self.ITEMS:
            row = tk.Frame(
                self._rows_container,
                bg=CARD_BG,
                highlightbackground=BORDER_COLOR,
                highlightthickness=1,
                padx=12,
                pady=8,
            )
            row.pack(fill="x", pady=4)

            left = tk.Frame(row, bg=CARD_BG)
            left.pack(side="left", fill="x", expand=True)

            top_line = tk.Frame(left, bg=CARD_BG)
            top_line.pack(fill="x")
            tk.Label(
                top_line,
                text=title,
                font=(FONT_FAMILY, 10, "bold"),
                fg=TEXT_PRIMARY,
                bg=CARD_BG,
            ).pack(side="left")

            st_lbl = tk.Label(
                top_line,
                text="",
                font=(FONT_FAMILY, 9, "bold"),
                bg=CARD_BG,
                padx=8,
            )
            st_lbl.pack(side="left")
            self._status_labels[key] = st_lbl

            tk.Label(
                left,
                text=desc,
                font=(FONT_FAMILY, 8),
                fg=TEXT_SECONDARY,
                bg=CARD_BG,
                wraplength=390,
                justify="left",
            ).pack(anchor="w", pady=(2, 0))

            btn = tk.Button(
                row,
                text="捕捉位置",
                font=(FONT_FAMILY, 9, "bold"),
                bg=LINE_GREEN,
                fg="white",
                activebackground=LINE_GREEN_HOVER,
                activeforeground="white",
                relief="flat",
                cursor="hand2",
                padx=12,
                pady=6,
                command=lambda k=key: self._start_capture(k),
            )
            btn.pack(side="right", padx=(8, 0))
            self._capture_btns[key] = btn

        footer = tk.Frame(body, bg=BG_COLOR)
        footer.pack(fill="x", pady=(12, 0))
        self._footer_frame = footer

        tk.Button(
            footer,
            text="喚醒 LINE 視窗",
            font=(FONT_FAMILY, 9),
            bg="#E2E8F0",
            fg=TEXT_PRIMARY,
            relief="flat",
            cursor="hand2",
            padx=10,
            pady=6,
            command=self._bring_line_front,
        ).pack(side="left")

        tk.Button(
            footer,
            text="清空全部校準",
            font=(FONT_FAMILY, 9),
            bg="#FEE2E2",
            fg=DANGER_RED,
            relief="flat",
            cursor="hand2",
            padx=10,
            pady=6,
            command=self._clear_all,
        ).pack(side="left", padx=(8, 0))

        tk.Button(
            footer,
            text="完成關閉",
            font=(FONT_FAMILY, 9, "bold"),
            bg=TEXT_PRIMARY,
            fg="white",
            relief="flat",
            cursor="hand2",
            padx=16,
            pady=6,
            command=self._on_close,
        ).pack(side="right")

    def _bring_line_front(self) -> None:
        win = w32.launch_or_show_line(timeout_sec=5.0)
        if win:
            w32.focus_window(win.hwnd)
        else:
            messagebox.showwarning(
                "找不到 LINE",
                "請先手動開啟並登入 Windows 版 LINE。",
                parent=self,
            )

    def _refresh_statuses(self) -> None:
        for key, _title, _desc in self.ITEMS:
            pt = self.app.config.get_point(key)
            lbl = self._status_labels[key]
            if pt:
                lbl.configure(
                    text=f"✓ 已校準 ({pt.dx}, {pt.dy})",
                    fg=LINE_GREEN,
                )
            else:
                lbl.configure(text="尚未校準", fg=WARN_AMBER)
        self.app.refresh_calibration_badge()

    def _start_capture(self, key: str) -> None:
        if key == "voice_call_confirm" and not self.app.config.get_point("call_button"):
            messagebox.showinfo(
                "建議順序",
                "請先校準「3. 電話圖示」，再校準「4. 語音通話確認按鈕」，這樣按鈕位置會更精準！",
                parent=self,
            )
            return

        self._capturing_key = key
        label = la.POINT_LABELS.get(key, key)
        for k, b in self._capture_btns.items():
            b.configure(state="disabled", bg="#CBD5E1" if k != key else WARN_AMBER)

        self.banner.configure(bg="#FEF3C7", fg="#92400E")
        self.banner_var.set(
            f"【正在捕捉：{label}】\n"
            f"請把滑鼠移到 LINE 的「{label}」上，按下鍵盤 [F8] 鎖定位置（按 [ESC] 取消）。"
        )
        self._dock_for_capture()
        # Automatically restore/bring LINE to the foreground so user can hover right over it
        win = w32.find_line_main_window()
        if win:
            w32.focus_window(win.hwnd)
        self._schedule_poll()

    def _stop_capture(self) -> None:
        self._capturing_key = None
        if self._poll_job:
            self.after_cancel(self._poll_job)
            self._poll_job = None
        for b in self._capture_btns.values():
            b.configure(state="normal", bg=LINE_GREEN)
        self._restore_from_capture()

    def _schedule_poll(self) -> None:
        self._poll_job = self.after(45, self._poll_keys)

    def _find_window_under_point(self, x: int, y: int) -> Optional[w32.WindowInfo]:
        wins = w32.enum_line_windows(include_invisible=False)
        for w in wins:
            left, top, right, bottom = w.rect
            if left <= x <= right and top <= y <= bottom:
                return w
        return None

    def _poll_keys(self) -> None:
        if not self._capturing_key:
            return

        x, y = w32.get_cursor_pos()
        under_win = self._find_window_under_point(x, y)
        label = la.POINT_LABELS.get(self._capturing_key, self._capturing_key)

        if w32.is_key_pressed(w32.VK_ESCAPE):
            self._stop_capture()
            self.banner.configure(bg="#E2E8F0", fg=TEXT_PRIMARY)
            self.banner_var.set("已取消捕捉。可重新點選任一項目進行校準。")
            return

        if w32.is_key_pressed(w32.VK_F8):
            key = self._capturing_key
            # Wait briefly for F8 release
            time.sleep(0.18)

            # Reject if cursor is still hovering over this calibration bar itself
            dlg_x = self.winfo_rootx()
            dlg_y = self.winfo_rooty()
            if (
                dlg_x <= x <= dlg_x + self.winfo_width()
                and dlg_y <= y <= dlg_y + self.winfo_height()
            ):
                self.banner.configure(bg="#FEE2E2", fg=DANGER_RED)
                self.banner_var.set(
                    "滑鼠還在精靈視窗上！請先將滑鼠移到 LINE 視窗的目標按鈕上，再按 [F8]。"
                )
                self._schedule_poll()
                return

            if not under_win:
                self.banner.configure(bg="#FEE2E2", fg=DANGER_RED)
                self.banner_var.set(
                    "滑鼠目前不在 LINE 視窗內！請先打開 LINE 並將滑鼠移到按鈕上，再按 [F8]。"
                )
                self._schedule_poll()
                return

            target_win = under_win

            call_xy = None
            if key == "voice_call_confirm":
                call_pt = self.app.config.get_point("call_button")
                if call_pt:
                    call_xy = la.resolve_screen_point(call_pt, target_win.rect)

            rel = la.compute_relative_point(
                key=key,
                screen_xy=(x, y),
                win_rect=target_win.rect,
                call_screen_xy=call_xy,
            )
            self.app.config.set_point(key, rel)
            self.app.config.save()
            w32.beep_alert()

            self._stop_capture()
            self._refresh_statuses()
            self.banner.configure(bg="#D1E7DD", fg="#0F5132")
            self.banner_var.set(
                f"✓ 已記錄「{label}」！(視窗：{target_win.title or 'LINE'}，相對偏移：{rel.dx}, {rel.dy})"
            )
            self.app.append_log(f"已校準「{label}」→ 相對偏移 ({rel.dx}, {rel.dy}) [{rel.anchor}]")
            return

        win_hint = (
            f"游標在 LINE 視窗內 ({target_name})"
            if (target_name := (under_win.title or "LINE") if under_win else None)
            else "游標目前不在 LINE 視窗內"
        )
        self.banner_var.set(
            f"【正在捕捉：{label}】 座標 ({x}, {y})｜{win_hint}\n"
            f"請對準目標按鈕後按鍵盤 [F8] 記錄（按 [ESC] 取消）"
        )
        self._schedule_poll()

    def _clear_all(self) -> None:
        if not messagebox.askyesno("確認清空", "確定要清除所有已校準的按鈕座標嗎？", parent=self):
            return
        self.app.config.points.clear()
        self.app.config.save()
        self._refresh_statuses()
        self.banner.configure(bg="#E2E8F0", fg=TEXT_PRIMARY)
        self.banner_var.set("已清空所有校準位置。")
        self.app.append_log("已清空全部按鈕校準座標。")

    def _on_close(self) -> None:
        self._stop_capture()
        self.destroy()


class LineAutoCallerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("LINE 預約撥號小工具")
        self.root.configure(bg=BG_COLOR)
        self._apply_icon()

        self.config = la.AppConfig.load()

        # Scheduling state
        self._target_time: Optional[datetime.datetime] = None
        self._is_scheduled = False
        self._is_dialing = False
        self._pre_alert_fired = False
        self._attempt_num = 1
        self._cancel_event = threading.Event()
        self._countdown_job: Optional[str] = None

        # Tk Variables
        self.mode_var = tk.StringVar(value=self.config.mode)
        self.contact_var = tk.StringVar(value=self.config.last_contact)
        self.schedule_type_var = tk.StringVar(value="delay")  # "delay" or "clock"
        self.delay_min_var = tk.StringVar(value="5")
        self.delay_sec_var = tk.StringVar(value="0")

        now_plus_5 = datetime.datetime.now() + datetime.timedelta(minutes=5)
        self.clock_hour_var = tk.StringVar(value=f"{now_plus_5.hour:02d}")
        self.clock_min_var = tk.StringVar(value=f"{now_plus_5.minute:02d}")

        self.dry_run_var = tk.BooleanVar(value=True)
        self.voice_confirm_var = tk.BooleanVar(value=self.config.need_voice_confirm)
        self.start_confirm_var = tk.BooleanVar(value=self.config.need_start_confirm)

        # Continuous redial Tk Variables
        self.redial_enabled_var = tk.BooleanVar(value=self.config.redial_enabled)
        interval_str = (
            str(int(self.config.redial_interval_min))
            if float(self.config.redial_interval_min).is_integer()
            else str(self.config.redial_interval_min)
        )
        self.redial_interval_var = tk.StringVar(value=interval_str)
        self.redial_timeout_var = tk.StringVar(value=str(self.config.redial_ring_timeout_sec))
        self.redial_max_var = tk.StringVar(value=str(self.config.redial_max_count))
        self.auto_hangup_var = tk.BooleanVar(value=self.config.auto_hangup_on_timeout)
        self._redial_inputs: list[tk.Widget] = []

        self._build_ui()
        self._on_mode_changed()
        self._on_schedule_type_changed()
        self._on_dry_run_changed()
        self._on_redial_toggled()
        self.refresh_calibration_badge()
        self._fit_window()
        self._poll_line_status()
        self.append_log("工具已啟動。首次使用請先點擊「校準 LINE 按鈕位置」。")

        self.root.protocol("WM_DELETE_WINDOW", self._on_app_close)

    def _apply_icon(self) -> None:
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        icon_path = os.path.join(base, "app_icon.ico")
        if os.path.isfile(icon_path):
            try:
                self.root.iconbitmap(icon_path)
            except Exception:
                pass

    def _fit_window(self) -> None:
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        w = min(max(self.root.winfo_reqwidth() + 24, 620), int(sw * 0.9))
        h = min(self.root.winfo_reqheight() + 20, int(sh * 0.9))
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(min(w, 560), min(h, 640))

    def _build_ui(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TCombobox", padding=4, font=(FONT_FAMILY, 10))

        # --- Header ---
        header = tk.Frame(self.root, bg=LINE_GREEN, padx=18, pady=10)
        header.pack(fill="x")

        title_row = tk.Frame(header, bg=LINE_GREEN)
        title_row.pack(fill="x")
        tk.Label(
            title_row,
            text="LINE 預約撥號小工具",
            font=(FONT_FAMILY, 15, "bold"),
            fg="white",
            bg=LINE_GREEN,
        ).pack(side="left")

        self.line_badge = tk.Label(
            title_row,
            text="偵測 LINE 中...",
            font=(FONT_FAMILY, 9, "bold"),
            fg="white",
            bg="#049E44",
            padx=10,
            pady=3,
        )
        self.line_badge.pack(side="right")

        tk.Label(
            header,
            text="設定幾分鐘後或指定時間，自動切換 LINE 電腦版並撥出語音通話",
            font=(FONT_FAMILY, 9),
            fg="#E8FFF1",
            bg=LINE_GREEN,
        ).pack(anchor="w", pady=(3, 0))

        # --- Main container ---
        container = tk.Frame(self.root, bg=BG_COLOR, padx=14, pady=8)
        container.pack(fill="both", expand=True)

        # Card 1: Target Contact & Mode
        card1 = self._make_card(container, "1. 撥號對象與模式")

        mode_row = tk.Frame(card1, bg=CARD_BG)
        mode_row.pack(fill="x", pady=(2, 8))

        modes = [
            (la.MODE_SEARCH, "自動搜尋聯絡人"),
            (la.MODE_CURRENT_CHAT, "目前開啟的聊天室"),
            (la.MODE_POPUP_CHAT, "獨立聊天視窗"),
        ]
        for val, text in modes:
            tk.Radiobutton(
                mode_row,
                text=text,
                variable=self.mode_var,
                value=val,
                font=(FONT_FAMILY, 9),
                bg=CARD_BG,
                fg=TEXT_PRIMARY,
                activebackground=CARD_BG,
                selectcolor=CARD_BG,
                command=self._on_mode_changed,
            ).pack(side="left", padx=(0, 12))

        contact_row = tk.Frame(card1, bg=CARD_BG)
        contact_row.pack(fill="x")
        tk.Label(
            contact_row,
            text="對象名稱：",
            font=(FONT_FAMILY, 10),
            fg=TEXT_PRIMARY,
            bg=CARD_BG,
        ).pack(side="left")

        self.contact_combo = ttk.Combobox(
            contact_row,
            textvariable=self.contact_var,
            values=self.config.recent_contacts,
            font=(FONT_FAMILY, 10),
        )
        self.contact_combo.pack(side="left", fill="x", expand=True, padx=(6, 0))

        self.mode_hint_lbl = tk.Label(
            card1,
            text="",
            font=(FONT_FAMILY, 8),
            fg=TEXT_SECONDARY,
            bg=CARD_BG,
        )
        self.mode_hint_lbl.pack(anchor="w", pady=(5, 0))

        # Card 2: Time Schedule & Continuous Redial
        card2 = self._make_card(container, "2. 預約時間與持續重撥")

        sched_tab = tk.Frame(card2, bg=CARD_BG)
        sched_tab.pack(fill="x", pady=(0, 8))
        tk.Radiobutton(
            sched_tab,
            text="倒數幾分鐘後",
            variable=self.schedule_type_var,
            value="delay",
            font=(FONT_FAMILY, 9, "bold"),
            bg=CARD_BG,
            fg=TEXT_PRIMARY,
            activebackground=CARD_BG,
            command=self._on_schedule_type_changed,
        ).pack(side="left", padx=(0, 16))
        tk.Radiobutton(
            sched_tab,
            text="指定時間 (24小時制)",
            variable=self.schedule_type_var,
            value="clock",
            font=(FONT_FAMILY, 9, "bold"),
            bg=CARD_BG,
            fg=TEXT_PRIMARY,
            activebackground=CARD_BG,
            command=self._on_schedule_type_changed,
        ).pack(side="left")

        sched_body = tk.Frame(card2, bg=CARD_BG)
        sched_body.pack(fill="x")

        # Delay frame
        self.delay_frame = tk.Frame(sched_body, bg=CARD_BG)
        self.delay_frame.pack(fill="x")

        delay_inputs = tk.Frame(self.delay_frame, bg=CARD_BG)
        delay_inputs.pack(fill="x")

        tk.Entry(
            delay_inputs,
            textvariable=self.delay_min_var,
            width=6,
            font=(FONT_FAMILY, 11, "bold"),
            justify="center",
            relief="solid",
            bd=1,
        ).pack(side="left")
        tk.Label(
            delay_inputs, text=" 分 ", font=(FONT_FAMILY, 10), bg=CARD_BG, fg=TEXT_PRIMARY
        ).pack(side="left")

        tk.Entry(
            delay_inputs,
            textvariable=self.delay_sec_var,
            width=5,
            font=(FONT_FAMILY, 11, "bold"),
            justify="center",
            relief="solid",
            bd=1,
        ).pack(side="left", padx=(6, 0))
        tk.Label(
            delay_inputs, text=" 秒後撥打", font=(FONT_FAMILY, 10), bg=CARD_BG, fg=TEXT_PRIMARY
        ).pack(side="left")

        quick_row = tk.Frame(self.delay_frame, bg=CARD_BG)
        quick_row.pack(fill="x", pady=(8, 0))
        tk.Label(
            quick_row, text="快速選擇：", font=(FONT_FAMILY, 8), bg=CARD_BG, fg=TEXT_SECONDARY
        ).pack(side="left")
        for mins in (1, 3, 5, 10, 15, 30, 60):
            tk.Button(
                quick_row,
                text=f"{mins}分",
                font=(FONT_FAMILY, 8),
                bg="#EEF2F6",
                fg=TEXT_PRIMARY,
                activebackground="#DCE3EC",
                relief="flat",
                cursor="hand2",
                padx=7,
                pady=2,
                command=lambda m=mins: self._set_quick_minutes(m),
            ).pack(side="left", padx=2)

        # Clock frame
        self.clock_frame = tk.Frame(sched_body, bg=CARD_BG)
        tk.Label(
            self.clock_frame, text="撥打時間：", font=(FONT_FAMILY, 10), bg=CARD_BG, fg=TEXT_PRIMARY
        ).pack(side="left")
        tk.Spinbox(
            self.clock_frame,
            from_=0,
            to=23,
            format="%02.0f",
            textvariable=self.clock_hour_var,
            width=4,
            font=(FONT_FAMILY, 11, "bold"),
            justify="center",
        ).pack(side="left")
        tk.Label(
            self.clock_frame, text=" : ", font=(FONT_FAMILY, 11, "bold"), bg=CARD_BG
        ).pack(side="left")
        tk.Spinbox(
            self.clock_frame,
            from_=0,
            to=59,
            format="%02.0f",
            textvariable=self.clock_min_var,
            width=4,
            font=(FONT_FAMILY, 11, "bold"),
            justify="center",
        ).pack(side="left")
        tk.Label(
            self.clock_frame,
            text="（若時間已過將自動排在明天）",
            font=(FONT_FAMILY, 8),
            fg=TEXT_SECONDARY,
            bg=CARD_BG,
        ).pack(side="left", padx=(8, 0))

        # --- Continuous Redial Controls ---
        tk.Frame(card2, bg=BORDER_COLOR, height=1).pack(fill="x", pady=(10, 8))

        tk.Checkbutton(
            card2,
            text="啟用持續重撥（未接聽自動掛斷後，過指定時間持續自動再撥）",
            variable=self.redial_enabled_var,
            font=(FONT_FAMILY, 9, "bold"),
            fg=TEXT_PRIMARY,
            bg=CARD_BG,
            activebackground=CARD_BG,
            command=self._on_redial_toggled,
        ).pack(anchor="w")

        redial_row = tk.Frame(card2, bg=CARD_BG)
        redial_row.pack(fill="x", pady=(4, 0), padx=(18, 0))

        tk.Label(
            redial_row, text="未接等待", font=(FONT_FAMILY, 9), bg=CARD_BG, fg=TEXT_SECONDARY
        ).pack(side="left")
        timeout_entry = tk.Entry(
            redial_row,
            textvariable=self.redial_timeout_var,
            width=4,
            font=(FONT_FAMILY, 9, "bold"),
            justify="center",
            relief="solid",
            bd=1,
        )
        timeout_entry.pack(side="left", padx=4)
        tk.Label(
            redial_row, text="秒｜掛斷後過", font=(FONT_FAMILY, 9), bg=CARD_BG, fg=TEXT_SECONDARY
        ).pack(side="left")
        interval_entry = tk.Entry(
            redial_row,
            textvariable=self.redial_interval_var,
            width=4,
            font=(FONT_FAMILY, 9, "bold"),
            justify="center",
            relief="solid",
            bd=1,
        )
        interval_entry.pack(side="left", padx=4)
        tk.Label(
            redial_row, text="分鐘再撥｜最多", font=(FONT_FAMILY, 9), bg=CARD_BG, fg=TEXT_SECONDARY
        ).pack(side="left")
        max_entry = tk.Entry(
            redial_row,
            textvariable=self.redial_max_var,
            width=4,
            font=(FONT_FAMILY, 9, "bold"),
            justify="center",
            relief="solid",
            bd=1,
        )
        max_entry.pack(side="left", padx=4)
        tk.Label(
            redial_row, text="次（0＝無限）", font=(FONT_FAMILY, 8), bg=CARD_BG, fg=TEXT_SECONDARY
        ).pack(side="left")

        hangup_cb = tk.Checkbutton(
            card2,
            text="超過等待秒數仍未掛斷時強制關閉通話視窗再重撥（不勾則視同對方已接聽並停止）",
            variable=self.auto_hangup_var,
            font=(FONT_FAMILY, 8),
            fg=TEXT_SECONDARY,
            bg=CARD_BG,
            activebackground=CARD_BG,
            command=self._save_redial_settings_silent,
        )
        hangup_cb.pack(anchor="w", padx=(18, 0), pady=(3, 0))
        self._redial_inputs = [timeout_entry, interval_entry, max_entry, hangup_cb]

        # Card 3: Countdown & Actions
        card3 = self._make_card(container, "3. 倒數計時與控制")

        self.countdown_lbl = tk.Label(
            card3,
            text="00:00:00",
            font=("Consolas", 26, "bold"),
            fg=TEXT_PRIMARY,
            bg=CARD_BG,
        )
        self.countdown_lbl.pack(pady=(2, 0))

        self.target_info_lbl = tk.Label(
            card3,
            text="尚未開始預約",
            font=(FONT_FAMILY, 9),
            fg=TEXT_SECONDARY,
            bg=CARD_BG,
        )
        self.target_info_lbl.pack(pady=(0, 10))

        btn_row = tk.Frame(card3, bg=CARD_BG)
        btn_row.pack(fill="x")

        self.start_btn = tk.Button(
            btn_row,
            text="開始預約撥號",
            font=(FONT_FAMILY, 11, "bold"),
            bg=LINE_GREEN,
            fg="white",
            activebackground=LINE_GREEN_HOVER,
            activeforeground="white",
            relief="flat",
            cursor="hand2",
            pady=9,
            command=self.start_schedule,
        )
        self.start_btn.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.cancel_btn = tk.Button(
            btn_row,
            text="取消預約",
            font=(FONT_FAMILY, 11, "bold"),
            bg="#F1F5F9",
            fg="#94A3B8",
            relief="flat",
            state="disabled",
            pady=9,
            width=11,
            command=self.cancel_schedule,
        )
        self.cancel_btn.pack(side="left", padx=(0, 6))

        self.test_btn = tk.Button(
            btn_row,
            text="預覽對位",
            font=(FONT_FAMILY, 10, "bold"),
            bg="#334155",
            fg="white",
            activebackground="#1E293B",
            activeforeground="white",
            relief="flat",
            cursor="hand2",
            pady=9,
            width=12,
            command=self.run_test_now,
        )
        self.test_btn.pack(side="left")

        opt_row = tk.Frame(card3, bg=CARD_BG)
        opt_row.pack(fill="x", pady=(8, 0))
        tk.Checkbutton(
            opt_row,
            text="測試按鈕改為「乾跑預覽」（打勾＝只移滑鼠不撥出；取消打勾＝立即真的撥打）",
            variable=self.dry_run_var,
            font=(FONT_FAMILY, 8),
            fg=TEXT_SECONDARY,
            bg=CARD_BG,
            activebackground=CARD_BG,
            command=self._on_dry_run_changed,
        ).pack(anchor="w")

        # Card 4: Calibration
        card4 = self._make_card(container, "4. LINE 按鈕校準（只需設定一次）")

        cal_row = tk.Frame(card4, bg=CARD_BG)
        cal_row.pack(fill="x")

        self.cal_badge_lbl = tk.Label(
            cal_row,
            text="",
            font=(FONT_FAMILY, 9, "bold"),
            bg=CARD_BG,
            justify="left",
        )
        self.cal_badge_lbl.pack(side="left", fill="x", expand=True)

        tk.Button(
            cal_row,
            text="校準 LINE 按鈕位置",
            font=(FONT_FAMILY, 9, "bold"),
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            cursor="hand2",
            padx=12,
            pady=6,
            command=self.open_calibration,
        ).pack(side="right")

        tk.Checkbutton(
            card4,
            text="點完電話圖示後，需要再點一次跳出的「語音通話」選單（一般 1 對 1 聊天請勾選）",
            variable=self.voice_confirm_var,
            font=(FONT_FAMILY, 8),
            fg=TEXT_SECONDARY,
            bg=CARD_BG,
            activebackground=CARD_BG,
            command=self._on_voice_confirm_changed,
        ).pack(anchor="w", pady=(6, 0))

        tk.Checkbutton(
            card4,
            text="點完「語音通話」後，自動確認最後的「開始通話」彈窗（未校準第 5 項時自動按 Enter）",
            variable=self.start_confirm_var,
            font=(FONT_FAMILY, 8),
            fg=TEXT_SECONDARY,
            bg=CARD_BG,
            activebackground=CARD_BG,
            command=self._on_start_confirm_changed,
        ).pack(anchor="w", pady=(2, 0))

        # Card 5: Log
        log_frame = tk.Frame(container, bg=BG_COLOR)
        log_frame.pack(fill="both", expand=True, pady=(6, 0))
        tk.Label(
            log_frame,
            text="執行紀錄",
            font=(FONT_FAMILY, 9, "bold"),
            fg=TEXT_SECONDARY,
            bg=BG_COLOR,
        ).pack(anchor="w", pady=(0, 3))

        self.log_text = tk.Text(
            log_frame,
            height=3,
            font=(FONT_FAMILY, 8),
            bg="#0F172A",
            fg="#E2E8F0",
            relief="flat",
            padx=8,
            pady=6,
            state="disabled",
            wrap="word",
        )
        self.log_text.pack(fill="both", expand=True)

    def _make_card(self, parent: tk.Widget, title: str) -> tk.Frame:
        outer = tk.Frame(
            parent,
            bg=CARD_BG,
            highlightbackground=BORDER_COLOR,
            highlightthickness=1,
            padx=12,
            pady=7,
        )
        outer.pack(fill="x", pady=(0, 6))
        tk.Label(
            outer,
            text=title,
            font=(FONT_FAMILY, 10, "bold"),
            fg=TEXT_PRIMARY,
            bg=CARD_BG,
        ).pack(anchor="w", pady=(0, 4))
        return outer

    def append_log(self, message: str) -> None:
        now = datetime.datetime.now().strftime("%H:%M:%S")
        line = f"[{now}] {message}\n"

        def _write() -> None:
            self.log_text.configure(state="normal")
            self.log_text.insert("end", line)
            self.log_text.see("end")
            self.log_text.configure(state="disabled")

        self.root.after(0, _write)

    def _poll_line_status(self) -> None:
        win = w32.find_line_main_window()
        if win:
            self.line_badge.configure(text="● 已偵測到 LINE", bg="#049E44")
        else:
            self.line_badge.configure(text="○ 未開啟 LINE", bg="#B45309")
        self.root.after(2000, self._poll_line_status)

    def _on_mode_changed(self) -> None:
        mode = self.mode_var.get()
        self.config.mode = mode
        self.config.save()

        if mode == la.MODE_CURRENT_CHAT:
            self.contact_combo.configure(state="disabled")
            self.mode_hint_lbl.configure(
                text="說明：直接對 LINE 主視窗「目前打開的聊天室」撥號（最穩，不怕搜錯同名好友）。"
            )
        elif mode == la.MODE_POPUP_CHAT:
            self.contact_combo.configure(state="normal")
            self.mode_hint_lbl.configure(
                text="說明：請先在 LINE 雙擊好友打開獨立聊天視窗，時間到時會自動切換該視窗並撥號。"
            )
        else:
            self.contact_combo.configure(state="normal")
            self.mode_hint_lbl.configure(
                text="說明：時間到時自動在 LINE 搜尋框輸入對象名稱、點第一筆結果並撥出語音通話。"
            )
        self.refresh_calibration_badge()

    def _on_schedule_type_changed(self) -> None:
        if self.schedule_type_var.get() == "delay":
            self.clock_frame.pack_forget()
            self.delay_frame.pack(fill="x")
        else:
            self.delay_frame.pack_forget()
            self.clock_frame.pack(fill="x", pady=(4, 4))

    def _on_voice_confirm_changed(self) -> None:
        self.config.need_voice_confirm = self.voice_confirm_var.get()
        self.config.save()
        self.refresh_calibration_badge()

    def _on_start_confirm_changed(self) -> None:
        self.config.need_start_confirm = self.start_confirm_var.get()
        self.config.save()

    def _on_dry_run_changed(self) -> None:
        if self.dry_run_var.get():
            self.test_btn.configure(text="預覽對位", bg="#334155")
        else:
            self.test_btn.configure(text="立即撥號", bg="#0284C7")

    def _on_redial_toggled(self) -> None:
        enabled = self.redial_enabled_var.get()
        state = "normal" if enabled else "disabled"
        for w in self._redial_inputs:
            w.configure(state=state)
        self._save_redial_settings_silent()

    def _save_redial_settings_silent(self) -> None:
        self.config.redial_enabled = self.redial_enabled_var.get()
        self.config.auto_hangup_on_timeout = self.auto_hangup_var.get()
        try:
            self.config.redial_interval_min = max(0.05, float(self.redial_interval_var.get().strip() or "1"))
        except ValueError:
            pass
        try:
            self.config.redial_ring_timeout_sec = max(10, int(float(self.redial_timeout_var.get().strip() or "60")))
        except ValueError:
            pass
        try:
            self.config.redial_max_count = max(0, int(self.redial_max_var.get().strip() or "0"))
        except ValueError:
            pass
        self.config.save()

    def _validate_redial_settings(self) -> bool:
        if not self.redial_enabled_var.get():
            self._save_redial_settings_silent()
            return True
        try:
            timeout_sec = int(float(self.redial_timeout_var.get().strip()))
            interval_min = float(self.redial_interval_var.get().strip())
            max_cnt = int(self.redial_max_var.get().strip())
            if timeout_sec < 10 or interval_min <= 0 or max_cnt < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "重撥參數錯誤",
                "請輸入正確的持續重撥數字：\n・未接等待至少 10 秒\n・重撥間隔需大於 0 分鐘\n・最多次數請填 0（無限）或正整數",
            )
            return False
        self.config.redial_enabled = True
        self.config.redial_ring_timeout_sec = timeout_sec
        self.config.redial_interval_min = interval_min
        self.config.redial_max_count = max_cnt
        self.config.auto_hangup_on_timeout = self.auto_hangup_var.get()
        self.config.save()
        return True

    def _set_quick_minutes(self, minutes: int) -> None:
        self.schedule_type_var.set("delay")
        self._on_schedule_type_changed()
        self.delay_min_var.set(str(minutes))
        self.delay_sec_var.set("0")

    def refresh_calibration_badge(self) -> None:
        missing = self.config.missing_calibration_keys(self.mode_var.get())
        if not missing:
            self.cal_badge_lbl.configure(
                text="✓ 目前模式所需按鈕皆已校準完成", fg=LINE_GREEN
            )
        else:
            names = "、".join(la.POINT_LABELS.get(k, k) for k in missing)
            self.cal_badge_lbl.configure(
                text=f"⚠ 尚未校準：{names}", fg=WARN_AMBER
            )

    def open_calibration(self) -> None:
        CalibrationDialog(self)

    def _validate_before_run(self) -> bool:
        mode = self.mode_var.get()
        contact = self.contact_var.get().strip()

        if mode in (la.MODE_SEARCH, la.MODE_POPUP_CHAT) and not contact:
            messagebox.showwarning("缺少對象名稱", "請先輸入要撥打的 LINE 聯絡人名稱。")
            return False

        missing = self.config.missing_calibration_keys(mode)
        if missing:
            names = "、".join(la.POINT_LABELS.get(k, k) for k in missing)
            go = messagebox.askyesno(
                "請先校準按鈕位置",
                f"目前模式尚未校準：{names}\n\n要現在開啟「校準精靈」嗎？（只需約 10 秒）",
            )
            if go:
                self.open_calibration()
            return False

        if contact:
            self.config.add_recent_contact(contact)
            self.config.save()
            self.contact_combo.configure(values=self.config.recent_contacts)
        return True

    def _compute_target_time(self) -> Optional[datetime.datetime]:
        now = datetime.datetime.now()
        if self.schedule_type_var.get() == "delay":
            try:
                mins = float(self.delay_min_var.get().strip() or "0")
                secs = float(self.delay_sec_var.get().strip() or "0")
            except ValueError:
                messagebox.showerror("時間格式錯誤", "請輸入正確的數字（分鐘／秒數）。")
                return None
            total_sec = mins * 60 + secs
            if total_sec < 1:
                messagebox.showwarning("時間太短", "預約時間至少需要 1 秒以上。")
                return None
            return now + datetime.timedelta(seconds=total_sec)
        else:
            try:
                hour = int(self.clock_hour_var.get().strip())
                minute = int(self.clock_min_var.get().strip())
                if not (0 <= hour <= 23 and 0 <= minute <= 59):
                    raise ValueError
            except ValueError:
                messagebox.showerror("時間格式錯誤", "請輸入有效的 24 小時制時間（00:00 ~ 23:59）。")
                return None
            target = now.replace(hour=hour, minute=minute, second=0, microsecond=0)
            if target <= now:
                target += datetime.timedelta(days=1)
            return target

    def start_schedule(self) -> None:
        if self._is_scheduled or self._is_dialing:
            return
        if not self._validate_before_run():
            return
        if not self._validate_redial_settings():
            return

        target = self._compute_target_time()
        if not target:
            return

        self._attempt_num = 1
        self._target_time = target
        self._is_scheduled = True
        self._pre_alert_fired = False
        self._cancel_event.clear()

        self._set_running_ui(True)

        contact_label = (
            "目前開啟的聊天室"
            if self.mode_var.get() == la.MODE_CURRENT_CHAT
            else self.contact_var.get().strip()
        )
        time_str = target.strftime("%Y-%m-%d %H:%M:%S")
        redial_note = ""
        if self.config.redial_enabled:
            max_txt = "無限次" if self.config.redial_max_count == 0 else f"最多 {self.config.redial_max_count} 次"
            redial_note = f"（未接每 {self.config.redial_interval_min:g} 分重撥，{max_txt}）"
        self.target_info_lbl.configure(
            text=f"預計於 {target.strftime('%H:%M:%S')} 撥打給「{contact_label}」{redial_note}",
            fg=LINE_GREEN,
        )
        self.append_log(f"已啟動預約：將於 {time_str} 自動撥打給「{contact_label}」{redial_note}。")
        self._tick_countdown()

    def _tick_countdown(self) -> None:
        if not self._is_scheduled or not self._target_time:
            return

        remaining = (self._target_time - datetime.datetime.now()).total_seconds()
        if remaining <= 0:
            self._is_scheduled = False
            self.countdown_lbl.configure(text="00:00:00", fg=LINE_GREEN)
            attempt_txt = f"第 {self._attempt_num} 次" if self.config.redial_enabled else ""
            self.target_info_lbl.configure(
                text=f"時間到！正在執行 LINE {attempt_txt}自動撥號...", fg=LINE_GREEN
            )
            self.root.attributes("-topmost", False)
            self._launch_dial_thread(dry_run=False)
            return

        rem_int = int(remaining + 0.999)
        hrs, rem = divmod(rem_int, 3600)
        mins, secs = divmod(rem, 60)
        self.countdown_lbl.configure(text=f"{hrs:02d}:{mins:02d}:{secs:02d}")

        # 10-second gentle reminder & cancel window
        if remaining <= 10.0:
            self.countdown_lbl.configure(fg=DANGER_RED)
            if not self._pre_alert_fired:
                self._pre_alert_fired = True
                w32.beep_alert()
                self.append_log("倒數最後 10 秒！請勿移動滑鼠，或按「取消預約」中止。")
                try:
                    self.root.deiconify()
                    self.root.attributes("-topmost", True)
                    self.root.lift()
                except Exception:
                    pass
        else:
            self.countdown_lbl.configure(fg=TEXT_PRIMARY)

        self._countdown_job = self.root.after(200, self._tick_countdown)

    def run_test_now(self) -> None:
        if self._is_scheduled or self._is_dialing:
            return
        if not self._validate_before_run():
            return
        if not self._validate_redial_settings():
            return

        dry_run = self.dry_run_var.get()
        if not dry_run:
            extra = (
                f"\n（且已勾選持續重撥：未接掛斷後每 {self.config.redial_interval_min:g} 分鐘自動再撥）"
                if self.config.redial_enabled
                else ""
            )
            ok = messagebox.askyesno(
                "確認實際撥號",
                f"您已取消勾選「乾跑預覽」，按下確定後將立刻透過 LINE 撥出電話！{extra}\n確定要繼續嗎？",
            )
            if not ok:
                return

        self._attempt_num = 1
        self._cancel_event.clear()
        self._set_running_ui(True)
        self.target_info_lbl.configure(
            text="正在執行「乾跑預覽」..." if dry_run else "正在執行立即撥號...",
            fg="#2563EB",
        )
        self.append_log("開始立即測試（乾跑預覽）..." if dry_run else "開始立即實際撥號...")
        self._launch_dial_thread(dry_run=dry_run)

    def _launch_dial_thread(self, dry_run: bool) -> None:
        self._is_dialing = True
        mode = self.mode_var.get()
        contact = self.contact_var.get().strip()
        attempt_num = self._attempt_num
        redial_enabled = (not dry_run) and self.config.redial_enabled

        def worker() -> None:
            before_hwnds = w32.get_line_window_hwnds() if redial_enabled else set()
            ok, msg = la.execute_line_call(
                config=self.config,
                contact_name=contact,
                mode=mode,
                dry_run=dry_run,
                log=self.append_log,
                cancel_event=self._cancel_event,
            )
            if not ok or not redial_enabled or self._cancel_event.is_set():
                self.root.after(0, lambda: self._on_dial_finished(ok, msg, dry_run))
                return

            # Continuous redial: monitor ringing / hang-up
            self.append_log(f"第 {attempt_num} 次撥號已送出，開始監控通話狀態...")

            def on_tick(rem_sec: int, status_text: str) -> None:
                m, s = divmod(max(0, rem_sec), 60)
                self.root.after(
                    0,
                    lambda: (
                        self.countdown_lbl.configure(text=f"00:{m:02d}:{s:02d}", fg="#2563EB"),
                        self.target_info_lbl.configure(
                            text=f"第 {attempt_num} 次撥號｜{status_text}", fg="#2563EB"
                        ),
                    ),
                )

            outcome = la.monitor_line_call_window(
                before_hwnds=before_hwnds,
                ring_timeout_sec=self.config.redial_ring_timeout_sec,
                auto_hangup=self.config.auto_hangup_on_timeout,
                cancel_event=self._cancel_event,
                log=self.append_log,
                on_tick=on_tick,
            )
            self.root.after(0, lambda: self._handle_redial_outcome(outcome, attempt_num))

        threading.Thread(target=worker, daemon=True).start()

    def _handle_redial_outcome(self, outcome: str, finished_attempt: int) -> None:
        self._is_dialing = False
        if outcome == "canceled" or self._cancel_event.is_set():
            return

        if outcome == "answered_active":
            self._on_dial_finished(True, f"第 {finished_attempt} 次通話已接聽，自動停止後續重撥！", False)
            return

        max_cnt = self.config.redial_max_count
        if max_cnt > 0 and finished_attempt >= max_cnt:
            self._on_dial_finished(True, f"已完成全部 {max_cnt} 次撥號嘗試，停止重撥。", False)
            return

        # Schedule next redial after cooldown interval
        self._attempt_num = finished_attempt + 1
        cooldown_sec = max(5.0, self.config.redial_interval_min * 60.0)
        next_target = datetime.datetime.now() + datetime.timedelta(seconds=cooldown_sec)
        self._target_time = next_target
        self._is_scheduled = True
        self._pre_alert_fired = False

        max_label = f"/{max_cnt}" if max_cnt > 0 else "（無限）"
        reason_map = {
            "ended_unanswered": "未接已掛斷",
            "ended_timeout_hangup": "逾時已自動掛斷",
            "no_call_window": "等待逾時",
        }
        reason = reason_map.get(outcome, "通話結束")
        info = (
            f"第 {finished_attempt} 次{reason}，將於 {next_target.strftime('%H:%M:%S')} "
            f"進行第 {self._attempt_num}{max_label} 次重撥"
        )
        self.target_info_lbl.configure(text=info, fg=WARN_AMBER)
        self.append_log(f"{info}（可隨時按「停止重撥」取消）。")
        self._tick_countdown()

    def _on_dial_finished(self, ok: bool, msg: str, dry_run: bool) -> None:
        self._is_dialing = False
        self._is_scheduled = False
        self._target_time = None
        self.root.attributes("-topmost", False)
        self._set_running_ui(False)

        self.append_log(msg)
        if ok:
            self.countdown_lbl.configure(text="00:00:00", fg=LINE_GREEN)
            self.target_info_lbl.configure(text=msg, fg=LINE_GREEN)
            if dry_run:
                self.root.lift()
                messagebox.showinfo("乾跑預覽完成", msg)
        else:
            self.countdown_lbl.configure(fg=DANGER_RED)
            self.target_info_lbl.configure(text=msg, fg=DANGER_RED)
            self.root.lift()
            messagebox.showwarning("執行未完成", msg)

    def cancel_schedule(self) -> None:
        if self._countdown_job:
            self.root.after_cancel(self._countdown_job)
            self._countdown_job = None
        self._cancel_event.set()
        self._is_scheduled = False
        self._target_time = None
        self.root.attributes("-topmost", False)
        self._set_running_ui(False)
        self.countdown_lbl.configure(text="00:00:00", fg=TEXT_SECONDARY)
        self.target_info_lbl.configure(text="已取消預約", fg=TEXT_SECONDARY)
        self.append_log("使用者已取消預約／撥號。")

    def _set_running_ui(self, running: bool) -> None:
        if running:
            self.start_btn.configure(state="disabled", bg="#94A3B8", cursor="arrow")
            self.test_btn.configure(state="disabled", bg="#94A3B8", cursor="arrow")
            cancel_txt = "停止重撥" if self.config.redial_enabled else "取消預約"
            self.cancel_btn.configure(
                text=cancel_txt,
                state="normal",
                bg=DANGER_RED,
                fg="white",
                activebackground=DANGER_RED_HOVER,
                activeforeground="white",
                cursor="hand2",
            )
        else:
            self.start_btn.configure(state="normal", bg=LINE_GREEN, cursor="hand2")
            self.test_btn.configure(state="normal", cursor="hand2")
            self._on_dry_run_changed()
            self.cancel_btn.configure(
                text="取消預約",
                state="disabled",
                bg="#F1F5F9",
                fg="#94A3B8",
                cursor="arrow",
            )

    def _on_app_close(self) -> None:
        if self._is_scheduled:
            if not messagebox.askyesno("確定離開？", "目前仍有預約撥號倒數中，關閉視窗將取消預約。確定要離開嗎？"):
                return
        self._cancel_event.set()
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    LineAutoCallerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
