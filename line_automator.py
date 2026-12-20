"""LINE Desktop automation workflow and relative-coordinate calibration manager."""

from __future__ import annotations

import json
import os
import sys
import threading
import time
from dataclasses import asdict, dataclass, field
from typing import Callable, Dict, List, Optional, Tuple

import win32_helper as w32

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, "config.json")

MODE_SEARCH = "search"
MODE_CURRENT_CHAT = "current_chat"
MODE_POPUP_CHAT = "popup_chat"


@dataclass
class RelativePoint:
    dx: int
    dy: int
    anchor: str  # "top_left", "top_right", "rel_call"


@dataclass
class AppConfig:
    mode: str = MODE_SEARCH
    last_contact: str = ""
    recent_contacts: List[str] = field(default_factory=list)
    need_voice_confirm: bool = True
    need_start_confirm: bool = True
    redial_enabled: bool = False
    redial_interval_min: float = 1.0
    redial_ring_timeout_sec: int = 60
    redial_max_count: int = 0  # 0 = unlimited until stopped/answered
    auto_hangup_on_timeout: bool = False
    step_delay_sec: float = 0.8
    search_wait_sec: float = 1.2
    points: Dict[str, Dict[str, object]] = field(default_factory=dict)

    def get_point(self, key: str) -> Optional[RelativePoint]:
        raw = self.points.get(key)
        if not isinstance(raw, dict):
            return None
        try:
            return RelativePoint(
                dx=int(raw["dx"]),
                dy=int(raw["dy"]),
                anchor=str(raw["anchor"]),
            )
        except (KeyError, TypeError, ValueError):
            return None

    def set_point(self, key: str, pt: RelativePoint) -> None:
        self.points[key] = asdict(pt)

    def add_recent_contact(self, name: str) -> None:
        clean = name.strip()
        if not clean:
            return
        self.last_contact = clean
        updated = [clean] + [c for c in self.recent_contacts if c != clean]
        self.recent_contacts = updated[:15]

    def missing_calibration_keys(self, mode: Optional[str] = None) -> List[str]:
        m = mode or self.mode
        required: List[str] = []
        if m == MODE_SEARCH:
            required.extend(["search_box", "first_result"])
        required.append("call_button")
        if self.need_voice_confirm:
            required.append("voice_call_confirm")
        return [k for k in required if self.get_point(k) is None]

    def save(self, path: str = CONFIG_PATH) -> None:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(asdict(self), f, ensure_ascii=False, indent=2)

    @classmethod
    def load(cls, path: str = CONFIG_PATH) -> "AppConfig":
        if not os.path.isfile(path):
            return cls()
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            cfg = cls()
            cfg.mode = data.get("mode", MODE_SEARCH)
            cfg.last_contact = data.get("last_contact", "")
            cfg.recent_contacts = list(data.get("recent_contacts", []))
            cfg.need_voice_confirm = bool(data.get("need_voice_confirm", True))
            cfg.need_start_confirm = bool(data.get("need_start_confirm", True))
            cfg.redial_enabled = bool(data.get("redial_enabled", False))
            cfg.redial_interval_min = float(data.get("redial_interval_min", 1.0))
            cfg.redial_ring_timeout_sec = int(data.get("redial_ring_timeout_sec", 60))
            cfg.redial_max_count = int(data.get("redial_max_count", 0))
            cfg.auto_hangup_on_timeout = bool(data.get("auto_hangup_on_timeout", False))
            cfg.step_delay_sec = float(data.get("step_delay_sec", 0.8))
            cfg.search_wait_sec = float(data.get("search_wait_sec", 1.2))
            points = data.get("points", {})
            if isinstance(points, dict):
                cfg.points = points
            return cfg
        except Exception:
            return cls()


POINT_LABELS: Dict[str, str] = {
    "search_box": "搜尋框",
    "first_result": "第一筆搜尋結果",
    "call_button": "聊天室電話圖示",
    "voice_call_confirm": "「語音通話」選單按鈕",
    "start_call_confirm": "最後「開始通話／通話」確認按鈕",
}


def compute_relative_point(
    key: str,
    screen_xy: Tuple[int, int],
    win_rect: Tuple[int, int, int, int],
    call_screen_xy: Optional[Tuple[int, int]] = None,
) -> RelativePoint:
    """Convert absolute screen coordinate into a window-relative offset."""
    x, y = screen_xy
    left, top, right, bottom = win_rect

    if key in ("search_box", "first_result"):
        return RelativePoint(dx=x - left, dy=y - top, anchor="top_left")
    if key == "call_button":
        return RelativePoint(dx=right - x, dy=y - top, anchor="top_right")
    if key == "voice_call_confirm":
        if call_screen_xy is not None:
            return RelativePoint(
                dx=x - call_screen_xy[0],
                dy=y - call_screen_xy[1],
                anchor="rel_call",
            )
        return RelativePoint(dx=right - x, dy=y - top, anchor="top_right")
    if key == "start_call_confirm":
        cx = (left + right) // 2
        cy = (top + bottom) // 2
        return RelativePoint(dx=x - cx, dy=y - cy, anchor="center")
    return RelativePoint(dx=x - left, dy=y - top, anchor="top_left")


def resolve_screen_point(
    pt: RelativePoint,
    win_rect: Tuple[int, int, int, int],
    call_screen_xy: Optional[Tuple[int, int]] = None,
) -> Tuple[int, int]:
    """Convert a stored RelativePoint back to current physical screen coordinates."""
    left, top, right, bottom = win_rect
    if pt.anchor == "top_left":
        return (left + pt.dx, top + pt.dy)
    if pt.anchor == "top_right":
        return (right - pt.dx, top + pt.dy)
    if pt.anchor == "rel_call" and call_screen_xy is not None:
        return (call_screen_xy[0] + pt.dx, call_screen_xy[1] + pt.dy)
    if pt.anchor == "center":
        cx = (left + right) // 2
        cy = (top + bottom) // 2
        return (cx + pt.dx, cy + pt.dy)
    return (left + pt.dx, top + pt.dy)


def _sleep_cancelable(seconds: float, cancel_event: threading.Event) -> bool:
    """Sleep in small chunks; return True if canceled."""
    end = time.time() + seconds
    while time.time() < end:
        if cancel_event.is_set():
            return True
        time.sleep(min(0.05, max(0.0, end - time.time())))
    return cancel_event.is_set()


def execute_line_call(
    config: AppConfig,
    contact_name: str,
    mode: str,
    dry_run: bool,
    log: Callable[[str], None],
    cancel_event: threading.Event,
) -> Tuple[bool, str]:
    """Run the automated LINE dialing sequence.

    Returns (success, message).
    """
    missing = config.missing_calibration_keys(mode)
    if missing:
        names = "、".join(POINT_LABELS.get(k, k) for k in missing)
        return False, f"尚未校準必要按鈕：{names}。請先點擊「校準按鈕位置」。"

    if mode in (MODE_SEARCH, MODE_POPUP_CHAT) and not contact_name.strip():
        return False, "請先輸入聯絡人名稱。"

    if mode == MODE_SEARCH:
        s_pt = config.get_point("search_box")
        r_pt = config.get_point("first_result")
        if s_pt and r_pt and r_pt.dy <= s_pt.dy + 15:
            return (
                False,
                "「1. 搜尋框」與「2. 第一筆搜尋結果」座標異常（第一筆結果應該在搜尋框下方）。\n"
                "為避免誤撥給上一個聊天對象，請先重新校準 1 和 2！",
            )

    if cancel_event.is_set():
        return False, "已取消執行。"

    # 1. Locate & focus target LINE window
    if mode == MODE_POPUP_CHAT:
        log(f"正在尋找「{contact_name}」的獨立聊天視窗...")
        target_win = w32.find_line_chat_window(contact_name)
        if not target_win:
            return False, f"找不到標題包含「{contact_name}」的 LINE 獨立聊天視窗，請先雙擊該好友開啟獨立視窗，或改用「自動搜尋聯絡人」模式。"
    else:
        log("正在喚醒並切換至 LINE 電腦版主視窗...")
        target_win = w32.launch_or_show_line(timeout_sec=8.0)
        if not target_win:
            return False, "找不到 LINE 電腦版視窗，請確認已登入並開啟 LINE 電腦版。"

    w32.focus_window(target_win.hwnd)
    if _sleep_cancelable(0.45, cancel_event):
        return False, "已取消執行。"

    # Refresh window rect after restore/focus
    rect = w32.get_window_rect(target_win.hwnd)
    if not rect:
        return False, "無法取得 LINE 視窗位置。"

    step_delay = max(0.25, config.step_delay_sec)
    search_wait = max(0.5, config.search_wait_sec)

    # 2. If search mode, search for the contact and open first result
    if mode == MODE_SEARCH:
        search_pt = config.get_point("search_box")
        result_pt = config.get_point("first_result")
        assert search_pt is not None and result_pt is not None

        sx, sy = resolve_screen_point(search_pt, rect)
        log(f"點擊 LINE 搜尋框 ({sx}, {sy})...")
        if dry_run:
            w32.smooth_move_cursor(sx, sy, duration=0.35)
        else:
            w32.click_at(sx, sy)
        if _sleep_cancelable(0.35, cancel_event):
            return False, "已取消執行。"

        if dry_run:
            log(f"[乾跑預覽] 將貼上聯絡人「{contact_name}」")
        else:
            log(f"輸入聯絡人「{contact_name}」...")
            if not w32.paste_text(contact_name):
                return False, "無法透過剪貼簿輸入聯絡人名稱。"
        if _sleep_cancelable(search_wait, cancel_event):
            return False, "已取消執行。"

        rx, ry = resolve_screen_point(result_pt, rect)
        log(f"點擊第一筆搜尋結果 ({rx}, {ry})...")
        if dry_run:
            w32.smooth_move_cursor(rx, ry, duration=0.35)
        else:
            w32.click_at(rx, ry)
        if _sleep_cancelable(step_delay, cancel_event):
            return False, "已取消執行。"

    # Refresh rect before clicking call button
    rect = w32.get_window_rect(target_win.hwnd) or rect

    # 3. Click Call icon
    call_pt = config.get_point("call_button")
    assert call_pt is not None
    cx, cy = resolve_screen_point(call_pt, rect)
    log(f"移動至電話圖示 ({cx}, {cy})...")
    if dry_run:
        w32.smooth_move_cursor(cx, cy, duration=0.35)
        if _sleep_cancelable(0.7, cancel_event):
            return False, "已取消執行。"
    else:
        w32.click_at(cx, cy)
        if _sleep_cancelable(step_delay, cancel_event):
            return False, "已取消執行。"

    # 4. Optional second click: Voice call dropdown option
    if config.need_voice_confirm:
        confirm_pt = config.get_point("voice_call_confirm")
        assert confirm_pt is not None
        vx, vy = resolve_screen_point(confirm_pt, rect, call_screen_xy=(cx, cy))
        if dry_run:
            log(f"[乾跑預覽] 移動至「語音通話」選單按鈕 ({vx}, {vy})，不實際撥出。")
            w32.smooth_move_cursor(vx, vy, duration=0.35)
            return True, "乾跑預覽完成！請確認滑鼠停留位置是否對準 LINE 按鈕。"
        else:
            log(f"點擊「語音通話」選單按鈕 ({vx}, {vy})...")
            w32.click_at(vx, vy)
            if _sleep_cancelable(max(step_delay, 0.9), cancel_event):
                return False, "已取消執行。"

    # 5. Optional third click / Enter: Final "開始通話 / 通話" confirmation dialog
    if not dry_run and config.need_start_confirm:
        start_pt = config.get_point("start_call_confirm")
        if start_pt is not None:
            # Prefer a newly popped-up foreground LINE confirmation window if present
            fg_hwnd = w32.user32.GetForegroundWindow()
            fg_rect = w32.get_window_rect(fg_hwnd) if fg_hwnd else None
            use_rect = rect
            if fg_hwnd and fg_hwnd != target_win.hwnd and fg_rect:
                fg_w = fg_rect[2] - fg_rect[0]
                fg_h = fg_rect[3] - fg_rect[1]
                if fg_w >= 180 and fg_h >= 120:
                    use_rect = fg_rect
            fx, fy = resolve_screen_point(start_pt, use_rect)
            log(f"點擊最後「開始通話」確認按鈕 ({fx}, {fy})...")
            w32.click_at(fx, fy)
        else:
            log("自動送出 Enter 鍵確認開始通話...")
            w32.send_key_tap(w32.VK_RETURN)
        return True, f"已完成自動撥號流程（對象：{contact_name or '目前聊天室'}）！"

    if dry_run:
        return True, "乾跑預覽完成！請確認滑鼠停留位置是否對準電話圖示。"
    return True, f"已點擊通話按鈕（對象：{contact_name or '目前聊天室'}）！"


def monitor_line_call_window(
    before_hwnds: set[int],
    ring_timeout_sec: int,
    auto_hangup: bool,
    cancel_event: threading.Event,
    log: Callable[[str], None],
    on_tick: Optional[Callable[[int, str], None]] = None,
) -> str:
    """Monitor LINE's newly opened call window after dialing.

    Returns one of:
      - "canceled": user canceled
      - "ended_unanswered": call window closed (unanswered auto-hangup or rejected)
      - "ended_timeout_hangup": reached timeout and closed call window automatically
      - "answered_active": call window stayed open past timeout+grace (likely answered)
      - "no_call_window": no separate call window detected; waited ring_timeout_sec
    """
    ring_timeout_sec = max(10, int(ring_timeout_sec))

    # 1. Wait up to 5 seconds for a new LINE call window to appear
    call_hwnd: Optional[int] = None
    detect_deadline = time.time() + 5.0
    while time.time() < detect_deadline:
        if cancel_event.is_set():
            return "canceled"
        new_hwnds = w32.get_line_window_hwnds() - before_hwnds
        if new_hwnds:
            call_hwnd = next(iter(new_hwnds))
            log(f"已偵測到 LINE 通話視窗，開始監控響鈴狀態（最多 {ring_timeout_sec} 秒）...")
            break
        time.sleep(0.25)

    start_ts = time.time()

    # 2. If no separate call window was detected, wait ring_timeout_sec before cooldown
    if call_hwnd is None:
        log(f"未偵測到獨立通話視窗，將等待 {ring_timeout_sec} 秒後進入重撥冷卻...")
        while True:
            if cancel_event.is_set():
                return "canceled"
            elapsed = int(time.time() - start_ts)
            rem = max(0, ring_timeout_sec - elapsed)
            if on_tick:
                on_tick(rem, f"等待通話結束 ({rem} 秒後進入重撥冷卻)")
            if elapsed >= ring_timeout_sec:
                return "no_call_window"
            time.sleep(0.25)

    # 3. Monitor the detected LINE call window
    # Give LINE an extra 15s grace buffer when auto_hangup is False so LINE's ~60s timeout can finish
    max_wait = ring_timeout_sec if auto_hangup else ring_timeout_sec + 15
    while True:
        if cancel_event.is_set():
            return "canceled"

        elapsed = int(time.time() - start_ts)
        if not w32.is_window_open(call_hwnd):
            log(f"偵測到 LINE 通話視窗已關閉（經過 {elapsed} 秒，未接掛斷或已結束）。")
            return "ended_unanswered"

        rem = max(0, max_wait - elapsed)
        if on_tick:
            mode_txt = "逾時將自動掛斷" if auto_hangup else "等待未接自動掛斷"
            on_tick(rem, f"通話響鈴監控中（已過 {elapsed} 秒｜{mode_txt}）")

        if elapsed >= max_wait:
            if auto_hangup:
                log(f"已達 {ring_timeout_sec} 秒仍未掛斷，正在自動關閉 LINE 通話視窗...")
                w32.close_window(call_hwnd)
                _sleep_cancelable(1.2, cancel_event)
                return "ended_timeout_hangup"
            log(f"通話視窗持續超過 {max_wait} 秒（判定對方已接聽），自動停止後續重撥。")
            return "answered_active"

        time.sleep(0.3)

