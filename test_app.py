"""Automated verification tests for LINE Scheduled Caller."""

import ctypes
import os
import tempfile
import tkinter as tk
import unittest

import app as gui
import line_automator as la
import win32_helper as w32


class TestLineAutoCaller(unittest.TestCase):
    def test_win32_input_struct_size(self) -> None:
        expected = 40 if ctypes.sizeof(ctypes.c_void_p) == 8 else 28
        self.assertEqual(ctypes.sizeof(w32.INPUT), expected)

    def test_cursor_and_line_discovery(self) -> None:
        x, y = w32.get_cursor_pos()
        self.assertIsInstance(x, int)
        self.assertIsInstance(y, int)
        launcher = w32.get_line_launcher_path()
        self.assertTrue(launcher is None or os.path.isfile(launcher))
        wins = w32.enum_line_windows()
        self.assertIsInstance(wins, list)

    def test_relative_point_survives_move_and_resize(self) -> None:
        orig_rect = (100, 100, 1100, 800)  # 1000x700
        # Call button is 120px from right edge, 45px from top
        call_rel = la.compute_relative_point("call_button", (980, 145), orig_rect)
        self.assertEqual(call_rel.anchor, "top_right")
        self.assertEqual((call_rel.dx, call_rel.dy), (120, 45))

        # Voice call button is 10px left and 42px below call button
        confirm_rel = la.compute_relative_point(
            "voice_call_confirm", (970, 187), orig_rect, call_screen_xy=(980, 145)
        )
        self.assertEqual(confirm_rel.anchor, "rel_call")
        self.assertEqual((confirm_rel.dx, confirm_rel.dy), (-10, 42))

        # Move AND resize window to (300, 50, 1600, 900) -> 1300x850
        new_rect = (300, 50, 1600, 900)
        new_call_xy = la.resolve_screen_point(call_rel, new_rect)
        self.assertEqual(new_call_xy, (1480, 95))

        new_confirm_xy = la.resolve_screen_point(
            confirm_rel, new_rect, call_screen_xy=new_call_xy
        )
        self.assertEqual(new_confirm_xy, (1470, 137))

    def test_config_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "config.json")
            cfg = la.AppConfig()
            cfg.add_recent_contact("測試好友")
            cfg.redial_enabled = True
            cfg.redial_interval_min = 1.0
            cfg.redial_ring_timeout_sec = 60
            cfg.redial_max_count = 3
            cfg.auto_hangup_on_timeout = True
            cfg.set_point("call_button", la.RelativePoint(120, 45, "top_right"))
            cfg.save(path)

            loaded = la.AppConfig.load(path)
            self.assertEqual(loaded.last_contact, "測試好友")
            self.assertEqual(loaded.recent_contacts, ["測試好友"])
            self.assertTrue(loaded.redial_enabled)
            self.assertEqual(loaded.redial_interval_min, 1.0)
            self.assertEqual(loaded.redial_ring_timeout_sec, 60)
            self.assertEqual(loaded.redial_max_count, 3)
            self.assertTrue(loaded.auto_hangup_on_timeout)
            pt = loaded.get_point("call_button")
            self.assertIsNotNone(pt)
            assert pt is not None
            self.assertEqual((pt.dx, pt.dy, pt.anchor), (120, 45, "top_right"))
            self.assertEqual(
                loaded.missing_calibration_keys(la.MODE_CURRENT_CHAT),
                ["voice_call_confirm"],
            )

    def test_gui_and_calibration_dialog_smoke(self) -> None:
        root = tk.Tk()
        root.withdraw()
        try:
            application = gui.LineAutoCallerApp(root)
            root.update_idletasks()

            dlg = gui.CalibrationDialog(application)
            dlg.withdraw()
            dlg.update_idletasks()
            dlg._on_close()
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main(verbosity=2)
