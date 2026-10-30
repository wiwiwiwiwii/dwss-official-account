"""macOS 平台适配测试，不访问真实 Office 安装或进程。"""
import signal
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import call, patch

if sys.platform != "darwin":
    # SIGKILL 与 macOS 路径约定只在 macOS 上成立
    raise unittest.SkipTest("Mac 专属模块，只在 macOS 上测试")

WS = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(WS / "src"))
sys.path.insert(0, str(WS / "mac"))

import mac_platform


class OfficeRowsTests(unittest.TestCase):
    def test_all_fields_with_and_without_powerpoint(self):
        # 完整比较两行，防止首页所需的字段遗漏或出现错误默认值。
        for installed in (False, True):
            with self.subTest(installed=installed), patch.object(
                mac_platform, "powerpoint_app", return_value=Path("/mock/PowerPoint.app") if installed else None
            ):
                self.assertEqual(mac_platform.office_rows(), [
                    {
                        "name": "Microsoft Word 桌面版", "ok": False,
                        "optional": True, "needed_for": "word",
                        "detail": mac_platform.WORD_UNSUPPORTED,
                        "note": mac_platform.WORD_UNSUPPORTED, "installable": False,
                    },
                    {
                        "name": "Microsoft PowerPoint 桌面版", "ok": installed,
                        "optional": True, "needed_for": "ppt",
                        "detail": "已安装，转换时验证可用性" if installed else "仅 .ppt/.pptx 需要；PDF 不受影响",
                        "installable": False,
                    },
                ])
        self.assertEqual(mac_platform.WORD_UNSUPPORTED,
                         "Mac 版暂不支持 Word 报告（依赖 Windows 版 Word 的自动化接口）")


class PowerPointAppTests(unittest.TestCase):
    def setUp(self):
        self.system = Path("/Applications")
        self.user = Path("/mock-user/Applications")
        self.dirs = patch.object(mac_platform, "APP_DIRS", (self.system, self.user))
        self.dirs.start()
        self.addCleanup(self.dirs.stop)

    def test_system_app_precedes_user_and_spotlight(self):
        with patch.object(Path, "is_file", return_value=True) as is_file, patch.object(
            mac_platform.subprocess, "run"
        ) as run:
            self.assertEqual(mac_platform.powerpoint_app(), self.system / "Microsoft PowerPoint.app")
        is_file.assert_called_once_with()
        run.assert_not_called()

    def test_user_app_precedes_spotlight(self):
        checked = []

        def is_file(path):
            checked.append(path)
            return path == self.user / "Microsoft PowerPoint.app/Contents/Info.plist"

        with patch.object(Path, "is_file", autospec=True, side_effect=is_file), patch.object(
            mac_platform.subprocess, "run"
        ) as run:
            self.assertEqual(mac_platform.powerpoint_app(), self.user / "Microsoft PowerPoint.app")
        self.assertEqual(checked, [folder / "Microsoft PowerPoint.app/Contents/Info.plist"
                                   for folder in (self.system, self.user)])
        run.assert_not_called()

    def test_spotlight_after_standard_locations(self):
        found = Path("/mock-external/Microsoft PowerPoint.app")
        checked = []

        def is_file(path):
            checked.append(path)
            return path == found / "Contents/Info.plist"

        with patch.object(Path, "is_file", autospec=True, side_effect=is_file), patch.object(
            mac_platform.subprocess, "run", return_value=SimpleNamespace(stdout=str(found) + "\n")
        ) as run:
            self.assertEqual(mac_platform.powerpoint_app(), found)
        self.assertEqual(checked, [folder / "Microsoft PowerPoint.app/Contents/Info.plist"
                                   for folder in (self.system, self.user)] + [found / "Contents/Info.plist"])
        run.assert_called_once_with(
            ["mdfind", "kMDItemCFBundleIdentifier == 'com.microsoft.Powerpoint'"],
            capture_output=True, text=True, timeout=10,
        )

    def test_spotlight_filters_invalid_results(self):
        found = Path("/mock-external/Valid.app")
        # 空行、非应用路径和缺少 Info.plist 的应用都不能被接受。
        output = "\n/mock-external/not-an-app\n/mock-external/Missing.app\n  " + str(found) + "  \n"
        with patch.object(Path, "is_file", autospec=True,
                          side_effect=lambda path: path == found / "Contents/Info.plist"), patch.object(
            mac_platform.subprocess, "run", return_value=SimpleNamespace(stdout=output)
        ):
            self.assertEqual(mac_platform.powerpoint_app(), found)

    def test_no_valid_spotlight_result_returns_none(self):
        with patch.object(Path, "is_file", return_value=False), patch.object(
            mac_platform.subprocess, "run", return_value=SimpleNamespace(stdout="\n/missing.app\n/not-app.txt\n")
        ):
            self.assertIsNone(mac_platform.powerpoint_app())

    def test_spotlight_exception_returns_none(self):
        for error in (OSError("missing mdfind"), TimeoutError("timeout")):
            with self.subTest(error=type(error).__name__), patch.object(Path, "is_file", return_value=False), patch.object(
                mac_platform.subprocess, "run", side_effect=error
            ):
                self.assertIsNone(mac_platform.powerpoint_app())


class ProcessAndEtaTests(unittest.TestCase):
    def test_kill_children_before_parent(self):
        # 同一个调用记录验证顺序，避免只验证两个操作各自发生过。
        with patch.object(mac_platform.subprocess, "run") as run, patch.object(
            mac_platform.os, "kill"
        ) as kill, patch.object(mac_platform, "threading") as threading:
            operations = unittest.mock.Mock()
            operations.attach_mock(run, "run")
            operations.attach_mock(kill, "kill")
            operations.attach_mock(threading.Thread, "Thread")
            mac_platform.kill_process_tree(4321)
        self.assertEqual(operations.mock_calls, [
            call.run(["pkill", "-KILL", "-P", "4321"], capture_output=True, timeout=10),
            call.kill(4321, signal.SIGKILL),
            call.Thread(target=mac_platform._cleanup_powerpoint, daemon=True),
            call.Thread().start(),
        ])

    def test_both_kill_errors_are_ignored(self):
        with patch.object(mac_platform.subprocess, "run", side_effect=RuntimeError("pkill failed")) as run, patch.object(
            mac_platform.os, "kill", side_effect=OSError("process gone")
        ) as kill, patch.object(mac_platform, "threading") as threading:
            self.assertIsNone(mac_platform.kill_process_tree(4321))
        run.assert_called_once_with(["pkill", "-KILL", "-P", "4321"], capture_output=True, timeout=10)
        kill.assert_called_once_with(4321, signal.SIGKILL)
        threading.Thread.assert_called_once_with(target=mac_platform._cleanup_powerpoint, daemon=True)
        threading.Thread.return_value.start.assert_called_once_with()

    def test_cleanup_thread_waits_before_cleaning_powerpoint(self):
        slides = SimpleNamespace(cleanup_orphans=unittest.mock.Mock())
        with patch.object(mac_platform.subprocess, "run"), patch.object(
            mac_platform.os, "kill"
        ), patch.object(mac_platform, "threading") as threading, patch.object(
            mac_platform.time, "sleep"
        ) as sleep, patch.dict(sys.modules, {"mac_slides": slides}):
            operations = unittest.mock.Mock()
            operations.attach_mock(sleep, "sleep")
            operations.attach_mock(slides.cleanup_orphans, "cleanup_orphans")
            mac_platform.kill_process_tree(4321)
            threading.Thread.call_args.kwargs["target"]()
        self.assertEqual(operations.mock_calls, [call.sleep(2), call.cleanup_orphans()])

    def test_cleanup_thread_ignores_cleanup_errors(self):
        cleanup = unittest.mock.Mock(side_effect=RuntimeError("cleanup failed"))
        with patch.object(mac_platform.subprocess, "run"), patch.object(
            mac_platform.os, "kill"
        ), patch.object(mac_platform, "threading") as threading, patch.object(
            mac_platform.time, "sleep"
        ) as sleep, patch.dict(sys.modules, {"mac_slides": SimpleNamespace(cleanup_orphans=cleanup)}):
            mac_platform.kill_process_tree(4321)
            self.assertIsNone(threading.Thread.call_args.kwargs["target"]())
        sleep.assert_called_once_with(2)
        cleanup.assert_called_once_with()

    def test_eta_creates_directory_and_returns_named_file(self):
        with tempfile.TemporaryDirectory() as temporary:
            data_dir = Path(temporary) / "nested" / "data"
            with patch.object(mac_platform, "DATA_DIR", data_dir), patch.object(
                mac_platform, "ETA_PATH", data_dir / "eta-k.json"
            ):
                result = mac_platform.eta_path()
                self.assertEqual(result, str(data_dir / "eta-k.json"))
                self.assertTrue(data_dir.is_dir())
                self.assertEqual(mac_platform.eta_path(), result)
                self.assertFalse(Path(result).exists())
        self.assertEqual(mac_platform.ETA_PATH.name, "eta-k.json")

    def test_eta_directory_error_is_ignored(self):
        with patch.object(Path, "mkdir", side_effect=OSError("permission denied")):
            self.assertEqual(mac_platform.eta_path(), str(mac_platform.ETA_PATH))


if __name__ == "__main__":
    unittest.main()
