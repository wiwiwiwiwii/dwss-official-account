"""Mac PowerPoint 导出：模拟 osascript，真实读写临时副本，不启动 Office。"""
import io
import json
import os
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import zipfile
from pathlib import Path
from unittest import mock

if sys.platform != "darwin":
    # SIGKILL、符号链接与 osascript 约定只在 macOS 上成立
    raise unittest.SkipTest("Mac 专属模块，只在 macOS 上测试")

import pypdfium2
from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "mac"))

import mac_slides
import slides


LAUNCH_SCRIPT = 'tell application id "com.microsoft.Powerpoint" to launch'
PDF_BYTES = b"%PDF-1.4\nmock PowerPoint export\n%%EOF\n"


class MacSlidesExport(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.container = self.root / "container"
        self.container.mkdir()
        self.source = self.root / "原始报告.PPTX"
        self.source.write_bytes(b"original presentation")
        self.original = self.source.read_bytes()
        self.target = self.root / "result.pdf"
        self.note = mock.Mock()
        self.finished = threading.Event()
        self.outcome = {}
        self.running = False
        self.launched = False
        self.close_result = "|quit"
        self.security = ""
        self.pdf_bytes = PDF_BYTES
        self.pdf_before_failure = False
        self.produce_pdf = True
        self.failures = {}
        self.export_paths = None
        container_patch = mock.patch.object(mac_slides, "CONTAINER", self.container)
        container_patch.start()
        self.addCleanup(container_patch.stop)
        app_patch = mock.patch.object(mac_slides.mac_platform, "powerpoint_app",
                                      return_value=Path("/mock/Microsoft PowerPoint.app"))
        self.app = app_patch.start()
        self.addCleanup(app_patch.stop)
        run_patch = mock.patch.object(mac_slides.subprocess, "run", side_effect=self.run_script)
        self.run = run_patch.start()
        self.addCleanup(run_patch.stop)

    def run_script(self, command, *, capture_output, text, timeout):
        self.assertEqual(command[:2], ["osascript", "-e"])
        self.assertTrue(capture_output)
        self.assertTrue(text)
        script = command[2]
        args = command[3:]
        if script == LAUNCH_SCRIPT:
            self.launched = True    # 启动超时也可能已经起来了：收尾照常去查、去关
        expected_timeout = {
            mac_slides.RUNNING_SCRIPT: 30,
            mac_slides.SECURITY_SCRIPT: 30,
            LAUNCH_SCRIPT: 120,
            mac_slides.EXPORT_SCRIPT: mac_slides.EXPORT_TIMEOUT,
            mac_slides.CLOSE_SCRIPT: mac_slides.CLOSE_TIMEOUT,
        }
        self.assertIn(script, expected_timeout)
        self.assertEqual(timeout, expected_timeout[script])
        if script == mac_slides.EXPORT_SCRIPT:
            self.assertEqual(len(args), 3)
            copy, pdf, name = args
            copy, pdf = Path(copy), Path(pdf)
            self.export_paths = (copy, pdf, name)
            self.assertEqual(copy.read_bytes(), self.source.read_bytes())
            self.assertEqual(copy.parent.parent, self.container / "tmp")
            self.assertRegex(copy.parent.name, r"^wechat-workbench-[0-9a-f]{12}$")
            self.assertRegex(name, r"^wechat-[0-9a-f]{12}\.pptx$")
            self.assertEqual(copy.name, name)
            self.assertEqual(pdf, copy.with_suffix(".pdf"))
            owner = json.loads((copy.parent / "owner.json").read_text(encoding="utf-8"))
            self.assertEqual(owner, {"pid": os.getpid(), "name": name,
                                     "started": not self.running, "opened": True,
                                     "security": self.security or "none"})
        elif script == mac_slides.CLOSE_SCRIPT:
            self.assertEqual(len(args), 3)
            if self.export_paths is not None:
                self.owner_on_close = json.loads(
                    (self.export_paths[0].parent / "owner.json").read_text(encoding="utf-8"))
        else:
            self.assertEqual(args, [])
        failure = self.failures.get(script)
        if script == mac_slides.EXPORT_SCRIPT and self.pdf_before_failure:
            self.export_paths[1].write_bytes(self.pdf_bytes)
        if isinstance(failure, BaseException):
            raise failure
        if failure:
            return subprocess.CompletedProcess(command, 1, stdout="", stderr=failure)
        if script == mac_slides.RUNNING_SCRIPT:
            output = "true\n" if self.running or self.launched else "false\n"
        elif script == mac_slides.CLOSE_SCRIPT:
            output = self.close_result
        else:
            output = self.security if script == mac_slides.SECURITY_SCRIPT else ""
            if script == mac_slides.EXPORT_SCRIPT and self.produce_pdf:
                self.export_paths[1].write_bytes(self.pdf_bytes)
        return subprocess.CompletedProcess(command, 0, stdout=output, stderr="")

    def convert(self):
        self.launched = False
        mac_slides.export_in_thread(self.source, self.target, self.note,
                                    self.finished, self.outcome)
        self.assertTrue(self.finished.is_set())
        self.assertEqual(self.source.read_bytes(), self.original)
        self.assertEqual(list(self.container.rglob("wechat-workbench-*")), [])

    def assert_failure(self, prefix):
        self.assertIsInstance(self.outcome.get("error"), slides.SlideError)
        self.assertTrue(str(self.outcome["error"]).startswith(prefix), self.outcome["error"])
        self.assertNotIn("pdf_at", self.outcome)
        self.assertFalse(self.target.exists())

    def close_args(self):
        calls = [call for call in self.run.call_args_list
                 if call.args[0][2] == mac_slides.CLOSE_SCRIPT]
        self.assertEqual(len(calls), 1)
        return calls[0].args[0][3:]

    def assert_warning(self, phrase):
        messages = [call.args[0] for call in self.note.call_args_list]
        self.assertTrue(any(message.startswith("[warn]") and phrase in message
                            for message in messages), messages)

    def test_started_exports_private_copy_and_removes_workdir(self):
        before = time.monotonic()
        self.convert()
        self.assertEqual([call.args[0][2] for call in self.run.call_args_list],
                         [mac_slides.RUNNING_SCRIPT, LAUNCH_SCRIPT, mac_slides.SECURITY_SCRIPT,
                          mac_slides.EXPORT_SCRIPT, mac_slides.RUNNING_SCRIPT, mac_slides.CLOSE_SCRIPT])
        self.assertEqual(self.target.read_bytes(), PDF_BYTES)
        self.assertNotIn("error", self.outcome)
        self.assertGreaterEqual(self.outcome["pdf_at"], before)
        self.assertLessEqual(self.outcome["pdf_at"], time.monotonic())
        self.assertEqual(self.close_args(), [self.export_paths[2], "1", "none"])
        self.assertFalse(self.export_paths[0].parent.exists())
        self.note.assert_not_called()

    def test_running_powerpoint_is_shared_without_launch_or_warning(self):
        self.running = True
        self.close_result = "|kept"
        self.convert()
        self.assertEqual([call.args[0][2] for call in self.run.call_args_list],
                         [mac_slides.RUNNING_SCRIPT, mac_slides.SECURITY_SCRIPT,
                          mac_slides.EXPORT_SCRIPT, mac_slides.RUNNING_SCRIPT, mac_slides.CLOSE_SCRIPT])
        self.assertEqual(self.close_args(), [self.export_paths[2], "0", "none"])
        self.assertEqual(self.target.read_bytes(), PDF_BYTES)
        self.assertNotIn("error", self.outcome)
        self.note.assert_not_called()

    def test_started_instance_kept_for_other_presentations_warns(self):
        self.close_result = "|kept"
        self.convert()
        self.assert_warning("其他演示文稿")
        self.assertEqual(self.target.read_bytes(), PDF_BYTES)
        self.assertIn("pdf_at", self.outcome)
        self.assertNotIn("error", self.outcome)

    def test_open_failure_and_close_dialog_timeout_are_reported(self):
        self.failures = {mac_slides.EXPORT_SCRIPT: "open: AppleEvent timed out (-1712)",
                         mac_slides.CLOSE_SCRIPT: "AppleEvent timed out (-1712)"}
        self.convert()
        self.assert_failure("PowerPoint 打不开这份文件")
        self.assertEqual(self.close_args(), [self.export_paths[2], "1", "none"])
        self.assert_warning("停在一个对话框上")

    def test_save_failure_has_export_failure_message(self):
        self.failures[mac_slides.EXPORT_SCRIPT] = "save: cannot save (-10000)"
        self.convert()
        self.assert_failure("PowerPoint 未能把这份文件另存为 PDF")
        self.close_args()

    def test_success_without_pdf_is_failure(self):
        self.produce_pdf = False
        self.convert()
        self.assert_failure("PowerPoint 没有导出 PDF。")
        self.close_args()

    def test_empty_pdf_is_failure(self):
        # 导出命令返回成功，零字节文件也不能视作有效输出。
        self.pdf_bytes = b""
        self.convert()
        self.assert_failure("PowerPoint 没有导出 PDF。")

    def test_automation_denied_while_checking_running_state(self):
        self.failures[mac_slides.RUNNING_SCRIPT] = "not authorized (-1743)"
        self.convert()
        self.assert_failure("macOS 未允许本程序控制 Microsoft PowerPoint")
        self.assertEqual(self.run.call_count, 1)

    def test_automation_denied_while_exporting(self):
        self.failures[mac_slides.EXPORT_SCRIPT] = "open: not authorized (-1743)"
        self.convert()
        self.assert_failure("macOS 未允许本程序控制 Microsoft PowerPoint")
        self.close_args()

    def test_missing_powerpoint_never_calls_osascript(self):
        self.app.return_value = None
        self.convert()
        self.assert_failure("没有找到可用的 Microsoft PowerPoint 桌面版")
        self.run.assert_not_called()

    def test_running_query_timeout_is_captured(self):
        self.failures[mac_slides.RUNNING_SCRIPT] = subprocess.TimeoutExpired("osascript", 30)
        self.convert()
        self.assert_failure("PowerPoint 未能把这份文件另存为 PDF")
        self.assertIn("超过 30 秒未返回", str(self.outcome["error"]))
        self.assertEqual(self.run.call_count, 1)

    def test_launch_timeout_is_captured_and_close_attempted(self):
        self.failures[LAUNCH_SCRIPT] = subprocess.TimeoutExpired("osascript", 120)
        self.convert()
        self.assert_failure("PowerPoint 未能把这份文件另存为 PDF")
        self.assertIn("超过 120 秒未返回", str(self.outcome["error"]))
        self.assertEqual(self.close_args(), ["", "1", "none"])

    def test_export_timeout_is_captured_and_close_attempted(self):
        self.failures[mac_slides.EXPORT_SCRIPT] = subprocess.TimeoutExpired(
            "osascript", mac_slides.EXPORT_TIMEOUT)
        self.convert()
        self.assert_failure("PowerPoint 未能把这份文件另存为 PDF")
        self.assertIn(f"超过 {mac_slides.EXPORT_TIMEOUT} 秒未返回", str(self.outcome["error"]))
        self.close_args()

    def test_close_timeout_warns_without_losing_export(self):
        self.failures[mac_slides.CLOSE_SCRIPT] = subprocess.TimeoutExpired(
            "osascript", mac_slides.CLOSE_TIMEOUT)
        self.convert()
        self.assert_warning("停在一个对话框上")
        self.assertEqual(self.target.read_bytes(), PDF_BYTES)
        self.assertIn("pdf_at", self.outcome)
        self.assertNotIn("error", self.outcome)

    def test_close_error_reports_only_the_document_close_warning(self):
        for state in ("quit", "kept"):
            with self.subTest(state=state):
                self.note.reset_mock()
                self.close_result = "cannot close (-10000)|" + state
                self.convert()
                self.note.assert_called_once_with(
                    "[warn] 关闭 PowerPoint 里本程序打开的文稿时出错：cannot close (-10000)")
                self.assertNotIn("error", self.outcome)
                self.assertEqual(self.target.read_bytes(), PDF_BYTES)

    def test_saved_security_is_forwarded_to_close_for_shared_powerpoint(self):
        self.running = True
        self.close_result = "|kept"
        for security in ("low", "ui", "off", "none", ""):
            with self.subTest(security=security):
                self.run.reset_mock()
                self.security = security
                self.convert()
                self.assertEqual(self.close_args(),
                                 [self.export_paths[2], "0", security or "none"])
                self.assertNotIn("error", self.outcome)
                self.note.assert_not_called()

    def test_export_script_disables_macros_before_opening(self):
        script = mac_slides.EXPORT_SCRIPT
        disable = script.index("set automation security to msoAutomationSecurityForceDisable")
        opening = script.index("open POSIX file sourcePath")
        self.assertLess(disable, opening)
        reader = mac_slides.SECURITY_SCRIPT
        for setting, value in (("msoAutomationSecurityLow", "low"),
                               ("msoAutomationSecurityByUI", "ui"),
                               ("msoAutomationSecurityForceDisable", "off")):
            self.assertIn(f'if currentSecurity is {setting} then set savedSecurity to "{value}"', reader)
        self.assertIn('set savedSecurity to "none"', reader)
        self.assertIn("return savedSecurity", reader)

    def test_security_is_saved_before_export_and_restored_on_kept_started_instance(self):
        # 本程序拉起、但用户另开了文稿而保留的实例：同样还原；原设置在导出前已写进 owner
        self.security = "ui"
        self.close_result = "|kept"
        self.failures[mac_slides.EXPORT_SCRIPT] = "open: broken (-1712)"
        self.produce_pdf = False
        self.convert()
        self.assertEqual(self.close_args()[1:], ["1", "ui"])
        self.assertEqual(self.owner_on_close["security"], "ui")
        script = mac_slides.CLOSE_SCRIPT
        self.assertLess(script.index("quit"), script.index("set automation security to msoAutomationSecurityByUI"))
        self.assertNotIn("if not startedByUs", script)

    def test_unreadable_security_does_not_fail(self):
        self.failures[mac_slides.SECURITY_SCRIPT] = "boom (-1708)"
        self.convert()
        self.assertNotIn("error", self.outcome)
        self.assertEqual(self.close_args()[2], "none")

    def test_export_error_with_usable_pdf_keeps_result(self):
        buffer = io.BytesIO()
        with Image.new("RGB", (1, 1), "white") as image:
            image.save(buffer, format="PDF")
        self.pdf_bytes = buffer.getvalue()
        self.pdf_before_failure = True
        self.failures[mac_slides.EXPORT_SCRIPT] = "save: cannot save (-10000)"
        self.convert()
        self.assertEqual(self.target.read_bytes(), self.pdf_bytes)
        document = pypdfium2.PdfDocument(str(self.target))
        try:
            self.assertEqual(len(document), 1)
        finally:
            document.close()
        self.assertIn("pdf_at", self.outcome)
        self.assertNotIn("error", self.outcome)
        self.note.assert_called_once_with(
            "[warn] PowerPoint 导出时报错，但 PDF 已写出，已继续转换：save: cannot save (-10000)")
        self.assertEqual(self.close_args(), [self.export_paths[2], "1", "none"])

    def test_export_error_with_broken_pdf_still_fails(self):
        self.pdf_before_failure = True
        self.pdf_bytes = b"not a PDF"
        self.failures[mac_slides.EXPORT_SCRIPT] = "save: cannot save (-10000)"
        self.convert()
        self.assert_failure("PowerPoint 未能把这份文件另存为 PDF")
        self.assertIn("save: cannot save (-10000)", str(self.outcome["error"]))
        self.note.assert_not_called()
        self.close_args()

    def test_export_cleans_orphans_before_checking_powerpoint(self):
        with mock.patch.object(mac_slides, "cleanup_orphans") as cleanup:
            operations = mock.Mock()
            operations.attach_mock(cleanup, "cleanup")
            operations.attach_mock(self.app, "app")
            self.convert()
        self.assertEqual(operations.mock_calls[:2],
                         [mock.call.cleanup(self.note), mock.call.app()])
        cleanup.assert_called_once_with(self.note)

    def test_close_dialog_error_codes_warn_without_losing_export(self):
        for code in (-128, -1712):
            with self.subTest(code=code):
                self.note.reset_mock()
                self.failures[mac_slides.CLOSE_SCRIPT] = f"AppleEvent failed ({code})"
                self.convert()
                self.assert_warning("停在一个对话框上")
                self.assertEqual(self.note.call_count, 1)
                self.assertNotIn("error", self.outcome)
                self.assertIn("pdf_at", self.outcome)
                self.assertEqual(self.target.read_bytes(), PDF_BYTES)

    def test_export_pdf_calls_mac_worker_for_minimal_pptx(self):
        # 包内只放页数检查需要的部件；PowerPoint 导出仍由模拟子进程生成。
        with zipfile.ZipFile(self.source, "w") as archive:
            archive.writestr("ppt/presentation.xml",
                             '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                             'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                             '<p:sldIdLst><p:sldId id="256" r:id="rId1"/>'
                             '</p:sldIdLst></p:presentation>')
            archive.writestr("ppt/_rels/presentation.xml.rels",
                             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                             '<Relationship Id="rId1" '
                             'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
                             'Target="slides/slide1.xml"/></Relationships>')
            archive.writestr("ppt/slides/slide1.xml",
                             '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>')
        self.original = self.source.read_bytes()
        self.assertEqual(slides.pptx_slide_counts(self.source), (1, 0))
        original_worker = slides._export_in_thread
        with mock.patch.object(slides, "_export_in_thread", mac_slides.export_in_thread):
            slides.export_pdf(self.source, self.target, self.note)
        self.assertIs(slides._export_in_thread, original_worker)
        self.assertEqual(self.target.read_bytes(), PDF_BYTES)
        self.assertEqual(self.source.read_bytes(), self.original)
        self.assertFalse(self.export_paths[0].parent.exists())
        self.note.assert_not_called()


class OrphanCleanupTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.container = Path(temporary.name)
        self.workdir = self.container / "tmp" / (mac_slides.WORK_PREFIX + "orphan")
        self.workdir.mkdir(parents=True)
        self.note = mock.Mock()
        patcher = mock.patch.object(mac_slides, "CONTAINER", self.container)
        patcher.start()
        self.addCleanup(patcher.stop)
        patcher = mock.patch.object(mac_slides.subprocess, "run")
        self.run = patcher.start()
        self.addCleanup(patcher.stop)
        self.run.return_value = subprocess.CompletedProcess([], 0, stdout="|quit", stderr="")

    def write_owner(self, **overrides):
        owner = {"pid": 4321, "name": "wechat-orphan.pptx", "started": True,
                 "opened": True, "security": "low"}
        owner.update(overrides)
        (self.workdir / "owner.json").write_text(json.dumps(owner), encoding="utf-8")

    def test_live_owner_is_skipped(self):
        self.write_owner()
        with mock.patch.object(mac_slides.os, "kill") as kill:
            mac_slides.cleanup_orphans(self.note)
        kill.assert_called_once_with(4321, 0)
        self.assertTrue((self.workdir / "owner.json").is_file())
        self.run.assert_not_called()

    def test_dead_owner_is_closed_before_directory_is_removed(self):
        self.write_owner()

        def close(command, **kwargs):
            self.assertTrue(self.workdir.is_dir())
            if command[2] == mac_slides.RUNNING_SCRIPT:
                return subprocess.CompletedProcess(command, 0, stdout="true\n", stderr="")
            self.assertEqual(command, ["osascript", "-e", mac_slides.CLOSE_SCRIPT,
                                       "wechat-orphan.pptx", "1", "low"])
            self.assertEqual(kwargs, {"capture_output": True, "text": True,
                                      "timeout": mac_slides.CLOSE_TIMEOUT})
            return subprocess.CompletedProcess(command, 0, stdout="|quit", stderr="")

        self.run.side_effect = close
        with mock.patch.object(mac_slides.os, "kill", side_effect=ProcessLookupError) as kill:
            mac_slides.cleanup_orphans(self.note)
        kill.assert_called_once_with(4321, 0)
        self.assertEqual([c.args[0][2] for c in self.run.call_args_list],
                         [mac_slides.RUNNING_SCRIPT, mac_slides.CLOSE_SCRIPT])
        self.assertFalse(self.workdir.exists())
        self.note.assert_not_called()

    def test_directory_without_owner_is_preserved(self):
        with mock.patch.object(mac_slides.os, "kill") as kill:
            mac_slides.cleanup_orphans(self.note)
        self.assertTrue(self.workdir.is_dir())
        kill.assert_not_called()
        self.run.assert_not_called()

    def test_unopened_dead_owner_is_removed_without_close(self):
        self.write_owner(opened=False, started=False)
        with mock.patch.object(mac_slides.os, "kill", side_effect=ProcessLookupError):
            mac_slides.cleanup_orphans(self.note)
        self.assertFalse(self.workdir.exists())
        self.run.assert_not_called()

    def test_symlink_and_regular_file_are_skipped(self):
        self.write_owner()
        preserved = self.container / "preserved"
        self.workdir.rename(preserved)
        link = self.workdir.with_name(mac_slides.WORK_PREFIX + "link")
        link.symlink_to(preserved, target_is_directory=True)
        regular = self.workdir.with_name(mac_slides.WORK_PREFIX + "file")
        regular.write_text("keep", encoding="utf-8")
        with mock.patch.object(mac_slides.os, "kill") as kill:
            mac_slides.cleanup_orphans(self.note)
        self.assertTrue(link.is_symlink())
        self.assertTrue(regular.is_file())
        self.assertTrue((preserved / "owner.json").is_file())
        kill.assert_not_called()
        self.run.assert_not_called()

    def test_malformed_owner_does_not_stop_other_cleanup(self):
        (self.workdir / "owner.json").write_text("not json", encoding="utf-8")
        malformed = self.workdir
        self.workdir = malformed.with_name(mac_slides.WORK_PREFIX + "valid")
        self.workdir.mkdir()
        self.write_owner()
        with mock.patch.object(mac_slides.os, "kill", side_effect=ProcessLookupError):
            mac_slides.cleanup_orphans(self.note)
        self.assertTrue(malformed.is_dir())
        self.assertFalse(self.workdir.exists())
        self.run.assert_called_once()

    def test_cleanup_error_is_swallowed(self):
        self.write_owner()
        with mock.patch.object(mac_slides.os, "kill", side_effect=ProcessLookupError), mock.patch.object(
            mac_slides.shutil, "rmtree", side_effect=OSError("permission denied")
        ):
            self.assertIsNone(mac_slides.cleanup_orphans(self.note))
        self.assertTrue(self.workdir.is_dir())
        self.run.assert_called_once()


if __name__ == "__main__":
    unittest.main(verbosity=2)


class CloseSkipsQuitPowerPoint(unittest.TestCase):
    def test_close_does_nothing_when_powerpoint_is_not_running(self):
        # 对已退出的 PowerPoint 发 AppleEvent 会把它拉起来：先查，不在运行就不发
        note = mock.Mock()
        with mock.patch.object(mac_slides, "_osascript", return_value="false") as run:
            mac_slides._close("wechat-x.pptx", True, "ui", note)
        run.assert_called_once_with(mac_slides.RUNNING_SCRIPT, [], 30)
        note.assert_not_called()

    def test_unopened_started_orphan_quits_without_closing_a_document(self):
        with tempfile.TemporaryDirectory() as folder:
            container = Path(folder)
            workdir = container / "tmp" / (mac_slides.WORK_PREFIX + "aa")
            workdir.mkdir(parents=True)
            (workdir / "owner.json").write_text(json.dumps(
                {"pid": 4321, "name": "wechat-aa.pptx", "started": True, "opened": False, "security": "none"}),
                encoding="utf-8")
            with mock.patch.object(mac_slides, "CONTAINER", container), \
                    mock.patch.object(mac_slides.os, "kill", side_effect=ProcessLookupError), \
                    mock.patch.object(mac_slides, "_close") as close:
                mac_slides.cleanup_orphans()
            close.assert_called_once()
            self.assertFalse(workdir.exists())

    def test_owner_is_written_right_after_the_directory_is_created(self):
        # 复制与读设置之前就有 owner.json：这段时间被结束也能被收尾
        with tempfile.TemporaryDirectory() as folder:
            container = Path(folder)
            source = container / "a.pptx"
            source.write_bytes(b"x")
            seen = {}

            def copy(src, dst):
                owner = json.loads((Path(dst).parent / "owner.json").read_text(encoding="utf-8"))
                seen.setdefault("owner", owner)
                raise OSError("disk full")

            with mock.patch.object(mac_slides, "CONTAINER", container), \
                    mock.patch.object(mac_slides.mac_platform, "powerpoint_app", return_value=Path("/x.app")), \
                    mock.patch.object(mac_slides, "_osascript", return_value="true"), \
                    mock.patch.object(mac_slides.shutil, "copyfile", side_effect=copy):
                outcome, finished = {}, threading.Event()
                mac_slides.export_in_thread(source, container / "out.pdf", mock.Mock(), finished, outcome)
            self.assertEqual(seen["owner"]["opened"], False)
            self.assertIn("error", outcome)
            self.assertTrue(finished.is_set())
