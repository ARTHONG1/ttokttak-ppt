import importlib.util
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch


class LinuxDesktopTests(unittest.TestCase):
    def setUp(self):
        script = Path(__file__).resolve().parents[1] / "setup/install.py"
        spec = importlib.util.spec_from_file_location("installer", script)
        self.installer = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(self.installer)
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.home = Path(directory.name).resolve() / "사용자 이름"
        self.config = self.home / "내 설정" / "user-dirs.dirs"
        self.config.parent.mkdir(parents=True)

    def resolve(self):
        with patch.object(self.installer.sys, "platform", "linux"), patch.dict(
                os.environ, {"XDG_CONFIG_HOME": str(self.config.parent)}):
            return self.installer.desktop_dir(self.home)

    def test_xdg_home_and_spaces(self):
        self.config.write_text('XDG_DESKTOP_DIR="$HOME/공유 바탕화면"\n', encoding="utf8")
        self.assertEqual(self.resolve(), self.home / "공유 바탕화면")

    def test_missing_or_disabled(self):
        self.assertEqual(self.resolve(), self.home / "Desktop")
        self.config.write_text('XDG_DESKTOP_DIR="$HOME/"', encoding="utf8")
        self.assertEqual(self.resolve(), self.home / "Desktop")
        (self.home / "바탕화면").mkdir()
        self.assertEqual(self.resolve(), self.home / "바탕화면")

    def test_absolute_path(self):
        if os.name == "nt":
            self.skipTest("POSIX absolute paths")
        self.config.write_text('XDG_DESKTOP_DIR="/mnt/work space/Desktop"', encoding="utf8")
        self.assertEqual(self.resolve(), Path("/mnt/work space/Desktop"))
