import os
from pathlib import Path
import subprocess
import tempfile
import unittest

SCRIPT = Path(__file__).resolve().parents[1] / "public/linux/install-zcalc.py"


class LauncherTest(unittest.TestCase):
    def test_install_reuses_desktop_and_uninstalls_only_own_files(self):
        with tempfile.TemporaryDirectory(prefix="zcalc launcher ") as folder:
            home = Path(folder)
            apps = home / ".local/share/applications"
            apps.mkdir(parents=True)
            source = apps / "chrome-installed.desktop"
            source.write_text("[Desktop Entry]\nType=Application\nName=ZCalc — Hoja de cálculo\nExec=/usr/bin/chrome --app-id=abc --profile-directory=Default\n")
            env = {**os.environ, "HOME": str(home), "XDG_DATA_HOME": str(home / ".local/share")}
            result = subprocess.run(["python3", str(SCRIPT)], env=env, capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, result.stderr)
            wrapper = home / ".local/bin/zcalc"
            self.assertIn("gio", wrapper.read_text())
            self.assertIn(str(source), wrapper.read_text())
            self.assertTrue(os.access(wrapper, os.X_OK))
            self.assertTrue((apps / "zcalc-launcher.desktop").exists())
            removed = subprocess.run(["python3", str(SCRIPT), "--uninstall"], env=env, capture_output=True)
            self.assertEqual(removed.returncode, 0)
            self.assertTrue(source.exists())
            self.assertFalse(wrapper.exists())

    def test_does_not_overwrite_user_command(self):
        with tempfile.TemporaryDirectory() as folder:
            home = Path(folder)
            (home / ".local/bin").mkdir(parents=True)
            command = home / ".local/bin/zcalc"
            command.write_text("my work")
            result = subprocess.run(["python3", str(SCRIPT)], env={**os.environ, "HOME": folder, "XDG_DATA_HOME": str(home / ".local/share")}, capture_output=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertEqual(command.read_text(), "my work")

    def test_multiple_profiles_require_explicit_choice(self):
        with tempfile.TemporaryDirectory() as folder:
            home = Path(folder)
            apps = home / ".local/share/applications"
            apps.mkdir(parents=True)
            for name in ("profile1", "profile2"):
                (apps / f"{name}.desktop").write_text("[Desktop Entry]\nType=Application\nName=ZCalc\nExec=/usr/bin/chrome --app-id=abc\n")
            env = {**os.environ, "HOME": folder, "XDG_DATA_HOME": str(home / ".local/share")}
            result = subprocess.run(["python3", str(SCRIPT)], env=env, capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("--desktop", result.stderr)
            self.assertFalse((home / ".local/bin/zcalc").exists())

    def test_desktop_and_command_work_with_spaces_and_do_not_execute_shell_fragments(self):
        with tempfile.TemporaryDirectory(prefix="zcalc test ") as folder:
            home = Path(folder)
            apps = home / ".local/share/applications"
            apps.mkdir(parents=True)
            source = apps / "ZCalc ' ; nope.desktop"
            source.write_text("[Desktop Entry]\nType=Application\nName=ZCalc\nExec=/usr/bin/chrome --app-id=abc\n")
            fakebin = home / "bin"
            fakebin.mkdir()
            gio = fakebin / "gio"
            gio.write_text('#!/bin/sh\nprintf "%s\\n" "$@"\n')
            gio.chmod(0o755)
            env = {**os.environ, "HOME": folder, "XDG_DATA_HOME": str(home / ".local/share"), "PATH": f"{fakebin}:{os.environ['PATH']}"}
            result = subprocess.run(["python3", str(SCRIPT)], env=env, capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, result.stderr)
            launched = subprocess.run([str(home / ".local/bin/zcalc")], env=env, capture_output=True, text=True)
            self.assertEqual(launched.returncode, 0)
            self.assertEqual(launched.stdout.splitlines(), ["launch", str(source)])
            rejected = subprocess.run([str(home / ".local/bin/zcalc"), "data.csv"], env=env, capture_output=True)
            self.assertEqual(rejected.returncode, 2)


if __name__ == "__main__":
    unittest.main()
