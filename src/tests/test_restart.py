import unittest
from types import SimpleNamespace
from unittest.mock import Mock, patch
from pathlib import Path
import sys
from converter.gui import ConverterApp


class RestartTests(unittest.TestCase):
    def test_restart_relaunches_current_interpreter_then_closes(self):
        app = SimpleNamespace(running=False, close=Mock(), root=None)
        with patch('converter.gui.subprocess.Popen') as launch, patch.object(sys, 'argv', ['main.py', '--mode', 'pharma']):
            ConverterApp.restart(app)
        command = launch.call_args.args[0]
        self.assertEqual(command[0], sys.executable)
        self.assertEqual(Path(command[1]).name, 'main.py')
        self.assertEqual(command[2:], ['--mode', 'pharma'])
        self.assertEqual(launch.call_args.kwargs['cwd'], str(Path(command[1]).parent))
        app.close.assert_called_once()

    def test_running_conversion_prevents_restart(self):
        app = SimpleNamespace(running=True, close=Mock())
        with patch('converter.gui.subprocess.Popen') as launch:
            ConverterApp.restart(app)
        launch.assert_not_called()
        app.close.assert_not_called()

    def test_launch_failure_keeps_original_window_open(self):
        app = SimpleNamespace(running=False, close=Mock(), root=None)
        with patch('converter.gui.subprocess.Popen', side_effect=OSError('not available')), \
             patch('converter.gui.messagebox.showerror') as error:
            ConverterApp.restart(app)
        error.assert_called_once()
        app.close.assert_not_called()
