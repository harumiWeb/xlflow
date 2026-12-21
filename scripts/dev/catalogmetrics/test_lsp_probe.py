from pathlib import Path
import tempfile
import unittest
from unittest import mock

import lsp_probe


class LSPFailureCleanupTest(unittest.TestCase):
    def test_failed_initialize_reaps_owned_process(self):
        process = mock.Mock()
        process.poll.return_value = None
        with tempfile.TemporaryDirectory() as tmp:
            request = {"server": "unused", "workspace": str(Path(tmp).resolve()), "metadata": tmp}
            with mock.patch.object(lsp_probe.subprocess, "Popen", return_value=process), \
                    mock.patch.object(lsp_probe.threading, "Thread"), \
                    mock.patch.object(lsp_probe.Client, "call", side_effect=RuntimeError("initialize failed")):
                with self.assertRaisesRegex(RuntimeError, "initialize failed"):
                    lsp_probe.Client(request)
        process.kill.assert_called_once_with()
        process.wait.assert_called_once_with(timeout=15)


if __name__ == "__main__":
    unittest.main()
