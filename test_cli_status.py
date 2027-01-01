import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import markdown_to_docx_converter as cli


class BatchStatusTest(unittest.TestCase):
    def test_failure_is_reported_after_all_files_are_processed(self):
        with tempfile.TemporaryDirectory() as folder:
            for name in ("first.md", "second.md"):
                (Path(folder) / name).write_text("Example", encoding="utf-8")
            args = ["converter", "-i", folder, "-o", str(Path(folder) / "out")]
            with patch("sys.argv", args), patch.object(
                cli, "convert_markdown_to_docx", side_effect=[False, True]
            ) as convert:
                with self.assertRaises(SystemExit) as status:
                    cli.main()
                self.assertEqual(status.exception.code, 1)
                self.assertEqual(convert.call_count, 2)

            with patch("sys.argv", args), patch.object(
                cli, "convert_markdown_to_docx", return_value=True
            ):
                cli.main()
