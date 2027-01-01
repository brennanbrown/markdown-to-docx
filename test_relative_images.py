import base64
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from markdown_to_docx_converter import convert_markdown_to_docx


class RelativeImageTest(unittest.TestCase):
    def test_embed_image_beside_nested_markdown_file(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            chapter = root / "chapter one"
            chapter.mkdir()
            image = base64.b64decode(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR4"
                "2mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
            )
            (chapter / "diagram.png").write_bytes(image)
            source = chapter / "example.md"
            source.write_text("![Diagram](diagram.png)", encoding="utf-8")
            output = root / "example.docx"

            self.assertTrue(convert_markdown_to_docx(source, output))
            with ZipFile(output) as document:
                media = [n for n in document.namelist() if n.startswith("word/media/")]
                self.assertIn(image, [document.read(n) for n in media])
