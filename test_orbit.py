import unittest, io, json, zipfile, hashlib, tempfile
from pathlib import Path
import app, updates, pymupdf


class Tests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def test_pdf(self):
        files = []
        for name in ["First", "Second"]:
            p = self.root / (name + ".pdf")
            with pymupdf.open() as doc:
                doc.new_page().insert_text((40, 40), name)
                doc.save(str(p))
            files.append(p)
        merged = app.merge(files)
        with pymupdf.open(str(merged)) as pdf:
            self.assertEqual([p.get_text().strip() for p in pdf], ["First", "Second"])
        original = app.convert(merged, "txt")
        original.write_text("Keep me")
        self.assertNotEqual(original, app.convert(merged, "txt"))
        self.assertEqual(original.read_text(), "Keep me")
        self.assertTrue(app.convert(merged, "docx").is_file())
        with self.assertRaises(ValueError):
            app.compress(merged, 5)

    def test_update(self):
        for platform in ("Windows-x64", "macOS-arm64", "macOS-x86_64", "Linux-x86_64"):
            root = self.root / platform
            root.mkdir()
            pointer = root / "current.txt"
            pointer.write_text("v1.2.3")
            (root / "automatic").touch()
            buf = io.BytesIO()
            name = "OrbitCore.exe" if platform == "Windows-x64" else "OrbitCore"
            with zipfile.ZipFile(buf, "w") as z:
                z.writestr(name, b"new")
                z.writestr("../escape", b"bad")
            payload = buf.getvalue()
            asset = dict(
                name=f"OrbitConvert-{platform}.zip",
                size=len(payload),
                digest="sha256:" + "0" * 64,
            )
            release = dict(tag_name="v1.10.0", assets=[asset])

            def fetch(url):
                return io.BytesIO(
                    json.dumps(release).encode() if url.endswith("/latest") else payload
                )

            def apply():
                updates.check(root, "demo/orbit", pointer.read_text(), platform, fetch)

            with self.assertRaises(ValueError):
                apply()
            self.assertEqual(pointer.read_text(), "v1.2.3")
            asset["digest"] = "sha256:" + hashlib.sha256(payload).hexdigest()
            release["prerelease"] = True
            apply()
            self.assertEqual(pointer.read_text(), "v1.2.3")
            release["prerelease"] = False
            apply()
            self.assertEqual(pointer.read_text(), "v1.10.0")
            self.assertEqual((root / "v1.10.0" / name).read_bytes(), b"new")
            self.assertFalse((root / "escape").exists())
            release["tag_name"] = "v1.0.0"
            apply()
            self.assertEqual(pointer.read_text(), "v1.10.0")
