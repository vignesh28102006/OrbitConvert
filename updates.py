import ssl, certifi, hashlib, json, os, re, sys, tempfile, threading, time, urllib.request, zipfile, shutil
from pathlib import Path
from build_info import REPO, VERSION, PLATFORM


def version(s):
    if not re.fullmatch(r"v[0-9]{1,8}\.[0-9]{1,8}\.[0-9]{1,8}", s):
        raise ValueError("Expected v1.2.3")
    return tuple(map(int, s[1:].split(".")))


def home():
    if sys.platform == "linux":
        return Path.home() / ".local/share/OrbitDesktop"
    base = (
        Path(os.environ["LOCALAPPDATA"])
        if sys.platform == "win32"
        else Path.home() / "Library/Application Support"
    )
    return base / "OrbitDesktop"


def fetch(url):
    return urllib.request.urlopen(
        urllib.request.Request(url, headers={"User-Agent": "OrbitConvert/" + VERSION}),
        timeout=20,
        context=ssl.create_default_context(cafile=certifi.where()),
    )


def check(root, repo, current, platform, request=fetch):
    if not re.fullmatch(r"[\w.-]+/[\w.-]+", repo):
        return
    with request(f"https://api.github.com/repos/{repo}/releases/latest") as response:
        release = json.load(response)
    tag = release["tag_name"]
    if (
        release.get("draft")
        or release.get("prerelease")
        or version(tag) <= version(current)
    ):
        return
    name = f"OrbitConvert-{platform}.zip"
    asset = next(a for a in release["assets"] if a["name"] == name)
    digest = asset.get("digest") or ""
    if not re.fullmatch("sha256:[a-f0-9]{64}", digest):
        raise ValueError("No SHA-256 for release")
    if not 0 < asset["size"] <= 350_000_000:
        raise ValueError("Unexpected archive size")
    with tempfile.TemporaryDirectory(dir=root) as td:
        directory = Path(td)
        archive = directory / "release.zip"
        sha = hashlib.sha256()
        with request(
            f"https://github.com/{repo}/releases/download/{tag}/{name}"
        ) as stream, archive.open("wb") as f:
            while chunk := stream.read(262144):
                sha.update(chunk)
                f.write(chunk)
                if f.tell() > asset["size"]:
                    raise ValueError("Oversized download")
        if (
            archive.stat().st_size != asset["size"]
            or "sha256:" + sha.hexdigest() != digest
        ):
            raise ValueError("Invalid download")
        exe = "OrbitCore.exe" if platform == "Windows-x64" else "OrbitCore"
        staged = directory / exe
        with zipfile.ZipFile(archive) as z:
            if not 0 < z.getinfo(exe).file_size <= 400_000_000:
                raise ValueError("Invalid application")
            with z.open(exe) as src, staged.open("wb") as dst:
                shutil.copyfileobj(src, dst)
        staged.chmod(0o755)
        pointer = root / "current.txt"
        if not (root / "automatic").exists() or pointer.read_text().strip() != current:
            return
        destination = root / tag
        destination.mkdir(exist_ok=True)
        staged.replace(destination / exe)
        new = directory / "current.txt"
        new.write_text(tag, encoding="ascii")
        new.replace(pointer)


def start():
    if not REPO or not getattr(sys, "frozen", False):
        return
    root = home()
    if not (root / "automatic").exists():
        return

    def run():
        try:
            stamp = root / "checked"
            if stamp.exists() and time.time() - stamp.stat().st_mtime < 21600:
                return
            stamp.touch()
            check(root, REPO, VERSION, PLATFORM)
            (root / "update-error.txt").unlink(missing_ok=True)
        except Exception as e:
            try:
                (root / "update-error.txt").write_text(str(e), encoding="utf8")
            except OSError:
                pass

    threading.Thread(target=run, daemon=False).start()
