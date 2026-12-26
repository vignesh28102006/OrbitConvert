import os, shutil, subprocess, sys, platform, zipfile, re
from pathlib import Path
from updates import version


def run(*args):
    subprocess.run(args, check=True)


def package():
    windows = sys.platform == "win32"
    linux = sys.platform == "linux" and platform.machine() == "x86_64"
    if not windows and not linux and sys.platform != "darwin":
        raise SystemExit("Build on Windows x64, Linux x86_64 or macOS")
    target = "Windows-x64" if windows else "macOS-" + platform.machine()
    if linux:
        target = "Linux-x86_64"
    repo = os.environ.get("GITHUB_REPOSITORY", "")
    tag = os.environ.get("GITHUB_REF_NAME", "v0.0.0")
    if os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch":
        tag = "v0.0.0"
        repo = ""
    version(tag)
    if repo and not re.fullmatch(r"[\w.-]+/[\w.-]+", repo):
        raise ValueError("Invalid repository")
    info = Path("build_info.py")
    previous = info.read_bytes()
    try:
        info.write_text(f"REPO={repo!r}\nVERSION={tag!r}\nPLATFORM={target!r}\n")
        run(
            sys.executable,
            "-m",
            "PyInstaller",
            "--clean",
            *[
                flag
                for mod in (
                    "numpy",
                    "scipy",
                    "pandas",
                    "matplotlib",
                    "torch",
                    "IPython",
                )
                for flag in ("--exclude-module", mod)
            ],
            "--onefile",
            "--noconfirm",
            "--name",
            "OrbitCore",
            *(["--windowed", "--icon", "windows/Menu/Orbit.ico"] if windows else []),
            "app.py",
        )
    finally:
        info.write_bytes(previous)
    stage = Path("dist/package")
    stage.mkdir(parents=True, exist_ok=False)
    core = Path("dist") / ("OrbitCore.exe" if windows else "OrbitCore")
    run(str(core.resolve()), "--self-test")
    shutil.copy2(core, stage)
    for file in ["README.md", "LICENSE"]:
        shutil.copy2(file, stage)
    (stage / "version.txt").write_text(tag + "\n")
    if windows:
        shutil.copytree("windows/Menu", stage / "Menu")
        run(
            str(
                Path(os.environ["WINDIR"])
                / "Microsoft.NET/Framework64/v4.0.30319/csc.exe"
            ),
            "/target:winexe",
            r"/win32icon:windows\Menu\Orbit.ico",
            r"/out:dist\package\Install.exe",
            r"windows\Launcher.cs",
        )
        run(
            sys.executable,
            "-m",
            "ziglang",
            "cc",
            "-shared",
            "windows/menu.cpp",
            "-o",
            "dist/package/Menu/Menu.dll",
            "-O2",
            "-fno-exceptions",
            "-fno-rtti",
            "-lshlwapi",
            "-lole32",
            "-luuid",
            "-lshell32",
            "-Wno-dll-attribute-on-redeclaration",
        )
        for extra in ["Menu.pdb", "Menu.lib"]:
            (stage / "Menu" / extra).unlink(missing_ok=True)
    elif linux:
        for script in Path("linux").glob("*.sh"):
            run("/bin/bash", "-n", str(script))
            shutil.copy2(script, stage)
            (stage / script.name).chmod(0o755)
        shutil.copy2("windows/Menu/150.png", stage / "orbit.png")
    else:
        for f in Path("mac").glob("*"):
            shutil.copy2(f, stage)
        (stage / "Install.command").chmod(0o755)
        run("/bin/bash", "-n", "mac/Install.command")
        run("/usr/bin/osacompile", "-o", "dist/Test.app", "mac/Launcher.applescript")
    with zipfile.ZipFile(
        f"dist/OrbitConvert-{target}.zip", "w", zipfile.ZIP_DEFLATED
    ) as archive:
        for f in stage.rglob("*"):
            if f.is_file():
                archive.write(f, f.relative_to(stage))


if __name__ == "__main__":
    package()
