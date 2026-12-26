# Orbit Convert

Convert documents, compress PDF and DOCX files to a size limit, and arrange multiple documents into one PDF. Files are processed locally. The updater contacts GitHub only for release information and downloads.

## Install from Releases

Download the ZIP for your computer from this repository's **Releases** page. Extract the entire ZIP before installing. Skip the GitHub source-code archives unless you want to develop the app.

| Computer | ZIP ending | Open |
| --- | --- | --- |
| Windows 10/11, x64 | Windows-x64.zip | Install.exe |
| Apple Silicon Mac | macOS-arm64.zip | Install.command |
| Intel Mac | macOS-x86_64.zip | Install.command |

These builds are unsigned and the Mac build is not notarized. Only install a release you trust. System policy may block installation. Python is bundled. Install [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) in Applications on Mac or the default Program Files folder on Windows for Word-format conversions. Windows uses desktop Microsoft Word when installed.

**Windows** — Open Orbit Convert from Start or right-click a supported document and choose Convert. If Windows rejects the unsigned modern menu extension, use Show more options → Convert. In this case use Start for multi-file selection. The developer's original local prototype uses a separate menu registration.

**Mac** — The installer creates Orbit Convert in your user Applications folder. Launch it to select documents or drag files onto the app. Finder can also offer Open With → Other → Orbit Convert. Grant access to chosen folders if prompted.

## Use

- Pick a document to open the circular menu. Press Escape to cancel.
- Choose Compress on a PDF or DOCX and enter a maximum in KB or MB. Auto chooses a preset. Smaller limits can reduce image quality. If the limit cannot be reached, the original stays intact.
- Select several documents at launch, or choose Merge and add files. Reorder before saving. Copies go beside the first document. Existing files are preserved.
- Supported inputs include PDF, DOCX, DOC, RTF, ODT and TXT. PDF conversion extracts text. Scans require OCR elsewhere. Converting or compressing can change formatting and invalidate digital signatures.

## Automatic updates

Select Yes during installation to trust future releases from this repository. On launch, at most every six hours, the app checks the latest stable GitHub release. A newer version downloads in the background. Orbit checks its size and GitHub SHA-256 digest, stages the core, then switches the version used on your next launch. A network or validation failure leaves the previous version selected. GitHub account security matters because the digest and release come from the same publisher.

The launcher, installer and Explorer extension are separate from the app core. Changes to those components require a fresh installation. No service runs when the app is idle. To opt out, delete the file named automatic inside the installation folder.

- Windows installation folder — %LOCALAPPDATA%\OrbitDesktop
- Mac installation folder — ~/Library/Application Support/OrbitDesktop

The file current.txt selects a version folder. To roll back, close Orbit, disable updates and change current.txt to an existing earlier version such as v1.0.0. Old version folders remain available. Check update-error.txt if an update fails.

## Publish your first release

Use a public GitHub repository. Upload the contents of this project including the hidden .github/workflows/release.yml file at the repository root. Using Git or GitHub Desktop preserves hidden files. Do not upload local documents, build folders or credentials.

1. Push the code to the default branch. Enable Actions. Optionally run **Build and release Orbit Convert** manually for test artifacts with updates disabled.
2. Create and push a new tag from the project folder.

~~~sh
git tag v1.0.0
git push origin v1.0.0
~~~

3. Watch the Actions tab. When all three platforms pass, the workflow creates a public release with the three ZIPs. Send friends the repository's Releases link.
4. For each update commit and push the changes, then repeat with a higher tag such as v1.0.1. Use a new, increasing tag every time. Do not create a release in advance. A normal commit alone does not publish.

GitHub Actions embeds the repository and version. No personal token is shipped. Keep the repository public, protect tag creation, and review workflow changes before releasing. Do not rename release assets. Moving to a different repository may require reinstalling.

## Development

Use a clean Python 3.12 virtual environment with Tk. Install requirements using python -m pip install -r requirements.txt. On Windows install ziglang==0.13.0 for packaging. Run python -m unittest -v, python app.py and python package.py. Build in a fresh checkout on each OS. Local builds default to v0.0.0 without an update feed.

Before announcing a release, test installation, file selection, compression, merging and an upgrade between two tags on actual target machines. The unsigned Windows extension may require Developer Mode. The fallback works without it.

## License

GNU AGPL version 3. See LICENSE. Uses PyMuPDF and MuPDF from Artifex, python-docx, Pillow, certifi, PyInstaller and, on Windows, pywin32. The source for each release is available under the corresponding tag.
