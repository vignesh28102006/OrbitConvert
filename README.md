![Orbit Convert cover with a document and an orbital ring.](.github/assets/project-cover.jpg)

# Orbit Convert

Convert documents, shrink a PDF or Word file to fit an upload limit, or combine several files into one PDF. Orbit Convert processes your documents on your computer and saves a new copy beside the original.

## Download

**Choose your computer below.** Each link downloads the latest release directly from GitHub. You don't need Python or a GitHub account.

| Computer | Download | Open after extracting |
| --- | --- | --- |
| Windows 10 or 11, 64-bit Intel or AMD | [**Download for Windows**](https://github.com/vignesh28102006/OrbitConvert/releases/latest/download/OrbitConvert-Windows-x64.zip) | `Install.exe` |
| Mac with an Apple M-series chip | [**Download for Apple silicon**](https://github.com/vignesh28102006/OrbitConvert/releases/latest/download/OrbitConvert-macOS-arm64.zip) | `Install.command` |
| Mac with an Intel processor | [**Download for Intel Mac**](https://github.com/vignesh28102006/OrbitConvert/releases/latest/download/OrbitConvert-macOS-x86_64.zip) | `Install.command` |
| Linux desktop, 64-bit Intel or AMD | [**Download for Linux**](https://github.com/vignesh28102006/OrbitConvert/releases/latest/download/OrbitConvert-Linux-x86_64.zip) | [Run the installer](#linux) |

**Unsure which Mac you have?** Open **Apple menu → About This Mac**. Choose Apple silicon if you see an Apple M-series chip, or Intel Mac if you see an Intel processor.

[Latest release and download files](https://github.com/vignesh28102006/OrbitConvert/releases/latest) · [How to use](#how-to-use) · [Troubleshooting](#troubleshooting) · [Automatic updates](#automatic-updates)

> **Before installing**
> The installers are unsigned and the Mac build is not notarized. Your computer may warn you or block installation. Only install a release you trust. If a managed computer blocks it, contact your administrator.

## Installation

### Windows

1. Open **Downloads**, right-click the Orbit Convert ZIP and choose **Extract All → Extract**.
2. Open the extracted folder and double-click **Install.exe**. Keep the other files in that folder during setup.
3. Choose **Yes** for automatic updates or **No** to update manually.
4. Open **Start → Orbit Convert** and select a document. You can also right-click a document in File Explorer and choose **Convert**. If it isn't visible, choose **Show more options → Convert**.

### Mac

1. Open **Downloads** in Finder and double-click the ZIP if your browser hasn't already extracted it.
2. Open the extracted folder and double-click **Install.command**. A Terminal window opens during installation.
3. Choose whether to enable automatic updates. Orbit Convert opens when setup finishes.
4. To use it again, press **Shift + Command + G** in Finder, enter `~/Applications` and open **Orbit Convert**. You can also drag files onto the app.

### Linux

This build targets **Ubuntu 24.04 x86_64** and compatible Linux desktops with X11 or XWayland. Run `uname -m` to check your architecture. ARM devices and older Linux distributions are not covered by this build.

1. Download the Linux ZIP and extract it. Open the folder containing `install.sh`.
2. Right-click the folder background, choose **Open in Terminal**, and run the following command as your normal user.

~~~bash
bash install.sh
~~~

3. Type **y** to enable automatic updates or press **Enter** to leave them off.
4. Search for **Orbit Convert** in Applications. You can also right-click a document, choose **Open With**, and select **Orbit Convert**. The installer leaves your default file associations unchanged.

For Word conversions on Ubuntu, install LibreOffice Writer from App Center or run `sudo apt install libreoffice-writer`. Orbit itself installs without administrator access.

### When do I need Word or LibreOffice?

PDF compression, DOCX compression, merging PDFs, and extracting PDF text to TXT or DOCX work without an office suite. To convert a Word document to PDF or include it in a merge, use desktop Microsoft Word on Windows or install [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) in the default location on Windows, in **Applications** on Mac, or through your Linux package manager.

## How to use

<img align="right" src="docs/convert-menu.png" width="230" alt="Circular menu for a PDF with Word, Text, Rich Text, OpenDoc, Compress and Merge options">

### Convert a document

Open one **PDF, DOCX, DOC, TXT, RTF or ODT** file. Select an output format from the circle. Press **Esc** to close it.

For example, open `Report.pdf` and click **DOCX** to create `Report.docx` in the same folder. If a file with that name already exists, Orbit adds a number to the new copy.

PDF conversion extracts editable text. Images and complex layouts may be lost. Scanned pages need text recognition (OCR) first.

<br clear="right">

### Compress a PDF or DOCX to fit an upload limit

1. Open the file and choose **Compress**.
2. For a 500 KB upload limit, enter **500** and select **KB**. For a 1.5 MB limit, enter **1.5** and select **MB**.
3. Click **Compress** to use your limit or **Auto** to let Orbit choose a preset.
4. Check the before-and-after sizes. The new copy has **- Compressed** in its name.

The target is a maximum. A smaller limit can reduce image quality. If Orbit cannot meet your limit, it reports the smallest size it found and saves no oversized copy.

### Merge documents into one PDF

1. Open Orbit Convert and select multiple files using **Ctrl** on Windows or Linux, or **Command** on Mac. You can also start with one file and choose **Merge → + Add**.
2. Select a file and use **Up** or **Down** to change the order. **Remove** takes it out of the list without deleting the original.
3. Click **Merge PDF**. The combined PDF is saved beside the first file in the list, with **- Merged** in its name.

Keep the original of any digitally signed document. Editing or converting a signed file can invalidate its signature.

## Troubleshooting

| Problem | What to try |
| --- | --- |
| I downloaded a folder of code. | Use a [download link above](#download). GitHub's **Code → Download ZIP** and **Source code** links contain the project files. |
| I can't find Convert on Windows. | Try **Show more options → Convert**. You can always open **Orbit Convert** from Start and select files there. |
| I can't find the app on Mac. | In Finder, press **Shift + Command + G** and enter `~/Applications/Orbit Convert.app`. |
| The Linux menu entry is missing. | Sign out and back in, or launch `~/.local/share/OrbitDesktop/orbit-convert` from a terminal. |
| The installer can't find a file. | Extract the whole ZIP into a fresh folder and start the installer from there. |
| Word conversion fails. | Check that the [office suite](#when-do-i-need-word-or-libreoffice) is installed and opens the source file. |
| A PDF has no readable text. | Check for blank pages. If the PDF is a scan, run OCR before converting it. |
| Compress is missing. | Compression is available for PDF and DOCX. Convert older DOC files to DOCX first. |

Still stuck? [Report an issue](https://github.com/vignesh28102006/OrbitConvert/issues/new) with your operating system, Orbit version, file type and error message. Leave private documents and personal details out of public reports.


## Automatic updates

Select Yes during installation to trust future releases from this repository. On launch, at most every six hours, the app checks the latest stable GitHub release. A newer version downloads in the background. Orbit checks its size and GitHub SHA-256 digest, stages the core, then switches the version used on your next launch. A network or validation failure leaves the previous version selected. GitHub account security matters because the digest and release come from the same publisher.

The launcher, installer and Explorer extension are separate from the app core. Changes to those components require a fresh installation. No service runs when the app is idle. To opt out, delete the file named automatic inside the installation folder.

- Windows installation folder — %LOCALAPPDATA%\OrbitDesktop
- Linux installation folder — `~/.local/share/OrbitDesktop`
- Mac installation folder — ~/Library/Application Support/OrbitDesktop

The file current.txt selects a version folder. To roll back, close Orbit, disable updates and change current.txt to an existing earlier version such as v1.0.0. Old version folders remain available. Check update-error.txt if an update fails.

## For contributors

### Publishing a release from your own fork

Use a public GitHub repository. Upload the contents of this project including the hidden .github/workflows/release.yml file at the repository root. Using Git or GitHub Desktop preserves hidden files. Do not upload local documents, build folders or credentials.

1. Push the code to the default branch. Enable Actions. Optionally run **Build and release Orbit Convert** manually for test artifacts with updates disabled.
2. Create and push a new tag from the project folder.

~~~sh
git tag v1.0.0
git push origin v1.0.0
~~~

3. Watch the Actions tab. When all four builds pass, the workflow creates a public release with four ZIPs. Send friends the repository's Releases link.
4. For each update commit and push the changes, then repeat with a higher tag such as v1.0.1. Use a new, increasing tag every time. Do not create a release in advance. A normal commit alone does not publish.

GitHub Actions embeds the repository and version. No personal token is shipped. Keep the repository public, protect tag creation, and review workflow changes before releasing. Do not rename release assets. Moving to a different repository may require reinstalling.

### Development

Use a clean Python 3.12 virtual environment with Tk. Install requirements using python -m pip install -r requirements.txt. On Windows install ziglang==0.13.0 for packaging. Run python -m unittest -v, python app.py and python package.py. Build in a fresh checkout on each OS. Local builds default to v0.0.0 without an update feed.

Before announcing a release, test installation, file selection, compression, merging and an upgrade between two tags on actual target machines. The unsigned Windows extension may require Developer Mode. The fallback works without it.

## License

GNU AGPL version 3. See [LICENSE](LICENSE). Uses PyMuPDF and MuPDF from Artifex, python-docx, Pillow, certifi, PyInstaller and, on Windows, pywin32. The source for each release is available under the corresponding tag.
