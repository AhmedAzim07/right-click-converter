# Right-Click Converter

**Right-click a file in Windows Explorer → Convert to ▸ → pick a format.** The converted file lands right next to the original (`report.docx` → `report.pdf`). Nothing is ever overwritten: if the name is taken you get `report (1).pdf`.

## Why this exists

Converting a file usually means hunting for a website, uploading your stuff, and hoping for the best. This puts the conversion where you already are: the right-click menu. Everything runs locally on your PC.

- **Covers a lot:** video, audio, images, Office docs, PDFs, e-books, notebooks, data files, archives, fonts and more (full table below).
- **Only shows what works:** the menu is built from what's actually installed on your PC, so you never click a conversion that can't run.
- **Batch friendly:** select many files, right-click once.
- **No admin rights:** everything lives in your user profile.

## Quick start

1. Get the code: **Code ▸ Download ZIP** on this page and unzip it, or:
   ```
   git clone https://github.com/AhmedAzim07/right-click-converter.git
   ```
2. Double-click **`install.bat`**.

That's it. The installer:
- installs Python 3.12 with winget if you don't have it,
- installs the Python libraries listed in `requirements.txt`,
- offers to install the external programs with `winget`:
  - **FFmpeg**: all audio and video
  - **LibreOffice**: Office documents. If Microsoft Office is installed, it gets used first.
  - **7-Zip** (optional): `.rar`, `.iso`, `.cab`
  - **calibre** (optional): e-books
- copies the app to `%LOCALAPPDATA%\FileConverter\app` (so you can delete the unzipped folder afterwards),
- adds the menu, but only for the conversions that can actually run on your PC.

> **Windows 11:** the new compact menu hides menus like this one under **Show more options** (or **Shift + right-click**). At the end, the installer asks whether you want the classic full menu by default. You can switch later with `py install.py --classic-menu` or `--modern-menu`.

If you install a tool later (for example LibreOffice), run `py install.py --refresh` to add its conversions to the menu.

**Uninstall:** double-click `uninstall.bat`. Add `--purge` to also delete the settings and logs.

### Requirements

- Windows 10 or 11
- Python 3.9+ from [python.org](https://www.python.org/downloads/). The installer will set this up for you through winget if it's missing. The **Microsoft Store** version of Python does **not** work (Windows sandboxes its registry writes, so Explorer never sees the menu) and the installer will tell you so.
- Optional but recommended: [winget](https://learn.microsoft.com/windows/package-manager/) (ships with current Windows) so the installer can fetch FFmpeg, LibreOffice, etc.

> The right-click menu is Windows-only, but the conversion engine itself is plain Python. On other systems you can use `convert.py` from the command line, and `py install.py --preview` prints the menus it would build on any OS.

## What converts to what

| Category | From | To |
|---|---|---|
| **Video** | mp4 mkv avi mov webm wmv flv m4v mpg 3gp mts m2ts ogv vob asf f4v rmvb divx mxf | mp4 mkv mov avi webm wmv flv mpg **gif** |
| **Audio** (also extracts the audio from any video) | mp3 wav flac aac m4a ogg opus wma aiff ac3 amr ape wv mka m4b caf dts mp2 spx au | mp3 wav flac m4a aac ogg opus wma aiff ac3 |
| **Images** | png jpg webp bmp gif tiff ico tga psd heic avif svg ppm pcx dds icns jp2 qoi | png jpg webp bmp gif tiff ico avif **pdf** (gif/webp can also become mp4/webm) |
| **Word docs** | docx doc docm dotx odt rtf txt html wpd wps | pdf docx odt rtf doc txt html epub md tex (+ mobi azw3 with calibre) |
| **Spreadsheets** | xlsx xls xlsm xlsb ods csv tsv | pdf xlsx ods xls csv tsv json parquet html md |
| **Presentations** | pptx ppt pptm ppsx odp key | pdf pptx odp ppt |
| **PDF** | pdf | docx txt png jpg webp tiff (+ epub mobi azw3 with calibre) |
| **Notebooks / code** | ipynb ↔ py | ipynb → py html md docx pdf · py → ipynb |
| **Markup** | md rst tex org textile typ wiki | pdf docx html odt epub pptx rst tex txt ipynb md |
| **Data** | csv tsv xlsx json jsonl parquet feather | xlsx csv tsv json parquet html md |
| **Config** | json yaml toml | json yaml toml |
| **Archives** | zip 7z tar tgz gz bz2 xz (+ rar iso cab with 7-Zip) | zip 7z tar.gz |
| **E-books** (calibre) | epub mobi azw3 fb2 lit pdb cbz cbr … | epub mobi azw3 pdf docx txt fb2 |
| **Subtitles** | srt vtt ass ssa | srt vtt ass |
| **Fonts** | ttf otf woff woff2 | woff woff2 ttf/otf |
| **Drawings** | vsd vsdx odg cdr pub wmf emf | pdf png svg |

To see the exact list for your PC, run `py "%LOCALAPPDATA%\FileConverter\app\convert.py" --list`, or `--list docx` for a single type.

## Details worth knowing

- **Fast video remuxing.** If the video and audio can be copied into the new container as they are (for example h264 in `.mkv` → `.mp4`), the file is repackaged in seconds with no quality loss. Otherwise it's re-encoded: x264 CRF 20 for mp4, mov and mkv; VP9 + Opus for webm.
- **Multiple files.** You can select many files and convert them in one go. Two conversions run at the same time and the rest wait their turn. Change `max_parallel` in the settings to adjust this.
- **Progress and cancel.** A small window with a progress bar and a Cancel button appears for anything that takes more than about a second. Cancelling leaves no half-written files behind.
- **Errors** appear in a popup. Full details go to `%LOCALAPPDATA%\FileConverter\converter.log`.
- **Multi-page and multi-sheet output:**
  - a multi-page PDF converted to PNG/JPG produces a folder of pages,
  - an Excel file with several sheets converted to CSV gives one CSV per sheet,
  - the same file converted to JSON gives an object keyed by sheet name.
- **ipynb → py** writes the `# %%` cell format that VS Code, PyCharm, Spyder and jupytext all treat as cells. `%magic` and `!shell` lines are commented out. **py → ipynb** splits the script back into cells at `# %%` markers.
- **Markdown/notebook → PDF** goes through Word or LibreOffice, so you don't need LaTeX.

## Settings

Settings live in `%LOCALAPPDATA%\FileConverter\config.json`:

```json
{
  "max_parallel": 2,
  "prefer_office": true,
  "pdf_image_dpi": 150,
  "jpg_quality": 92,
  "webp_quality": 90,
  "video_crf": 20,
  "gif_fps": 12,
  "gif_max_width": 720
}
```

`prefer_office: false` makes LibreOffice take priority over Microsoft Office.

## Command line

```
py convert.py pdf "C:\docs\report.docx"
py convert.py mp3 song1.opus song2.opus
py convert.py --list
```

## How it works

| File | Role |
|---|---|
| `install.py` | Writes per-user registry keys under `HKCU\Software\Classes\SystemFileAssociations\.<ext>\shell\FileConverter`. Each menu item runs `pythonw convert.py <target> "%1"`. Also installs dependencies and copies the app to `%LOCALAPPDATA%`. |
| `convert.py` | Entry point the menu calls. Converts into a hidden staging folder next to the source, then moves the result into place without overwriting. Lock files cap how many conversions run at once. A small tkinter window shows progress. |
| `conversions.py` | The registry of conversions. Each handler is registered with `@conv(...)` and declares which backend it needs. When several handlers can do the same job, the lowest `priority` that's available wins. |
| `tools.py` | Finds FFmpeg / LibreOffice / 7-Zip / calibre, checks which Python backends are importable, and loads the settings. |

Because the menu is generated from the registry, **adding a conversion never means touching the installer**.

## Project structure

```
right-click-converter/
├── convert.py          # entry point used by the right-click menu and the CLI
├── conversions.py      # every supported conversion
├── tools.py            # tool discovery, backend checks, config
├── install.py          # installer / menu builder
├── install.bat         # double-click installer
├── uninstall.bat       # double-click uninstaller
├── requirements.txt    # Python dependencies
├── LICENSE
└── README.md
```

## Adding your own conversion

Every conversion is a small function in `conversions.py`:

```python
@conv(["heic"], ["jpg"], "heif", "Image")          # sources, targets, required tool, menu group
def my_handler(src, dst, ctx):
    ...                                            # write dst; ctx.run([...]) runs a program
```

After editing, run `py install.py --refresh`. You can check what the menu would look like without installing anything: `py install.py --preview`.

## Troubleshooting

| Problem | Fix |
|---|---|
| No "Convert to" in the menu on Windows 11 | Click **Show more options** or press **Shift + right-click**, or run `py install.py --classic-menu`. |
| Installer says you're using the Microsoft Store Python | Install Python from python.org (or `winget install Python.Python.3.12`) and run `install.bat` again. |
| A format you expected is missing | Install the tool it needs (FFmpeg, LibreOffice, 7-Zip, calibre), then run `py install.py --refresh`. |
| A conversion fails | The popup shows the error. Full details are in `%LOCALAPPDATA%\FileConverter\converter.log`. |

## Contributing

Bug reports and pull requests are welcome. If you add a conversion, keep the handler small, declare its backend honestly (so the menu hides it when the tool is missing), and run `py install.py --preview` to check the menu still looks right.

## License

[MIT](LICENSE)
