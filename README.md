[English](README.md) · [Tiếng Việt](README.vi.md)

# Shadrovert

A Windows document converter by Shadrowsily for Word, PDF and images. Export a Word report to PDF, combine receipt images into one document, or turn PDF pages into images for a presentation. Files are processed locally, and the interface is in Vietnamese.

## Convert from File Explorer

With the Windows 11 x64 integration installed, right-click a supported file, choose **Shadrovert** and select the target format. Start a conversion from its folder without opening the main application first.

For example, right-click **Report.docx**, choose **Shadrovert → Sang PDF**, then save the proposed **Report.pdf** beside the original. The progress window closes when the conversion finishes.

The Explorer menu handles one source file at a time. PDF-to-image conversion from this menu uses 300 DPI.

## Supported conversions

| Conversion | How it works |
| --- | --- |
| Word → PDF | Exports DOC or DOCX through desktop Microsoft Word to preserve document layout |
| PDF → Word | Produces DOCX. For PDFs identified as PowerPoint exports, it uses page backdrops with editable text boxes for available horizontal text |
| Images → PDF | Combines JPG, PNG, WebP, BMP, TIFF, GIF, JPEG 2000 or AVIF images, with controls to reorder pages |
| PDF → Images | Exports each page as PNG, JPEG, TIFF, BMP or WebP at 72, 150, 200, 300 or 600 DPI |

PDF-to-Word layout may change, especially with complex tables or missing fonts. Scanned PDFs need OCR before their text can be edited in Word.

## Run from source

Use Windows and Python 3.13 with Tkinter. Word-to-PDF conversion additionally requires desktop Microsoft Word, opened and configured at least once.

Open PowerShell in the repository directory.

~~~powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
~~~

Choose a conversion mode, select files with **Chọn tệp…**, then press **Chuyển đổi…** and choose an output location. For image collections, use **Lên** and **Xuống** to reorder pages. Select **Mở kết quả** when the conversion is complete.

## Package the application

Build a standalone executable with PyInstaller on Windows x64.

~~~powershell
.\.venv\Scripts\python.exe -m pip install pyinstaller==6.22.3
.\.venv\Scripts\python.exe -m PyInstaller --onefile --windowed --name ChuyenDoiTaiLieu --icon assets/app.ico --add-data "assets;assets" --collect-all pypdfium2_raw --collect-all pypdfium2 app.py
~~~

The executable is created at **dist/ChuyenDoiTaiLieu.exe**.

### Build the Windows 11 context menu

You need LLVM MinGW x64 and MakeAppx from the Windows SDK. Set the two variables below to your installed tool locations.

~~~powershell
$cxx = 'C:\path\to\x86_64-w64-mingw32-clang++.exe'
$makeappx = 'C:\path\to\MakeAppx.exe'

.\.venv\Scripts\python.exe -m PyInstaller --onedir --windowed --name ChuyenDoiTaiLieu --icon assets/app.ico --add-data "assets;assets" --collect-all pypdfium2_raw --collect-all pypdfium2 app.py
.\.venv\Scripts\python.exe explorer\build.py --cxx $cxx --makeappx $makeappx
.\.venv\Scripts\python.exe explorer\build_setup.py --cxx $cxx
~~~

Run **dist/CaiDat-Shadrovert.exe** and approve the administrator prompt to install the unsigned MSIX package you built. Uninstall it through **Settings → Apps → Installed apps → Shadrovert**.

## Source layout

| File | Responsibility |
| --- | --- |
| [app.py](app.py) | Tkinter interface and progress updates from conversion workers |
| [converter.py](converter.py) | Word COM, pdf2docx, img2pdf and PDFium conversions, with temporary output before final placement |
| [slide_docx.py](slide_docx.py) | Word pages reconstructed from PowerPoint PDFs using PyMuPDF and python-docx |
| [explorer_menu.py](explorer_menu.py) | Output selection and conversion progress for Explorer actions |
| [explorer/](explorer/) | C++ Explorer commands, installer, manifests and packaging scripts |
