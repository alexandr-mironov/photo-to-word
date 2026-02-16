# README [[ru]](README_ru.md)

# PhotoToWord 📸 → 📄

A simple Windows utility that converts a folder of photos into a Word document with EXIF metadata. Each photo appears on a separate landscape-oriented page with its camera settings displayed below.

## 🎯 Purpose

This application serves as a **practical example** of integrating several Python libraries to solve a common task:
- Processing image files in a folder
- Extracting EXIF metadata from photos
- Creating formatted Word documents
- Building a standalone Windows executable

## ✨ Features

- **Drag & Drop** - Simply drag a folder onto the executable
- **Command Line Support** - Full CLI integration
- **Automatic Formatting** - Each photo on its own landscape page
- **EXIF Extraction** - Camera model, date, lens, exposure settings, and more
- **Smart Image Scaling** - Automatically resizes images to fit the page with EXIF data
- **No Microsoft Word Required** - Creates .docx files directly

## 📋 Requirements (for development)

- Python 3.8+
- [python-docx](https://python-docx.readthedocs.io/) - Create and modify Word documents
- [Pillow (PIL)](https://python-pillow.org/) - Image processing
- [exifread](https://github.com/ianare/exifread) - Read EXIF metadata
- [PyInstaller](https://pyinstaller.org/) - Create standalone executable

## 🚀 Quick Start

### For Users (No Python needed)

1. Download the latest `PhotoToWord.exe` from [Releases](https://github.com/alexandr-mironov/photo-to-word/releases)
2. Drag any folder with photos onto the .exe file
3. Wait for processing - a Word document will appear in the same folder

### For Developers

```bash
# Clone the repository
git clone https://github.com/alexandr-mironov/photo-to-word.git
cd photo-to-word

# Install dependencies
pip install -r requirements.txt

# Run directly
python src/main.py "C:\path\to\photos"

# Build your own executable
python scripts/build_exe.py
```
## 📖 Usage Examples

### Drag & Drop (Easiest)

1. Open File Explorer
2. Select a folder with photos
3. Drag it onto PhotoToWord.exe
4. Done! 📄

### Command Line

```bash
# Process current folder
PhotoToWord.exe

# Process specific folder
PhotoToWord.exe "C:\Users\Name\Pictures\Vacation"

# Save with custom name
PhotoToWord.exe "C:\Photos" --output "C:\Reports\vacation_photos.docx"

# Verbose output
PhotoToWord.exe "C:\Photos" --verbose
```

## 🖼️ Output Format

For each photo, the Word document includes:
- Photo number and filename
- Resized image (optimally scaled to fit)
- EXIF data table with:
    - Camera model & manufacturer
    - Shooting date 
    - Lens information 
    - Focal length, aperture, shutter speed, ISO
    - And more...

## 🛠️ How It Works

1. Scans the folder for image files (.jpg, .jpeg, .png, .tiff, .bmp)
2. Extracts EXIF metadata using exifread/Pillow 
3. Calculates optimal image size to fit on a landscape page with metadata 
4. Creates a Word document using python-docx 
5. Formats each photo on a separate page with aligned metadata

## 📁 Project Structure

```text
photo-to-word/
├── src/ # Source code
│ ├── main.py # Entry point
├── scripts/ # Build and utility scripts
│ └── build_exe.py # Create executable
├── requirements.txt     # Python dependencies
├── README.md           # This file
└── icon.ico            # Application icon (optional)
```
## 🎓 Learning Points

This project demonstrates:
- Working with filesystem in Python 
- Image processing with Pillow 
- EXIF metadata extraction 
- Document generation with python-docx 
- Creating Windows executables with PyInstaller 
- Command-line argument parsing 
- Error handling and logging

## 📝 License

MIT License - feel free to use, modify, and distribute.

## 🤝 Contributing

Contributions are welcome! Feel free to:
- Report bugs 
- Suggest features 
- Submit pull requests

## ⚠️ Known Limitations

- Processes only local folders (no network paths in drag & drop)
- Maximum image size limited by available memory 
- Some RAW formats not supported

#### Made with ❤️ using Python
