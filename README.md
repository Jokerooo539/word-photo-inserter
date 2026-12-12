# Add Desktop photos to the Nachinola Word template

This Windows Python script places photos from your Desktop's `img` folder into the item rows of `RB- Nachinola.docx`. It saves the finished copy as `RB.docx` on the Desktop and leaves the original template alone.

The script replaces sample photos in the `Description Of Item` column, keeps the row text, and adds item rows before TOTAL when there are more photos than existing item rows. Photos are placed in filename order; names like `01-shutters.jpg` help control their order. Supported formats: JPG/JPEG, PNG, BMP, GIF, TIF/TIFF.

## Setup

Install Python 3, then open PowerShell in this project folder and run:

```powershell
py -m pip install -r requirements.txt
```

## Run

```powershell
py insert_photos_into_word.py
```

The template and `img` folder should be on the Desktop. The script checks image files and reports an error if a required path is missing.
