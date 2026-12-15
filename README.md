# Liên Hoa Kinh Thư

Kinh sách Tịnh Độ, ấn tống lưu thông. A free website for reading Pure Land books online and downloading print-ready PDFs.

The live site is served by GitHub Pages from the `docs/` folder.

## Adding a new book

1. Make a folder `books/<short-name>/` (lowercase, dashes, no accents), for example `books/a-di-da/`.
2. Put these files in it:
   - `book.docx`: the book in Word.
   - `cover.jpg`: the front cover.
   - `print-A5.pdf` (recommended): the PDF exported from Word with **File › Save as › PDF**. If it is missing, the build makes one with LibreOffice.
3. Add an entry for the book to `books.json` (copy the existing one and change the text).
4. Run the build and commit the result:

   ```
   pip install python-docx pypdf
   python3 tools/build.py
   ```

The build reads the Word file to make the online reader (chapters are found from centred, bold, all-caps headings) and makes the A4 large-print PDF from the A5 PDF.
