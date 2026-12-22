# Pháp Thí Lưu Thông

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
If the book folder has `print-A4.docx` or `print-A6.docx`, those Word files are turned into the A4 and A6 downloads the same way. A PDF exported from Word and saved as `final-A4.pdf`, `final-A5.pdf` or `final-A6.pdf` is used as it is instead (best, because it keeps Word's exact page numbers).

A B5 edition (176 × 250 mm) is offered when the book folder has `final-B5.pdf`.

If the book folder has a `listen.html`, it is published at `kinh/<slug>/nghe/` unchanged, and a "Nghe đọc kinh" button links to it.

The picture at the top of the home page is `static/banner.jpg`. Replace it with another picture of the same name to change it.

## Translations of the online reader

The English page of a book shows the translation in `books/<slug>/en/*.json` when those files exist.
Each file maps a section id (for example `pham-6`) to `{"title": ..., "sub": ..., "blocks": [...]}`.
`blocks` has one HTML string per paragraph of the Vietnamese section, in the same order, with `null` where the Vietnamese has a picture.
A section whose block count does not match stays in Vietnamese, and the build prints a warning.
The PDFs are always the Vietnamese book.
