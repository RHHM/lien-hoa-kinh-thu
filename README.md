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

## Music

`static/nhac-niem-phat.mp3` is an original calm piece (drone, singing bowls and a soft flute line following the rhythm of "Na-mô A-di-đà Phật"), made for this site and free to use. It starts on the visitor's first click, tap or key press, and the music button turns it off. To use a different recording, replace that file with another MP3 of the same name that you have the right to share.

## Translations of the online reader

The English page of a book shows the translation in `books/<slug>/en/*.json` when those files exist.
Each file maps a section id (for example `pham-6`) to `{"title": ..., "sub": ..., "blocks": [...]}`.
`blocks` has one HTML string per paragraph of the Vietnamese section, in the same order, with `null` where the Vietnamese has a picture.
A section whose block count does not match stays in Vietnamese, and the build prints a warning.
The PDFs are always the Vietnamese book.
