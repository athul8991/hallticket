# Automated Hall Ticket Generator

Generates one PDF hall ticket per student from `data.xlsx` using
`front_reference.pdf` as the default front-page template (the newer design
supplied as a reference, which includes the extra **Class** row). The original
`front.pdf` is left untouched and can still be selected with `--pdf front.pdf`.
Each output is a clone of the chosen front page with the student values drawn
on top, followed by the static `back.pdf` page (when present).

## Requirements

Python 3.13 (also works on 3.10+) and the packages in `requirements.txt`:

```powershell
python -m pip install -r requirements.txt
```

The GUI uses Tkinter, which is included in the standard Windows Python
installer. It has a "Back Page PDF" selector; leaving it empty generates
front-only tickets.

## Usage

Command line (default files are `front.pdf`, `data.xlsx` and `output/`):

```powershell
python fill_pdf.py
python fill_pdf.py --pdf template.pdf --back back.pdf --excel students.xlsx --output tickets
python fill_pdf.py --back ""          # front page only (no back page)
python fill_pdf.py --preview          # one ticket, for layout checking
```

Desktop GUI:

```powershell
python fill_pdf.py --gui
```

## Excel columns

Required headers (case/whitespace differences are tolerated):

`Name`, `School Name`, `Hall Ticket No`, `School Code`,
`Participation Category`, `Category Code`, `Group Code`,
`In-charge Name`, `Organiser Name`.

An optional `Class` column (also accepted as `Call`) is supported; when
present, its value is printed on the extra Class row of `front_reference.pdf`.
Just add that column to your Excel sheet — no code change is needed.

Rows with a blank name or hall ticket number, and duplicate hall ticket
numbers, are skipped and reported. Blank cells in other columns are simply
left empty on the ticket. Existing output files are never overwritten — a
numeric suffix (`_1`, `_2`, ...) is added instead.

## Adjusting text positions

All coordinates live in the `FIELDS` table near the top of `fill_pdf.py`.
Each field stores:

- `x`, `y` — PDF points, bottom-left origin; `y` is the text baseline, set
  about 6 pt above the dotted line so values print above it
- `max_width` — available width before the font starts shrinking
- `font_size`, `min_font_size` — normal and smallest allowed size

Values were measured from the supplied A5 page (595.2 x 420.96 pt). To change
the layout, edit only that table; the processing code is independent of it.
The value font is Arial Bold at 12 pt (other bold Windows fonts, regular Arial
and reportlab Vera are fallbacks), so accented characters are supported. Long
values shrink automatically down to 5 pt and are truncated if necessary.
