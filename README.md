[README.md](https://github.com/user-attachments/files/36590424/README.md)
# Quiz Table to Picture

A small Python tool that turns the quiz tables in an Excel sheet into clean pictures and files each one in the right folder, automatically.

![Example output](docs/example_output.png)

## The problem

I write daily multiple-choice quizzes for two exam series (10 questions for one, 5 for the other). Every quiz has a table in Excel with the topic and answer for each question, and my staff need a picture of that table to mark the papers.

I used to take screenshots, crop them, group them and send them on WhatsApp by hand, every day. This tool replaces that.

## What it does

- Finds every quiz table in the sheet by looking for the green `STAFF / ANSWER / LESSON / CHECKING` header.
- Reads the quiz name next to each table, for example `2027 Quiz 421`.
- Draws the table as a PNG that looks like the Excel table.
- Saves it as `<series>/<number>/<number>.png`, so `2027 Quiz 421` goes to `2027/421/421.png`.

### Safety checks (the part I care about most)

- **Series never mix.** Run it for `--series 2027` or `--series 2028` and the other series is not touched.
- **Only the latest week.** Tables are grouped under yellow date bands (like `Dec 14-20`). By default only the newest band is processed, so old pictures are never overwritten.
- **Unfinished tables are skipped.** If any `ANSWER` cell is blank, no picture is made, so a half-filled table cannot replace a good one.
- **No stray folders.** If the number folder doesn't exist, it warns instead of creating one.
- **Preview mode** shows what would be saved and writes nothing.
- It reads a temporary copy of the Excel file, so Excel and Google Drive are never disturbed.

## Try the demo

The `demo` folder has a fake sheet with fake names and topics.

```bash
pip install -r requirements.txt
python quiz_pics.py --root demo --preview     # see what would happen
python quiz_pics.py --root demo               # make the pictures
```

Example output:

```
Date band: Dec 14-20   (add --all for every week)

saved  2028 Quiz 136  ->  demo/2028/136/136.png
saved  2027 Quiz 413  ->  demo/2027/413/413.png
saved  2027 Quiz 414  ->  demo/2027/414/414.png

Saved 3 picture(s).

Needs your attention:
  - 2028 Quiz 137: answers not all filled in yet, skipped
```

Other options: `--series 2027`, `--band "Dec 7-13"`, `--all`, `--force`.

## Use it on your own sheet

1. Install Python and run `pip install -r requirements.txt` (on Windows, `Install_Once.bat` does this).
2. Keep your Excel file as `Orders Main.xlsx` in a folder that also holds the `2027` and `2028` folders, each with one subfolder per quiz number.
3. Put `quiz_pics.py` and the `.bat` files in a subfolder of that folder (mine is called `Order pics`). The script finds the Excel file one level up.
4. Each table needs its name (like `2027 Quiz 421`) in a cell to its left, and a yellow row above each week with the date range.
5. Double-click `Make_2027_Pictures.bat` or `Make_2028_Pictures.bat`.

To change the colours or turn the polished look off, edit the `LOOK OF THE PICTURE` block at the top of `quiz_pics.py`.

## Built with

Python, [openpyxl](https://openpyxl.readthedocs.io) to read the Excel file, and [Pillow](https://python-pillow.org) to draw the pictures.

I designed the workflow and the safety rules and tested it on my real sheets. The code was written with help from an AI assistant (Claude).

## Privacy

The real quiz sheet contains answer keys and staff names, so `.gitignore` blocks `.xlsx` and `.png` files. Only the fake demo sheet is included.
