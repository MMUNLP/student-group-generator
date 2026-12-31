# Student group generator

A local web dashboard that splits students into random project groups and shows the result to the class.

## Author

Xia Cui (x.cui@mmu.ac.uk)

## Run

```
pip install -r requirements.txt
python app.py
```

Or double-click `start.bat`. The dashboard opens at http://127.0.0.1:8765 (use `--port` to change it).

## Use

1. Choose a participant CSV or Excel (`.xlsx`) file. It can contain either:
   - `Surname/Name` (surname first) and `Username` columns, or
   - `First name`, `Last name`, and `Username` or `Email address` columns.
   Grade columns are not required.
2. Set the number of students per group and press **Generate groups**.
3. Press **Presentation mode** before showing the screen. Press Esc to leave it.
4. **Download Excel** or **Download PDF** saves `First name, Last name, Student ID, Email address, Group`.
   Each group is color-coded consistently within the output.

The group size is a maximum. Sizes differ by at most one, e.g. 88 students at 6 gives 13 groups of 6 and 2 of 5.

The email address is taken from `Email address` when present, otherwise `Username`.

## Student data

The server only listens on this computer and writes no student data to disk. The current groups are kept
in the browser's local storage so a page refresh does not lose them; press **Clear** to remove them.

## Tests

```
python -m unittest discover -s tests -t .
```

## License

This project is released under the [MIT License](LICENSE).
