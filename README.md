# Excel cleaner

Upload a messy Excel or CSV file and get a clean one back, ready for a dashboard. Every change is listed, and the file never leaves your device.

**[Try it live](https://gantaswethanjali.github.io/excel_cleaner.html)**

![Excel cleaner showing a cleaned sample sales file](docs/preview.png)

## The problem

Analysts spend hours fixing the same things before they can build a dashboard: prices stored as text, three date styles in one column, `SUP02` and `sup-02`, copied rows, and blanks written as `NULL`, `N/A` or `unknown`.

## What it does

| Fixes by itself | Lists for a person to decide |
|---|---|
| Extra spaces and unwanted characters | Repeated IDs with different details |
| Numbers, dates and percentages stored as text | Totals that don't match quantity × price |
| `Yes`, `Y`, `1` and `TRUE` in one column | Unusually high or low values |
| The same name or code written in different ways | Invalid emails, phone numbers and discounts |
| Exact copies and total rows, which can be put back | Missing values |

It finds the table when there are titles and notes around it, works out the unique ID (including one made of two columns), and cleans every sheet in a workbook.

The download has the clean data, the rows removed, what needs checking and what changed.

## How it decides

- **It never guesses amounts.** Blanks are filled only if you turn on a repair, and only from what the file itself shows.
- **Nothing is thrown away.** Removed rows are kept on their own sheet, with the reason.
- **Rules are general.** For example, each date separator is judged on its own, because a file can hold `25/01/2024` from one system and `01-25-2024` from another.

## Testing

`npm install && npm test` runs:

- **Known answers:** 300 made-up HR, hospital, school, stock and bank tables, about 200,000 cells, are spoiled at random, cleaned and compared with the correct version.
- **Characters:** checks that `C#`, `AT&T`, `O'Brien` and Telugu text survive, then runs 1,500 random sheets to look for crashes.

These tests cover the kinds of mess I thought of. Real files will bring others.

## Limits

- One table per sheet, with column names in one row
- Files up to 20 MB, with no password
- Formulas are saved as their values

## Built with

Plain JavaScript, HTML and CSS, and [SheetJS](https://sheetjs.com) to read and write Excel files. I set the rules and tested them on messy files, and used AI to help write the code.

## Licence

Copyright © 2026 Swethanjali Ganta. All rights reserved. See [LICENSE](LICENSE).
