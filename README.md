# Spreadsheet UI

A browser-based spreadsheet prototype built with React. It provides an editable grid, a small set of formulas and data-cleaning actions, basic cell formatting, and Excel workbook import.

**Live demo:** [Open the app](https://Suhassuresha.github.io/Web-Application-Mimicking-Google-Sheets/)

## Features

- Edit cells in a 10-row, 5-column starting grid; add or remove rows and columns.
- Enter basic arithmetic formulas and functions such as `SUM`, `AVERAGE`, `MAX`, `MIN`, `COUNT`, `MEDIAN`, and `MODE`.
- Use text helpers (`TRIM`, `UPPER`, `LOWER`) and range actions (`REMOVE_DUPLICATES`, `FIND_AND_REPLACE`).
- Apply bold, italic, font-size, and text-color styles to a selected cell.
- Import the first worksheet from a workbook file.

## Run locally

Requirements: Node.js and npm.

```bash
git clone https://github.com/Suhassuresha/Web-Application-Mimicking-Google-Sheets.git
cd Web-Application-Mimicking-Google-Sheets
npm install
npm start
```

The development server prints its local URL, usually `http://localhost:3000`.

## Build and deploy

```bash
npm run build
```

The repository is configured for GitHub Pages. To publish with the included `gh-pages` script, configure GitHub access and run:

```bash
npm run deploy
```

## Known limits

- The **Save** and **Create Chart** buttons are placeholders and do not currently save a workbook or create a chart.
- Workbook import reads the first sheet; export is not implemented.
- This is a small prototype, not a full spreadsheet compatibility layer. Formula syntax and cell-reference handling are limited to the implemented functions.

## Stack

React, `xlsx`, Chart.js dependencies, and CSS. The app is a client-side single-page interface; it has no backend or account storage.
