# The Accountant
Personal finance tracker. All data stays in a local Excel file, one sheet per year.

## Run
Open `index.html` in Chrome or Edge, then **Open Excel file** (try `sample/sample_db.xlsx`, made-up figures).

## Change dropdown choices
Edit `config.js` and reload.

## Files
`app.js` logic and views, `styles.css` design, `config.js` choices, `lib/` ExcelJS 4.4.0 (MIT).

## Desktop app (needs Node.js)
    npm install --save-dev electron electron-builder
    npm start
    npm run dist
