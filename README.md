
[1]: https://badgen.net/coveralls/c/github/litejs/xlsx
[2]: https://coveralls.io/r/litejs/xlsx
[3]: https://badgen.net/packagephobia/install/@litejs/xlsx
[4]: https://packagephobia.now.sh/result?p=@litejs/xlsx
[5]: https://badgen.net/badge/icon/Buy%20Me%20A%20Tea/orange?icon=kofi&label
[6]: https://www.buymeacoffee.com/lauriro


LiteJS Xlsx &ndash; [![Coverage][1]][2] [![Size][3]][4] [![Buy Me A Tea][5]][6]
===========

Lightweight (<10KB) XLSX file creator for Browser and Node.js.

Why?  
Sometimes you just want to add `Download as Excel` button next to `Download as csv`.  
Sometimes you just want to send a simple xlsx with email without adding 30MB of packages.

Examples
--------

```javascript
const { createXlsx } = require("@litejs/xlsx");
const fileAsUint8Array = await createXlsx({
    styles: {
        My1: {
            font: { sz: 15, name: "Calibri" },
            fill: "FFFF00",
        },
    },
    sheets: [
        {
            name: 'Products',
            freeze: { rows: 1, cols: 0 },
            cols: '20,10,10', // Simple column widths
            data: [
                ['Apple', 1.99, 10],
                ['Banana', 0.99, 15],
                ['Orange', 2.49, 8],
                ['Totals', '=SUM(B1:B3)', {style: 'bold', value: '=SUM(C1:C3)'}]
            ]
        },
        {
            name: 'Types',
            cols: '20,40',
            data: [
                ['true', true],
                ['false', false],
                ['Default Date', new Date(1514900750001)],
                ['Datetime', { format: 'datetime', value: new Date(1514900750001) }],
                ['Date', { format: 'date', value: new Date(1514900750001) }],
            ]
        },
        {
            name: 'Styles',
            data: [
                [{ style: 'My1', value: 'Cell with custom stype'}, 1],
                { height: 25, data: ['Row with custom height', 2] },
            ]
        },
    ]
})
```

Styles accept an `alignment` object, for example
`{ alignment: { vertical: "center", wrapText: true } }`.
Alignment is preserved when a cell also uses a date or datetime format.

Sheets accept `mergeCells: ["A1:D1", "B2:D2"]` to merge cell ranges.
Place the value in the top-left cell of each range.

To export untrusted text, set `formulas: false` on the workbook.
Strings starting with `=` are then literal text, including styled cells.
The default retains formula detection for existing workbooks.
For one cell, use `text` instead of `value`: `{ style: "bold", text: "=SUM(C1:C3)" }`.

## Contributing

Follow [Coding Style Guide](https://github.com/litejs/litejs/wiki/Style-Guide),
run tests `npm install; npm test`.


> Copyright (c) 2025-2026 Lauri Rooden &lt;lauri@rooden.ee&gt;  
[MIT License](https://litejs.com/MIT-LICENSE.txt) |
[GitHub repo](https://github.com/litejs/xlsx) |
[npm package](https://npmjs.org/package/@litejs/xlsx) |
[Buy Me A Tea][6]

