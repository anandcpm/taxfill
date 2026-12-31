# TaxFill

TaxFill prepares monthly figures for North Carolina sales and use tax and Wake County prepared food and beverage tax.

Open `index.html` in a browser. The page starts with an illustrative example and the current month. Enter the business name, reporting period, net sales, and the three amounts collected. Review the totals, then print or download the Excel workbook. Reset example restores the four amounts.

The calculations and workbook generation run locally. The References section links to filing portals and rate information.

## Development

The initial source comes from the final TaxFill HTML mockup. The workbook template is embedded in `app.js`. The example inputs should produce $850 for NC and $10 for Wake County.

Format and check the source with Prettier 3 using the repository settings.

```sh
npx prettier@3 --write index.html styles.css app.js
npx prettier@3 --check index.html styles.css app.js
```
