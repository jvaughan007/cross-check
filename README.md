# Cross-Check

One of the cells in your spreadsheet is wrong. Cross-Check finds it, shows you why, and hands you the fix.

**[Website](https://cross-check-vert.vercel.app/)** · **[Open the app](https://cross-check-vert.vercel.app/app.html)**

[![Cross-Check](img/share.jpg)](https://cross-check-vert.vercel.app/)

## Try it in a minute

1. Open the app. An example workbook with planted mistakes is already loaded.
2. Click a red finding. You see the cell, its neighbors, and what gave it away.
3. Approve the fix, then save a corrected copy. The original is never touched.
4. Drop in your own `.xlsx`. It is read in your browser and is not uploaded anywhere. If you choose to watch a file or set a cell aside, some row names and formulas are saved in that browser on that device.

## What it catches

- Numbers typed over a formula
- Formulas that point at the wrong row
- Totals that leave rows out
- Numbers stored as text
- Error cells and duplicate IDs
- Formulas that changed since the last time you checked the file

## How well it works

Tested on 161 real company workbooks that were held back while the checks were being built. Mistakes were planted in them, then counted.

| Test | Result |
| --- | --- |
| Number typed over a formula, in runs of matching formulas | 129 of 135 caught (96%) |
| Formula pointing at the wrong row, in runs of matching formulas | 125 of 133 caught (94%) |
| Total cut one row short | 67 of 75 caught (89%) |
| Mistake planted in any formula at all | 180 of 303 caught (59%) |
| "Likely wrong" flags that pointed at something really off | 21 of 28 (75%) |

The last row was graded by the AI model that helped build the tool, not by an outside reviewer. A one-of-a-kind formula has no neighbors to disagree with, which is why the fourth number is lower.

## How it is built

Plain HTML and JavaScript. No server, no build step, no account.

| File | What it does |
| --- | --- |
| `index.html` | The website |
| `app.html` | The app |
| `engine.js` | Finds the errors and traces what each one does to the totals. Runs in a browser or in Node |
| `fixer.js` | Writes approved fixes into a copy of the workbook and leaves the rest of the file alone |
| `vendor/` | [SheetJS](https://sheetjs.com) 0.18.5, Apache 2.0, reads the workbook |
| `test/live.js` | Runs the whole demo in a real browser |

## Run it yourself

```
npx serve .
```

## Status

A hackathon build. Pricing is on the site, but checkout is not connected.
