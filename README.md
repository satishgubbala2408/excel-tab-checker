# Excel Tab Checker

Find hidden tabs and different job numbers in Excel files before you use them.

**[Open the tool](https://satishgubbala2408.github.io/excel-tab-checker/)** and press **Try sample files**.

![The tool shows a file with a hidden tab and a file with two job numbers](images/screenshot.png)

## Why I made it

I am a site engineer. Material lists come to us as Excel files, and people often make a new list by copying an old one. Two things go wrong:

- **A tab from the old job is still in the file, but hidden.** You do not see it, but a program that reads the file does, and it can add the old quantities to the new job.
- **One tab still has the job number of another job.** The file looks right until someone orders from it.

Both are hard to see by eye. This tool checks many files in one go.

## How to use it

1. Open the tool, or download this repository and double-click `index.html`.
2. Drop Excel files, or a whole folder, on the page.
3. Look at the files on top of the list. They have a hidden tab, different job numbers, or could not be read.

The tool looks for the words **Job No**, **Job Number** or **Job #** and takes the number after them. If your files use another word, such as **Project No**, type it in the box.

## Your files stay with you

The files are read inside your browser. The page has no server behind it, no tracking and no outside code, and a security rule in the page ([`index.html`](index.html)) stops it from sending data to other websites.

## What it can read

| File | Can it be checked? |
| --- | --- |
| `.xlsx`, `.xlsm` | Yes |
| `.xls` (Excel 95 to 2003) | Yes |
| `.xlsb` | No. Save it as `.xlsx` first |
| Files with a password to open | No. The tool tells you |
| Web pages or text saved with an Excel name | No. The tool tells you |

It shows a hidden tab even when that tab is there on purpose, for example a list for drop-down boxes. You decide if it is a problem. It does not find hidden rows or columns, and it never changes your file.

## For developers

Plain JavaScript with no dependencies and no build step.

| File | What it does |
| --- | --- |
| [`reader.js`](reader.js) | Reads the ZIP and XML of `.xlsx`, and the compound file and BIFF records of `.xls` |
| [`checker.js`](checker.js) | The two checks |
| [`app.js`](app.js) | The page |
| [`samples/`](samples) | Example files with made-up data |

Run the tests with Node.js 22 or newer:

```
node --test
```

I also compared the reader with [SheetJS](https://sheetjs.com) on more than 1,300 real Excel files. Tab names, hidden states, texts and numbers were the same in every file that could be opened.

## License

[MIT](LICENSE). Free to use and change.
