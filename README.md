# docx

[![BloodPkg](https://bloodpkg.org/badge/sv1ffff/docx.svg)](https://bloodpkg.org/pkg/sv1ffff/docx/)

Write a real Word document from Blood: headings, paragraphs with bold and
italic runs, bullet and numbered lists, tables and page breaks.

## How it works

A `.docx` file is a ZIP archive of XML parts. This package builds those parts
and zips them with Blood's own `zip` package, so there is no C library, no
Office install and no template file to ship. The output opens in Word,
LibreOffice, Google Docs and Pages.

The parts it writes:

| Part | What it is |
| --- | --- |
| `[Content_Types].xml` | tells the reader what each part is |
| `_rels/.rels` | points at the main document |
| `word/document.xml` | the text, lists and tables |
| `word/_rels/document.xml.rels` | points at the styles and numbering |
| `word/styles.xml` | title, three heading levels, default font |
| `word/numbering.xml` | one bullet list and one numbered list |
| `docProps/core.xml` | title and author shown in file properties |

Everything is built in memory. `to_bytes` gives you the bytes, which is what a
web handler returns, and `save` writes them to a path.

## Install

```blood
Package {
    name: "reports"
    entry: "reports.main"
    deps: [
        Dep { name: "docx", source: .Git { url: "https://github.com/sv1ffff/docx", tag: "v0.1.0" } }
        Dep { name: "zip", source: .Blood }
    ]
}
```

Then `blood pkg lock`. Writing to disk needs the `std.sys.Fs` capability.

## Example

This is the whole program. Put it in `main.blood`, run `blood run`, and
`report.docx` appears next to it.

```blood
namespace reports

pub fn main() -> u8 needs { std.sys.Fs } fails { std.sys.IoError, docx.Error } {
    let d = docx.Document.new()
    d.meta("Monthly report", "Saif Fikry")

    d.title("Monthly report")
    d.paragraph("Revenue by region, March.")

    d.heading(1, "Numbers")
    let headers = Vec.new<str>()
    headers.push("Region")
    headers.push("Revenue")
    let rows = Vec.new<Vec<str>>()
    let egypt = Vec.new<str>()
    egypt.push("Egypt")
    egypt.push("1200")
    rows.push(egypt)
    d.table(headers, rows)

    d.heading(2, "Notes")
    d.bullet("Prices are in euros")
    d.numbered("Send to the accountant")

    let runs = Vec.new<docx.Run>()
    runs.push(docx.Run.plain("Prepared "))
    runs.push(docx.Run.bold("automatically"))
    d.rich(runs)

    d.save("report.docx")?
    0
}
```

The package's own `example.blood` is the same document as a function, and a
test builds it on every run.

## What you get

- `Document`: `new`, `meta(title, author)`, `title`, `heading(level, text)`,
  `paragraph`, `rich(runs)`, `bullet`, `numbered`, `table(headers, rows)`,
  `page_break`, `to_bytes`, `save`.
- `Run`: text plus `bold`, `italic`, `underline` flags, all defaulting to false,
  so `Run { text: "hi" }` is a plain run. `Run.plain`, `Run.bold` and
  `Run.italic` are shortcuts.
- `esc`: the XML escaping used on every piece of text. It scans for ASCII
  characters, so Arabic, Chinese and emoji pass through byte for byte.

A table with more columns than a row has values pads the missing cells instead
of producing a broken file. A table with no headers produces nothing at all.

## Tests

16 tests, `blood test`. No network, no Office install, nothing on disk except
one archive held in memory. They cover the archive structure, the seven parts,
XML escaping, Arabic text, heading levels, list numbering, table cells, padding
a short row, rich runs, the page break and the page size.

```
ok listed=0 picked=16 executed=16 passed=16 failed=0
```

`blood check` and `blood lint` are clean.

Beyond the tests I generated a document and opened it in LibreOffice 7.3. It
converted to PDF with the right title and author, and the text came out with the
table intact, the bullets as bullets, the numbered list as 1 and 2, and the
Arabic word readable. That is the check that matters.

## Limits

- Text, lists, tables and page breaks. No images, no hyperlinks, no headers or
  footers, no footnotes, no columns.
- Fonts are not embedded. The default is Calibri and the reader substitutes if
  it is missing.
- The numbering is one flat level. Nested lists are not supported.

## License

MIT. See LICENSE.
