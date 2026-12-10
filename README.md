# xlkit

Read and write Excel `.xlsx` workbooks from R, and fill in workbooks
people made by hand without losing their charts and formats.

Like other R packages, xlkit can write to specific cells in an existing
workbook. What sets xlkit apart is that it patches the worksheet XML
directly and copies every untouched workbook part byte for byte.

```r
library(xlkit)

births <- read_xlsx("births.xlsx", sheet = "Births 2024", range = "B5:F40")

write_xlsx(list(Summary = summary, Detail = births), "report.xlsx",
           formats = c(women = "#,##0", births = "#,##0", asfr = "0.0"))

write_cells("template.xlsx", sheet = "Cover", C4 = 1250, C5 = as.Date("2024-12-31"))
```

- **Cells as Excel shows them.** A sheet by its tab name, a range as
  `B5:F40`, a header by its row number. No counting rows to skip.
- **Types from every cell.** A column with one text cell in row 5,000
  is text, not numbers with an `NA`. Name the columns whose type you
  want and the rest are guessed.
- **Nothing lost quietly.** Cells that do not fit a type, and Excel
  errors such as `#N/A`, are `NA` with a warning that names the cells,
  and `xlsx_problems()` lists them.
- **Readable output by default.** A bold header that stays in view, and
  columns as wide as their contents. Number formats by column name.
- **Templates stay intact.** `write_sheet()` and `write_cells()` keep
  charts, comments, conditional formats, pivot tables, and macros.
  `write_xlsx()` replaces an existing file only with `replace = TRUE`.
- **Labels.** Variable labels as the header, value labels as the
  text, and long headers back as variable labels, for labelled columns
  from haven, labelled, sjlabelled or dtaparser.

Two judges, Claude Sonnet and GPT Terra, compared xlkit's design and
documentation with those of readxl and writexl, openxlsx2, pandas,
openpyxl, polars, XLSX.jl, SheetJS and ExcelJS on 13 fixed tasks,
blind to which library was which, and both scored xlkit higher on
design and on documentation against every one of them. Against Stata's
`import excel`, `export excel` and `putexcel`, which the judges scored
from their own knowledge, without blinding and on design only, both
scored xlkit's design higher. The rubric, the prompts and every
response are in [docs/judging](docs/judging/round-3/README.md).

## Install

On macOS and Windows, with the current R release:

```r
install.packages("xlkit", repos = c("https://jbearak.github.io/xlkit", "https://cloud.r-project.org"))
```

That repository holds binaries for macOS (arm64), Windows (x86_64) and
Ubuntu 24.04 (x86_64), so nothing is compiled. See
[Install](docs/r.md#install) for Ubuntu, for other versions of R, which
build from source with Rust (<https://rustup.rs>), and for what to do
when it fails. xlkit needs R 4.2 or later.

xlkit reads and writes the labelled columns of haven, labelled,
sjlabelled and dtaparser, and needs none of them installed.

## Guide

[docs/r.md](docs/r.md) covers every task with examples that run against
workbooks shipped with the package (`xlkit_example()`):

| to | see |
|---|---|
| read a sheet, and know each column's type | [Read a sheet](docs/r.md#read-a-sheet) |
| pick a sheet by name, list sheets, read a range or a table below titles | [Choose a sheet and a range](docs/r.md#choose-a-sheet-and-a-range) |
| handle blank, repeated and two-row headers, and clean names | [Header rows and column names](docs/r.md#header-rows-and-column-names) |
| choose some columns' types, and find cells that did not convert | [Column types](docs/r.md#column-types) |
| read dates, date-times, times and the 1904 date system | [Dates and times](docs/r.md#dates-and-times) |
| treat `NA`, `.` or `-` as missing, and find Excel errors | [Missing values and Excel errors](docs/r.md#missing-values-and-excel-errors) |
| read every sheet at once | [Read every sheet](docs/r.md#read-every-sheet) |
| write a table, and know what each column becomes | [Write a table](docs/r.md#write-a-table) |
| write one table per sheet, or several on one sheet | [Write several tables](docs/r.md#write-several-tables) |
| number formats, bold headers, widths, frozen panes, filters | [Format the output](docs/r.md#format-the-output) |
| fill in a template: replace a sheet, put values into cells | [Fill in an existing workbook](docs/r.md#fill-in-an-existing-workbook) |
| write Stata's variable and value labels, read headers as labels | [Variable labels and value labels](docs/r.md#variable-labels-and-value-labels) |
| understand a warning or an error | [Messages](docs/r.md#messages-and-what-to-do-about-them) |
| look up every argument | [Reference](docs/r.md#reference) |

## Coming from another tool

Each page gives the xlkit line for the code you already write:

| coming from | see |
|---|---|
| Stata: `import excel`, `export excel`, `putexcel` | [docs/stata.md](docs/stata.md) |
| SAS: `PROC IMPORT`, `PROC EXPORT`, `ODS EXCEL`, the `XLSX` engine | [docs/sas.md](docs/sas.md) |
| SPSS: `GET DATA /TYPE=XLSX`, `SAVE TRANSLATE` | [docs/spss.md](docs/spss.md) |
| Python: pandas, openpyxl, polars | [docs/python.md](docs/python.md) |
| R: readxl and writexl | [docs/readxl.md](docs/readxl.md) |
| R: openxlsx2 | [docs/openxlsx2.md](docs/openxlsx2.md) |
| R: openxlsx | [docs/openxlsx.md](docs/openxlsx.md) |

## Acknowledgements

xlkit reads with [calamine](https://github.com/tafia/calamine) and
writes new workbooks with
[rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter). Its
design learned from readxl, writexl, openxlsx2, pandas, openpyxl,
polars, XLSX.jl, SheetJS and ExcelJS, and its surgical edits from
[Table Viewer](https://github.com/jbearak/table-viewer). See
[ACKNOWLEDGEMENTS.md](ACKNOWLEDGEMENTS.md).

## License

GPL-3.0. See [LICENSE](LICENSE).
