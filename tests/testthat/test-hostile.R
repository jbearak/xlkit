# Workbooks that claim far more than they hold (tools/make-examples.py,
# hostile()). Each used to end the R session or run until memory or
# patience ran out.

test_that("a sheet whose two cells are at opposite corners is refused", {
  expect_error(
    read_xlsx(fixture("sparse.xlsx")),
    "spans A1:XFD1048576, 17179869184 cells, but only 2 of them hold anything"
  )
})

test_that("shared strings that claim trillions of strings are refused", {
  expect_error(read_xlsx(fixture("sst-count.xlsx")), "claim 100000000000000 strings")
  expect_error(xlsx_sheets(fixture("sst-count.xlsx")), "claim 100000000000000 strings")
})

test_that("a zip entry's claimed size is not set aside before an edit", {
  path <- temp_copy(fixture("zip64-size.xlsx"))
  write_cells(path, "Sheet1", A2 = 98)
  expect_identical(read_xlsx(path, header = FALSE)[[1]], c(120L, 98L))
})

test_that("a table that says it covers the whole sheet is cleared cell by filled cell", {
  path <- temp_copy(fixture("big-table.xlsx"))
  quietly(write_sheet(data.frame(year = 2024, births = 101), path, sheet = "Data", at = "A1"))
  expect_identical(bare(read_xlsx(path, sheet = "Data")), tibble::tibble(year = 2024L, births = 101L))
})

test_that("writing over a workbook keeps its permissions", {
  skip_on_os("windows")
  old <- Sys.umask("022")
  on.exit(Sys.umask(old), add = TRUE)
  path <- temp_xlsx()
  write_xlsx(data.frame(births = 1:3), path)
  expect_identical(format(file.mode(path)), "644")
  Sys.chmod(path, "600")
  write_cells(path, 1, A5 = 4L)
  expect_identical(format(file.mode(path)), "600")
  Sys.chmod(path, "640")
  write_xlsx(data.frame(births = 1:2), path, replace = TRUE)
  expect_identical(format(file.mode(path)), "640")
  made <- temp_xlsx()
  write_cells(made, "Sheet1", A1 = 1)
  expect_identical(format(file.mode(made)), "644")
})

test_that("a table or defined name over the whole sheet is refused, not laid out", {
  expect_error(
    read_xlsx(fixture("big-table.xlsx"), range = "Births"),
    "\"Births\" covers A1:XFD1048576, 17,179,869,184 cells, but only 8 cells of its sheet hold anything"
  )
  expect_error(
    read_xlsx(fixture("big-name.xlsx"), range = "Everything"),
    "\"Everything\" covers A1:XFD1048576"
  )
})

test_that("a shared string shown in many cells is kept once", {
  df <- read_xlsx(fixture("repeated-string.xlsx"), header = FALSE)
  long <- paste(c(rep("births", 14286)), collapse = " ")
  expect_identical(nrow(df), 2000L)
  expect_true(all(df[[1]] == long))
})

test_that("a part that unzips to far more than its file holds is refused", {
  skip_on_cran()
  expect_error(read_xlsx(fixture("inflated-styles.xlsx")), "xl/styles.xml unzips to more than")
  expect_error(xlsx_sheets(fixture("inflated-styles.xlsx")), "xl/styles.xml unzips to more than")
  path <- temp_copy(fixture("inflated-styles.xlsx"))
  expect_error(write_cells(path, "Sheet1", A2 = 98), "xl/styles.xml unzips to more than")
})

test_that("a control character in a sheet name, font or format is refused before writing", {
  path <- temp_xlsx()
  expect_error(write_xlsx(list("a\001b" = data.frame(births = 1)), path), "has a control character")
  expect_error(write_xlsx(data.frame(births = 1), path, formats = c(births = "0\001")), "has a control character")
  expect_error(xl_style(font = "Arial\002"), "has a control character")
  expect_false(file.exists(path))
})

test_that("an edit keeps text that looks like an escaped character, and control characters", {
  path <- temp_xlsx()
  write_xlsx(data.frame(note = "first"), path)
  write_cells(path, 1, A3 = "pre_x0041_post", A4 = "a\001b", A5 = "_x0041\001")
  expect_identical(read_xlsx(path)$note, c("first", "pre_x0041_post", "a\001b", "_x0041\001"))
})

test_that("writing through a symbolic link changes the file it points to", {
  skip_on_os("windows")
  path <- temp_xlsx()
  write_xlsx(data.frame(births = 120L), path)
  link <- file.path(tempfile("xlkit-link-"), "link.xlsx")
  dir.create(dirname(link))
  file.symlink(path, link)
  write_cells(link, 1, A3 = 98L)
  expect_identical(Sys.readlink(link), path)
  expect_identical(read_xlsx(path)$births, c(120L, 98L))
  write_xlsx(data.frame(births = 105L), link, replace = TRUE)
  expect_identical(Sys.readlink(link), path)
  expect_identical(read_xlsx(path)$births, 105L)
  # A link, given relative to its folder, to a workbook not made yet.
  dir <- dirname(link)
  file.symlink("later.xlsx", file.path(dir, "ahead.xlsx"))
  write_xlsx(data.frame(births = 120L), file.path(dir, "ahead.xlsx"))
  expect_identical(Sys.readlink(file.path(dir, "ahead.xlsx")), "later.xlsx")
  expect_identical(read_xlsx(file.path(dir, "later.xlsx"))$births, 120L)
  # A loop of links is refused, and left as it was.
  file.symlink("loop2.xlsx", file.path(dir, "loop1.xlsx"))
  file.symlink("loop1.xlsx", file.path(dir, "loop2.xlsx"))
  expect_error(write_xlsx(data.frame(births = 1L), file.path(dir, "loop1.xlsx"), replace = TRUE), "in a loop")
  expect_identical(Sys.readlink(file.path(dir, "loop1.xlsx")), "loop2.xlsx")
})

test_that("a guess at a misspelled name skips names of very different length", {
  long <- strrep("births", 5000)
  expect_null(xlkit:::closest(long, paste0(long, "x")))
  expect_null(xlkit:::closest("birth", strrep("b", 30000)))
  expect_identical(xlkit:::closest("brths", c("births", strrep("b", 30000))), "births")
  # Nor among so many names that comparing them all would take long.
  expect_null(xlkit:::closest("brths", c(rep("deaths", 200000), "births")))
})

test_that("cell formats that share one long number format are refused before they are copied", {
  expect_error(xlsx_sheets(fixture("shared-format.xlsx")), "its cell formats would take more than 268435456 bytes")
  expect_error(read_xlsx(fixture("shared-format.xlsx")), "its cell formats would take more than")
})

test_that("sheets that are each just sparse enough are refused together", {
  expect_error(
    read_sheets(fixture("sparse-sheets.xlsx"), header = FALSE),
    "its sheets up to \"Births 2022\" span 19988480 cells, but only 4 of them hold anything"
  )
})

test_that("shared strings that claim more strings than they unzip to are refused", {
  expect_error(xlsx_sheets(fixture("sst-claim.xlsx")), "claim 2000000 strings")
})

test_that("a sheet added beside one that declares its own prefix declares it too", {
  path <- temp_copy(fixture("sheet-prefix.xlsx"))
  quietly(write_cells(path, "Notes", A1 = "births"))
  con <- unz(path, "xl/workbook.xml")
  xml <- paste(readLines(con, warn = FALSE), collapse = "")
  close(con)
  expect_match(xml, '<x:sheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Notes"', fixed = TRUE)
  expect_match(xml, '<x:calcPr xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', fixed = TRUE)
  expect_identical(xlsx_sheets(path), c("Births", "Notes"))
})

test_that("a calculation chain relationship that points at a sheet does not remove it", {
  path <- temp_copy(fixture("chain-target.xlsx"))
  write_cells(path, "Total", A1 = 1)
  expect_identical(read_xlsx(path, sheet = "Births")$births, c(98L, 105L))
})

test_that("an edit finds a sheet whose relationship id has another prefix and spaces", {
  path <- temp_copy(fixture("spaced-id.xlsx"))
  write_cells(path, "Births", C1 = "deaths", C2 = 40L)
  expect_identical(xlsx_sheets(path), "Births")
  expect_identical(bare(read_xlsx(path)), tibble::tibble(year = 2023L, births = 105L, deaths = 40L))
})

test_that("an edit refuses a workbook with a sheet whose part it cannot find", {
  path <- temp_copy(fixture("no-id.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, "Births", C1 = 1), "no-id.xlsx could not be read")
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("names that are each just sparse enough are refused together", {
  path <- fixture("sparse-names.xlsx")
  expect_identical(dim(read_xlsx(path, sheet = "Births 2024", range = "Block", header = FALSE)), c(51000L, 100L))
  expect_error(
    read_sheets(path, range = "Block", header = FALSE),
    "\"Block\" on the sheets up to this one covers 10,200,000 cells, but only 4 cells of those sheets hold anything"
  )
})

test_that("a merged range listed many times, or overlapping another, names its columns once", {
  df <- quietly(read_xlsx(fixture("repeated-merges.xlsx")))
  expect_identical(names(df), c("Births", "Births_B", "C", "year"))
})

test_that("sheets that are one part, or have one name, are refused", {
  expect_error(read_sheets(fixture("shared-part.xlsx")), "its sheets \"S1\" and \"S2\" are both the part xl/worksheets/sheet1.xml")
  expect_error(xlsx_sheets(fixture("shared-part.xlsx")), "are both the part")
  expect_error(read_xlsx(fixture("same-name.xlsx")), "it has two sheets named \"BIRTHS\"")
})

test_that("a workbook held open is read anew once it changes", {
  # Windows does not let a file that is open be replaced.
  skip_on_os("windows")
  path <- temp_xlsx()
  write_xlsx(data.frame(births = 105L), path)
  xlkit:::hold_workbook(path, NULL)
  on.exit(xlkit:::release_workbook(), add = TRUE)
  expect_identical(read_xlsx(path)$births, 105L)
  write_xlsx(data.frame(births = c(98L, 101L), deaths = 40L), path, replace = TRUE)
  expect_identical(bare(read_xlsx(path)), tibble::tibble(births = c(98L, 101L), deaths = 40L))
  expect_identical(read_xlsx(fixture("spaced-id.xlsx"))$births, 105L)
})

test_that("a name that belongs only to other sheets is refused, not read from the first", {
  expect_error(
    read_xlsx(fixture("scoped-names.xlsx"), sheet = "C", range = "LocalBlock"),
    "The defined name \"LocalBlock\" belongs to sheets \"A\" and \"B\", not to sheet \"C\"."
  )
})

test_that("a name only another sheet has is refused", {
  path <- fixture("scoped-names.xlsx")
  expect_identical(read_xlsx(path, sheet = "A", range = "OnlyA")$year, 2021L)
  expect_error(
    read_xlsx(path, sheet = "B", range = "OnlyA"),
    "The defined name \"OnlyA\" belongs to sheet \"A\", not to sheet \"B\"."
  )
})

test_that("read_sheets() reads each sheet once, whatever the range names", {
  path <- fixture("scoped-names.xlsx")
  expect_identical(lapply(read_sheets(path, sheets = c("A", "B"), range = "Other"), `[[`, "year"),
                   list(A = c(2023L, 2024L), B = c(2021L, 2022L)))
  expect_error(
    read_sheets(path, range = "FirstYear", header = FALSE),
    "`range = \"FirstYear\"` on sheet \"B\" reads sheet \"B\", which `read_sheets()` has read already.",
    fixed = TRUE
  )
})

test_that("a header or range that stretches a few far cells over the sheet is refused", {
  path <- temp_xlsx()
  write_cells(path, "Births", XFD1048576 = 1)
  expect_error(
    read_xlsx(path, range = "A1"),
    "`range = \"A1\"` covers A1:XFD1048576, 17,179,869,184 cells, but only 1 cells of its sheet hold anything"
  )
  cells <- stats::setNames(as.list(1:10), paste0(LETTERS[1:10], 1048576))
  path <- temp_xlsx()
  do.call(write_cells, c(list(path, "Births"), cells))
  expect_error(read_xlsx(path, header = 1), "`header = 1` covers A1:J1048576, 10,485,760 cells, but only 10 cells")
  # Two sheets that each stretch just far enough to pass alone.
  cells <- stats::setNames(as.list(1:10), paste0(LETTERS[1:10], "600000"))
  path <- temp_xlsx()
  do.call(write_cells, c(list(path, "Births"), cells))
  do.call(write_cells, c(list(path, "Deaths"), cells))
  expect_identical(dim(read_xlsx(path, "Deaths", header = 1)), c(599999L, 10L))
  expect_error(
    read_sheets(path, header = 1),
    "`header = 1` on the sheets up to this one covers 12,000,000 cells, but only 20 cells of those sheets hold anything"
  )
  # Unstretched, the same cells read as they are.
  expect_identical(dim(read_xlsx(path, header = FALSE)), c(1L, 10L))
})

test_that("an edit reads a table named many times once", {
  path <- temp_copy(fixture("repeated-table.xlsx"))
  write_cells(path, "Births", C5 = 1)
  expect_identical(read_xlsx(path, "Births", range = "C5", header = FALSE)[[1]], 1L)
})

test_that("an edit leaves a table its sheet does not list, and refuses one two sheets share", {
  path <- temp_copy(fixture("stale-table.xlsx"))
  write_sheet(data.frame(year = 2023, deaths = 39), path, sheet = "Deaths", at = "A1")
  expect_match(part_text(zip_parts(path), "xl/tables/table1.xml"), 'ref="A1:B3"')
  expect_identical(dim(read_xlsx(path, range = "BirthsTable")), c(2L, 2L))
  path <- temp_copy(fixture("two-sheet-table.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(
    write_sheet(data.frame(year = 2023, deaths = 39), path, sheet = "Deaths", at = "A1"),
    "its table part xl/tables/table1.xml belongs to more than one sheet"
  )
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("a table whose range is in lower case keeps its header on edit", {
  path <- temp_copy(fixture("lower-table.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(
    write_cells(path, "Births", A1 = "Year"),
    "A1 is in the header row of Excel table \"BirthsTable\" \\(A1:B3\\)"
  )
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("an added sheet's part does not differ from another only in case", {
  path <- temp_copy(fixture("capital-part.xlsx"))
  quietly(write_cells(path, "Deaths", A1 = 40))
  expect_identical(xlsx_sheets(path), c("Births", "Deaths"))
  expect_true("xl/worksheets/sheet2.xml" %in% names(zip_parts(path)))
})


test_that("an array formula or merged range written in lower case still guards its cells", {
  path <- temp_copy(fixture("lower-ranges.xlsx"))
  before <- zip_parts(path)
  expect_error(write_cells(path, "Births", A2 = 5), "part of an array formula over A1:A2")
  expect_error(write_cells(path, "Births", D1 = 42), "inside the merged range C1:D1")
  # A2 shows the array's second result, though the sheet stores no cell
  # there: a merge may keep it as its top-left cell, but not hide it.
  expect_error(write_cells(path, "Births", merge = "A1:A2"), "would hide the value in A2")
  expect_identical(zip_parts(path), before)
  write_cells(path, "Births", merge = "A2:A3")
  expect_true(grepl('ref="A2:A3"', part_text(zip_parts(path), "xl/worksheets/sheet1.xml")))
})

test_that("a merged range whose ref cannot be read stops the edit", {
  path <- temp_copy(fixture("unreadable-merge.xlsx"))
  before <- zip_parts(path)
  expect_error(write_cells(path, "Births", F9 = 5), "range \\(ref\\) of a merged range or formula cannot be read")
  expect_identical(zip_parts(path), before)
})

test_that("zip entries that share their bytes are refused before reading or copying", {
  msg <- "its zip entries overlap"
  expect_error(read_xlsx(fixture("overlapping-entries.xlsx")), msg)
  expect_error(xlsx_sheets(fixture("overlapping-entries.xlsx")), msg)
  path <- temp_copy(fixture("overlapping-entries.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, 1, A2 = 98), msg)
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("an edit refuses a part not in UTF-8 rather than misread or garble it", {
  path <- temp_copy(fixture("latin1-sheet.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(
    write_cells(path, "Births", A1 = "Année"),
    "xl/worksheets/sheet1.xml is encoded as ISO-8859-1"
  )
  expect_identical(readBin(path, "raw", file.size(path)), before)
  # A table read as UTF-8 from UTF-16 bytes would not be found, and
  # replacing the sheet would clear its cells and leave the table.
  path <- temp_copy(fixture("utf16-table.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(
    write_sheet(data.frame(year = 2023), path, sheet = "Births"),
    "xl/tables/table1.xml is encoded as UTF-16"
  )
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("an edit refuses a sheet whose row gives its cells' prefix another namespace", {
  path <- temp_copy(fixture("rebound-row.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, "Births", A1 = "Year"), "gives the namespace prefix its cells are written with another meaning")
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("a rewritten cell keeps an explicit s=\"0\" over its column's format", {
  path <- temp_copy(fixture("zero-style.xlsx"))
  write_cells(path, "Rates", B2 = 0.105)
  expect_match(part_text(zip_parts(path), "xl/worksheets/sheet1.xml"), '<c r="B2" s="0"')
})

test_that("a cell past Excel's last row or column is refused", {
  expect_error(read_xlsx(fixture("past-last-column.xlsx")), "a cell past Excel's last row or column \\(row 1, column 16385\\)")
  expect_error(read_xlsx(fixture("past-last-row.xlsx")), "a cell past Excel's last row or column \\(row 1048577, column 1\\)")
})

test_that("more elements of a kind than a part its size could need are refused", {
  expect_error(xlsx_sheets(fixture("many-strings.xlsx")), "xl/sharedStrings.xml has 1049577 shared strings")
  expect_error(read_xlsx(fixture("many-fonts.xlsx")), "xl/styles.xml has 1049577 fonts")
  expect_error(xlsx_sheets(fixture("many-names.xlsx")), "xl/workbook.xml has 1049576 defined names")
  expect_error(read_xlsx(fixture("many-merges.xlsx")), "sheet \"Births\" has 1049576 merged ranges")
  # The edit reads the styles part whole as well.
  path <- temp_copy(fixture("many-fonts.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, "Births", C4 = 1), "fonts")
  expect_identical(readBin(path, "raw", file.size(path)), before)
  # A styles part under another name is counted too.
  path <- temp_copy(fixture("renamed-styles.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, "Births", C4 = 1), "xl/look.xml has [0-9]+ tags")
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("an edit refuses a sheet whose rows lack a reference", {
  path <- temp_copy(fixture("row-without-ref.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, "Births", A2 = 2021), "a row has no reference \\(r\\)")
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("a new number format never takes General's id", {
  # The file's custom format has the largest id an unsigned int holds;
  # one more used to wrap to 0, turning every General cell into a date.
  path <- temp_copy(fixture("top-format-id.xlsx"))
  write_cells(path, "Births", C2 = 45000, styles = list(C2 = xl_style(format = "yyyy-mm-dd")))
  styles <- part_text(zip_parts(path), "xl/styles.xml")
  expect_no_match(styles, '<numFmt numFmtId="0"')
  expect_match(styles, '<numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>')
})

test_that("a new sheet never takes sheetId 0", {
  path <- temp_copy(fixture("top-sheet-id.xlsx"))
  quietly(write_sheet(data.frame(year = 2023), path, sheet = "Marriages"))
  expect_match(part_text(zip_parts(path), "xl/workbook.xml"), '<sheet name="Marriages" sheetId="2"')
})

test_that("charts that repeat a formula past what their size could need are refused", {
  path <- temp_copy(fixture("many-chart-formulas.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(
    write_cells(path, "Births", A4 = 2023),
    "its charts have more than the 1048576 formulas"
  )
  expect_identical(readBin(path, "raw", file.size(path)), before)
  # Two charts, each under the allowance and over it together.
  path <- temp_copy(fixture("split-chart-formulas.xlsx"))
  expect_error(write_cells(path, "Births", A4 = 2023), "its charts have more than the 1048576 formulas")
  path <- temp_copy(fixture("nested-chart-formula.xlsx"))
  expect_error(write_cells(path, "Births", A4 = 2023), "xl/charts/chart1.xml has a formula inside a formula")
})

test_that("a sheet with more cells than a file its size could hold is refused", {
  msg <- "hold more than the 1048576 cells xlkit reads from a file its size"
  expect_error(read_xlsx(fixture("many-cells.xlsx")), msg)
  expect_error(read_sheets(fixture("many-cells.xlsx")), msg)
  # Each sheet gives one cell over and over: under the allowance alone,
  # over it together.
  expect_identical(bare(read_xlsx(fixture("repeated-cells.xlsx"), sheet = "Deaths", header = FALSE))[[1]], 1L)
  expect_error(read_sheets(fixture("repeated-cells.xlsx")), 'its sheets up to "Deaths" hold more than the 1048576 cells')
})

test_that("an edit refuses a sheet whose end tags do not match", {
  path <- temp_copy(fixture("mismatched-end.xlsx"))
  before <- readBin(path, "raw", file.size(path))
  expect_error(
    write_cells(path, "Births", C2 = 99),
    "expected `</t>`, but `</definedName>` was found"
  )
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("dates written over a format millions of characters long read it once", {
  path <- temp_copy(fixture("long-format.xlsx"))
  # Read again for each date, the format took 4 seconds; read once, 0.2
  # (styles.rs tests that it is read once).
  write_cells(path, "Births", A5 = as.Date("2024-01-01") + 0:199)
  expect_identical(read_xlsx(path, header = FALSE, range = "A5:A6")[[1]], as.Date(c("2024-01-01", "2024-01-02")))
})

test_that("a sheet chosen by number is the one written, whatever R lowers its name to", {
  path <- temp_copy(fixture("dotted-i.xlsx"))
  write_cells(path, 2, A2 = 88)
  write_cells(path, "i", A3 = 89)
  expect_identical(read_xlsx(path, sheet = 1, header = FALSE)[[1]], 41L)
  expect_identical(read_xlsx(path, sheet = 2, header = FALSE)[[1]], c(42L, 88L, 89L))
  # A name that matches neither as spelled, but both in lower case.
  expect_error(write_cells(path, "I", A4 = 90), "cannot tell which of them \"I\" names")
})

test_that("a new sheet is not written over one Rust lowers to the same name", {
  # R lowers "\u039f\u03a3" to "\u03bf\u03c3"; Rust, with a final sigma, to "\u03bf\u03c2".
  skip_if(tolower("\u039f\u03a3") == "\u03bf\u03c2")
  path <- temp_xlsx()
  write_xlsx(list("\u039f\u03a3" = data.frame(births = 120L)), path)
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, "\u03bf\u03c2", A1 = 1), "only in case, so xlkit cannot tell whether to add a sheet")
  expect_identical(readBin(path, "raw", file.size(path)), before)
})

test_that("resizing a table keeps its columns, not a tableColumn in an extension", {
  path <- temp_copy(fixture("table-column-ext.xlsx"))
  write_sheet(data.frame(year = 2021:2023, births = c(120L, 98L, 101L)), path, sheet = "Births", at = "A1")
  table <- part_text(zip_parts(path), "xl/tables/table1.xml")
  expect_match(table, '<tableColumns count="2"><tableColumn id="1" name="year"><extLst>', fixed = TRUE)
  expect_match(table, '</tableColumn><tableColumn id="2" name="births" /></tableColumns>', fixed = TRUE)
})

test_that("a table named through a nearer namespace declaration keeps its header", {
  path <- temp_copy(fixture("table-nearer-prefix.xlsx"))
  expect_error(write_cells(path, "Births", A1 = 88), "header row of Excel table \"BirthsTable\"")
})

test_that("a sheet that lists a table xlkit cannot find is not edited", {
  path <- temp_copy(fixture("table-lost.xlsx"))
  expect_error(write_cells(path, "Births", A1 = 88), "lists a table whose part xlkit cannot find")
  path <- temp_copy(fixture("table-wrapped.xlsx"))
  expect_error(write_cells(path, "Births", A1 = 88), "lists a table whose part xlkit cannot find")
})

test_that("no sheet is added to a Strict workbook", {
  path <- temp_copy(fixture("strict.xlsx"))
  expect_identical(read_xlsx(path, header = FALSE)[[1]], 7L)
  before <- readBin(path, "raw", file.size(path))
  expect_error(write_cells(path, "Later", A1 = 8), "is in Strict Open XML")
  expect_identical(readBin(path, "raw", file.size(path)), before)
  write_cells(path, "Births", A2 = 8)
  expect_identical(read_xlsx(path, header = FALSE)[[1]], c(7L, 8L))
  # Strict by its namespace alone, spelled with a character reference.
  path <- temp_copy(fixture("strict-escaped.xlsx"))
  expect_error(write_cells(path, "Later", A1 = 8), "is in Strict Open XML")
  # A root that only declares Strict's namespace for an unused prefix.
  path <- temp_copy(fixture("strict-prefix.xlsx"))
  write_cells(path, "Later", A1 = 8)
  expect_identical(read_xlsx(path, sheet = "Later", header = FALSE)[[1]], 8L)
})
