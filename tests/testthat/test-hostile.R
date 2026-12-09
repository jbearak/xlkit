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
