# docs/r.md, "Choose a sheet and a range".

births <- function() xlkit_example("births.xlsx")

test_that("a sheet is chosen by name or by position", {
  by_name <- read_xlsx(births(), sheet = "Regions")
  by_position <- read_xlsx(births(), sheet = 4)
  expect_identical(by_name, by_position)
  expect_identical(names(by_name), c("region", "code", "area_km2"))
})

test_that("a sheet name that is not there stops with the names that are", {
  err <- expect_error(read_xlsx(births(), sheet = "Births 2042"), class = "rlang_error")
  expect_identical(first_line(err), "births.xlsx has no sheet \"Births 2042\".")
  msg <- conditionMessage(err)
  expect_match(msg, "Did you mean \"Births 2024\"?", fixed = TRUE)
  expect_match(msg, "Its sheets are \"Summary\", \"Births 2023\", \"Births 2024\", \"Regions\" and \"Notes\".", fixed = TRUE)
  expect_error(read_xlsx(births(), sheet = 9), "births.xlsx has 5 sheets, so there is no sheet 9.", fixed = TRUE)
  expect_error(read_xlsx(births(), sheet = "zzzzzzzz"), "has no sheet \"zzzzzzzz\"")
})

test_that("chart sheets are listed, and reading one is an error", {
  path <- xlkit_example("template.xlsx")
  expect_true("Chart" %in% xlsx_sheets(path))
  expect_error(
    read_xlsx(path, sheet = "Chart"),
    "Sheet \"Chart\" of template.xlsx is a chart sheet, and xlkit reads only worksheets.",
    fixed = TRUE
  )
  expect_error(read_xlsx(path, sheet = 2), "Its worksheets are \"Cover\" and \"Data\"", fixed = TRUE)
})

test_that("a range is read as Excel shows it, and header = 5 reads the same table", {
  t1 <- read_xlsx(births(), sheet = "Births 2024", range = "B5:F40")
  expect_identical(dim(t1), c(35L, 5L))
  expect_identical(names(t1), c("region", "age", "women", "births", "asfr"))
  expect_type(t1$women, "integer")
  expect_type(t1$asfr, "double")
  expect_identical(t1, read_xlsx(births(), sheet = "Births 2024", header = 5))
  expect_identical(t1, read_xlsx(births(), sheet = 3, range = "B5:F40"))
  expect_identical(t1, read_xlsx(births(), range = "'Births 2024'!B5:F40"))
  expect_identical(t1, read_xlsx(births(), sheet = "Births 2024", range = "B5"))
  expect_identical(t1, read_xlsx(births(), sheet = "Births 2024", range = "B5:F"))
  expect_identical(t1, read_xlsx(births(), sheet = "Births 2024", range = "$B$5:$F$40"))
  expect_identical(t1, read_xlsx(births(), sheet = "Births 2024", range = "F40:B5"))
  # An Excel table by name, from any sheet.
  expect_identical(t1, read_xlsx(births(), range = "BirthsTable"))
  expect_identical(t1, read_xlsx(births(), sheet = "Notes", range = "birthstable"))
})

test_that("a defined name reads its range", {
  regions <- read_xlsx(births(), range = "RegionList")
  expect_identical(regions, read_xlsx(births(), sheet = "Regions"))
  expect_identical(
    read_xlsx(edge(), range = "Block"),
    read_xlsx(edge(), sheet = "Ranges", range = "B3:D8")
  )
  expect_error(read_xlsx(births(), range = "BirthsTabel"), "has no Excel table or defined name \"BirthsTabel\"")
  expect_error(read_xlsx(births(), range = "BirthsTabel"), "Did you mean \"BirthsTable\"")
})

test_that("each form of range covers the cells the docs say", {
  # Ranges: a header in B3:D3, numbers B4:B8, text C4:C8, D4:D8 but D6,
  # and a stray "stray" in F10.
  read <- function(...) quietly(read_xlsx(edge(), sheet = "Ranges", ...))
  exact <- read(range = "B3:D12")
  expect_identical(dim(exact), c(9L, 3L))
  expect_identical(exact$a, c(4:8, NA, NA, NA, NA))
  corner <- read(range = "B3")
  expect_identical(names(corner), c("a", "b", "c", "E", "F"))
  expect_identical(nrow(corner), 7L)
  expect_identical(corner$F[[7]], "stray")
  open_bottom <- read(range = "B3:D")
  expect_identical(dim(open_bottom), c(5L, 3L))
  columns <- read(range = "B:D")
  expect_identical(columns, open_bottom)
  rows <- read(range = "3:8")
  expect_identical(rows, open_bottom)
  rows_with_stray <- read(range = "3:10")
  expect_identical(names(rows_with_stray), c("a", "b", "c", "E", "F"))
  expect_identical(read(range = "C5:C6", header = FALSE)$C, c("r5", "r6"))
})

test_that("ranges outside the sheet or past Excel's limits stop and say which", {
  ranges <- function(r) read_xlsx(edge(), sheet = "Ranges", range = r)
  expect_error(ranges("H1:K4"), "`range = \"H1:K4\"` lies outside the cells of sheet \"Ranges\", which hold data in B3:F10.", fixed = TRUE)
  expect_error(ranges("A1:B1048577"), "goes past Excel's last row, 1,048,576.", fixed = TRUE)
  expect_error(ranges("A1:XFE2"), "goes past Excel's last column, XFD.", fixed = TRUE)
  expect_error(ranges("XFE1"), "goes past Excel's last column, XFD.", fixed = TRUE)
  expect_error(ranges("A0:B2"), "has row 0", fixed = TRUE)
  expect_error(ranges("B5:F40:G"), "is not a range xlkit knows", fixed = TRUE)
  expect_error(ranges("B-5"), "is not a range xlkit knows", fixed = TRUE)
  expect_error(read_xlsx(edge(), sheet = "Empty", range = "A1:B2"), "sheet \"Empty\", which is empty", fixed = TRUE)
  expect_error(ranges(c("A1", "B2")), "`range` must be one string")
})

test_that("header rows must lie in the range", {
  expect_error(
    read_xlsx(births(), sheet = "Births 2024", range = "B5:F40", header = 3),
    "`header = 3` is outside `range = \"B5:F40\"`, which covers rows 5 to 40.", fixed = TRUE
  )
  t <- read_xlsx(births(), sheet = "Births 2024", range = "B4:F40", header = 5)
  expect_identical(names(t), c("region", "age", "women", "births", "asfr"))
  expect_identical(nrow(t), 35L)
})

test_that("a header row below the data stops and names the last row with data", {
  expect_error(
    read_xlsx(births(), sheet = "Births 2024", header = 50),
    "`header = 50`, but the last row with data in sheet \"Births 2024\" is 40.", fixed = TRUE
  )
  expect_error(read_xlsx(births(), sheet = "Births 2024", header = 50), "Its data is in B1:F40.", fixed = TRUE)
  expect_error(
    read_xlsx(births(), sheet = "Births 2024", range = "B:F", header = 41:42),
    "`header = 41:42`, but the last row with data in `range = \"B:F\"` is 40.", fixed = TRUE
  )
  # The last row with data is still a header, with no rows below it.
  last <- read_xlsx(births(), sheet = "Births 2024", header = 40)
  expect_identical(nrow(last), 0L)
  expect_identical(ncol(last), 5L)
})

test_that("a title in row 1 is read as the header, with a warning that says what to do", {
  w <- expect_warning(t <- read_xlsx(births(), sheet = "Births 2024"), class = "rlang_warning")
  expect_identical(
    first_line(w),
    "Row 1 has text only in B1 (\"Births by region and age of mother, 2024\"), but the rows below have up to 5 columns."
  )
  expect_match(
    conditionMessage(w),
    "If the header is lower down, give its row: `header = 5`, or the range: `range = \"B5:F40\"`.",
    fixed = TRUE
  )
  expect_identical(names(t)[[1]], "Births by region and age of mother, 2024")
  # No warning when the header or range is given, or the sheet has no title.
  expect_no_warning(read_xlsx(births(), sheet = "Births 2024", header = 5))
  expect_no_warning(read_xlsx(births(), sheet = "Regions"))
  expect_no_warning(read_xlsx(births(), sheet = "Notes"))
})

test_that("a name each sheet has is read from the sheet asked for", {
  path <- fixture("scoped-names.xlsx")
  expect_identical(read_xlsx(path, sheet = "B", range = "LocalBlock")$year, c(2023L, 2024L))
  expect_identical(read_xlsx(path, sheet = 2, range = "LocalBlock")$year, c(2023L, 2024L))
  expect_identical(read_xlsx(path, sheet = c(tab = "B"), range = "LocalBlock")$year, c(2023L, 2024L))
  expect_identical(read_xlsx(path, sheet = "b", range = "LocalBlock")$year, c(2023L, 2024L))
  expect_identical(read_xlsx(path, range = "LocalBlock")$year, c(2021L, 2022L))
  # The name that belongs to the sheet, wherever its cells are.
  expect_identical(read_xlsx(path, sheet = "A", range = "Other")$year, c(2023L, 2024L))
  expect_identical(read_xlsx(path, sheet = "B", range = "Other")$year, c(2021L, 2022L))
  expect_identical(read_xlsx(path, range = "LowerB")$year, c(2023L, 2024L))
})

test_that("a defined name for one cell reads that cell alone", {
  df <- read_xlsx(fixture("scoped-names.xlsx"), range = "FirstYear", header = FALSE)
  expect_identical(dim(df), c(1L, 1L))
  expect_identical(df[[1]], 2023L)
})
