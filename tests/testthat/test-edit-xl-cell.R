# xl_cell(), and write_cells() calls that can run again: docs/stata.md's
# putexcel example in its two forms, and a merge the sheet already has.

template <- function() temp_copy(xlkit_example("template.xlsx"))

# The unzipped sheet XML and styles.xml of a workbook, by part name.
sheet_parts <- function(path) {
  parts <- zip_parts(path)
  parts[grepl("^xl/(worksheets/sheet[^/]*|styles)[.]xml$", names(parts))]
}

cover_xml <- function(path) part_text(zip_parts(path), "xl/worksheets/sheet1.xml")

merge_count <- function(xml) lengths(regmatches(xml, gregexpr("<mergeCell ", xml, fixed = TRUE)))

# Form A: styles by cell.
form_a <- function(path) {
  write_cells(
    path, sheet = "Cover",
    C4 = 1250,
    C5 = as.Date("2024-12-31"),
    B2 = "Results for 2024",
    styles = list(B2 = xl_style(bold = TRUE, font = "Calibri", size = 14, align = "center")),
    merge = "B2:F2"
  )
}

# Form B: the style beside the value.
form_b <- function(path) {
  write_cells(
    path, sheet = "Cover",
    C4 = 1250,
    C5 = as.Date("2024-12-31"),
    B2 = xl_cell("Results for 2024", bold = TRUE, font = "Calibri", size = 14, align = "center"),
    merge = "B2:F2"
  )
}

test_that("both forms run twice or one after the other, and write the same sheet and styles", {
  forms <- list(A = form_a, B = form_b)
  for (start in c("template", "new file")) {
    alone <- list()
    for (order in list(c("A", "A"), c("B", "B"), c("A", "B"), c("B", "A"))) {
      runs <- paste0(start, ": ", order[[1]], " then ", order[[2]])
      path <- if (start == "template") template() else temp_xlsx("results.xlsx")
      forms[[order[[1]]]](path)
      first <- sheet_parts(path)
      alone[[order[[1]]]] <- first
      expect_no_error(forms[[order[[2]]]](path))
      expect_identical(sheet_parts(path), first, label = runs)
      expect_identical(merge_count(cover_xml(path)), 1L, label = runs)
    }
    expect_identical(alone$A, alone$B, label = paste0(start, ": A alone"))
    expect_identical(read_xlsx(path, "Cover", range = "B2:B2", header = FALSE)[[1]], "Results for 2024")
    expect_identical(read_xlsx(path, "Cover", range = "C5:C5", header = FALSE)[[1]], as.Date("2024-12-31"))
  }

  skip_if_no_openpyxl()
  # C5 of the template shows dates, so it keeps its format; a new cell
  # gets yyyy-mm-dd.
  path <- template()
  form_b(path)
  seen <- openpyxl(path)
  expect_identical(seen_cell(seen, "C5", "Cover")$format, "d mmm yyyy")
  b2 <- seen_cell(seen, "B2", "Cover")
  expect_identical(b2[c("bold", "size", "font", "align")],
                   list(bold = TRUE, size = "14.0", font = "'Calibri'", align = "'center'"))
  expect_identical(seen$merged$range[seen$merged$sheet == "Cover"], "B2:F2")
  path <- temp_xlsx("results.xlsx")
  form_b(path)
  expect_identical(seen_cell(openpyxl(path), "C5", "Cover")$format, "yyyy-mm-dd")
})

test_that("a merge the sheet has, asked for again with a style, keeps one range and gets the style", {
  path <- template()
  write_cells(path, "Cover", merge = "B2:F2")
  write_cells(path, "Cover", merge = list("B2:F2" = xl_style(fill = "lightyellow")))
  expect_identical(merge_count(cover_xml(path)), 1L)
  skip_if_no_openpyxl()
  expect_identical(seen_cell(openpyxl(path), "B2", "Cover")$fill, "FFFFE0")
})

test_that("a new merge beside one the sheet has is added", {
  path <- template()
  write_cells(path, "Cover", merge = "B2:F2")
  write_cells(path, "Cover", B7 = "Births by region", merge = c("B2:F2", "B7:F7"))
  xml <- cover_xml(path)
  expect_match(xml, '<mergeCells count="2"><mergeCell ref="B2:F2"/><mergeCell ref="B7:F7"/></mergeCells>',
               fixed = TRUE)
})

test_that("a merge the sheet has still keeps its other cells empty, and a partial overlap is refused", {
  path <- template()
  write_cells(path, "Cover", merge = "B2:F2")
  expect_error(write_cells(path, "Cover", C2 = 1, merge = "B2:F2"),
               "C2 is inside the merged range B2:F2, which shows only its top-left cell, B2.", fixed = TRUE)
  expect_no_error(write_cells(path, "Cover", C2 = NA, merge = "B2:F2"))
  expect_no_error(write_cells(path, "Cover", styles = list(C2 = xl_style(bold = TRUE)), merge = "B2:F2"))
  expect_error(write_cells(path, "Cover", merge = "B2:E2"),
               "`merge = \"B2:E2\"` overlaps the merged range B2:F2", fixed = TRUE)
  expect_error(write_cells(path, "Cover", merge = c("B2:F2", "B2:F2")), "overlap, which Excel does not allow")
  expect_identical(merge_count(cover_xml(path)), 1L)
})

test_that("a value's own style goes over styles and merge styles, one property at a time", {
  path <- temp_xlsx()
  write_cells(
    path, "Births",
    B2 = xl_cell("Births by region, 2024", size = 14, color = "#1F4E79"),
    styles = list("B2:F2" = xl_style(align = "center", size = 10, bold = TRUE),
                  B2 = xl_style(italic = TRUE, bold = FALSE)),
    merge = list("B2:F2" = xl_style(fill = "#FFF2CC", color = "#C00000"))
  )
  # The style is the value's, not the range's.
  unmerged <- temp_xlsx()
  write_cells(unmerged, "Births", B2 = xl_cell(1250, size = 14), C2 = 980,
              styles = list("B2:C2" = xl_style(size = 10, bold = TRUE)))
  skip_if_no_openpyxl()
  b2 <- seen_cell(openpyxl(path), "B2")
  expect_identical(b2[c("size", "color", "align", "bold", "italic", "fill")],
                   list(size = "14.0", color = "1F4E79", align = "'center'", bold = FALSE, italic = TRUE,
                        fill = "FFF2CC"))
  seen <- openpyxl(unmerged)
  expect_identical(seen_cell(seen, "B2")[c("size", "bold")], list(size = "14.0", bold = TRUE))
  expect_identical(seen_cell(seen, "C2")[c("size", "bold")], list(size = "10.0", bold = TRUE))
})

test_that("xl_cell() takes NA, formulas, dates and spliced lists", {
  # NA empties the cell, keeps its format and adds the fill.
  path <- template()
  write_cells(path, "Cover", C4 = xl_cell(NA, fill = "lightyellow"))
  expect_identical(read_xlsx(path, "Cover", range = "B4:C4", header = FALSE, types = "text")$C, NA_character_)
  # A date with a format of its own, and a date without one.
  dates <- temp_xlsx()
  write_cells(dates, "Births",
              A1 = xl_cell(as.Date("2024-12-31"), format = "d mmmm yyyy"),
              A2 = xl_cell(as.Date("2024-06-30"), bold = TRUE),
              A3 = xl_cell(as.POSIXlt("2024-12-31 08:30:00", tz = "UTC"), italic = TRUE))
  got <- read_xlsx(dates, range = "A1:A2", header = FALSE)[[1]]
  expect_identical(got, as.Date(c("2024-12-31", "2024-06-30")))
  expect_identical(read_xlsx(dates, range = "A3:A3", header = FALSE)[[1]],
                   as.POSIXct("2024-12-31 08:30:00", tz = "UTC"))
  formula <- temp_xlsx()
  write_cells(formula, "Births", A1 = 2, A2 = 3, A3 = xl_cell(xl_formula("SUM(A1:A2)"), bold = TRUE))
  # Spliced from a list, as `!!!` passes it.
  spliced <- temp_xlsx()
  cells <- list(B2 = xl_cell("Total fertility rate", bold = TRUE), C2 = xl_cell(1.62, format = "0.00"))
  write_cells(spliced, "Births", !!!cells)
  expect_identical(read_xlsx(spliced, range = "C2:C2", header = FALSE)[[1]], 1.62)

  skip_if_no_openpyxl()
  c4 <- seen_cell(openpyxl(path), "C4", "Cover")
  expect_identical(c4[c("value", "format", "fill")], list(value = "", format = "#,##0", fill = "FFFFE0"))
  seen <- openpyxl(dates)
  expect_identical(seen_cell(seen, "A1")$format, "d mmmm yyyy")
  expect_identical(seen_cell(seen, "A2")[c("format", "bold")], list(format = "yyyy-mm-dd", bold = TRUE))
  expect_identical(seen_cell(seen, "A3")[c("format", "italic")], list(format = "yyyy-mm-dd hh:mm:ss", italic = TRUE))
  a3 <- seen_cell(openpyxl(formula), "A3")
  expect_identical(a3[c("type", "value", "bold")], list(type = "f", value = "'=SUM(A1:A2)'", bold = TRUE))
  seen <- openpyxl(spliced)
  expect_true(seen_cell(seen, "B2")$bold)
  expect_identical(seen_cell(seen, "C2")$format, "0.00")
})

test_that("a later value for the same cell replaces an xl_cell(), style and all", {
  path <- temp_xlsx()
  write_cells(path, "Births", B2 = xl_cell("old", bold = TRUE), B2 = "new",
              C2 = "old", C2 = xl_cell("new", italic = TRUE))
  expect_identical(unlist(read_xlsx(path, range = "B2:C2", header = FALSE)), c(B = "new", C = "new"))
  skip_if_no_openpyxl()
  seen <- openpyxl(path)
  expect_false(seen_cell(seen, "B2")$bold)
  expect_true(seen_cell(seen, "C2")$italic)
})

test_that("a percent format given with a value gets the message styles give", {
  given <- expect_message(write_cells(temp_xlsx(), "Births", A1 = xl_cell(25, format = "0%")),
                          class = "rlang_message")
  styled <- expect_message(write_cells(temp_xlsx(), "Births", A1 = 25, styles = list(A1 = xl_style(format = "0%"))),
                           class = "rlang_message")
  expect_identical(conditionMessage(given), conditionMessage(styled))
  expect_match(conditionMessage(given), "A1 has the value 25 and the format \"0%\"", fixed = TRUE)
})

test_that("xl_cell() holds one value, and says how to style more", {
  expect_snapshot(error = TRUE, {
    xl_cell(c(1.62, 1.58))
    xl_cell(matrix(1.62))
    xl_cell(data.frame(asfr = 0.05))
    xl_cell(list(1.62))
    xl_cell(NULL)
    xl_cell(xl_cell(1.62))
    xl_cell(character())
    xl_cell(as.POSIXlt(c("2024-01-01", "2024-07-01"), tz = "UTC"))
    xl_cell(mean)
    xl_cell(1.62, size = 0)
    xl_cell("Births", align = "middle")
  })
})

test_that("xl_cell() prints its value and style", {
  expect_snapshot({
    xl_cell("Results for 2024", bold = TRUE, font = "Calibri", size = 14, align = "center")
    xl_cell(1250)
    xl_cell(NA, fill = "lightyellow")
    xl_cell(xl_formula("SUM(C2:C9)"), bold = TRUE)
    xl_cell(as.Date("2024-12-31"), format = "d mmm yyyy")
    format(xl_cell(1.62, border = c(top = "thin")))
  })
})
