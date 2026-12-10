# xl_cell() holds one value, and says how to style more

    Code
      xl_cell(c(1.62, 1.58))
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It has 2 values.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(matrix(1.62))
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It is a 1 x 1 matrix.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(data.frame(asfr = 0.05))
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It is a data frame.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(list(1.62))
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It is a list.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(NULL)
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It is NULL.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(xl_cell(1.62))
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It is already an `xl_cell()`.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(character())
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It has no values.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(as.POSIXlt(c("2024-01-01", "2024-07-01"), tz = "UTC"))
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It has 2 values.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(mean)
    Condition
      Error in `xl_cell()`:
      ! `value` must be one value for one cell, such as a number, text, a date or NA.
      x It is a function.
      i Write a vector, matrix or data frame bare, and style its cells with `styles`, such as `styles = list("B2:D4" = xl_style(bold = TRUE))`.
    Code
      xl_cell(1.62, size = 0)
    Condition
      Error in `xl_cell()`:
      ! `size` must be a font size in points, from 1 to 409, or NULL.
    Code
      xl_cell("Births", align = "middle")
    Condition
      Error in `xl_cell()`:
      ! `align` must be "left", "center" or "right", or NULL.
      x It is "middle".

# xl_cell() prints its value and style

    Code
      xl_cell("Results for 2024", bold = TRUE, font = "Calibri", size = 14, align = "center")
    Output
      <xl_cell> "Results for 2024" with bold, size 14, font "Calibri", align "center"
    Code
      xl_cell(1250)
    Output
      <xl_cell> 1250 (keeps the cell's style)
    Code
      xl_cell(NA, fill = "lightyellow")
    Output
      <xl_cell> NA with fill "#FFFFE0"
    Code
      xl_cell(xl_formula("SUM(C2:C9)"), bold = TRUE)
    Output
      <xl_cell> =SUM(C2:C9) with bold
    Code
      xl_cell(as.Date("2024-12-31"), format = "d mmm yyyy")
    Output
      <xl_cell> 2024-12-31 with format "d mmm yyyy"
    Code
      format(xl_cell(1.62, border = c(top = "thin")))
    Output
      [1] "<xl_cell> 1.62 with border top thin"

