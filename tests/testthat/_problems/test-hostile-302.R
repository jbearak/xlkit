# Extracted from test-hostile.R:302

# setup ------------------------------------------------------------------------
library(testthat)
test_env <- simulate_test_env(package = "xlkit", path = "..")
attach(test_env, warn.conflicts = FALSE)

# test -------------------------------------------------------------------------
path <- temp_copy(fixture("lower-ranges.xlsx"))
before <- zip_parts(path)
expect_error(write_cells(path, "Births", A2 = 5), "part of an array formula over A1:A2")
expect_error(write_cells(path, "Births", D1 = 42), "inside the merged range C1:D1")
expect_error(write_cells(path, "Births", merge = "A2:A3"), "would hide the value in A2")
expect_error(write_cells(path, "Births", merge = "A1:A2"), "would hide the value in A2")
expect_identical(zip_parts(path), before)
write_cells(path, "Births", merge = "A3:A4")
