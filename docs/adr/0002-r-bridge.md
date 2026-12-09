# The R bridge: Rust never calls R

Rust code runs only on plain memory. To read, Rust parses the sheet into
columns of its own (`Vec<f64>`, `Vec<i32>`, `Vec<u8>` for logicals,
strings as one byte buffer with offsets) and returns them through a C
ABI; one C file, `src/init.c`, copies them into R vectors and frees the
Rust side. To write, C reads R's vectors into a struct of pointers and
lengths (doubles, integers, and strings as `const char *` from
`translateCharUTF8`) and passes it to Rust, which only reads it.

Because Rust never calls R's API, an R error can never jump over a
Rust frame, and Rust never needs `PROTECT`. Rust reports failures as a
status code and a UTF-8 message. C returns them to R, which raises the
error with rlang, after Rust has returned and freed what it held. If R
fails while C copies a result (out of memory), an external pointer's
finalizer frees the Rust buffers.

Rust keeps no state between calls, with one exception: `read_sheets()`
asks Rust to keep the workbook it reads open (`xl_hold`) and releases it
when it returns, even on an error. Opening a workbook checks every part
and reads its shared strings and styles, and doing that once per sheet
made a workbook of thousands of small sheets take time that grows with
the square of their number. A read of another file, or of the same file
after its size or time of change moved, opens that file as usual.

## Considered options

- **dtaparser's bridge**, where Rust fills R vectors through shims that
  run under `R_UnwindProtect`. It keeps one copy of the data, which
  matters for 10 GB `.dta` files. A worksheet is at most 1,048,576 rows,
  and calamine holds the sheet in memory anyway, so a second copy for
  the copy into R costs little, and the bridge stays simple.
- **extendr**: a large dependency and macros for a bridge of a few
  hundred lines, as dta-parser ADR 0007 found.
