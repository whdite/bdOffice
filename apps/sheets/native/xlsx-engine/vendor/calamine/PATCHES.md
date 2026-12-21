# Calamine 0.38.0

The MIT-licensed library sources are from the crates.io release, with tests, examples, benches and their manifest entries omitted from packaging. The application uses this local copy so Windows, macOS and offline builds use the same decoder.

Local changes are limited to binary reference decoding and single-cell array formulas in src/xls.rs, src/xlsb/mod.rs, src/xlsb/cells_reader.rs and src/utils.rs. Reference coordinates are decoded from the packed column flags. The sheet index in an XLS area token must be resolved through EXTERNSHEET just like a single reference. The new code also resolves supported future-function names such as _xlfn.XLOOKUP from the array formula record.

Before replacing this copy, run the parent crate's legacy workbook tests and the desktop interop suite. Keep the upstream license.
