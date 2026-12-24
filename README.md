
# XLSX.jl

[![CI][ci-img]][ci-url]
[![codecov][codecov-img]][codecov-url]
[![stable][docs-stable-img]][docs-stable-url]
[![dev][docs-dev-img]][docs-dev-url]
[![License][license-img]](LICENSE)
[![DOI][doi-img]][doi-url]

[ci-img]: https://img.shields.io/github/actions/workflow/status/JuliaData/XLSX.jl/ci.yml?branch=master&event=push&style=flat-square&logo=githubactions&logoColor=white&labelColor=475569&label=CI
[ci-url]: https://github.com/JuliaData/XLSX.jl/actions/workflows/ci.yml?query=branch%3Amaster
[codecov-img]: https://img.shields.io/codecov/c/github/JuliaData/XLSX.jl/master?style=flat-square&logo=codecov&logoColor=white&labelColor=475569&label=codecov
[codecov-url]: https://codecov.io/gh/JuliaData/XLSX.jl
[docs-stable-img]: https://img.shields.io/badge/docs-stable-16A34A?style=flat-square&logo=gitbook&logoColor=white&labelColor=475569
[docs-stable-url]: https://juliadata.github.io/XLSX.jl/stable
[docs-dev-img]: https://img.shields.io/badge/docs-dev-D97706?style=flat-square&logo=gitbook&logoColor=white&labelColor=475569
[docs-dev-url]: https://juliadata.github.io/XLSX.jl/dev
[license-img]: https://img.shields.io/badge/license-MIT-0284C7?style=flat-square&logo=readme&logoColor=white&labelColor=475569
[doi-img]: https://img.shields.io/badge/DOI-10.5281%2Fzenodo.19894703-DB2777?style=flat-square&logo=doi&logoColor=white&labelColor=475569
[doi-url]: https://doi.org/10.5281/zenodo.19894703

Excel file reader/writer for the Julia language.

## Introduction

**XLSX.jl** is a Julia package to read and write
[Excel](https://www.microsoft.com/microsoft-365/excel) spreadsheet files.

Internally, an Excel XLSX file is just a
[Zip](https://en.wikipedia.org/wiki/Zip_(file_format)) file with a set of
[XML](https://en.wikipedia.org/wiki/XML) files inside.
The formats for these XML files are described in
the [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) standard.

This package follows ECMA-376 to parse and generate XLSX files.

## Requirements

* Julia v1.10 (LTS) or more recent

* Linux, macOS or Windows.

## Installation

From a Julia session, run:

```julia
julia> using Pkg

julia> Pkg.add("XLSX")
```

## Features

* Read and write cell values, ranges and whole tables through the
  [Tables.jl](https://github.com/JuliaData/Tables.jl) interface, so data goes straight to and from a `DataFrame`
* Stream the rows of large files with `eachrow` and `eachtablerow`, without loading the whole sheet
* Cell formatting (fonts, fills, borders, alignment, number formats) and conditional formats
* Formulas and defined names
* Insert and delete rows and columns, with formulas and everything else that refers to them updated
* Data validation, including drop-down lists
* AutoFilter buttons on plain ranges
* Sheet visibility (hidden and very hidden), tab colours, sheet protection and page setup for printing
* Native Excel Tables
* Merged cells, column widths, row heights, hidden and grouped rows and columns, and freeze/split panes
* Hyperlinks, images and cell comments
* Native Excel charts: read, format and create
* [FileIO.jl](https://github.com/JuliaIO/FileIO.jl) integration

See the [documentation](https://juliadata.github.io/XLSX.jl/stable) for guides and the full API.

## Quick Start

```julia
using XLSX, DataFrames

df = DataFrame(name = ["a", "b", "c"], value = [1.5, 2.5, 3.5])
XLSX.writetable("data.xlsx", df; sheetname = "Data", overwrite = true)

df2 = DataFrame(XLSX.readtable("data.xlsx", "Data"))

XLSX.openxlsx("data.xlsx", mode = "rw") do xf
    sheet = xf["Data"]
    sheet["C1"] = "Total"
    XLSX.setFormula(sheet, "C2", "=SUM(B2:B4)")
    XLSX.setFont(sheet, "C1"; bold = true)
end
```

## Source Code

The source code for this package is hosted at
[https://github.com/juliadata/XLSX.jl](https://github.com/juliadata/XLSX.jl).

## License

The source code for the package **XLSX.jl** is licensed under
the [MIT License](https://raw.githubusercontent.com/juliadata/XLSX.jl/master/LICENSE).

## Getting Help

If you're having any trouble, have any questions about this package
or want to ask for a new feature,
just open a new [issue](https://github.com/juliadata/XLSX.jl/issues).

## Contributing

Contributions are always welcome!

To contribute, fork the project on [GitHub](https://github.com/juliadata/XLSX.jl)
and send a Pull Request.

## References

* [ECMA Open XML White Paper](https://www.ecma-international.org/wp-content/uploads/OpenXML-White-Paper.pdf)

* [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/)

* [Excel file limits](https://support.microsoft.com/en-us/excel/excel-specifications-and-limits)

## Related Packages

* [FileIO.jl](https://github.com/JuliaIO/FileIO.jl): simple tabular read and save from/to Excel

* [LibXLSXWriter.jl](https://github.com/jaakkor2/LibXLSXWriter.jl): wrapper for libxlsxwriter_jll. libxlsxwriter is a C library for creating Excel XLSX files

* [XLSXDecrypt.jl](https://github.com/TimG1964/XLSXDecrypt.jl): read and write password-encrypted
  `.xlsx` files, with XLSX.jl.

* [CallFromExcel.jl](https://github.com/PGS62/CallFromExcel.jl): call Julia from Excel worksheet
  formulas and VBA (64-bit Excel for Windows).
