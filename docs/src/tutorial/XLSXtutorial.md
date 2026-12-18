```@meta
# The doctests read myfile.xlsx, which sits beside this page. Each one moves into this
# folder and moves back afterwards: the rest of the build, writing the HTML included,
# works relative to the folder it started in.
DocTestSetup = quote
    import XLSX
    global _doctest_start_dir = pwd()
    cd(joinpath(pkgdir(XLSX), "docs", "src", "tutorial"))
end
DocTestTeardown = quote
    cd(_doctest_start_dir)
end
```

# XLSX Tutorial

## Setup

First, make sure you have the **XLSX.jl** package installed.

```julia
julia> using Pkg

julia> Pkg.add("XLSX")
```

## Getting Started

The basic usage is to read an Excel file and read values.

```jldoctest tutorial
julia> import XLSX

julia> xf = XLSX.readxlsx("myfile.xlsx")
XLSXFile("myfile.xlsx") containing 3 Worksheets
            sheetname size          range
-------------------------------------------------
              mysheet 4x2           A1:B4
           othersheet 1x1           A1:A1
                named 4x2           A1:B4

julia> XLSX.sheetnames(xf)
3-element Vector{String}:
 "mysheet"
 "othersheet"
 "named"

julia> sh = xf["mysheet"] # get a reference to a Worksheet
4×2 Worksheet: ["mysheet"](A1:B4)

julia> sh[2, 2] # access element "B2" (2nd row, 2nd column)
"first"

julia> sh["B2"] # you can also use the cell name
"first"

julia> sh["A2:B4"] # or a cell range
3×2 Matrix{Any}:
 1  "first"
 2  "second"
 3  "third"

julia> XLSX.readdata("myfile.xlsx", "mysheet", "A2:B4") # shorthand for all above
3×2 Matrix{Any}:
 1  "first"
 2  "second"
 3  "third"

julia> sh[:] # all data inside worksheet's dimension
4×2 Matrix{Any}:
  "HeaderA"  "HeaderB"
 1           "first"
 2           "second"
 3           "third"

julia> xf["mysheet!A2:B4"] # you can also query values using a sheet reference
3×2 Matrix{Any}:
 1  "first"
 2  "second"
 3  "third"

julia> xf["mysheet!A:B"] # Column ranges are also supported
4×2 Matrix{Any}:
  "HeaderA"  "HeaderB"
 1           "first"
 2           "second"
 3           "third"

julia> xf["mysheet!2:4"] # And so are row ranges
3×2 Matrix{Any}:
 1  "first"
 2  "second"
 3  "third"

julia> xf["NAMED_CELL"] # you can even read named ranges
"B4 is a named cell from sheet \"named\""
```

To follow along, download [`myfile.xlsx`](myfile.xlsx).

To inspect the internal representation of each cell, use the `getcell` or `getcellrange` methods.
They show a summary of what each cell stores, such as `XLSX.Cell(B2, 102)` or `XLSX.Cell(A1, sst #0)`.
Strings are stored once in the workbook's shared strings table (sst), so a cell shows the string's index there. Use `getdata` to get the value itself.

The example above used `xf = XLSX.readxlsx(filename)` to open a file, so all file contents are fetched at once from disk.

You can also use `XLSX.openxlsx` to read file contents as needed (see [Reading Large Excel Files and Caching](@ref)).

If you need to read or write an Excel file that is protected with a password, consider using [XLSXDecrypt.jl](https://github.com/TimG1964/XLSXDecrypt.jl) with XLSX.jl.

## Data Types

This package uses the following concrete types when handling XLSX files.

```@docs
XLSX.CellConcreteType
```

- Abstract types of these concrete types are converted to the appropriate concrete type when writing.

- `Nothing` values are converted to `Missing` when writing.

## Read Tabular Data

The [`XLSX.gettable`](@ref) method returns tabular data from a spreadsheet as a struct `XLSX.DataTable`
that implements [`Tables.jl`](https://github.com/JuliaData/Tables.jl) interface.
You can use it to create a `DataFrame` from [DataFrames.jl](https://github.com/JuliaData/DataFrames.jl).
Check the docstring for `gettable` method for more advanced options.

There are also two helper methods [`XLSX.readtable`](@ref) and [`XLSX.readto`](@ref) to read from file 
directly, as shown in the following examples.

```julia
julia> using DataFrames, XLSX

julia> df = DataFrame(XLSX.readtable("myfile.xlsx", "mysheet")) # Returns a `Tables.jl` table that `DataFrame` can accept
3×2 DataFrame
 Row │ HeaderA  HeaderB 
     │ Int64    String  
─────┼──────────────────
   1 │       1  first
   2 │       2  second
   3 │       3  third

julia> df = XLSX.readto("myfile.xlsx", "mysheet", DataFrame) # Returns a `DataFrame` directly.
3×2 DataFrame
 Row │ HeaderA  HeaderB 
     │ Int64    String  
─────┼──────────────────
   1 │       1  first
   2 │       2  second
   3 │       3  third


```

The third argument chooses the columns, as in `"A:B"`. A cell range chooses the rows
as well: its first row is the header and its last row the last one read. This reads one
of several tables on a sheet:

```julia
julia> teams = DataFrame(XLSX.readtable("myfile.xlsx", "summary", "A1:C4"))   # header in row 1

julia> players = DataFrame(XLSX.readtable("myfile.xlsx", "summary", "A6:C21"))  # header in row 6
```

## Read an Excel Table

Excel Tables (created in Excel with *Insert → Table*, or via `Ctrl+T`) are named,
structured ranges. XLSX.jl reads them as `XLSX.Table` objects, which know their own
bounds — so unlike a plain cell range, there's no need to work out where the data
starts and stops, and the header row and any totals row are excluded automatically.

```julia
julia> import XLSX

julia> xf = XLSX.readxlsx("tables.xlsx")

julia> sh = xf["Sheet1"]

julia> XLSX.tables(sh)          # every Table on the sheet
2-element Vector{XLSX.Table}:
 Table("IO_Table", A1:C8, 3 cols)
 Table("Age_height", E1:G6, 3 cols, +totals)

julia> t = XLSX.table(sh, "Age_height")
XLSX.Table: "Age_height"
  id      : 2
  range   : E1:G6
  columns : name, age, height
  style   : TableStyleMedium2 (row stripes)
  totals  : yes
```

A `Table` conforms to the `Tables.jl` interface, so it can be passed straight to a
sink, or read via [`XLSX.gettable`](@ref) / [`XLSX.getdata`](@ref):

```julia
julia> using DataFrames

julia> DataFrame(t)             # Tables.jl source

julia> XLSX.gettable(t)         # as an XLSX.DataTable

julia> XLSX.getdata(t)          # as a Matrix
```

To read a Table straight from a file, pass `table_name` to
[`XLSX.readtable`](@ref) or [`XLSX.readto`](@ref):

```julia
julia> df = XLSX.readto("tables.xlsx", "Sheet1", DataFrame; table_name="Age_height")

julia> df = XLSX.readto("tables.xlsx", DataFrame; table_name="Age_height")  # searches all sheets
```

Tables can also be created and modified — see [`XLSX.addtable!`](@ref),
[`XLSX.settotals!`](@ref), [`XLSX.appendtable!`](@ref) and
[`XLSX.deletetable!`](@ref), and `writetable`'s `as_table` keyword.

## Reading Cells as a Julia Matrix

Use [`XLSX.readdata`](@ref) or [`XLSX.getdata`](@ref) to read content as a Julia matrix.
The cells come as they are, so a header row is just the first row of the matrix; for
column names and a type for each column, use [`XLSX.readtable`](@ref) above.

```jldoctest tutorial
julia> import XLSX

julia> m = XLSX.readdata("myfile.xlsx", "mysheet!A1:B3")
3×2 Matrix{Any}:
  "HeaderA"  "HeaderB"
 1           "first"
 2           "second"
```

Indexing in a `Worksheet` will dispatch to [`XLSX.getdata`](@ref) method.

```jldoctest tutorial
julia> xf = XLSX.readxlsx("myfile.xlsx")
XLSXFile("myfile.xlsx") containing 3 Worksheets
            sheetname size          range
-------------------------------------------------
              mysheet 4x2           A1:B4
           othersheet 1x1           A1:A1
                named 4x2           A1:B4

julia> xf["mysheet!A1:B3"]
3×2 Matrix{Any}:
  "HeaderA"  "HeaderB"
 1           "first"
 2           "second"

julia> sheet = xf["mysheet"]
4×2 Worksheet: ["mysheet"](A1:B4)

julia> sheet["A1:B3"]
3×2 Matrix{Any}:
  "HeaderA"  "HeaderB"
 1           "first"
 2           "second"
```

But indexing in a single cell will return a single value instead of a matrix.

```jldoctest tutorial
julia> sheet["A1"]
"HeaderA"
```

If you don't know the desired range in advance, you can take advantage of the
[`XLSX.readtable`](@ref) and [`XLSX.gettable`](@ref) methods.

```jldoctest tutorial
julia> dtable = XLSX.readtable("myfile.xlsx", "mysheet")
XLSX.DataTable with 2 columns and 3 rows.

julia> m = hcat(dtable.data...)
3×2 Matrix{Any}:
 1  "first"
 2  "second"
 3  "third"
```

## Reading Large Excel Files and Caching

The method `XLSX.openxlsx` has a `enable_cache` option to control worksheet cells caching.

Cache is enabled by default, so if you read a worksheet cell twice it will use the cached value instead of reading from disk 
the second time.

If `enable_cache=false`, worksheet cells will always be read from disk. In addition, if `enable_cache=false` 
and `openxlsx` is used with do-syntax, the xlsx file itself will be opened as a `FileArray` so that the 
zip archives themselves are not read into memory. This is useful when you want to read a spreadsheet that 
doesn't fit into memory.

The following example shows how you would read worksheet cells, one row at a time,
where `myfile.xlsx` is a spreadsheet that doesn't fit into memory.

```jldoctest tutorial
julia> XLSX.openxlsx("myfile.xlsx", enable_cache=false) do f
           sheet = f["mysheet"]
           for r in XLSX.eachrow(sheet)
              # r is a `SheetRow`. Values are read using column references
              rn = XLSX.row_number(r) # `SheetRow` row number
              v1 = r[1]    # will read value at column 1
              v2 = r["B"]  # will read value at column 2
              println("v1=$v1, v2=$v2")
           end
       end
v1=HeaderA, v2=HeaderB
v1=1, v2=first
v1=2, v2=second
v1=3, v2=third
```

You could also stream tabular data using `XLSX.eachtablerow(sheet)`, which is the underlying iterator in the `gettable` method.
Check docstrings for `XLSX.eachtablerow` for more advanced options.

```jldoctest tutorial
julia> XLSX.openxlsx("myfile.xlsx", enable_cache=false) do f
           sheet = f["mysheet"]
           for r in XLSX.eachtablerow(sheet)
               # r is a `TableRow`. Values are read using column labels or numbers
               rn = XLSX.row_number(r) # `TableRow` row number
               v1 = r[1] # will read value at table column 1
               v2 = r[:HeaderB] # will read value at column labeled `:HeaderB`
               println("v1=$v1, v2=$v2")
            end
       end
v1=1, v2=first
v1=2, v2=second
v1=3, v2=third
```

## Writing Excel Files

This section shows ways of writing values. For the ways of creating, opening and saving
workbooks, see [Creating and editing workbooks](creatingWorkbooks.md).

### Create New Files

Opening a file in `write` mode with `XLSX.openxlsx` will open a new (blank) Excel file for editing.

```julia
XLSX.openxlsx("my_new_file.xlsx", mode="w") do xf
    sheet = xf[1]
    XLSX.renamesheet!(sheet, "new_sheet") # Default sheet name is `Sheet1`
    sheet["A1"] = "this"
    sheet["A2"] = "is a"
    sheet["A3"] = "new file"
    sheet["A4"] = 100

    # Vectors and matricies fill from the anchor cell
    sheet["A5"] = collect(1:5) # Fills a row `A5:E5` - equivalent to `sheet["A5", dim=2] = collect(1:4)`
    sheet["A6"] = ["this", "fills", "across", "five", "cells"] # Fills `A6:E6`
    sheet["B1", dim=1] = collect(1:4)  # will fill a column from `B1:B4`
    sheet["C1"] = ["this"; "fills"; "a"; "column";;] # a 4x1 matrix fills a column `D1:D4`
    sheet["A7"] = [ 1 2 3 ; 4 5 6 ; 7 8 9 ] # will add a 3x3 matrix from `A7:C9`
    
    # Or name a 1D range explicitly to fill from a vector - the number of values must match the number of cells
    sheet["D1:D4"] = ["this", "fills", "a", "column"] # Also fills a column from `D1:D4`
    sheet["A10:C10"] = [1, 2, 3] # This fills a row from `A10:C10`
end
```

### Edit Existing Files

Opening a file in `read-write` mode with `XLSX.openxlsx` will open an existing Excel file for editing.
This will preserve existing data and formatting in the original file.

```julia
XLSX.openxlsx("my_new_file.xlsx", mode="rw") do xf
    sheet = xf[1]
    sheet["B1"] = "new data"
end
```

!!! warning

    Using do-block syntax in "rw" mode will overwrite the file you read in with the modified data when the do block ends. To keep the original, open the file in "rw" mode without a do block and write the `XLSXFile` to another file name with [`XLSX.writexlsx`](@ref). Parts XLSX.jl doesn't model, such as pivot tables and slicers, are kept but not refreshed: see the warning on [`XLSX.openxlsx`](@ref).

### Export Tabular Data from a Worksheet

Given a sheet reference, use the `XLSX.writetable!` method. Anchor cell defaults to cell `"A1"`.

```julia
using XLSX, Test

filename = "myfile.xlsx"

columns = Vector()
push!(columns, [1, 2, 3])
push!(columns, ["a", "b", "c"])

labels = [ "column_1", "column_2"]

XLSX.openxlsx(filename, mode="w") do xf
    sheet = xf[1]
    XLSX.writetable!(sheet, columns, labels, anchor_cell=XLSX.CellRef("B2"))

    # write the same data to a new sheet
    newsheet = addsheet!(xf, "my_new_sheet")
    XLSX.writetable!(newsheet, columns, labels, anchor_cell=XLSX.CellRef("B2"))

end

# read data back
XLSX.openxlsx(filename) do xf
    sheet = xf[1]
    @test sheet["B2"] == "column_1"
    @test sheet["C2"] == "column_2"
    @test sheet["B3"] == 1
    @test sheet["B4"] == 2
    @test sheet["B5"] == 3
    @test sheet["C3"] == "a"
    @test sheet["C4"] == "b"
    @test sheet["C5"] == "c"

    newsheet = xf["my_new_sheet"]
    @test newsheet["B2"] == "column_1"
    @test newsheet["C2"] == "column_2"
    @test newsheet["B3"] == 1
    @test newsheet["B4"] == 2
    @test newsheet["B5"] == 3
    @test newsheet["C3"] == "a"
    @test newsheet["C4"] == "b"
    @test newsheet["C5"] == "c"
end
```

You can also use `XLSX.writetable` to write directly to a new file (see next section).

### Export Tabular Data from any `Tables.jl` compatible source

To export tabular data to Excel, use `XLSX.writetable` method, which accepts either columns and column names,
or any `Tables.jl` table.

```julia
julia> using Dates

julia> import DataFrames, XLSX

julia> df = DataFrames.DataFrame(integers=[1, 2, 3, 4], strings=["Hey", "You", "Out", "There"], floats=[10.2, 20.3, 30.4, 40.5], dates=[Date(2018,2,20), Date(2018,2,21), Date(2018,2,22), Date(2018,2,23)], times=[Dates.Time(19,10), Dates.Time(19,20), Dates.Time(19,30), Dates.Time(19,40)], datetimes=[Dates.DateTime(2018,5,20,19,10), Dates.DateTime(2018,5,20,19,20), Dates.DateTime(2018,5,20,19,30), Dates.DateTime(2018,5,20,19,40)])
4×6 DataFrame
 Row │ integers  strings  floats   dates       times     datetimes
     │ Int64     String   Float64  Date        Time      DateTime
─────┼───────────────────────────────────────────────────────────────────────
   1 │        1  Hey         10.2  2018-02-20  19:10:00  2018-05-20T19:10:00
   2 │        2  You         20.3  2018-02-21  19:20:00  2018-05-20T19:20:00
   3 │        3  Out         30.4  2018-02-22  19:30:00  2018-05-20T19:30:00
   4 │        4  There       40.5  2018-02-23  19:40:00  2018-05-20T19:40:00

julia> XLSX.writetable("df.xlsx", df)
```
Pass `as_table=true` to write the data as an Excel Table rather than plain cells:

```julia
julia> XLSX.writetable("df.xlsx", df; as_table=true, table_name="Data")
```

You can also export multiple tables to Excel, each table in a separate worksheet.
Pass a `(columns, names)` tuple to a keyword argument for each sheet name, or a
vector of `("sheet name", columns, names)` tuples if the sheet names aren't valid
Julia identifiers. For any Tables.jl-compatible source, pass a list of
`"sheet name" => table` or `:sheet_name => table` pairs, or the pairs as separate
arguments.

```julia
julia> import DataFrames, XLSX

julia> df1 = DataFrames.DataFrame(COL1=[10,20,30], COL2=["Fist", "Sec", "Third"])
3×2 DataFrame
 Row │ COL1   COL2
     │ Int64  String
─────┼───────────────
   1 │    10  Fist
   2 │    20  Sec
   3 │    30  Third

julia> df2 = DataFrames.DataFrame(AA=["aa", "bb"], AB=[10.1, 10.2])
2×2 DataFrame
 Row │ AA      AB
     │ String  Float64
─────┼─────────────────
   1 │ aa         10.1
   2 │ bb         10.2

julia> XLSX.writetable("report.xlsx", "REPORT_A" => df1, :REPORT_B => df2)
```

Or, alternatively, with plain vectors rather than a DataFrame

```
julia> cols_a = [[10, 20, 30], ["Fist", "Sec", "Third"]];

julia> names_a = ["COL1", "COL2"];

julia> cols_b = [["aa", "bb"], [10.1, 10.2]];

julia> names_b = ["AA", "AB"];

julia> XLSX.writetable("report_columns.xlsx"; REPORT_A=(cols_a, names_a), REPORT_B=(cols_b, names_b))
```

Sheet names given as keywords must be valid Julia identifiers. For names like
`"Report A"`, pass a vector of `(sheetname, columns, names)` tuples instead:

```
julia> XLSX.writetable("report_columns.xlsx",
           [("Report A", cols_a, names_a), ("Report B", cols_b, names_b)];
           overwrite=true)
```

Finally, this last example shows how to do the same thing, but when you don't know how many tables you'll be exporting in advance.

```julia
df1 = DataFrame(A=[1,2], B=[3,4])
df2 = DataFrame(C=["Hey", "you"], D=["out", "there"])

sheet_names = [ "1st", "2nd" ]
dataframes = [ df1, df2 ]

@assert length(sheet_names) == length(dataframes)

XLSX.openxlsx("report.xlsx", mode="w") do xf
    for i in eachindex(sheet_names)
        sheet_name = sheet_names[i]
        df = dataframes[i]
        
        if i == firstindex(sheet_names)
            sheet = xf[1]
            XLSX.renamesheet!(sheet, sheet_name)
            XLSX.writetable!(sheet, df)
        else
            sheet = XLSX.addsheet!(xf, sheet_name)
            XLSX.writetable!(sheet, df)        
        end
    end
end
```

## Tables.jl interface

The types XLSX.DataTable, XLSX.TableRowIterator and XLSX.Table (an Excel Table) all conform to the 
[Tables.jl](https://github.com/JuliaData/Tables.jl) interface. An instance of `XLSX.TableRowIterator` 
is created by `XLSX.eachtablerow(sheet)`; for an Excel Table, `XLSX.eachtablerow(t)` returns 
an `XLSX.XLSXTableRowIterator`.

Also, both `XLSX.writetable` and `XLSX.XLSXFile` accept an argument that conforms to the `Tables.jl` interface.

As an example, the type `DataFrame` from [DataFrames](https://github.com/JuliaData/DataFrames.jl) package
supports the `Tables.jl` interface. The following code writes and reads back a `DataFrame` to an Excel file.

```julia
julia> using Dates

julia> import DataFrames, XLSX

julia> df = DataFrames.DataFrame(integers=[1, 2, 3, 4], strings=["Hey", "You", "Out", "There"], floats=[10.2, 20.3, 30.4, 40.5], dates=[Date(2018,2,20), Date(2018,2,21), Date(2018,2,22), Date(2018,2,23)], times=[Dates.Time(19,10), Dates.Time(19,20), Dates.Time(19,30), Dates.Time(19,40)], datetimes=[Dates.DateTime(2018,5,20,19,10), Dates.DateTime(2018,5,20,19,20), Dates.DateTime(2018,5,20,19,30), Dates.DateTime(2018,5,20,19,40)])
4×6 DataFrame
 Row │ integers  strings  floats   dates       times     datetimes
     │ Int64     String   Float64  Date        Time      DateTime
─────┼───────────────────────────────────────────────────────────────────────
   1 │        1  Hey         10.2  2018-02-20  19:10:00  2018-05-20T19:10:00
   2 │        2  You         20.3  2018-02-21  19:20:00  2018-05-20T19:20:00
   3 │        3  Out         30.4  2018-02-22  19:30:00  2018-05-20T19:30:00
   4 │        4  There       40.5  2018-02-23  19:40:00  2018-05-20T19:40:00

julia> XLSX.writetable("output_table.xlsx", df, overwrite=true, sheetname="report", anchor_cell="B2")

julia> f = XLSX.readxlsx("output_table.xlsx")
XLSXFile("output_table.xlsx") containing 1 Worksheet
            sheetname size          range
-------------------------------------------------
               report 6x7           A1:G6


julia> s = f["report"]
6×7 Worksheet: ["report"](A1:G6)

julia> df2 = XLSX.eachtablerow(s) |> DataFrames.DataFrame
4×6 DataFrame
 Row │ integers  strings  floats   dates       times     datetimes
     │ Int64     String   Float64  Date        Time      DateTime
─────┼───────────────────────────────────────────────────────────────────────
   1 │        1  Hey         10.2  2018-02-20  19:10:00  2018-05-20T19:10:00
   2 │        2  You         20.3  2018-02-21  19:20:00  2018-05-20T19:20:00
   3 │        3  Out         30.4  2018-02-22  19:30:00  2018-05-20T19:30:00
   4 │        4  There       40.5  2018-02-23  19:40:00  2018-05-20T19:40:00
```
Some other packages provide functions (such as `CSV.read`) that can take a sink function 
to accept a `Tables.jl` table. `XLSXFile` can serve as such a sink function, allowing 
`XLSXFile` objects to be created directly.

For example, using the example of `CSV.read`:
```
julia> using CSV, XLSX

julia> xf = CSV.read("iris.csv", XLSXFile)
XLSXFile("blank.xlsx") containing 1 Worksheet
            sheetname size          range
-------------------------------------------------
               Sheet1 151x5         A1:E151
```