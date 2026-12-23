# Opens every workbook in a folder in Excel, and lists those it can't open or would repair:
#
#     julia --project=ENV test/open_in_excel.jl [FOLDER]
#
# ENV is an environment with XLSX.jl. FOLDER is where the tests save their files when
# `SAVE_FILES` is true (see runtests.jl). It needs Windows, with Excel.
#
# The files are copied to a temporary folder and opened there, read-only, with macros and
# links off, in Excels of their own: any already running is left alone.
#
# With its prompts off, Excel refuses a file it would otherwise offer to repair. Two damaged
# files are opened first, to check that it does. One fault it is known to let through is a
# defined name that is also a cell's, such as `A1`.
#
# Each is given a password, so one that needs another is refused rather than asked about.
using XLSX

# The testsets that leave a workbook Excel can't open, on purpose, as they start the names of
# their files. Theirs are listed too, but only others count as failures.
const BROKEN_ON_PURPOSE = [
    # files/
    "dates",                                            # a date that isn't one
    "ensure_workbook_is_xlsx__-_",                      # a content type missing or unknown
    "check_minimum_requirements_-_missing_mandatory",
    "byte_scanner__caches_match_the_cursor_s",          # some made from invalid sheets
    # tables/ and sheets/
    "parse_totals_settings_-_unrecognized",
    "deletesheet__keeps_shared_parts",                  # an empty pivot cache
    "shared_formulas_the_edit_moves_alike",             # one that refers to another sheet
    "a_one-cell_shared_formula",                        # its range altered
    "consolidated_ranges",                              # a link to a file that isn't there
    # charts/
    "getChartKind",                                     # a chart with nothing in it
    "a_new_chart_s_anchor_takes_the_drawing_s",         # a namespace not declared
    "style_rung__no_answer_where_Excel",                # a chart without its style part
    "axis_ids_past_Int32",                              # Excel refuses ids that large
    "setChartAnchor_on_other_programs",                 # a chart in half a group of shapes
]

const COPIES = 2          # Excels running at once
const BATCH = 100         # files each is given at a time
const TIMEOUT = 600       # seconds for a batch, in case Excel stops to ask something

const SCRIPT = """
Set excel = CreateObject("Excel.Application")
excel.DisplayAlerts = False
excel.AskToUpdateLinks = False
excel.EnableEvents = False
excel.AutomationSecurity = 3
Set list = CreateObject("Scripting.FileSystemObject").OpenTextFile(WScript.Arguments(0))
On Error Resume Next
Do Until list.AtEndOfStream
    path = list.ReadLine
    Err.Clear
    Set book = Nothing
    Set book = excel.Workbooks.Open(path, 0, True, , "none")
    If Err.Number = 0 And Not book Is Nothing Then
        WScript.Echo path
        book.Close False
    End If
Loop
excel.Quit
"""

# Those of `files` Excel didn't open.
function refused(files, work)
    list, io = mktemp(work; cleanup=false)
    foreach(f -> println(io, f), files)
    close(io)
    out = IOBuffer()
    script = joinpath(work, "open.vbs")
    p = run(pipeline(`cscript //nologo //T:$TIMEOUT $script $list`; stdout=out); wait=false)
    wait(p)
    opened = Set(strip.(split(String(take!(out)), '\n')))
    return filter(!in(opened), files)
end

# A copy of the workbook `src` with `change` made to its first sheet's XML.
function damaged(src, dst, change)
    r = XLSX.ZipArchives.ZipReader(read(src))
    XLSX.ZipArchives.ZipWriter(dst) do w
        for n in XLSX.ZipArchives.zip_names(r)
            xml = XLSX.ZipArchives.zip_readentry(r, n, String)
            n == "xl/worksheets/sheet1.xml" && (xml = replace(xml, change))
            XLSX.ZipArchives.zip_writefile(w, n, codeunits(xml))
        end
    end
    return dst
end

function check_the_check(work)
    dir = mkdir(joinpath(work, "check"))
    good, xf = joinpath(dir, "good.xlsx"), XLSX.newxlsx("s")
    xf["s"]["A1"] = "text"
    XLSX.writexlsx(good, xf)
    merge = "</sheetData><mergeCells count=\"1\"><mergeCell ref=\"nowhere\"/></mergeCells>"
    bad = [
        damaged(good, joinpath(dir, "bad1.xlsx"), "</sheetData>" => merge),
        damaged(good, joinpath(dir, "bad2.xlsx"), "<v>0</v>" => "<v>99</v>"),
    ]
    refused([good; bad], work) == bad ||
        error("Excel didn't open a good file, or opened a damaged one: this check isn't reliable here.")
    return nothing
end

function main(folder)
    files = filter(f -> occursin(r"\.xl[st][xm]$"i, f), readdir(folder))
    isempty(files) && error("No workbooks in $folder")
    failed = String[]
    mktempdir() do work
        write(joinpath(work, "open.vbs"), replace(SCRIPT, "\n" => "\r\n"))
        check_the_check(work)
        copies = [cp(joinpath(folder, f), joinpath(work, f)) for f in files]
        batches = collect(Iterators.partition(copies, BATCH))
        asyncmap(batches; ntasks=COPIES) do batch
            # one file can stop the rest of its batch: each one missing is tried on its own
            for f in refused(collect(batch), work)
                isempty(refused([f], work)) || push!(failed, basename(f))
            end
        end
    end
    label(f) = replace(f, r"^outfile_\d+_" => "")
    expected = filter(f -> any(b -> startswith(label(f), b), BROKEN_ON_PURPOSE), failed)
    setdiff!(failed, expected)
    foreach(f -> println("not opened, as expected: ", f), sort!(expected))
    foreach(f -> println("NOT OPENED: ", f), sort!(failed))
    println(
        "$(length(files)) files: Excel can't open $(length(failed)), and " *
        "$(length(expected)) broken on purpose.",
    )
    return isempty(failed)
end

main(isempty(ARGS) ? joinpath(@__DIR__, "data", "output_files") : ARGS[1]) || exit(1)
