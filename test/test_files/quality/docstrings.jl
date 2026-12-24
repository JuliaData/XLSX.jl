#
# docstrings.jl - every docstring in the package's source is attached to the definition
# it documents. Julia attaches a docstring only to the code straight after it: a blank
# line or a comment in between leaves it a bare string, dropped without a warning, and
# code moved in between takes the docstring for itself.
#

using Base.JuliaSyntax:
    parseall, SyntaxNode, children, kind, first_byte, last_byte, source_line, @K_str

# (`byte_range` is newer than Julia 1.10's JuliaSyntax)
_bytes(n) = first_byte(n):last_byte(n)

# The name a docstring's signature line gives (`f(x)`, `M.f(x)`, `T{S}`, `@m`), or `nothing` when
# the line is prose, not a signature.
function _doc_name(doc::AbstractString)
    lines = filter(!isempty, strip.(split(replace(doc, "\"\"\"" => "", "\"" => ""), '\n')))
    isempty(lines) && return nothing
    m = match(r"^(?:[A-Za-z_]\w*\.)*(@?[A-Za-z_][\w!]*)\s*[({]", first(lines))
    return m === nothing ? nothing : (String(m[1]), String(first(lines)))
end

# The name a definition defines.
function _def_name(src::AbstractString)
    s = replace(
        src,
        r"^(?:(?:@inline|@noinline|@generated|Base\.@kwdef|@kwdef|const|global|mutable|abstract type|primitive type|struct|function|macro)\s+)+" => "",
    )
    m = match(r"^(?:\(\w*::)?(?:[A-Za-z_]\w*\.)*([A-Za-z_][\w!]*)", s)
    return m === nothing ? nothing : String(m[1])
end

# (file, line, problem) for each docstring not attached to what it documents, in the `.jl` files
# under `dirs`.
function misplaced_docstrings(dirs)
    bad = Tuple{String,Int,String}[]
    for dir in dirs, (root, _, files) in walkdir(dir), f in files
        endswith(f, ".jl") || continue
        path = joinpath(root, f)
        src = read(path, String)
        tree = parseall(SyntaxNode, src; filename=path, ignore_warnings=true)
        line(n) = source_line(n.source, first(_bytes(n)))
        function walk(node)
            for ch in something(children(node), SyntaxNode[])
                k = kind(ch)
                if k == K"doc"
                    d, def = children(ch)
                    sig = _doc_name(src[_bytes(d)])
                    name = _def_name(strip(src[_bytes(def)]))
                    if sig !== nothing &&
                        name !== nothing &&
                        sig[1] != name &&
                        !occursin(name, sig[2])
                        push!(
                            bad,
                            (
                                relpath(path, dirname(dir)),
                                line(def),
                                "the docstring of `$(sig[1])` is on `$name`",
                            ),
                        )
                    end
                elseif k == K"string"
                    push!(
                        bad,
                        (
                            relpath(path, dirname(dir)),
                            line(ch),
                            "a docstring attached to nothing",
                        ),
                    )
                elseif k in (K"module", K"block", K"toplevel")
                    walk(ch)
                end
            end
            return nothing
        end
        walk(tree)
    end
    return bad
end

@testset "docstrings are attached to what they document" begin
    pkg = pkgdir(XLSX)
    bad = misplaced_docstrings(filter(isdir, [joinpath(pkg, "src"), joinpath(pkg, "ext")]))
    for (file, l, problem) in bad
        @error "a misplaced docstring" location = "$file:$l" problem
    end
    @test isempty(bad)
    # the check finds both faults
    mktempdir() do dir
        write(
            joinpath(dir, "x.jl"),
            "\"\"\"\n    f(x)\n\"\"\"\n\ng(x) = x\n\n\"\"\"\n    h(x)\n\"\"\"\nconst K = 1\n",
        )
        @test length(misplaced_docstrings([dir])) == 2
    end
end

@testset "older names are the same functions" begin
    for (old, new) in (
        :removeAutoFilter => :deleteAutoFilter,
        :removeCheckbox => :deleteCheckbox,
        :removeHeaderFooter => :deleteHeaderFooter,
        :removeIgnoredErrors => :deleteIgnoredErrors,
        :removeMergedCells => :deleteMergedCells,
        :removePanes => :deletePanes,
        :removePrintArea => :deletePrintArea,
        :removePrintTitles => :deletePrintTitles,
        :removeTabColor => :deleteTabColor,
        :removetotals! => :deletetotals!,
        :clearConditionalFormats => :deleteConditionalFormats,
    )
        @test getfield(XLSX, old) === getfield(XLSX, new)
    end
end
