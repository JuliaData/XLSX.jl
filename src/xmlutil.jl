# =============================================================================
# XML helpers
# =============================================================================

# ── elements ─────────────────────────────────────────────────────────────────
xml_elements(node) = XML.elements(node)

has_localname(n, tag::AbstractString) = localname(n) == tag

function first_element_with_tag(
    node::Union{Nothing,XML.Node}, tag::AbstractString
)::Union{Nothing,XML.Node}
    isnothing(node) && return nothing
    for n in XML.eachelement(node)
        has_localname(n, tag) && return n
    end
    return nothing
end

function elements_with_tag(node::XML.Node, tag::AbstractString)
    return XML.Node[n for n in XML.eachelement(node) if has_localname(n, tag)]
end

function xml_root_element(doc::XML.Node)::XML.Node
    for n in XML.eachelement(doc)
        return n
    end
    return throw(XLSXError("Document has no root element"))
end

function xml_root_element(lz::XML.LazyNode)
    c = XML.Cursor(lz)
    while XML.next!(c) !== nothing
        XML.nodetype(c) == XML.Element && return XML.LazyNode(c)
    end
    return throw(XLSXError("Document has no root element"))
end

# ── text ─────────────────────────────────────────────────────────────────────
function text_value(node::XML.Node)::Union{Nothing,String}
    v = XML.is_simple_value(node)
    isnothing(v) || return String(v)
    for c in XML.children(node)
        XML.nodetype(c) in (XML.Text, XML.CData) && return String(XML.value(c))
    end
    return nothing
end

child_text(node::Union{Nothing,XML.Node}, tag::AbstractString)::Union{Nothing,String} =
    (el=first_element_with_tag(node, tag); isnothing(el) ? nothing : text_value(el))

# ── attributes ───────────────────────────────────────────────────────────────
function get_attr(node::XML.Node, key::AbstractString, default::AbstractString="")
    return get(node, key, default)
end

"""
    _attr(node, key) -> Union{Nothing,String}

Read an attribute, normalising absence to `nothing`. `get_attr` returns `""`
for a missing attribute, which is fine where a default is being applied but
loses information wherever absent and explicitly-empty must stay distinct —
throughout DrawingML, where an absent attribute means "inherit".

Accepts `nothing` as the node, so an optional child element can be passed
straight through: `_attr(first_element_with_tag(el, "latin"), "typeface")`.
"""
function _attr(node::XML.Node, key::AbstractString)
    return (v=get_attr(node, key); isempty(v) ? nothing : v)
end
_attr(::Nothing, ::AbstractString) = nothing

# DrawingML percentage attributes are in thousandths of a percent. Returns a
# fraction, not a percentage: 60000 -> 0.6. Used for color transforms
# (lumMod, satMod, shade, tint), text baseline, normAutofit scaling and line
# spacing — anything reading `_attr_pct` or `_attr_pct_opt` lands here.
@inline _pct(v::Int) = v / 100_000

"""Value of a *namespace-prefixed* attribute matched by local name (`r:id`, `x:id`, …).
Unprefixed attributes are skipped deliberately: a bare `id` on `<c:chart>` or `embed`
on `<a:blip>` is a different attribute, not the relationship reference.

The prefix is a per-document choice: a relationship id may be written `r:id`,
`relationships:id` or anything else bound to the relationships namespace (#507).
Takes an element or its attributes (as `XML.attributes` gives them, or `nothing`)."""
get_prefixed_attr(node::XML.Node, key::AbstractString)::Union{Nothing,String} =
    get_prefixed_attr(XML.attributes(node), key)

function get_prefixed_attr(atts, key::AbstractString)::Union{Nothing,String}
    isnothing(atts) && return nothing
    for (k, v) in atts
        occursin(':', k) &&
            !startswith(k, "xmlns:") &&
            has_localname(k, key) &&
            return String(v)
    end
    return nothing
end

"""Declare the relationships namespace as `r` on `root` unless it is already
declared there, before writing an `r:id` into the part it roots."""
function _ensure_r_namespace!(root::XML.Node)
    haskey(something(XML.attributes(root), Dict{String,String}()), "xmlns:r") ||
        (root["xmlns:r"] = NS_R)
    return nothing
end

"""
    ns_prefixes(root) -> Dict{String,String}

Map namespace URI to the prefix declared for it on `root`, from the `xmlns:*`
attributes of the chart part's `c:chartSpace`. Read from the file rather than
assumed, because a prefix is a per-document choice even though Excel always
writes `c` and `a`.
"""
function ns_prefixes(root::XML.Node)
    out = Dict{String,String}()
    for (k, v) in something(XML.attributes(root), Dict{String,String}())
        if k == "xmlns"
            out[v] = ""
        elseif startswith(k, "xmlns:")
            out[v] = k[7:end]
        end
    end
    return out
end

# A chart part's prefixes, for building elements in it: `ns_prefixes`, and Excel's
# `a` for DrawingML when the root doesn't declare it (a writer may declare it only on
# the elements that use it). `_with_drawingml_ns` then declares it on the root.
function chart_ns_prefixes(root::XML.Node)
    out = ns_prefixes(root)
    haskey(out, NS_A) || "a" in values(out) || (out[NS_A] = "a")
    return out
end

# `root` with `xmlns:a` declared on it, if an element in it uses `a:` and it has no
# such declaration (see `ns_prefixes`).
function _with_drawingml_ns(root::XML.Node)::XML.Node
    atts = something(XML.attributes(root), Dict{String,String}())
    haskey(atts, "xmlns:a") && return root
    uses(n) =
        XML.nodetype(n) == XML.Element &&
        (startswith(XML.tag(n), "a:") || any(uses, XML.children(n)))
    any(uses, XML.children(root)) || return root
    return with_attribute(root, "xmlns:a", NS_A)
end

function child_val(node::Union{Nothing,XML.Node}, tag::AbstractString, default::Int)::Int
    el = first_element_with_tag(node, tag)
    isnothing(el) && return default
    v = get(el, "val", nothing)
    isnothing(v) && return default
    return something(tryparse(Int, v), default)
end

"""
    with_attribute(node, name, value) -> XML.Node

Return a node equal to `node` with attribute `name` set to `value`, replacing
any existing value in place so attribute order is preserved. A `nothing` value
removes the attribute.

An attribute can be set in place (`node[name] = value`) only on a node that already
has attributes, and none can be removed in place, so this rebuilds the node instead;
the original is left unchanged — see [`insert_child`](@ref).
"""
function with_attribute(node::XML.Node, name::AbstractString, value)
    attrs = isnothing(node.attributes) ? Pair{String,String}[] : copy(node.attributes)
    i = findfirst(p -> first(p) == name, attrs)

    if isnothing(value)
        isnothing(i) && return node
        deleteat!(attrs, i)
    elseif isnothing(i)
        push!(attrs, String(name) => string(value))
    else
        attrs[i] = String(name) => string(value)
    end

    return typeof(node)(
        XML.nodetype(node),
        XML.tag(node),
        isempty(attrs) ? nothing : attrs,
        XML.value(node),
        node.children,
    )
end

# ── nodes ──────────────────────────────────────────────────────────────────
function copynode(o::XML.Node)
    attrs = isnothing(o.attributes) ? nothing : copy(o.attributes)
    children =
        isnothing(o.children) ? nothing : XML.Node{String}[copynode(x) for x in o.children]
    return XML.Node{String}(o.nodetype, o.tag, attrs, o.value, children)
end

# -- XML tree helpers

# Remove all children with tag given by att[2] from a parent XML node with a tag given by att[1].
function unlink(node::XML.Node, att::Tuple{String,String}, pfx::String="")
    new_node = XML.Element(pfx * first(att))

    atts = XML.attributes(node)
    isnothing(atts) || foreach(((k, v),) -> new_node[k] = v, atts)

    for child in XML.children(node)
        localname(child) != last(att) && push!(new_node, child)
    end

    return new_node
end

# `node` with `pfx` (`"x:"`, or `""` for none) put on each element tag in it that has
# no prefix: for elements built unprefixed and added to a part whose main namespace
# has a prefix. Tags that have a prefix of their own (`x14:...`) are kept.
function _with_prefix(node::XML.Node, pfx::AbstractString)::XML.Node
    (isempty(pfx) || XML.nodetype(node) != XML.Element) && return node
    tag = XML.tag(node)
    kids = XML.Node[_with_prefix(k, pfx) for k in something(XML.children(node), XML.Node[])]
    el = XML.Element(occursin(':', tag) ? tag : pfx * tag, kids...)
    for (k, v) in something(XML.attributes(node), Dict{String,String}())
        el[k] = v
    end
    return el
end

function keep_prefix(node, pfx)
    pfx && return XML.tag(node)
    return localname(node)
end

# Find the index location of child and grandchild in a parent XML node.
function find_child_index(children, target)
    pfx = occursin(":", target)
    return findfirst(c -> keep_prefix(c, pfx) == target, children)
end
function get_idces(doc::XML.Node, t, b)
    chn = XML.children(doc)
    i = find_child_index(chn, t)
    i === nothing && return nothing, nothing

    j = find_child_index(XML.children(chn[i]), b)
    return i, j
end

# ── attribute editing ─────────────────────────────────────────────────────────
# An attribute can be set in place (`node[k] = v`) only on an element that already
# has attributes, and none can be removed in place. These build elements anew instead.

# An element's attributes, in order, as a vector to change and build from.
function _atts_vector(n::XML.Node)
    return Pair{String,String}[
        String(k) => String(v) for
        (k, v) in something(XML.attributes(n), Dict{String,String}())
    ]
end

# `atts` with each change applied in place: a `nothing` value removes the attribute.
function _merge_atts(atts::Vector{Pair{String,String}}, changes)
    out = copy(atts)
    for (k, v) in changes
        i = findfirst(p -> first(p) == k, out)
        if isnothing(v)
            isnothing(i) || deleteat!(out, i)
        else
            isnothing(i) ? push!(out, k => v) : (out[i] = k => v)
        end
    end
    return out
end

# An element with these attributes and children. An element made with no children
# takes none.
function _xml_element(tag::AbstractString, atts, kids=XML.Node[])
    el = isempty(kids) ? XML.Element(tag) : XML.Element(tag, kids...)
    for (k, v) in atts
        el[k] = v
    end
    return el
end

# `node` rebuilt with `changes` (pairs; a `nothing` value removes the attribute) made
# to its attributes, and its children kept.
function _with_atts(node::XML.Node, changes)
    return _xml_element(
        XML.tag(node),
        _merge_atts(_atts_vector(node), changes),
        something(XML.children(node), XML.Node[]),
    )
end

"""
    remove_attr!(node::XML.Node, key::String)

Remove the attribute `key` from `node`, if present. No-op if `node` has no
attributes at all, or doesn't have `key`.
"""
function remove_attr!(node::XML.Node, key::String)
    attrs = XML.attributes(node)
    isnothing(attrs) && return nothing
    filter!(p -> first(p) != key, node.attributes)
    return nothing
end

# ── in-place edits XML.jl has no public call for (yet) ────────────────────────
# XML.jl documents `push!(parent, child)`, `parent[i] = child` and `node[key] = value`
# (on a node that already has attributes), but no call to insert or delete a child at
# a position, or to delete an attribute. Until it has (requested upstream), these
# helpers make those edits on the node's own vectors, and are the only code in
# XLSX.jl that does: when XML.jl gains the calls, only these bodies change.

# Insert `child` among `node`'s children at position `i`.
function _insert_child!(node::XML.Node, i::Integer, child::XML.Node)
    insert!(XML.children(node), i, child)
    return node
end

# Delete `node`'s child at position `i` (or the positions in `i`).
function _delete_child!(node::XML.Node, i)
    deleteat!(XML.children(node), i)
    return node
end

# Keep only the children of `node` for which `f` is true.
function _filter_children!(f, node::XML.Node)
    kids = XML.children(node)
    kids isa Vector && filter!(f, kids)
    return node
end

# Replace `node`'s children at positions `r` with `new`.
function _splice_children!(node::XML.Node, r, new)
    splice!(XML.children(node), r, new)
    return node
end

# Delete every child of `node`.
function _empty_children!(node::XML.Node)
    kids = XML.children(node)
    kids isa Vector && empty!(kids)
    return node
end

# ── building a node from vectors ──────────────────────────────────────────────
# XML.jl's public way to build an element, `XML.Element(tag, kids...)` then `el[k] = v`
# for each attribute, measured 4–14× slower than its `Node` constructor (Dec 2026), which
# is not documented. Chart edits rebuild nodes, and each new cell format builds one, so
# XLSX.jl uses the constructor, here only, until XML.jl has a public form (requested
# upstream with the in-place edits above).

# A new element with attributes `atts` and children `kids` (`nothing` for none).
function _element_node(tag::AbstractString, atts::Vector{Pair{String,String}}, kids)
    return XML.Node{String}(XML.Element, String(tag), atts, nothing, kids)
end

# `n` with its tag, attributes or children replaced; the rest shared with `n`.
function _rebuilt(n::XML.Node; tag=XML.tag(n), attributes=n.attributes, children=n.children)
    return typeof(n)(XML.nodetype(n), tag, attributes, XML.value(n), children)
end
