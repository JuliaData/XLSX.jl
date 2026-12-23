# The file forms of the functions that take a sheet and a cell or range: each also takes the
# file and a reference with its sheet (`"Sheet1!A1"`), as the formatting functions do.

for f in (
    :addComment,
    :deleteComment,
    :getComment,
    :addThreadedComment,
    :addThreadedReply,
    :deleteThreadedComment,
    :getThreadedComment,
    :setThreadedCommentResolved,
    :addHyperlink,
    :deleteHyperlink,
    :getHyperlink,
    :addImage,
    :deleteImage,
    :getDataValidation,
    :getConditionalFormats,
)
    @eval begin
        """
            $($(string(f)))(xf::XLSXFile, "Sheet1!A1", args...; kw...)

        The same, on a cell or range given with its sheet.
        """
        function $f(xf::XLSXFile, ref::AbstractString, args...; kw...)
            ws, r = _rowcol_sheet(xf, ref)
            return $f(ws, r, args...; kw...)
        end
    end
end
