
-- Convert all complex equations in one in-memory document. Let the same
-- Pandoc writer used by Export handle limits, matrices and large operators.
-- Keep a slot for failed formulas so a later expression cannot shift up.
local function office(equations)
  local paragraphs = {}
  for _, eq in ipairs(equations) do
    paragraphs[#paragraphs+1] = pandoc.Para({pandoc.Math(eq.kind, eq.tex)})
  end
  local bytes = pandoc.write(pandoc.Pandoc(paragraphs), "docx")
  for _, entry in ipairs(pandoc.zip.Archive(bytes).entries) do
    if entry.path == "word/document.xml" then
      local result = {}
      for p in entry:contents():gmatch("<w:p>(.-)</w:p>") do
        local body = p:match("<m:oMath>(.-)</m:oMath>")
        if not body or p:find("<m:oMath>.-<m:oMath>") then body = "" end
        result[#result+1] = body
      end
      assert(#result == #equations)
      return pandoc.json.encode(result)
    end
  end
  error("no document.xml")
end

local opts = pandoc.WriterOptions{html_math_method={method="mathml"}}
for line in io.lines() do
  local ok, result = pcall(function()
    local data = pandoc.json.decode(line)
    if data.equations then return office(data.equations) end
    local doc = pandoc.Pandoc({pandoc.Plain({pandoc.Math(data.kind,data.tex)})})
    return pandoc.json.encode(pandoc.write(doc, "html", opts))
  end)
  io.write(ok and result or "null", "\n")
  io.flush()
end
