
local opts = pandoc.WriterOptions{html_math_method={method="mathml"}}
for line in io.lines() do
  local ok, result = pcall(function()
    local data = pandoc.json.decode(line)
    local doc = pandoc.Pandoc({pandoc.Plain({pandoc.Math(data.kind,data.tex)})})
    return pandoc.json.encode(pandoc.write(doc, "html", opts))
  end)
  io.write(ok and result or "null", "\n")
  io.flush()
end
