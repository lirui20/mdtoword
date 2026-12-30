-- Work on parsed text so the source, math, code and link targets stay intact.
-- Both the HTML and Word writers understand the Superscript node.
local function numeric_citation(body)
  local normalized = body:gsub("，", ","):gsub("、", ",")
                         :gsub("–", "-"):gsub("—", "-"):gsub("－", "-")
  for part in (normalized .. ","):gmatch("(.-),") do
    if not part:match("^%s*[1-9]%d*%s*$") and
       not part:match("^%s*[1-9]%d*%s*%-%s*[1-9]%d*%s*$") then
      return false
    end
  end
  return true
end

local function citations(inlines)
  -- A space inside [1, 3-5] splits the citation across several text nodes.
  local out, run = pandoc.Inlines{}, pandoc.Inlines{}
  local function flush()
    if #run == 0 then return end
    local text, pos = pandoc.utils.stringify(run), 1
    for start, body, stop in text:gmatch("()%[([^%[%]]+)%]()") do
      if numeric_citation(body) then
        out:extend(pandoc.Inlines(text:sub(pos, start - 1)))
        local sup = pandoc.Superscript(pandoc.Inlines("[" .. body .. "]"))
        if FORMAT == "html5" then
          sup = pandoc.Span({sup}, pandoc.Attr("", {"mdw-citation"}))
        end
        out:insert(sup)
        pos = stop
      end
    end
    if pos == 1 then out:extend(run)
    else out:extend(pandoc.Inlines(text:sub(pos))) end
    run = pandoc.Inlines{}
  end
  local raised = false
  for _, el in ipairs(inlines) do
    if not raised and (el.t == "Str" or el.t == "Space") then
      run:insert(el)
    else
      flush()
      if el.t == "RawInline" and el.format == "html" then
        if el.text:match("^<sup[ >]") then raised = true end
        if el.text == "</sup>" then raised = false end
      end
      out:insert(el)
    end
  end
  flush()
  return out
end

-- Reserve a full line for a cited heading if the other columns can spare
-- the space. Preserve the total width, including in narrow Word sections.
local function fit_header(t)
  local row, specs = t.head.rows[1], t.colspecs
  if not row or #row.cells ~= #specs or #specs < 2 or page_pt <= 0 then return end
  local widths, needed, cited = {}, {}, {}
  local shortage, spare, all_short = 0, 0, 0
  for i, cell in ipairs(row.cells) do
    if cell.col_span ~= 1 then return end
    widths[i] = specs[i][2] or 1 / #specs
    local text = pandoc.utils.stringify(cell.contents)
    if text:find("[", 1, true) then
      cell.contents:walk {Superscript = function(s)
        local body = pandoc.utils.stringify(s):match("^%[(.+)%]$")
        if body and numeric_citation(body) then cited[i] = true end
      end}
    end
    local em = 0
    for _, code in utf8.codes(text) do em = em + (code < 128 and 0.52 or 1) end
    -- Allow for bold glyphs and Pandoc's whole-percent HTML column widths.
    needed[i] = math.ceil(100 * ((em + 0.56) * cell_pt + pad_pt) / page_pt) / 100
    local missing = math.max(0, needed[i] - widths[i])
    if cited[i] then shortage = shortage + missing end
    all_short = all_short + missing
    spare = spare + math.max(0, widths[i] - needed[i])
  end
  if shortage == 0 then return end
  local fit_all = spare >= all_short
  if fit_all then
    shortage = all_short
  elseif spare < shortage then
    -- Let longer uncited headings wrap, without collapsing their columns.
    spare = 0
    for i, width in ipairs(widths) do
      if not cited[i] then needed[i] = math.min(needed[i], width * 0.75) end
      spare = spare + math.max(0, width - needed[i])
    end
  end
  if spare < shortage then return end
  for i, width in ipairs(widths) do
    local give = math.max(0, width - needed[i]) * shortage / spare
    specs[i][2] = (fit_all or cited[i]) and math.max(needed[i], width - give) or width - give
  end
  t.colspecs = specs
  return t
end

function Pandoc(doc)
  local bibliography
  local function skip() return nil, false end
  local function section(el)
    local title = pandoc.utils.stringify(el.content):gsub("%s", ""):lower()
    if el.t == "Header" and bibliography and el.level <= bibliography then
      bibliography = nil
    end
    if title == "参考文献" or title == "references" then
      bibliography = el.level or 6
    end
    if bibliography then return skip() end
  end
  local formatted = doc:walk {
    traverse = "topdown",
    Header = section, Para = section,
    Inlines = function(xs) if not bibliography then return citations(xs) end end,
    Superscript = skip, Subscript = skip, Link = skip, Cite = skip, Image = skip
  }
  return formatted:walk {Table = fit_header}
end
