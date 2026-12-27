
function HorizontalRule()
  return {}
end


local TEMPLATE = "|  |  |  |\n|:--|:-:|--:|\n|  |  |  |\n"

local function build_numbered(math, tag)
  math.text = math.text:gsub("\\tag%s*{[^}]*}", ""):gsub("^%s+", ""):gsub("%s+$", "")
  local tbl = pandoc.read(TEMPLATE, "markdown").blocks[1]
  local row = tbl.bodies[1].body[1]
  row.cells[1].contents = {}
  row.cells[2].contents = { pandoc.Plain({ math }) }
  row.cells[3].contents = { pandoc.Plain({ pandoc.Str("(" .. tag .. ")") }) }
  tbl.colspecs = {
    { pandoc.AlignLeft,   0.08 },
    { pandoc.AlignCenter, 0.84 },
    { pandoc.AlignRight,  0.08 },
  }
  tbl.attr = pandoc.Attr("", { "md2word-equation" })
  return tbl
end

local function trim_inline_whitespace(inlines)
  while #inlines > 0 and
        (inlines[1].t == "Space" or inlines[1].t == "SoftBreak" or
         inlines[1].t == "LineBreak") do
    table.remove(inlines, 1)
  end
  while #inlines > 0 and
        (inlines[#inlines].t == "Space" or inlines[#inlines].t == "SoftBreak" or
         inlines[#inlines].t == "LineBreak") do
    table.remove(inlines)
  end
end

local function normalize_math_text(text)
  -- 兼容 AI/富文本编辑器常见的重复数学定界：$\(...\)$、$$\[...\]$$。
  -- Pandoc 已经根据外层 $ 生成 Math 节点，内层定界符必须去掉。
  local inner = text:match("^%s*\\%((.-)\\%)%s*$")
  if not inner then
    inner = text:match("^%s*\\%[(.-)\\%]%s*$")
  end
  if inner then
    text = inner
  end

  -- Markdown 转义有时会被带进公式，例如 \sum\_{i=1}^n；在数学环境中
  -- “下划线 + 花括号”应当是下标，而不是字面下划线。
  text = text:gsub("\\_(%b{})", "_%1")
  return text
end

function Math(el)
  local normalized = normalize_math_text(el.text)
  if normalized ~= el.text then
    el.text = normalized
    return el
  end
  return nil
end

-- Word 不会为段落内的 MathML 自动建立独立段落。普通段落和紧凑
-- 列表项（Plain）都要拆开，行内数学仍留在原来的文字中。
local function split_display_math(el)
  local blocks = {}
  local pending = {}
  local found = false

  local function flush_pending()
    trim_inline_whitespace(pending)
    if #pending > 0 then
      table.insert(blocks, pandoc.Para(pending))
    end
    pending = {}
  end

  local skip = 0
  for i, inline in ipairs(el.content) do
    if i == skip then
      -- The adjacent empty span carries the number outside the math.
    elseif inline.t == "Math" and inline.mathtype == "DisplayMath" then
      flush_pending()
      found = true
      local tag = inline.text:match("\\tag%s*{([^}]*)}")
      local marker = el.content[i+1]
      if marker and marker.t == "Span" and #marker.content == 0 and marker.attributes["mdw-number"] then
        tag = marker.attributes["mdw-number"]
        skip = i+1
      end
      if tag then
        table.insert(blocks, build_numbered(inline, tag))
      else
        table.insert(blocks, pandoc.Para({inline}))
      end
    else
      table.insert(pending, inline)
    end
  end

  if found then
    flush_pending()
    return blocks
  end
  return nil
end

Para = split_display_math
Plain = split_display_math

function CodeBlock(el)
  -- 常见 AI/编辑器会用 ```math ... ``` 表示公式，但 Pandoc 默认把它当
  -- 代码块。将 class=math 的围栏代码块显式提升为 DisplayMath。
  local is_math = false
  for _, class in ipairs(el.classes) do
    if class == "math" then
      is_math = true
      break
    end
  end
  if not is_math then
    return nil
  end

  local text = normalize_math_text(el.text):gsub("^%s+", ""):gsub("%s+$", "")
  local math = pandoc.Math("DisplayMath", text)
  local tag = el.attributes["mdw-number"] or text:match("\\tag%s*{([^}]*)}")
  if tag then
    return build_numbered(math, tag)
  end
  return pandoc.Para({ math })
end
