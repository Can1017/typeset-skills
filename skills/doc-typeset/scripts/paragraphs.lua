-- Convert only paired TeX norm delimiters, before Pandoc loses the distinction
-- between \| and a true \parallel relation. Leave explicit \left and \right alone.
function Math(el)
  if FORMAT == "typst" and not el.text:match("\\left%s*\\|") then
    el.text = el.text:gsub("\\|(.-)\\|(%s*[_^]?)", function(body, suffix)
      if body ~= "" and suffix:find("[_^]") then
        return "\\lVert " .. body .. "\\rVert" .. suffix
      end
    end)
    return el
  end
end

-- Work on the AST: a dollar pair inside code or a link destination is literal.
local function ends_in_math(item)
  while item and (item.t == "Strong" or item.t == "Emph" or item.t == "Span"
      or item.t == "Link") do
    item = item.content[#item.content]
  end
  return item and item.t == "Math" and item.mathtype == "InlineMath"
end

local function starts_with_closer(item)
  if item.t ~= "Str" or item.text == "" then return false end
  local first = utf8.char(utf8.codepoint(item.text))
  return ("，。；：！？、）》」』】”’"):find(first, 1, true) ~= nil
end

-- Bind footnote markers and CJK punctuation without modifying verbatim content.
function Inlines(items)
  if FORMAT ~= "typst" then return end
  for i = #items, 2, -1 do
    if (items[i].t == "Note" and items[i-1].t ~= "Space")
        or (starts_with_closer(items[i]) and ends_in_math(items[i-1])) then
      items:insert(i, pandoc.RawInline("typst", utf8.char(0x2060)))
    end
  end
  return items
end

-- Give real Markdown image nodes local names before Typst serialization.
-- Code examples and strings that happen to contain image("...") stay literal.
local image_count = 0
function Image(el)
  local manifest = os.getenv("TYPESET_IMAGE_MANIFEST")
  if FORMAT ~= "typst" or not manifest or el.src:match("^%a+://") or el.src:match("^data:") then
    return
  end
  image_count = image_count + 1
  local name = "asset-" .. image_count .. (el.src:match("(%.[%w]+)$") or "")
  local file = assert(io.open(manifest, "ab"))
  file:write(name, "\0", el.src, "\0")
  file:close()
  el.src = name
  return el
end

-- Record relative local file links from AST so typst_render.py can convert
-- existing paths into file:/// URIs (avoiding macOS Preview OSStatus -50).
local link_count = 0
function Link(el)
  local manifest = os.getenv("TYPESET_LINK_MANIFEST")
  local target = el.target or ""
  if FORMAT ~= "typst" or not manifest or target == ""
      or target:match("^#") or target:match("^//")
      or target:match("^%a[%w+.-]*:") then
    return
  end
  link_count = link_count + 1
  local token = "TYPESETLOCALLINK" .. link_count .. "END"
  local file = assert(io.open(manifest, "ab"))
  file:write(token, "\0", target, "\0")
  file:close()
  el.target = token
  return el
end

-- Tag only whole paragraphs. Do not rewrite code, table cells, links or inline markup.
function Pandoc(doc)
  for _,b in ipairs(doc.blocks) do
    if b.t == "Para" then
      local text = pandoc.utils.stringify(b):gsub("　"," "):lower()
      for _,word in ipairs({"来源","数据来源","资料来源","图片来源","图源","出处","资料出处","示例说明","注","表注","图注","source","sources","note"}) do
        if text:match("^"..word.."：") or text:match("^"..word..":") or text:match("^"..word.."%s") then
          b.content:insert(1,pandoc.RawInline("typst","#tsSource["))
          b.content:insert(pandoc.RawInline("typst","]"))
          break
        end
      end
    end
  end
  return doc
end
