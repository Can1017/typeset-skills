-- Work on Pandoc nodes so code, math, URLs and citation keys remain literal.
local labels = {}
local sequence = {eq=0, tab=0, fig=0}
local prefix = {eq='式', tab='表', fig='图'}

local function mark(block, kind, key)
  local id = kind .. ':' .. key
  if labels[id] then error('重复标签 ' .. id) end
  sequence[kind] = sequence[kind] + 1
  local number = tostring(sequence[kind])
  local text = prefix[kind] .. (kind == 'eq' and '（'..number..'）' or ' '..number)
  local anchor = 'CnRef' .. kind .. number
  labels[id] = {text=text, anchor=anchor}
  block.content[1] = pandoc.Span({pandoc.Str(text)}, pandoc.Attr(anchor))
end

local function tag(block)
  if block and (block.t == 'Para' or block.t == 'Plain') then
    local first = block.content[1]
    if first and first.t == 'Str' then
      return first.text:match('^{{(%a+):([%w_%-]+)}}$')
    end
  end
end

local function replace(str)
  local parts = pandoc.List()
  local pos = 1
  while true do
    local a,b,key = str.text:find('{{ref:([%w_:%-]+)}}',pos)
    if not a then break end
    local obj = labels[key]
    if not obj then error('引用目标不存在 ' .. key) end
    if a > pos then parts:insert(pandoc.Str(str.text:sub(pos,a-1))) end
    parts:insert(pandoc.Link({pandoc.Str(obj.text)},'#' .. obj.anchor))
    pos = b + 1
  end
  local tail = str.text:sub(pos)
  if tail:find('{{ref:') or tail:match('{{eq:') or tail:match('{{fig:') or tail:match('{{tab:') then
    error('标签位置或格式有误 ' .. tail)
  end
  if pos == 1 then return end
  if #tail > 0 then parts:insert(pandoc.Str(tail)) end
  return parts
end

function Pandoc(doc)
  local blocks = doc.blocks
  for i,block in ipairs(blocks) do
    local kind,key = tag(block)
    if kind == 'eq' then
      local previous = blocks[i-1]
      if #block.content ~= 1 or not previous or previous.t ~= 'Para'
        or #previous.content ~= 1 or previous.content[1].mathtype ~= 'DisplayMath'
      then error('公式标签须单独成段，置于独立公式之后 ' .. key) end
      mark(block,kind,key)
    elseif kind == 'tab' then
      if not blocks[i+1] or blocks[i+1].t ~= 'Table' then error('表题应紧邻表格 ' .. key) end
      mark(block,kind,key)
    elseif block.t == 'Figure' then
      local caption = block.caption.long[1]
      local role,figkey = tag(caption)
      if role == 'fig' then
        mark(caption,role,figkey)
        -- The alternative text is a second copy of the caption in Pandoc.
        block.content = block.content:walk({Image=function(img)
          img.caption[1] = pandoc.Str(labels['fig:'..figkey].text)
          return img
        end})
      end
    end
  end
  return doc:walk({Str=replace})
end
