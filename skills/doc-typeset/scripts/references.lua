-- Apply only to reference sections and Pandoc citeproc entries. Never touch code, table cells or notes.
local function is_header(value)
  local s = value:gsub("　"," "):gsub("%s",""):lower():gsub(":$",""):gsub("：$","")
  return s == "参考文献" or s == "references" or s == "bibliography"
end

local function wrap(p)
  if FORMAT ~= "typst" then return p end
  local label
  local first = p.content[1]
  if first and first.t == "Str" then
    label = first.text:match("^%[(%d+)%]")
    if label then
      local rest = first.text:sub(#label+3)
      if rest ~= "" then first.text = rest else p.content:remove(1) end
      if p.content[1] and p.content[1].t == "Space" then p.content:remove(1) end
    end
  end
  local start = label and ("#tsEntry(label: [\\["..label.."\\]])[") or "#tsEntry["
  p.content:insert(1, pandoc.RawInline("typst",start))
  p.content:insert(pandoc.RawInline("typst","]"))
  return p
end

local function manual(p, out)
  local group = pandoc.List()
  local function flush()
    if #group == 0 then return end
    local part = pandoc.Para(group)
    if pandoc.utils.stringify(part):match("^%[%d+%]") then part=wrap(part) end
    out:insert(part)
    group = pandoc.List()
  end
  for i,token in ipairs(p.content) do
    local next_token=p.content[i+1]
    if (token.t=="SoftBreak" or token.t=="LineBreak") and next_token and next_token.t=="Str" and next_token.text:match("^%[%d+%]") then
      flush()
    else group:insert(token) end
  end
  flush()
end

function Pandoc(doc)
  local active=false
  local out=pandoc.List()
  for _,b in ipairs(doc.blocks) do
    if b.t=="Header" then
      active=is_header(pandoc.utils.stringify(b))
      if active and not b.classes:includes("unnumbered") then b.classes:insert("unnumbered") end
      out:insert(b)
    elseif b.t=="Para" and is_header(pandoc.utils.stringify(b)) then
      active=true
      if FORMAT=="typst" then
        b.content:insert(1,pandoc.RawInline("typst","#block(sticky: true, above: 8pt, below: 4pt)[#strong["))
        b.content:insert(pandoc.RawInline("typst","]]"))
      end
      out:insert(b)
    elseif b.t=="Div" and b.identifier=="refs" then
      for _,entry in ipairs(b.content) do
        if entry.t=="Div" and entry.classes:includes("csl-entry") then
          for _,p in ipairs(entry.content) do if p.t=="Para" then wrap(p) end end
        end
      end
      out:insert(b)
      active=false
    elseif active and b.t=="Para" and pandoc.utils.stringify(b):match("^%[%d+%]") then
      manual(b,out)
    else
      if b.t=="Para" then active=false end
      out:insert(b)
    end
  end
  doc.blocks=out
  return doc
end
