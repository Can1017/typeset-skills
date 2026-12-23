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
