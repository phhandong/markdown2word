-- captions_refs_headings.lua
-- Combined Lua filter for markdown->docx conversion:
--   1. Image captions: image-only para followed by emph-only para ->
--      wrap caption in Div custom-style="Figure Caption"
--   2. References: items under a "参考资料" heading get [1], [2], ... prefix
--   3. Chinese section numbering:
--        H1 -> 一、 二、 三、 ...
--        H2 -> 1.1 1.2 ...
--        H3 -> 1.1.1 ...
--        H4 -> 1.1.1.1 ...
--      (pandoc's own --number-sections must be OFF)

local cn_num = {"一","二","三","四","五","六","七","八","九","十",
                "十一","十二","十三","十四","十五","十六","十七","十八","十九","二十"}
local function cn(n)
  if n <= #cn_num then return cn_num[n] end
  return tostring(n) -- fallback
end

local counters = {0,0,0,0} -- h1,h2,h3,h4
local in_references = false

function Pandoc(doc)
  local out = {}
  local i = 1
  local blocks = doc.blocks
  -- references counter (separate from headings)
  local ref_n = 0
  while i <= #blocks do
    local b = blocks[i]

    -- detect heading to set in_references flag and section numbers
    if b.t == "Header" then
      local lvl = b.level
      local text = pandoc.utils.stringify(b)
      if text:match("参考资料") or text:match("参考文献") then
        in_references = true
      else
        -- any non-reference H1 resets the flag? keep simple: only references section
      end
      -- increment counters
      counters[lvl] = counters[lvl] + 1
      for j = lvl+1, 4 do counters[j] = 0 end
      -- build prefix
      local prefix
      if lvl == 1 then
        prefix = cn(counters[1]) .. "、"
      elseif lvl == 2 then
        prefix = counters[1] .. "." .. counters[2]
      elseif lvl == 3 then
        prefix = counters[1] .. "." .. counters[2] .. "." .. counters[3]
      elseif lvl == 4 then
        prefix = counters[1] .. "." .. counters[2] .. "." .. counters[3] .. "." .. counters[4]
      else
        prefix = ""
      end
      -- prepend prefix as a Str at the front of the header content
      if prefix ~= "" then
        local new_content = {pandoc.Str(prefix .. " ")}
        -- H4: strip a leading "N. " (e.g. "1. ") from the original heading text
        if lvl == 4 then
          -- find first Str, strip leading "<digits>. " optionally followed by space
          for _, c in ipairs(b.content) do
            if c.t == "Str" then
              local s = c.text
              -- remove leading number + dot + optional space (Chinese/fullwidth too)
              s = s:gsub("^%d+%.%s*", "")
              s = s:gsub("^%d+%．%s*", "")
              c.text = s
              break
            end
          end
        end
        for _, c in ipairs(b.content) do table.insert(new_content, c) end
        b.content = new_content
      end
      table.insert(out, b)
      i = i + 1
    -- image + emph caption pair
    elseif b.t == "Para" and is_image_only_para(b)
           and i + 1 <= #blocks
           and blocks[i+1].t == "Para"
           and is_emph_only_para(blocks[i+1]) then
      local cap = blocks[i+1]
      local runs = {}
      for _, el in ipairs(cap.content) do
        if el.t == "Emph" then
          for _, c in ipairs(el.content) do table.insert(runs, c) end
        else
          table.insert(runs, el)
        end
      end
      local cap_para = pandoc.Para(runs)
      local div = pandoc.Div({ cap_para })
      div.attributes["custom-style"] = "Figure Caption"
      table.insert(out, b)
      table.insert(out, div)
      i = i + 2
    -- references list items: prepend [n], convert to plain paras (no bullet)
    elseif in_references and b.t == "BulletList" then
      for _, item in ipairs(b.content) do
        ref_n = ref_n + 1
        -- build a single inline list from the item's blocks
        local inl = {pandoc.Str("[" .. ref_n .. "] ")}
        for _, blk in ipairs(item) do
          if blk.t == "Plain" or blk.t == "Para" then
            for _, c in ipairs(blk.content) do table.insert(inl, c) end
          end
        end
        local para = pandoc.Para(inl)
        local div = pandoc.Div({ para })
        div.attributes["custom-style"] = "Reference"
        table.insert(out, div)
      end
      i = i + 1
    else
      table.insert(out, b)
      i = i + 1
    end
  end
  doc.blocks = out
  return doc
end

function is_image_only_para(p)
  return p.t == "Para" and #p.content == 1 and p.content[1].t == "Image"
end
function is_emph_only_para(p)
  return p.t == "Para" and #p.content == 1 and p.content[1].t == "Emph"
end
