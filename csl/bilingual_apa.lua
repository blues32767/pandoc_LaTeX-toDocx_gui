-- bilingual_apa.lua
-- Pandoc Lua filter (run AFTER --citeproc) for APA 7th bilingual (Chinese + English) formatting:
-- 1. In-text citations: converts Chinese segments (& -> 、, et al. -> 等, n.d. -> 無日期, , -> ，)
--    while keeping English citations in standard APA 7th format.
-- 2. Bibliography (#refs): sorts Chinese entries before English entries, and formats Chinese
--    entries with Chinese punctuation (、, （year）。, 無日期) while preserving URLs/DOIs.

local function has_cjk(s)
  if not s then return false end
  -- UTF-8 CJK Unified Ideographs (U+4E00 - U+9FFF)
  return s:find("[\228-\233][\128-\191][\128-\191]") ~= nil
end

local function is_url_or_doi(s)
  return s:match("^https?://") ~= nil or s:match("^doi:") ~= nil
end

-- Split inline list by "; " (semicolon separating multiple citations inside a single Cite)
local function split_citation_segments(inlines)
  local segments = {}
  local current = {}
  for _, el in ipairs(inlines) do
    if el.t == "Str" and el.text:sub(-1) == ";" then
      local stem = el.text:sub(1, -2)
      if stem ~= "" then
        table.insert(current, pandoc.Str(stem))
      end
      table.insert(segments, current)
      current = {}
    else
      table.insert(current, el)
    end
  end
  if #current > 0 then
    table.insert(segments, current)
  end
  return segments
end

local function format_zh_intext_segment(seg)
  local txt = pandoc.utils.stringify(seg)
  if not has_cjk(txt) then
    return seg
  end
  local out = {}
  local i = 1
  while i <= #seg do
    local el = seg[i]
    -- Handle " et al." -> "等" (removing preceding space)
    if el.t == "Space" and seg[i+1] and seg[i+1].t == "Str" and seg[i+1].text == "et"
       and seg[i+2] and seg[i+2].t == "Space" and seg[i+3] and seg[i+3].t == "Str"
       and seg[i+3].text:match("^al%.") then
      local tail = seg[i+3].text:sub(4) -- e.g. "," or ""
      tail = tail:gsub(",", "，")
      table.insert(out, pandoc.Str("等" .. tail))
      i = i + 4
    -- Handle " & " or " and " between Chinese authors -> "、"
    elseif el.t == "Space" and seg[i+1] and seg[i+1].t == "Str"
       and (seg[i+1].text == "&" or seg[i+1].text == "and")
       and seg[i+2] and seg[i+2].t == "Space" then
      -- Remove trailing comma on previous Str if any
      if #out > 0 and out[#out].t == "Str" then
        out[#out].text = out[#out].text:gsub("[,，]$", ""):gsub("、$", "")
      end
      table.insert(out, pandoc.Str("、"))
      i = i + 3
    elseif el.t == "Str" then
      local t = el.text
      t = t:gsub("n%.d%.", "無日期")
      t = t:gsub("無日期%-([a-z])", "無日期%1")
      t = t:gsub(",$", "，")
      table.insert(out, pandoc.Str(t))
      i = i + 1
    elseif el.t == "Space" then
      -- Drop space right after full-width comma/punctuation in Chinese citations
      if #out > 0 and out[#out].t == "Str" and out[#out].text:match("[，、]$") then
        i = i + 1
      else
        table.insert(out, el)
        i = i + 1
      end
    else
      table.insert(out, el)
      i = i + 1
    end
  end
  return out
end

function Cite(el)
  local txt = pandoc.utils.stringify(el.content)
  if not has_cjk(txt) then
    return nil
  end
  local segs = split_citation_segments(el.content)
  local rebuilt = {}
  for idx, seg in ipairs(segs) do
    -- Strip leading Space of subsequent segments
    if idx > 1 and #seg > 0 and seg[1].t == "Space" then
      table.remove(seg, 1)
    end
    local formatted = format_zh_intext_segment(seg)
    for _, item in ipairs(formatted) do
      table.insert(rebuilt, item)
    end
    if idx < #segs then
      -- Use full-width semicolon if previous segment is Chinese, else "; "
      if has_cjk(pandoc.utils.stringify(seg)) then
        table.insert(rebuilt, pandoc.Str("；"))
      else
        table.insert(rebuilt, pandoc.Str(";"))
        table.insert(rebuilt, pandoc.Space())
      end
    end
  end
  -- Convert outer parentheses to full-width if the entire citation is purely Chinese
  local all_zh = true
  for _, seg in ipairs(segs) do
    if not has_cjk(pandoc.utils.stringify(seg)) then
      all_zh = false
      break
    end
  end
  if all_zh and #rebuilt > 0 then
    if rebuilt[1].t == "Str" then
      rebuilt[1].text = rebuilt[1].text:gsub("^%(", "（")
    end
    if rebuilt[#rebuilt].t == "Str" then
      rebuilt[#rebuilt].text = rebuilt[#rebuilt].text:gsub("%)$", "）")
    end
  end
  el.content = rebuilt
  return el
end

-- Check if a bibliography entry is Chinese (based on its author/leading text)
local function is_zh_entry(div)
  local txt = pandoc.utils.stringify(div)
  -- Look at the first 24 bytes (author portion)
  local head = txt:sub(1, 24)
  return has_cjk(head)
end

local function format_zh_bib_inlines(inlines)
  local out = {}
  local i = 1
  local seen_year = false
  while i <= #inlines do
    local el = inlines[i]
    -- Preserve links (URLs / DOIs) untouched
    if el.t == "Link" then
      table.insert(out, el)
      i = i + 1
    -- Handle ", & " or " & " or " and " between Chinese authors (before year)
    elseif not seen_year and el.t == "Space" and inlines[i+1] and inlines[i+1].t == "Str"
       and (inlines[i+1].text == "&" or inlines[i+1].text == "and")
       and inlines[i+2] and inlines[i+2].t == "Space" then
      if #out > 0 and out[#out].t == "Str" then
        out[#out].text = out[#out].text:gsub("[,，]$", ""):gsub("、$", "")
      end
      table.insert(out, pandoc.Str("、"))
      i = i + 3
    -- Handle " et al." -> "等"
    elseif el.t == "Space" and inlines[i+1] and inlines[i+1].t == "Str" and inlines[i+1].text == "et"
       and inlines[i+2] and inlines[i+2].t == "Space" and inlines[i+3] and inlines[i+3].t == "Str"
       and inlines[i+3].text:match("^al%.") then
      table.insert(out, pandoc.Str("等"))
      i = i + 4
    elseif el.t == "Str" then
      local t = el.text
      if is_url_or_doi(t) then
        table.insert(out, el)
      else
        -- Detect year token like "(2021)." or "(n.d.-a)." or "(2021a)."
        if not seen_year and (t:match("^%(%d%d%d%d[a-z]?%)%.?$") or t:match("^%(n%.d%.%-?[a-z]?%)%.?$")) then
          seen_year = true
          -- Remove trailing period & space before year in Chinese APA: 張德銳（2021）。
          if #out > 0 and out[#out].t == "Space" then
            table.remove(out)
          end
          if #out > 0 and out[#out].t == "Str" then
            out[#out].text = out[#out].text:gsub("%.$", "")
          end
          t = t:gsub("n%.d%.", "無日期")
          t = t:gsub("無日期%-([a-z])", "無日期%1")
          t = t:gsub("^%(", "（"):gsub("%)%.?$", "）。")
          table.insert(out, pandoc.Str(t))
        elseif not seen_year then
          -- Author list comma -> 、
          t = t:gsub(",$", "、")
          table.insert(out, pandoc.Str(t))
        else
          -- After year: replace trailing period with 。 (except numbers/abbreviations)
          if has_cjk(t) then
            t = t:gsub("%.$", "。")
            t = t:gsub(",$", "，")
          elseif t:match("^%d+.*%d+%.$") or t:match("^%d+%.$") then
            t = t:gsub("%.$", "。")
          elseif t:match("^%d+%((%d+)%),$") then
            t = t:gsub(",$", "，")
          elseif t:match("^%((%d+)%),$") then
            t = t:gsub(",$", "，")
          end
          table.insert(out, pandoc.Str(t))
        end
      end
      i = i + 1
    elseif el.t == "Emph" then
      -- Journal title or volume in italics: convert trailing comma/period if CJK
      local inner = format_zh_bib_inlines(el.content)
      table.insert(out, pandoc.Emph(inner))
      i = i + 1
    elseif el.t == "Space" then
      -- Remove space after full-width Chinese punctuation unless followed by URL
      local next_is_url = inlines[i+1] and (inlines[i+1].t == "Link" or (inlines[i+1].t == "Str" and is_url_or_doi(inlines[i+1].text)))
      if not next_is_url and #out > 0 and out[#out].t == "Str" and out[#out].text:match("[、，。]$") then
        i = i + 1
      elseif not next_is_url and #out > 0 and out[#out].t == "Emph" then
        local last_s = pandoc.utils.stringify(out[#out])
        if last_s:match("[、，。]$") then
          i = i + 1
        else
          table.insert(out, el)
          i = i + 1
        end
      else
        table.insert(out, el)
        i = i + 1
      end
    else
      table.insert(out, el)
      i = i + 1
    end
  end
  return out
end

function Div(el)
  if el.identifier ~= "refs" then
    return nil
  end
  local zh_entries = {}
  local en_entries = {}
  local other_blocks = {}

  for _, block in ipairs(el.content) do
    if block.t == "Div" and block.classes:includes("csl-entry") then
      if is_zh_entry(block) then
        local new_block = block:walk({
          Para = function(p) return pandoc.Para(format_zh_bib_inlines(p.content)) end,
          Plain = function(p) return pandoc.Plain(format_zh_bib_inlines(p.content)) end,
        })
        table.insert(zh_entries, new_block)
      else
        table.insert(en_entries, block)
      end
    else
      table.insert(other_blocks, block)
    end
  end

  local combined = {}
  for _, b in ipairs(other_blocks) do table.insert(combined, b) end
  for _, b in ipairs(zh_entries) do table.insert(combined, b) end
  for _, b in ipairs(en_entries) do table.insert(combined, b) end

  el.content = combined
  return el
end
