-- Academic Pandoc Lua filter for memo-docx.
-- Runs BEFORE --citeproc so @eq:/@tbl:/@fig: cross-references become sentinel
-- markers instead of missing citations, and preserves numbered equation/table/figure labels.

local DIV_STYLE_MAP = {
  ["abstract"] = "Abstract",
  ["table-note"] = "TableNote",
  ["memo-meta"] = "MemoMeta",
  ["keywords"] = "TableNote",
}

local VALID_REF_KINDS = {
  eq = true,
  tbl = true,
  fig = true,
}

local function parse_ref_key(key)
  local kind, rest = key:match("^(%a+):(.+)$")
  if kind and VALID_REF_KINDS[kind] and rest ~= "" then
    return kind, rest
  end
  return nil, nil
end

local function make_equation_envelope(eq_id, math_el)
  return {
    pandoc.Para({ pandoc.Str("[[MEMO_EQ_START:" .. eq_id .. "]]") }),
    pandoc.Para({ math_el }),
    pandoc.Para({ pandoc.Str("[[MEMO_EQ_END]]") }),
  }
end

local function extract_label_from_inlines(inlines, expected_kind)
  local n = #inlines
  if n == 0 then
    return nil
  end
  local last = inlines[n]
  if last.t ~= "Str" then
    return nil
  end
  local kind, label = last.text:match("^{#(%a+):([^}]+)}$")
  if not kind then
    kind, label = last.text:match("^%[#(%a+):([^%]]+)%]$")
  end
  if kind and label and (expected_kind == nil or kind == expected_kind) and VALID_REF_KINDS[kind] then
    table.remove(inlines, n)
    while #inlines > 0 and (inlines[#inlines].t == "Space" or inlines[#inlines].t == "SoftBreak") do
      table.remove(inlines, #inlines)
    end
    return kind, label
  end
  return nil
end

local function prepend_caption_marker(caption, marker)
  if caption.long == nil or #caption.long == 0 then
    caption.long = { pandoc.Plain({ pandoc.Str(marker) }) }
    return
  end
  local first_block = caption.long[1]
  if first_block.t == "Plain" or first_block.t == "Para" then
    table.insert(first_block.content, 1, pandoc.Space())
    table.insert(first_block.content, 1, pandoc.Str(marker))
  else
    table.insert(caption.long, 1, pandoc.Plain({ pandoc.Str(marker) }))
  end
end

function Cite(el)
  local has_ref = false
  local has_real = false
  for _, c in ipairs(el.citations) do
    local kind = parse_ref_key(c.id)
    if kind then
      has_ref = true
    else
      has_real = true
    end
  end

  if not has_ref then
    return nil
  end

  local out = pandoc.List()
  local real_cites = pandoc.List()
  local ref_count = 0

  for _, c in ipairs(el.citations) do
    local kind, rest = parse_ref_key(c.id)
    if kind then
      if ref_count > 0 then
        out:insert(pandoc.Str(","))
        out:insert(pandoc.Space())
      end
      for _, inl in ipairs(c.prefix) do
        out:insert(inl)
      end
      if #c.prefix > 0 then
        out:insert(pandoc.Space())
      end
      out:insert(pandoc.Str("[[MEMO_REF:" .. kind .. ":" .. rest .. "]]"))
      for _, inl in ipairs(c.suffix) do
        out:insert(inl)
      end
      ref_count = ref_count + 1
    else
      real_cites:insert(c)
    end
  end

  if has_real and #real_cites > 0 then
    out:insert(pandoc.Space())
    out:insert(pandoc.Cite(el.content, real_cites))
  end

  return out
end

local CJK_STOP_CPS = {}
for _, cp in utf8.codes("、。，；：（）【】《》“”‘’？！—…·") do
  CJK_STOP_CPS[cp] = true
end

local function is_id_codepoint(cp)
  if cp < 128 then
    return (cp >= 48 and cp <= 57)
      or (cp >= 65 and cp <= 90)
      or (cp >= 97 and cp <= 122)
      or cp == 95 or cp == 45 or cp == 46
  end
  return not CJK_STOP_CPS[cp]
end

local function is_ascii_alnum(byte_val)
  return (byte_val >= 48 and byte_val <= 57)
    or (byte_val >= 65 and byte_val <= 90)
    or (byte_val >= 97 and byte_val <= 122)
end

local function replace_at_refs(text)
  local out = {}
  local pos = 1
  local len = #text
  while pos <= len do
    local s, e, kind = text:find("@(%a+):", pos)
    if not s then
      table.insert(out, text:sub(pos))
      break
    end
    local prev_ok = (s == 1) or not is_ascii_alnum(text:byte(s - 1))
    if prev_ok and VALID_REF_KINDS[kind] then
      local id_start = e + 1
      local id_end = e
      local first_cp = nil
      for cp_pos, cp in utf8.codes(text:sub(id_start)) do
        if first_cp == nil then
          first_cp = cp
        elseif first_cp < 128 and cp >= 128 then
          break
        end
        if not is_id_codepoint(cp) then
          break
        end
        local ch_len = #utf8.char(cp)
        id_end = id_start + cp_pos - 1 + ch_len - 1
      end
      local raw_id = text:sub(id_start, id_end)
      local clean_id, trail = raw_id:match("^(.-)(%.*)$")
      if clean_id and clean_id ~= "" then
        table.insert(out, text:sub(pos, s - 1))
        table.insert(out, "[[MEMO_REF:" .. kind .. ":" .. clean_id .. "]]" .. trail)
        pos = id_end + 1
      else
        table.insert(out, text:sub(pos, e))
        pos = e + 1
      end
    else
      table.insert(out, text:sub(pos, e))
      pos = e + 1
    end
  end
  return table.concat(out)
end

local function has_balanced_delims(s)
  local depth = 0
  for i = 1, #s do
    local ch = s:sub(i, i)
    if ch == "(" or ch == "[" then
      depth = depth + 1
    elseif ch == ")" or ch == "]" then
      depth = depth - 1
      if depth < 0 then
        return false
      end
    end
  end
  return depth == 0
end

local function is_currency_false_positive(raw)
  local s = raw:match("^%s*(.-)%s*$") or ""
  if s == "" then
    return false
  end
  if s:find("\\%a+") then
    return false
  end
  if s:match("^%d[%d,]*%.?%d*[kKmMbBtT]?%s*/%a+") or s:match("^%d[%d,]*%.?%d*[kKmMbBtT]?%s+%a%a+") then
    return true
  end
  if not has_balanced_delims(s) then
    return true
  end
  return false
end

function Math(el)
  if el.mathtype == "InlineMath" and is_currency_false_positive(el.text) then
    return pandoc.Str("$" .. el.text .. "$")
  end
  return nil
end

function Str(el)
  if not el.text:find("[ref:", 1, true) and not el.text:find("@", 1, true) then
    return nil
  end
  local replaced = el.text:gsub("%[ref:(%a+):([^%]%s]+)%]", function(kind, id)
    if VALID_REF_KINDS[kind] then
      return "[[MEMO_REF:" .. kind .. ":" .. id .. "]]"
    end
    return nil
  end)
  replaced = replace_at_refs(replaced)
  if replaced ~= el.text then
    return pandoc.Str(replaced)
  end
  return nil
end

function Div(el)
  local eq_id = el.identifier:match("^eq:(.+)$")
  if eq_id then
    local new_content = pandoc.List()
    local replaced = false
    for _, blk in ipairs(el.content) do
      if not replaced and (blk.t == "Para" or blk.t == "Plain") and #blk.content == 1
        and blk.content[1].t == "Math" and blk.content[1].mathtype == "DisplayMath"
      then
        for _, env_blk in ipairs(make_equation_envelope(eq_id, blk.content[1])) do
          new_content:insert(env_blk)
        end
        replaced = true
      else
        new_content:insert(blk)
      end
    end
    if replaced then
      el.identifier = ""
      el.content = new_content
    end
  end

  if not el.attributes["custom-style"] then
    for _, cls in ipairs(el.classes) do
      local mapped = DIV_STYLE_MAP[cls]
      if mapped then
        el.attributes["custom-style"] = mapped
        break
      end
    end
  end
  return el
end

local function trim_trailing_breaks(inlines)
  while #inlines > 0 and (inlines[#inlines].t == "Space" or inlines[#inlines].t == "SoftBreak") do
    table.remove(inlines, #inlines)
  end
end

local function transform_para_or_plain(el, make_block)
  local content = el.content
  if #content == 0 then
    return nil
  end

  local last_idx = #content
  while last_idx > 0 and (content[last_idx].t == "Space" or content[last_idx].t == "SoftBreak") do
    last_idx = last_idx - 1
  end
  if last_idx >= 2 and content[last_idx].t == "Str" then
    local eq_id = content[last_idx].text:match("^{#eq:([^}]+)}$")
      or content[last_idx].text:match("^%[#eq:([^%]]+)%]$")
    if eq_id then
      local math_idx = last_idx - 1
      while math_idx > 0 and (content[math_idx].t == "Space" or content[math_idx].t == "SoftBreak") do
        math_idx = math_idx - 1
      end
      if math_idx >= 1 and content[math_idx].t == "Math" and content[math_idx].mathtype == "DisplayMath" then
        local leading = pandoc.List()
        for i = 1, math_idx - 1 do
          leading:insert(content[i])
        end
        trim_trailing_breaks(leading)
        local out = {}
        if #leading > 0 then
          table.insert(out, make_block(leading))
        end
        for _, env_blk in ipairs(make_equation_envelope(eq_id, content[math_idx])) do
          table.insert(out, env_blk)
        end
        return out
      end
    end
  end

  if #content == 1 and content[1].t == "Image" and content[1].identifier then
    local img_id = content[1].identifier:match("^fig:(.+)$")
    if img_id then
      local img = content[1]
      img.identifier = ""
      local cap_inlines = pandoc.List({ pandoc.Str("[[MEMO_FIG:" .. img_id .. "]]") })
      if #img.caption > 0 then
        cap_inlines:insert(pandoc.Space())
        for _, inl in ipairs(img.caption) do
          cap_inlines:insert(inl)
        end
      end
      return {
        el,
        pandoc.Div(
          { pandoc.Para(cap_inlines) },
          pandoc.Attr("", {}, { ["custom-style"] = "ImageCaption" })
        ),
      }
    end
  end

  local kind, label = extract_label_from_inlines(content, nil)
  if kind == "tbl" then
    table.insert(content, 1, pandoc.Space())
    table.insert(content, 1, pandoc.Str("[[MEMO_TBL:" .. label .. "]]"))
    return el
  elseif kind == "fig" then
    table.insert(content, 1, pandoc.Space())
    table.insert(content, 1, pandoc.Str("[[MEMO_FIG:" .. label .. "]]"))
    return el
  end
  return nil
end

function Para(el)
  return transform_para_or_plain(el, pandoc.Para)
end

function Plain(el)
  return transform_para_or_plain(el, pandoc.Plain)
end

function Table(el)
  local tbl_id = el.identifier:match("^tbl:(.+)$")
  if tbl_id then
    el.identifier = ""
  elseif el.caption and el.caption.long and #el.caption.long > 0 then
    local last_blk = el.caption.long[#el.caption.long]
    if last_blk.t == "Plain" or last_blk.t == "Para" then
      local kind, label = extract_label_from_inlines(last_blk.content, "tbl")
      if kind == "tbl" then
        tbl_id = label
      end
    end
  end

  if tbl_id then
    prepend_caption_marker(el.caption, "[[MEMO_TBL:" .. tbl_id .. "]]")
    return el
  end
  return nil
end

function Figure(el)
  local fig_id = el.identifier:match("^fig:(.+)$")
  if fig_id then
    el.identifier = ""
  else
    for _, blk in ipairs(el.content) do
      if blk.t == "Plain" or blk.t == "Para" then
        for _, inl in ipairs(blk.content) do
          if inl.t == "Image" and inl.identifier then
            local img_id = inl.identifier:match("^fig:(.+)$")
            if img_id then
              fig_id = img_id
              inl.identifier = ""
              break
            end
          end
        end
      end
      if fig_id then
        break
      end
    end
  end

  if not fig_id and el.caption and el.caption.long and #el.caption.long > 0 then
    local last_blk = el.caption.long[#el.caption.long]
    if last_blk.t == "Plain" or last_blk.t == "Para" then
      local kind, label = extract_label_from_inlines(last_blk.content, "fig")
      if kind == "fig" then
        fig_id = label
      end
    end
  end

  if fig_id then
    prepend_caption_marker(el.caption, "[[MEMO_FIG:" .. fig_id .. "]]")
    return el
  end
  return nil
end

local function has_cjk_codepoint(s)
  if not s or s == "" then
    return false
  end
  for _, cp in utf8.codes(s) do
    if cp >= 0x4E00 and cp <= 0x9FFF then
      return true
    end
  end
  return false
end

function Meta(meta)
  if meta.lang == nil and meta.title ~= nil then
    if has_cjk_codepoint(pandoc.utils.stringify(meta.title)) then
      meta.lang = pandoc.MetaInlines({ pandoc.Str("zh-CN") })
      return meta
    end
  end
  return nil
end

function Pandoc(doc)
  if doc.meta.lang == nil then
    local cjk_found = (doc.meta.title ~= nil and has_cjk_codepoint(pandoc.utils.stringify(doc.meta.title)))
    if not cjk_found then
      for _, blk in ipairs(doc.blocks) do
        if blk.t == "Header" and has_cjk_codepoint(pandoc.utils.stringify(blk.content)) then
          cjk_found = true
          break
        end
      end
    end
    if cjk_found then
      doc.meta.lang = pandoc.MetaInlines({ pandoc.Str("zh-CN") })
    end
  end
  return doc
end
