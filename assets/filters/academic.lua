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

function Str(el)
  if not el.text:find("[ref:", 1, true) and not el.text:find("@", 1, true) then
    return nil
  end
  local replaced = el.text:gsub("%[ref:(%a+):([%w_%-%.]+)%]", function(kind, id)
    if VALID_REF_KINDS[kind] then
      return "[[MEMO_REF:" .. kind .. ":" .. id .. "]]"
    end
    return nil
  end)
  replaced = replaced:gsub("@(%a+):([%w_%-%.]+)", function(kind, id)
    if VALID_REF_KINDS[kind] then
      local clean_id, trail = id:match("^(.-)(%.*)$")
      if clean_id ~= "" then
        return "[[MEMO_REF:" .. kind .. ":" .. clean_id .. "]]" .. trail
      end
    end
    return nil
  end)
  if replaced ~= el.text then
    return pandoc.Str(replaced)
  end
  return nil
end

function Div(el)
  local eq_id = el.identifier:match("^eq:(.+)$")
  if eq_id then
    for _, blk in ipairs(el.content) do
      if (blk.t == "Para" or blk.t == "Plain") and #blk.content == 1
        and blk.content[1].t == "Math" and blk.content[1].mathtype == "DisplayMath"
      then
        return make_equation_envelope(eq_id, blk.content[1])
      end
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

function Para(el)
  local content = el.content
  if #content >= 2 and content[1].t == "Math" and content[1].mathtype == "DisplayMath" then
    local last = content[#content]
    if last.t == "Str" then
      local eq_id = last.text:match("^{#eq:([^}]+)}$") or last.text:match("^%[#eq:([^%]]+)%]$")
      if eq_id then
        local only_spaces = true
        for i = 2, #content - 1 do
          if content[i].t ~= "Space" and content[i].t ~= "SoftBreak" then
            only_spaces = false
            break
          end
        end
        if only_spaces then
          return make_equation_envelope(eq_id, content[1])
        end
      end
    end
  end

  if #content == 1 and content[1].t == "Image" and content[1].identifier then
    local img_id = content[1].identifier:match("^fig:(.+)$")
    if img_id then
      content[1].identifier = ""
      table.insert(content[1].caption, 1, pandoc.Space())
      table.insert(content[1].caption, 1, pandoc.Str("[[MEMO_FIG:" .. img_id .. "]]"))
      return el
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
