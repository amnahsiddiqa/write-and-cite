-- Pandoc Lua filter: Markdown citations -> live Zotero citations in Word (.docx).
-- Citations are written with Zotero item keys, e.g. [@S4MBRNCS] or [@S4MBRNCS; @F4UESNNG].
-- The filter asks the running Zotero app for each item, so no reference file is needed.
--
--   pandoc draft.md --csl ~/Zotero/styles/nature.csl --lua-filter zotero-word.lua -o out.docx
--
-- Do NOT add --citeproc: the filter formats the citations itself.
-- Needs pandoc >= 3.1.1, Zotero running with its local API enabled, and the personal library.

if FORMAT ~= "docx" then return {} end

local API = "http://localhost:23119/api/users/0/items/"
local counter = 0

local function xml_escape(s)
  return (s:gsub("&", "&amp;"):gsub("<", "&lt;"):gsub(">", "&gt;"))
end

local function raw(xml) return pandoc.RawInline("openxml", xml) end

local function field_open(code)
  return raw('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    .. '<w:r><w:instrText xml:space="preserve">' .. xml_escape(code) .. '</w:instrText></w:r>'
    .. '<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
end

local field_close = raw('<w:r><w:fldChar w:fldCharType="end"/></w:r>')

-- Ask Zotero for one item as CSL JSON. Returns nil if Zotero has no such item.
local function fetch_item(key)
  if not key:match("^[A-Z0-9]+$") or #key ~= 8 then return nil end
  local ok, _, body = pcall(pandoc.mediabag.fetch, API .. key .. "?format=csljson")
  if not ok or not body then return nil end
  local parsed_ok, data = pcall(pandoc.json.decode, body, false)
  if not parsed_ok or type(data) ~= "table" or not data[1] then return nil end
  return data[1]
end

local function check_zotero()
  local ok = pcall(pandoc.mediabag.fetch, "http://localhost:23119/api/users/0/items?limit=1&format=keys")
  if not ok then
    error("zotero-word.lua: cannot reach Zotero. Open Zotero and enable Settings > Advanced > "
      .. '"Allow other applications on this computer to communicate with Zotero".')
  end
end

function Pandoc(doc)
  check_zotero()

  -- 1. Collect every cited key and fetch it from Zotero.
  local items, order, missing = {}, {}, {}
  doc:walk({
    Cite = function(el)
      for _, c in ipairs(el.citations) do
        if items[c.id] == nil and not missing[c.id] then
          local item = fetch_item(c.id)
          if item then
            items[c.id] = { uri = item.id, itemData = item }
            order[#order + 1] = c.id
          else
            missing[c.id] = true
            io.stderr:write("zotero-word.lua: NOT IN ZOTERO: @" .. c.id .. " (left as plain text)\n")
          end
        end
      end
    end,
  })

  -- 2. Let pandoc format citations and the reference list, so the file reads
  --    correctly even before Zotero's Refresh is clicked.
  local style = "http://www.zotero.org/styles/nature"
  if doc.meta.csl then
    local name = pandoc.utils.stringify(doc.meta.csl):match("([^/]+)%.csl$")
    if name then style = "http://www.zotero.org/styles/" .. name end
  end
  if doc.meta["zotero-style"] then style = pandoc.utils.stringify(doc.meta["zotero-style"]) end

  pandoc.system.with_temporary_directory("zotero-word", function(dir)
    local refs = {}
    for _, key in ipairs(order) do
      local copy = {}
      for k, v in pairs(items[key].itemData) do copy[k] = v end
      copy.id = key
      refs[#refs + 1] = copy
    end
    local path = dir .. "/refs.json"
    local f = assert(io.open(path, "w"))
    f:write(pandoc.json.encode(refs))
    f:close()
    doc.meta.bibliography = path
    doc = pandoc.utils.citeproc(doc)
    doc.meta.bibliography = nil
  end)

  -- 3. Document preferences, so Zotero's Word plugin knows the style without asking.
  doc.meta["ZOTERO_PREF_1"] = '<data data-version="3" zotero-version="7.0"><session id="pandoc'
    .. tostring(os.time()) .. '"/><style id="' .. style
    .. '" locale="en-US" hasBibliography="1" bibliographyStyleHasBeenSet="0"/>'
    .. '<prefs><pref name="fieldType" value="Field"/></prefs></data>'

  -- 4. Wrap each citation in a Zotero field.
  doc = doc:walk({
    Cite = function(el)
      local list = {}
      for _, c in ipairs(el.citations) do
        local ref = items[c.id]
        if not ref then return nil end
        local item = { id = ref.uri, uris = { ref.uri }, itemData = ref.itemData }
        local prefix, suffix = pandoc.utils.stringify(c.prefix), pandoc.utils.stringify(c.suffix)
        if prefix ~= "" then item.prefix = prefix end
        if suffix ~= "" then item.suffix = suffix end
        if c.mode == "SuppressAuthor" then item["suppress-author"] = true end
        list[#list + 1] = item
      end
      counter = counter + 1
      local text = pandoc.utils.stringify(el.content)
      local code = "ADDIN ZOTERO_ITEM CSL_CITATION " .. pandoc.json.encode({
        citationID = "pandoc" .. counter,
        properties = { formattedCitation = text, plainCitation = text, noteIndex = 0 },
        citationItems = list,
        schema = "https://github.com/citation-style-language/schema/raw/master/csl-citation.json",
      })
      local out = pandoc.List({ field_open(code) })
      out:extend(el.content)
      out:insert(field_close)
      return out
    end,
  })

  -- 5. Wrap the reference list in a Zotero bibliography field.
  doc = doc:walk({
    Div = function(div)
      if div.identifier ~= "refs" then return nil end
      local total = 0
      div:walk({ Para = function() total = total + 1 end })
      if total == 0 then return nil end
      local n = 0
      return div:walk({
        Para = function(p)
          n = n + 1
          if n == 1 then
            p.content:insert(1, field_open(
              'ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY'))
          end
          if n == total then p.content:insert(field_close) end
          return p
        end,
      })
    end,
  })

  return doc
end
