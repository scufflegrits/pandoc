local token = os.getenv("ROUNDTRIP_TOKEN")
-- Keep media inert. Only references from the snapshot can be reused.
function Image(image)
  return pandoc.Str(token .. "ImagePath=" .. image.src)
end

function RawBlock(block)
  if block.text == "<!-- section:start orientation=landscape -->" then
    return pandoc.Para(token .. "BeginLandscapeSection")
  elseif block.text == "<!-- section:end -->" then
    return pandoc.Para(token .. "EndLandscapeSection")
  end
  if block.text:match("^<!%-%- review:") then return {} end
  if block.text == "<!-- no caption -->" then return pandoc.Para(token .. "Uncaptioned") end
  if block.text == "<!-- page-break -->" then return pandoc.Para(token .. "PageBreak") end
  local marking = block.text:match("^<!%-%- marking%-rows: (.-) %-%->$")
  if marking then return pandoc.Para(token .. "Mark=" .. marking) end
  error("Unsupported marker " .. block.text)
end

function RawInline(x) if x.text == "<br>" then return pandoc.LineBreak() end error("Unsupported inline markup") end

function Header(h)
  for key, value in pairs(h.attributes) do
    if (key ~= "appendix" and key ~= "appendix-title") or h.level ~= 1
        or not value:match("^[A-Z]$") then
      error("Invalid heading marker " .. key)
    end
    h.content:insert(pandoc.Str(token .. key .. "=" .. value))
  end
  h.attributes = {}
  return h
end
function Link(link)
  if link.target:sub(1,1) == "#" then
    link.target = "https://" .. token .. ".invalid/" .. link.target:sub(2)
  end
  return link
end
