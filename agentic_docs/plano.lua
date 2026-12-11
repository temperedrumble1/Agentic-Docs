-- plano.lua: envuelve en paginas Typst los Div .plano (hoja Tabloid) y .apaisada (Carta apaisada).
local function typst(s) return pandoc.RawBlock('typst', s) end

function Div(d)
  if d.classes:includes('plano') then
    local land = d.attributes['land'] == '1'
    local pg
    if d.attributes['pw'] then
      pg = '#page(width: ' .. d.attributes['pw'] .. 'in, height: ' .. d.attributes['ph'] .. 'in, margin: (x: 0.4in, top: 0.4in, bottom: 0.65in))['
    elseif land then
      pg = '#page(width: 17in, height: 11in, margin: (x: 0.4in, top: 0.4in, bottom: 0.65in))['
    else
      pg = '#page(width: 11in, height: 17in, margin: (x: 0.4in, top: 0.4in, bottom: 0.65in))['
    end
    local out = pandoc.List{typst(pg)}
    out:extend(d.content)
    out:insert(typst(']'))
    return out
  elseif d.classes:includes('apaisada') then
    local out = pandoc.List{typst('#page(flipped: true)[')}
    out:extend(d.content)
    out:insert(typst(']'))
    return out
  end
end

-- Tablas: columnas por defecto a la izquierda y anchos automaticos (el .md usa pipes con separadores iguales).
function Table(t)
  for _, cs in ipairs(t.colspecs) do
    if cs[1] == pandoc.AlignDefault then cs[1] = pandoc.AlignLeft end
    cs[2] = nil
  end
  return t
end

-- Div .nobreak: tabla corta + leyenda en un bloque no partible
local viejo_Div = Div
function Div(d)
  if d.classes:includes('nobreak') then
    local out = pandoc.List{typst('#block(breakable: false)[')}
    out:extend(d.content)
    out:insert(typst(']'))
    return out
  end
  return viejo_Div(d)
end

-- salto de pagina solo antes del primer encabezado sin numerar (inicio de anexos);
-- el parrafo que antecede a una ecuacion en bloque queda pegado a ella (sticky)
local function solo_ecuacion(b)
  if b.t ~= 'Para' and b.t ~= 'Plain' then return false end
  for _, x in ipairs(b.content) do
    if x.t == 'Math' and x.mathtype == 'DisplayMath' then return true end
  end
  return false
end

function Pandoc(doc)
  local out, primero = pandoc.List{}, true
  for i, b in ipairs(doc.blocks) do
    if b.t == 'Header' and b.level <= 2 and b.classes:includes('unnumbered') and primero then
      primero = false
      out:insert(typst('#pagebreak(weak: true)'))
    end
    local sig = doc.blocks[i + 1]
    if b.t == 'Para' and sig and solo_ecuacion(sig) and not solo_ecuacion(b) then
      out:insert(typst('#block(sticky: true)['))
      out:insert(b)
      out:insert(typst(']'))
    else
      out:insert(b)
    end
  end
  doc.blocks = out
  return doc
end
