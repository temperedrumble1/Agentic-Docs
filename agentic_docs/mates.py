"""Delimita símbolos residuales sin alterar cifras ni las matemáticas existentes."""
import re

_PROTEGIDO = re.compile(
    r'(?<![\\$])\$\$.*?\$\$|(?<![\\$])\$(?!\$)[^\n$]+?\$(?!\$)'
    r'|`[^`]*`|!?\[[^\]]*\]\([^)]*\)|\[@[^\]]*\]|\{#[^}]*\}|https?://\S+|<!--.*?-->', re.S)
_SIMBOLO = re.compile(r'(?<![\w\\])(?:[A-Za-zΔ][A-Za-z0-9]*(?:_[A-Za-z0-9]+)+)(?!\w)')


def delimitar_simbolos(texto):
    """Variables con subíndice; identificadores hidráulicos en texto recto."""
    def convertir(m):
        s = m.group(0)
        base, indice = s.split('_', 1)
        if s.isupper() and base not in ('Q', 'P', 'K', 'NPSH'):
            return r'$\text{' + s.replace('_', r'\_') + '}$'
        base = base.replace('Δ', r'\Delta ')
        return '$' + base + '_{' + indice.replace('_', r'\_') + '}$'

    partes, inicio = [], 0
    for m in _PROTEGIDO.finditer(texto):
        partes.extend((_SIMBOLO.sub(convertir, texto[inicio:m.start()]), m.group(0)))
        inicio = m.end()
    partes.append(_SIMBOLO.sub(convertir, texto[inicio:]))
    return ''.join(partes)
