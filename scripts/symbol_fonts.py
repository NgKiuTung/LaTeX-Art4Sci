"""Preserve icon and symbol glyphs in newly converted templates."""

GLYPHS = {9650: 'ArtFourSciSymbols', 61573: 'ArtFourSciIcons', 61448: 'ArtFourSciIcons', 61617: 'ArtFourSciIcons', 61568: 'ArtFourSciIcons', 61633: 'ArtFourSciIcons', 61571: 'ArtFourSciIcons', 61674: 'ArtFourSciIcons', 61508: 'ArtFourSciIcons', 61614: 'ArtFourSciIcons', 61635: 'ArtFourSciIcons', 61667: 'ArtFourSciIcons', 61510: 'ArtFourSciIcons', 61456: 'ArtFourSciIcons', 61649: 'ArtFourSciIcons', 61464: 'ArtFourSciIcons', 9312: 'ArtFourSciEnclosed', 9313: 'ArtFourSciEnclosed', 9314: 'ArtFourSciEnclosed'}
FONTS = {
    'ArtFourSciIcons': ('fontawesome', 'FontAwesome.ttf'),
    'ArtFourSciSymbols': ('notosanssymbols2', 'NotoSansSymbols2-Regular.ttf'),
    'ArtFourSciMath': ('notosansmath', 'NotoSansMath-Regular.ttf'),
    'ArtFourSciEnclosed': ('notosanssymbols', 'NotoSansSymbols.ttf'),
}


def apply_symbol_fonts(source):
    marker = '% Explicit fonts for icon/symbol glyphs absent from the text font.'
    prefix, body = source.split('\\begin{document}', 1)
    if marker in prefix:
        return source
    present = {chr(cp):name for cp,name in GLYPHS.items() if chr(cp) in body}
    if not present:
        return source
    header = marker+'\n'
    for name in sorted(set(present.values())):
        folder, filename = FONTS[name]
        header += ('\\IfFileExists{../../../fonts/'+folder+'/'+filename+'}\n'
                   '  {\\newfontface\\'+name+'[Path=../../../fonts/'+folder+'/]{'+filename+'}}\n'
                   '  {\\newfontface\\'+name+'[Path=fonts/'+folder+'/]{'+filename+'}}\n')
    body = ''.join('{\\'+present[c]+' '+c+'}' if c in present else c for c in body)
    return prefix+header+'\n\\begin{document}'+body
