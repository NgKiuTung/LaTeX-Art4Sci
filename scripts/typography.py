"""Apply the project's Times New Roman / SimSun / Cambria Math policy."""
import re

MATH_CODEPOINTS = [8730]


def font_setup(has_cjk=False):
    setup = r"""\usepackage{fontspec}
\setmainfont{Times New Roman}[BoldFont={Times New Roman Bold},ItalicFont={Times New Roman},BoldItalicFont={Times New Roman Bold}]
\setsansfont{Times New Roman}[BoldFont={Times New Roman Bold},ItalicFont={Times New Roman},BoldItalicFont={Times New Roman Bold}]
\renewcommand{\familydefault}{\rmdefault}
\usepackage{unicode-math}
\setmathfont{Cambria Math}
"""
    if has_cjk:
        setup += r"""\usepackage{babel}
\babelprovide[import,main]{english}
\babelprovide[import,onchar=ids fonts]{chinese}
\babelfont{rm}[BoldFont={Times New Roman Bold},ItalicFont={Times New Roman},BoldItalicFont={Times New Roman Bold}]{Times New Roman}
\babelfont{sf}[BoldFont={Times New Roman Bold},ItalicFont={Times New Roman},BoldItalicFont={Times New Roman Bold}]{Times New Roman}
\babelfont[chinese]{rm}[BoldFont=SimSun,BoldFeatures={FakeBold=2}]{SimSun}
\babelfont[chinese]{sf}[BoldFont=SimSun,BoldFeatures={FakeBold=2}]{SimSun}
"""
    return setup


def apply_math_symbols(source):
    prefix, body = source.split('\\begin{document}', 1)
    for cp in MATH_CODEPOINTS:
        char = chr(cp)
        body = body.replace('\\ensuremath{'+char+'}', char)
        body = body.replace(char, '\\ensuremath{'+char+'}')
    return prefix+'\\begin{document}'+body


def apply_typography(source):
    has_cjk = '\\babelprovide' in source
    source = re.sub(r'\\usepackage\{fontspec\}.*?(?=\\usepackage\{(?:graphicx|xcolor)\})',
                    lambda match: font_setup(has_cjk), source, count=1, flags=re.S)
    source = source.replace('\\itshape ', '').replace('\\itshape','')
    return apply_math_symbols(source)
