# Bundled symbol fonts

These unmodified fonts fill glyphs absent from the Times New Roman / SimSun text families. Text fonts remain system dependencies.

| Font | Source | License |
| --- | --- | --- |
| Font Awesome 4.7.0, by Dave Gandy | [upstream tag](https://github.com/FortAwesome/Font-Awesome/tree/v4.7.0) | [SIL OFL 1.1](fontawesome/OFL.txt), [upstream notice](https://fontawesome.com/v4/license/) |
| Noto Sans Symbols 2 | [Google Fonts](https://github.com/google/fonts/tree/main/ofl/notosanssymbols2) | [SIL OFL 1.1](notosanssymbols2/OFL.txt) |
| Noto Sans Symbols | [Google Fonts](https://github.com/google/fonts/tree/main/ofl/notosanssymbols) | [SIL OFL 1.1](notosanssymbols/OFL.txt) |
| Noto Sans Math | [Google Fonts](https://github.com/google/fonts/tree/main/ofl/notosansmath) | [SIL OFL 1.1](notosansmath/OFL.txt) |

Download URLs and SHA-256 checksums are recorded in `sources.json`. These font licenses apply separately from the project's MIT license.

For an icon/symbol template, retain the repository's `fonts/` directory. For a standalone Overleaf project, place the selected `.tex` and its `assets/` at the project root and upload `fonts/` alongside them. Font files are loaded directly; system installation is unnecessary.
