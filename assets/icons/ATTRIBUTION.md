# Icon attribution

All ribbon icons in this folder are rendered from **Fluent System Icons**
regular (outline) variants by `scripts/generate-ribbon-icons.js`:

- Source: https://github.com/microsoft/fluentui-system-icons
- License: MIT © Microsoft Corporation
- Regenerate all 129 files with `node scripts/generate-ribbon-icons.js`.
  The script renders each control at 16/32/80 px with `@resvg/resvg-js`,
  selecting the nearest available regular Fluent size. Source SVGs are not
  vendored; names follow the ribbon control (`<group>-<suffix>-<size>.png`).
- Output has a fully transparent background. Group accents are applied to the
  outline glyph: royal blue (footnotes), navy (profiles), indigo (tools), teal
  (format), amber (cleanup), slate (breaks), cyan (tables), purple
  (references), and green (select). Destructive actions use red.
- Keep the regular/outline variants. The earlier filled-glyph pass flood-tinted
  the whole icon square and Office rendered most controls as solid blue blocks.

## Add-in icon

`assets/icon-*.png` are derived from the PawaTuls artwork supplied in
`docs/Glossy Word Formatting Magic Icon.png`. The 16 px variant uses the
document badge so it stays legible in compact ribbon and dialog surfaces.

## MIT License

Copyright (c) Microsoft Corporation.

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
