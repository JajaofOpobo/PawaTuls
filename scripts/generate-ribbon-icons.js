/**
 * Regenerates the ribbon PNGs from Fluent System Icons (regular style).
 *
 * The first icon pass used Fluent's filled glyphs and flood-tinted the alpha
 * mask, which turned most ribbon controls into solid colour blocks. This
 * generator renders the regular (outline) variants instead, preserves a fully
 * transparent background, and applies the PawaTuls group accent.
 *
 * Usage: node scripts/generate-ribbon-icons.js
 */
const fs = require("fs");
const path = require("path");
const React = require("react");
const { renderToStaticMarkup } = require("react-dom/server");
const icons = require("@fluentui/react-icons");
const { Resvg } = require("@resvg/resvg-js");

const outDir = path.join(__dirname, "..", "assets", "icons");

const groupColors = {
  footnotes: "#1D4ED8",
  profiles: "#1E3A5F",
  tools: "#4338CA",
  format: "#0F766E",
  cleanup: "#B45309",
  breaks: "#475569",
  tables: "#0E7490",
  references: "#6D28D9",
  select: "#15803D",
};

const danger = new Set([
  "footnotes-remove",
  "footnotes-endnotes",
  "footnotes-endtotext",
  "tables-removetables",
]);

/** base file name -> Fluent icon base name (without size/style suffix) */
const iconMap = {
  "footnotes-review": "BookSearch",
  "footnotes-remove": "DocumentDismiss",
  "footnotes-endnotes": "DocumentEndnote",
  "footnotes-endtotext": "DocumentTextExtract",

  "profiles-courtbody": "DocumentText",
  "profiles-courtheading": "TextHeader1",
  "profiles-singlereset": "ArrowReset",

  "tools-tools": "Toolbox",

  "format-collapse": "TextCollapse",
  "format-ordinals": "TextNumberListLtr",
  "format-lftopm": "TextParagraphDirectionRight",
  "format-pmtolf": "TextParagraphDirectionLeft",
  "format-fieldtext": "TextField",
  "format-listtext": "TextBulletListLtr",

  "cleanup-emptyparas": "TextParagraph",
  "cleanup-emptylines": "LineHorizontal1Dashes",
  "cleanup-tabsspaces": "Spacebar",
  "cleanup-extraspacing": "TextLineSpacing",
  "cleanup-hidden": "EyeOff",
  "cleanup-frames": "Frame",
  "cleanup-dropcaps": "TextFont",
  "cleanup-horizlines": "LineHorizontal3",

  "breaks-pagebreaks": "DocumentPageBreak",
  "breaks-columnbreaks": "ColumnTriple",
  "breaks-sectionbreaks": "SplitVertical",
  "breaks-allbreaks": "ArrowSplit",

  "select-headings": "TextHeader1",
  "select-pictures": "Image",
  "select-tables": "Table",
  "select-emptyparas": "TextParagraph",
  "select-shortparas": "TextWordCount",

  "tables-removetables": "TableDismiss",
  "tables-emptyrows": "TableDeleteRow",
  "tables-emptycols": "TableDeleteColumn",
  "tables-controls": "TableSettings",
  "tables-pictures": "ImageTable",
  "tables-textboxes": "Textbox",
  "tables-resize50": "ArrowMinimize",
  "tables-resize100": "ArrowFit",
  "tables-resize150": "ArrowMaximize",

  "references-hyperlinks": "Link",
  "references-comments": "Comment",
  "references-bookmarks": "Bookmark",
};

// Prefer the variant drawn for the target size. Fall back to the nearest
// available Fluent size so every one of the 129 files is produced.
const sizeFallbacks = {
  16: [16, 20, 24],
  32: [32, 24, 20, 48],
  80: [48, 32, 24, 20],
};

function resolveComponent(baseName, targetSize) {
  const candidates = sizeFallbacks[targetSize].map(
    (size) => `${baseName}${size}Regular`
  );
  const found = candidates.find((name) => Boolean(icons[name]));
  if (!found) {
    throw new Error(
      `No regular Fluent icon found for ${baseName} (tried ${candidates.join(
        ", "
      )})`
    );
  }
  return found;
}

function renderIcon(componentName, color, targetSize) {
  const element = React.createElement(icons[componentName], {
    primaryFill: color,
  });
  let svg = renderToStaticMarkup(element);
  svg = svg.replace(/currentColor/g, color);

  const viewBox = svg.match(/viewBox="0 0 ([\d.]+) ([\d.]+)"/);
  const intrinsic = viewBox ? Math.max(Number(viewBox[1]), Number(viewBox[2])) : 24;
  svg = svg.replace(/width="[^"]*"/, `width="${intrinsic}"`);
  svg = svg.replace(/height="[^"]*"/, `height="${intrinsic}"`);

  const resvg = new Resvg(svg, {
    fitTo: { mode: "width", value: targetSize },
    background: "rgba(0,0,0,0)",
  });
  return resvg.render().asPng();
}

function main() {
  fs.mkdirSync(outDir, { recursive: true });
  let written = 0;

  for (const [baseName, iconBase] of Object.entries(iconMap)) {
    const prefix = baseName.split("-")[0];
    const color = danger.has(baseName)
      ? "#B91C1C"
      : groupColors[prefix];

    if (!color) {
      throw new Error(`No accent colour for ${baseName}`);
    }

    for (const size of [16, 32, 80]) {
      const componentName = resolveComponent(iconBase, size);
      const png = renderIcon(componentName, color, size);
      const file = path.join(outDir, `${baseName}-${size}.png`);
      fs.writeFileSync(file, png);
      written += 1;
    }
  }

  console.log(`Wrote ${written} ribbon icons to ${outDir}`);
}

main();
