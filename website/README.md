# Enciclopedia de instrumentos automotrices

Astro static website generated from the 16 Word/PDF instrument reports in the parent folder. The editable content source is `src/content/instruments/*.md`.

## Preview locally

From the repository root:

```bash
npm run content:build
npm run build
```

The uploadable output is `dist/`. To preview it locally, run `npm run preview`.

To rebuild the Markdown content and images after changing the source documents:

```bash
python3 scripts/build_markdown.py
```
