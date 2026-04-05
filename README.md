# pptx-generator Skill

**PptxGenJS Skill for CodeBuddy** — Generate, edit, and read PowerPoint presentations with best practices.

## Version

v1.1 — Optimized for image handling and color validation

## What's New in v1.1

### New Files
- **`references/image-handling.md`** — Complete guide for image insertion: path rules, sizing modes, missing-image fallback
- **`references/pptx-utils.js`** — Utility library with 7 helper functions

### Updated Files
- **`SKILL.md`** — Added Image Checklist, tool library references, `colorPalette()` in compile.js
- **`references/pitfalls.md`** — Added Image-Related Pitfalls section

### Utility Functions (`pptx-utils.js`)

| Function | Purpose |
|----------|---------|
| `smartImage(slide, imgPath, x, y, w, h, opts)` | Smart image insertion with auto aspect-ratio + missing-file fallback |
| `placeholder(slide, x, y, w, h, label)` | Draw a placeholder rectangle when image is missing |
| `pageBadge(slide, pageNum, theme, opts)` | Add page number badge (circle or pill style) |
| `colorPalette(primaryColors, extraColors)` | Validate colors at startup (auto-strips # prefix) |
| `layoutGrid(opts)` | Grid calculator for consistent layout spacing |
| `validateColors(colorObj)` | Batch validate hex colors |
| `makeShadow(overrides)` | Shadow factory (prevents object reuse bugs) |

## Quick Start

```bash
# Install dependencies
npm install -g pptxgenjs
pip install "markitdown[pptx]"

# Copy utility library to your project
cp references/pptx-utils.js slides/utils/
```

## Key Rules

1. **Colors**: Always use 6-char hex WITHOUT `#` prefix (e.g., `"FF0000"`)
2. **Images**: Use `smartImage()` from utils for all images
3. **Page Numbers**: Use `pageBadge()` on every non-cover slide
4. **Shadows**: Use `makeShadow()` factory to prevent object-reuse bugs
5. **Paths**: Always use `path.join(__dirname, ...)` for portability

## File Structure

```
pptx-generator/
├── SKILL.md                          # Main skill definition
├── README.md                         # This file
├── .gitignore                        # Git ignore rules
└── references/
    ├── design-system.md              # Color palettes, fonts, style recipes
    ├── editing.md                    # Template editing workflow
    ├── image-handling.md             # [NEW] Image insertion guide
    ├── pitfalls.md                   # QA process + common pitfalls + image pitfalls
    ├── pptx-utils.js                 # [NEW] Utility library (7 functions)
    ├── pptxgenjs.md                  # Complete API reference
    └── slide-types.md                # Slide page types & layouts
```

## License

MIT
