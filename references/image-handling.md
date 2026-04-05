# Image Handling Guide

## Decision Tree

```
Need to insert an image?
|
+- Is it a real photo/screenshot? ---> Use smartImage() with path
+- Is it from a URL?               ---> Use smartImage() with { source: 'url' }
+- Is it an icon/small graphic?    ---> Consider base64 data URI
+- Might the file be missing?       ---> Use smartImage() (auto-fallback)
```

## Path Rules

### ALWAYS use path.join()

```javascript
// CORRECT -- portable across machines
const path = require('path');
const IMG_DIR = path.join(__dirname, 'imgs');
const imgPath = path.join(IMG_DIR, 'screenshot.png');

// WRONG -- breaks when moved
const imgPath = 'C:\\Users\\YourName\\project\\imgs\\screenshot.png';
```

### Chinese/Special Characters in Paths

PptxGenJS handles UTF-8 paths, but manual string concatenation can break them:

```javascript
// RISKY
const imgPath = __dirname + '/imgs/截图.png';

// SAFE
const imgPath = path.join(__dirname, 'imgs', '截图.png');
```

## Sizing Modes

### Contain (Default) -- Fit Inside Box

Image scales to fit within the bounding box, preserving aspect ratio. May have letterboxing.

```javascript
{ sizing: { type: 'contain', w: 5, h: 3 } }
```

### Cover -- Fill Box (May Crop)

Image scales to cover the entire bounding box, preserving aspect ratio. Edges may be cropped.

```javascript
{ sizing: { type: 'cover', w: 5, h: 3 } }
```

### Crop -- Cut Specific Portion

Extract a specific rectangular region from the image.

```javascript
{ sizing: { type: 'crop', x: 0.5, y: 0.5, w: 2, h: 2 } }
```

## Anti-Pattern: Duplicate w/h

**When `sizing` is used, the outer `w`/`h` on `addImage` are IGNORED.**

```javascript
// CONFUSING -- outer w/h are silently ignored
slide.addImage({
  path: img, x: 1, y: 1, w: 5, h: 3,          // <-- IGNORED
  sizing: { type: 'contain', w: 5, h: 3 }        // <-- Actually used
});

// CLEAN -- use smartImage() which handles this internally
smartImage(slide, img, 1, 1, 5, 3);
```

## Missing Image Fallback

### Option 1: Automatic Placeholder (Recommended)

Use `smartImage()` from `pptx-utils.js`:

```javascript
smartImage(slide, './imgs/missing.png', 1, 1, 4, 3);
// Automatically shows placeholder if file doesn't exist
```

### Option 2: Manual Check

```javascript
if (fs.existsSync(imgPath)) {
  slide.addImage({ path: imgPath, x: 1, y: 1, w: 4, h: 3 });
} else {
  // Draw placeholder rectangle
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: 1, y: 1, w: 4, h: 3,
    fill: { color: "F1F5F9" },
    rectRadius: 0.08
  });
  slide.addText('Image not found: missing.png', {
    x: 1, y: 2.3, w: 4, h: 0.4,
    fontSize: 10, color: "94A3B8", align: 'center'
  });
}
```

### Option 3: Skip Silently

```javascript
smartImage(slide, imgPath, 1, 1, 4, 3, { fallback: 'skip' });
```

## Performance Tips

1. **Prefer file paths over URLs** -- URL images require network access during generation and may fail silently
2. **Use base64 for small icons** -- Avoids file I/O overhead for icons < 50KB
3. **Avoid oversized source images** -- PptxGenJS embeds at original resolution; resize before adding if > 2000px
4. **Batch image reads** -- If using many images, read them all first then add to slides

## Color in Placeholders

**NEVER use # prefix in any color within placeholders or shapes:**

```javascript
// WRONG -- will corrupt the PPTX file
fill: { color: "#F1F5F9" }

// CORRECT
fill: { color: "F1F5F9" }
```
