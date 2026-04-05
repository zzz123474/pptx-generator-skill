/**
 * pptx-utils.js -- PptxGenJS Utility Library
 *
 * A collection of reusable helper functions for generating PowerPoint presentations
 * with PptxGenJS. Addresses common pain points:
 *   - Smart image insertion (aspect ratio + fallback)
 *   - Consistent page numbering badges
 *   - Color validation (auto-strip # prefix)
 *   - Layout grid calculations
 *   - Shadow factory (prevents object reuse bugs)
 *
 * Usage:
 *   const utils = require('./pptx-utils');
 *   utils.smartImage(slide, './imgs/photo.png', 1, 1, 5, 3);
 *   utils.pageBadge(slide, 5, theme);
 */

'use strict';

const fs = require('fs');
const path = require('path');

// ══════════════════════════════════════
// smartImage -- Smart Image Insertion ════
// ══════════════════════════════════════

/**
 * Insert an image with automatic:
 *   - Aspect ratio preservation (contain mode)
 *   - Centering within the target area
 *   - Missing-file fallback (placeholder or skip)
 *
 * @param {Object} slide - PptxGenJS slide object (from pres.addSlide())
 * @param {string} imgPath - File path or URL to the image
 * @param {number} x - Target X position (inches)
 * @param {number} y - Target Y position (inches)
 * @param {number} w - Target width (inches) -- bounding box
 * @param {number} h - Target height (inches) -- bounding box
 * @param {Object} [opts] - Options: mode, source, fallback, fallbackLabel
 */
function smartImage(slide, imgPath, x, y, w, h, opts) {
  opts = Object.assign({
    mode: 'contain',
    source: 'path',
    fallback: 'placeholder',
    fallbackLabel: null
  }, opts || {});

  const exists = opts.source === 'path' ? fs.existsSync(imgPath) : true;

  if (!exists) {
    if (opts.fallback === 'skip') return;
    return placeholder(slide, x, y, w, h, opts.fallbackLabel || path.basename(imgPath));
  }

  const imageOpts = { x, y, w, h, sizing: { type: opts.mode, w, h } };

  if (opts.source === 'data') {
    imageOpts.data = imgPath;
  } else {
    imageOpts.path = imgPath;
  }

  slide.addImage(imageOpts);
}

// ══════════════════════════════════════
// placeholder -- Missing Image Fallback ══
// ══════════════════════════════════════

function placeholder(slide, x, y, w, h, label) {
  const labelText = label || 'Image not found';

  slide.addShape('roundRect', {
    x, y, w, h,
    fill: { color: 'F8F9FB' },
    rectRadius: 0.08
  });

  slide.addShape('roundRect', {
    x, y, w, h,
    line: { color: 'CBD5E1', dashType: 'dash', width: 1.2, transparency: 30 },
    fill: { transparency: 100 },
    rectRadius: 0.08
  });

  slide.addText(labelText, {
    x, y: y + h / 2 - 0.18, w, h: 0.36,
    fontSize: 10,
    fontFace: 'Microsoft YaHei',
    color: '94A3B8',
    align: 'center',
    valign: 'middle'
  });
}

// ══════════════════════════════════════
// pageBadge -- Page Number Badge ═════════
// ══════════════════════════════════════

/**
 * Add a page number badge to the bottom-right corner.
 *
 * @param {Object} slide - PptxGenJS slide object
 * @param {number} pageNum - Current page number
 * @param {Object} [theme] - Theme colors object with .accent property
 * @param {Object} [opts] - Options: style ('circle'|'pill'), pad (boolean)
 */
function pageBadge(slide, pageNum, theme, opts) {
  opts = Object.assign({ style: 'circle', pad: false }, opts || {});

  const badgeColor = (theme && theme.accent) || '7C3AED';
  const displayNum = opts.pad ? String(pageNum).padStart(2, '0') : String(pageNum);

  if (opts.style === 'pill') {
    // Pill style badge
    const bx = 12.25, by = 7.05, bw = 0.6, bh = 0.34;

    slide.addShape('roundRect', {
      x: bx, y: by, w: bw, h: bh,
      fill: { color: badgeColor.replace(/^#/, '') },
      rectRadius: 0.17
    });

    slide.addText(displayNum, {
      x: bx, y: by, w: bw, h: bh,
      fontSize: 11, bold: true, fontFace: 'Arial',
      color: 'FFFFFF', align: 'center', valign: 'middle'
    });
  } else {
    // Circle style badge (default)
    const bx = 12.55, by = 7.0, bs = 0.46;
    const bgColor = 'EDE9FE';

    slide.addShape('ellipse', { x: bx, y: by, w: bs, h: bs, fill: { color: bgColor } });
    slide.addShape('ellipse', {
      x: bx, y: by, w: bs, h: bs,
      line: { color: badgeColor.replace(/^#/, ''), width: 1.2, transparency: 40 },
      fill: { transparency: 100 }
    });

    slide.addText(displayNum, {
      x: bx, y: by, w: bs, h: bs,
      fontSize: 12, bold: true, fontFace: 'Arial',
      color: badgeColor.replace(/^#/, ''),
      align: 'center', valign: 'middle'
    });
  }
}

// ══════════════════════════════════════
// colorPalette -- Color Validation ════════
// ══════════════════════════════════════

/**
 * Create a validated color palette object. Automatically strips '#' prefixes.
 *
 * @param {Object} primaryColors - Main palette colors
 * @param {Object} [extraColors] - Additional utility colors
 * @returns {Object} Cleaned color object with all # prefixes removed
 */
function colorPalette(primaryColors, extraColors) {
  const result = {};
  const stripHash = (color) => (!color) ? '000000' : String(color).replace(/^#/, '');

  const processObj = (obj) => {
    Object.keys(obj).forEach(key => { result[key] = stripHash(obj[key]); });
  };

  processObj(primaryColors || {});
  processObj(extraColors || {});
  return result;
}

// ══════════════════════════════════════
// layoutGrid -- Grid Calculator ══════════
// ══════════════════════════════════════

/**
 * Calculate grid positions for consistent layout spacing.
 *
 * @param {Object} opts - Grid configuration
 * @returns {Object} Grid helper with get(col, row) and region() methods
 */
function layoutGrid(opts) {
  opts = Object.assign({
    cols: 2, rows: 2,
    marginX: 0.5, marginY: 0.5,
    gapX: 0.3, gapY: 0.2,
    slideW: 10, slideH: 5.625
  }, opts || {});

  const availableW = opts.slideW - (2 * opts.marginX) - ((opts.cols - 1) * opts.gapX);
  const availableH = opts.slideH - (2 * opts.marginY) - ((opts.rows - 1) * opts.gapY);
  const cellW = availableW / opts.cols;
  const cellH = availableH / opts.rows;

  return {
    cellW, cellH,

    get: function(col, row) {
      return {
        x: opts.marginX + col * (cellW + opts.gapX),
        y: opts.marginY + row * (cellH + opts.gapY),
        w: cellW, h: cellH
      };
    },

    region: function(col, row, spanCols, spanRows) {
      const start = this.get(col, row);
      return {
        x: start.x, y: start.y,
        w: spanCols * cellW + (spanCols - 1) * opts.gapX,
        h: spanRows * cellH + (spanRows - 1) * opts.gapY
      };
    }
  };
}

// ══════════════════════════════════════
// validateColors -- Batch Validator ══════
// ══════════════════════════════════════

/**
 * Validate that all values in a color object are proper hex format.
 *
 * @param {Object} colorObj - Color name-value pairs
 * @returns {Object} { valid: boolean, issues: string[], cleaned: Object }
 */
function validateColors(colorObj) {
  const issues = [];
  const cleaned = {};

  Object.entries(colorObj || {}).forEach(([key, val]) => {
    const str = String(val).trim();

    if (str.startsWith('#')) {
      issues.push(`# prefix detected in "${key}"`);
      cleaned[key] = str.replace(/^#/, '');
    } else if (/^[0-9a-fA-F]{6}$/.test(str)) {
      cleaned[key] = str.toUpperCase();
    } else if (/^[0-9a-fA-F]{3}$/.test(str)) {
      cleaned[key] = str.split('').map(c => c + c).join('').toUpperCase();
    } else {
      issues.push(`Invalid hex format: "${key}" = "${str}"`);
      cleaned[key] = '000000';
    }
  });

  return { valid: issues.length === 0, issues, cleaned };
}

// ══════════════════════════════════════
// makeShadow -- Shadow Factory ══════════
// ══════════════════════════════════════

/**
 * Create a fresh shadow options object for each use.
 * Prevents the common PptxGenJS bug where reusing the same shadow
 * object reference causes corruption across multiple shapes.
 *
 * @param {Object} [overrides] - Override default shadow properties
 * @returns {Object} Fresh shadow configuration
 */
function makeShadow(overrides) {
  const defaults = {
    type: 'outer', blur: 6, offset: 2, angle: 45,
    color: '1E293B', opacity: 0.10
  };
  return Object.assign({}, defaults, overrides || {});
}

// ══════════════════════════════════════
// Exports ════════════════════════════════
// ══════════════════════════════════════

module.exports = {
  smartImage, placeholder, pageBadge,
  colorPalette, layoutGrid, validateColors, makeShadow
};
