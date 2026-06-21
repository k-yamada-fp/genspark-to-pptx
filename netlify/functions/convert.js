const { parse } = require('node-html-parser');
const PptxGenJS = require('pptxgenjs');

// ---- 定数 ----
const SLIDE_W_PX = 1920;
const SLIDE_H_PX = 1080;
const PPTX_W_IN  = 13.33;
const PPTX_H_IN  = 7.5;
const SCALE_X = PPTX_W_IN / SLIDE_W_PX;
const SCALE_Y = PPTX_H_IN / SLIDE_H_PX;

// ---- ユーティリティ ----
function parseStyle(s) {
  const obj = {};
  if (!s) return obj;
  s.split(';').forEach(p => {
    const [k, ...v] = p.split(':');
    if (k && v.length) obj[k.trim()] = v.join(':').trim();
  });
  return obj;
}

function px(val) {
  return parseFloat(String(val || '0').replace('px','')) || 0;
}

function toHex(color) {
  if (!color || color === 'transparent' || color === 'none') return null;
  const c = String(color).trim();
  if (c.startsWith('#')) {
    const h = c.slice(1);
    if (h.length === 3) return h.split('').map(x => x+x).join('').toUpperCase();
    return h.slice(0,6).toUpperCase();
  }
  const m = c.match(/rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (m) return [m[1],m[2],m[3]].map(n => parseInt(n).toString(16).padStart(2,'0')).join('').toUpperCase();
  return null;
}

const inX = v => Math.round(px(v) * SCALE_X * 10000) / 10000;
const inY = v => Math.round(px(v) * SCALE_Y * 10000) / 10000;

function fontWeight(val) {
  if (!val) return 400;
  if (val === 'bold') return 700;
  if (val === 'normal') return 400;
  return parseInt(val) || 400;
}

function resolveFontFamily(ff) {
  if (!ff) return 'Noto Sans JP';
  if (/Noto Serif JP/i.test(ff)) return 'Noto Serif JP';
  if (/Noto Sans JP/i.test(ff)) return 'Noto Sans JP';
  if (/IBM Plex Mono/i.test(ff)) return 'IBM Plex Mono';
  if (/monospace/i.test(ff)) return 'Courier New';
  if (/serif/i.test(ff)) return 'Georgia';
  return 'Calibri';
}

function textAlign(val) {
  if (val === 'center') return 'center';
  if (val === 'right') return 'right';
  return 'left';
}

function parseTextRuns(node, defaultStyle) {
  const runs = [];
  const defColor  = toHex(defaultStyle['color']) || '1F2A37';
  const defBold   = fontWeight(defaultStyle['font-weight']) >= 600;
  const defSize   = Math.round(px(defaultStyle['font-size']) * SCALE_Y * 72 / 0.75 * 10) / 10;
  const defFont   = resolveFontFamily(defaultStyle['font-family']);
  const isUpper   = defaultStyle['text-transform'] === 'uppercase';

  function processNode(n) {
    if (n.nodeType === 3) {
      let text = n.rawText
        .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"').replace(/&#039;/g, "'")
        .replace(/\s+/g, ' ');
      if (!text.trim()) return;
      if (isUpper) text = text.toUpperCase();
      runs.push({ text, options: { color: defColor, bold: defBold, fontSize: defSize, fontFace: defFont } });
    } else if (n.tagName === 'BR') {
      runs.push({ text: '\n', options: {} });
    } else if (n.tagName === 'SPAN') {
      const ss = parseStyle(n.getAttribute('style') || '');
      const spanColor  = toHex(ss['color']) || defColor;
      const spanBold   = ss['font-weight'] ? fontWeight(ss['font-weight']) >= 600 : defBold;
      const spanSize   = ss['font-size'] ? Math.round(px(ss['font-size']) * SCALE_Y * 72 / 0.75 * 10) / 10 : defSize;
      const spanFont   = ss['font-family'] ? resolveFontFamily(ss['font-family']) : defFont;
      const spanItalic = ss['font-style'] === 'italic';
      n.childNodes.forEach(child => {
        if (child.nodeType === 3) {
          let text = child.rawText
            .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&')
            .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
            .replace(/&quot;/g, '"').replace(/&#039;/g, "'")
            .replace(/\s+/g, ' ');
          if (!text.trim()) return;
          if (isUpper) text = text.toUpperCase();
          runs.push({ text, options: { color: spanColor, bold: spanBold, fontSize: spanSize, fontFace: spanFont, italic: spanItalic } });
        } else {
          processNode(child);
        }
      });
    } else {
      n.childNodes.forEach(processNode);
    }
  }

  node.childNodes.forEach(processNode);
  while (runs.length && !runs[0].text.trim()) runs.shift();
  while (runs.length && !runs[runs.length-1].text.trim()) runs.pop();
  return runs;
}

function convertHtmlToPptx(htmlContent) {
  const root = parse(htmlContent);
  const container = root.querySelector('.slide-container');
  if (!container) throw new Error('.slide-container が見つかりません');

  const containerStyle = parseStyle(container.getAttribute('style') || '');
  const bgColor = toHex(containerStyle['background'] || containerStyle['background-color']) || 'F4F4F0';

  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: 'GENSPARK', width: PPTX_W_IN, height: PPTX_H_IN });
  pptx.layout = 'GENSPARK';

  const slide = pptx.addSlide();
  slide.background = { color: bgColor };

  const objects = container.querySelectorAll('[data-object="true"]');

  objects.forEach(el => {
    const type  = el.getAttribute('data-object-type');
    const style = parseStyle(el.getAttribute('style') || '');
    const x = inX(style['left']);
    const y = inY(style['top']);
    const w = inX(style['width']);
    const h = inY(style['height']);

    if (type === 'shape') {
      const fillColor = toHex(style['background'] || style['background-color']);
      const isLine    = px(style['height']) <= 2;
      if (isLine) {
        slide.addShape(pptx.ShapeType.line, {
          x, y, w, h: 0,
          line: { color: fillColor || '1F2A37', width: Math.max(1, Math.round(px(style['height']))), endArrowType: 'none' },
        });
      } else {
        slide.addShape(pptx.ShapeType.rect, {
          x, y, w, h,
          fill: fillColor ? { color: fillColor } : { type: 'none' },
          line: { type: 'none' },
        });
      }
    } else if (type === 'textbox') {
      const runs = parseTextRuns(el, style);
      if (!runs.length) return;

      const align         = textAlign(style['text-align']);
      const lineHeightRaw = parseFloat(style['line-height']) || 1.2;
      const fontSize      = Math.round(px(style['font-size']) * SCALE_Y * 72 / 0.75 * 10) / 10;
      const bold          = fontWeight(style['font-weight']) >= 600;
      const fontFace      = resolveFontFamily(style['font-family']);
      const color         = toHex(style['color']) || '1F2A37';

      const paragraphs = [];
      let cur = [];
      runs.forEach(r => {
        if (r.text === '\n') { paragraphs.push(cur); cur = []; }
        else cur.push(r);
      });
      if (cur.length) paragraphs.push(cur);

      const paraOptions = { align, lineSpacingMultiple: lineHeightRaw };
      const textOptions = { x, y, w, h, fontSize, bold, color, fontFace, wrap: true, valign: 'top', margin: 0, paraSpaceAfter: 0, paraSpaceBefore: 0 };

      if (paragraphs.length === 1 && paragraphs[0].length === 1) {
        slide.addText(paragraphs[0][0].text, { ...textOptions, ...paraOptions });
      } else {
        const pptxRuns = [];
        paragraphs.forEach((para, pi) => {
          para.forEach(r => {
            pptxRuns.push({
              text: r.text,
              options: {
                ...paraOptions,
                fontSize:  r.options.fontSize  || fontSize,
                bold:      r.options.bold      !== undefined ? r.options.bold : bold,
                color:     r.options.color     || color,
                fontFace:  r.options.fontFace  || fontFace,
                italic:    r.options.italic    || false,
                breakLine: false,
              }
            });
          });
          if (pi < paragraphs.length - 1) {
            pptxRuns.push({ text: '', options: { ...paraOptions, breakLine: true } });
          }
        });
        slide.addText(pptxRuns, textOptions);
      }
    }
  });

  return pptx.write({ outputType: 'nodebuffer' });
}

// ---- Netlify Function ハンドラー ----
exports.handler = async (event) => {
  // CORS preflight
  if (event.httpMethod === 'OPTIONS') {
    return {
      statusCode: 204,
      headers: {
        'Access-Control-Allow-Origin': '*',
        'Access-Control-Allow-Methods': 'POST, OPTIONS',
        'Access-Control-Allow-Headers': 'Content-Type',
      },
      body: '',
    };
  }

  if (event.httpMethod !== 'POST') {
    return { statusCode: 405, body: 'Method Not Allowed' };
  }

  try {
    const body = JSON.parse(event.body || '{}');
    const { html, filename } = body;

    if (!html) {
      return { statusCode: 400, body: JSON.stringify({ error: 'html が必要です' }) };
    }

    const pptxBuffer = await convertHtmlToPptx(html);
    const base64     = Buffer.from(pptxBuffer).toString('base64');
    const outName    = (filename || 'slide').replace(/\.html?$/i, '') + '.pptx';

    return {
      statusCode: 200,
      headers: {
        'Access-Control-Allow-Origin': '*',
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ pptx: base64, filename: outName }),
    };
  } catch (err) {
    console.error(err);
    return {
      statusCode: 500,
      headers: { 'Access-Control-Allow-Origin': '*', 'Content-Type': 'application/json' },
      body: JSON.stringify({ error: err.message }),
    };
  }
};
