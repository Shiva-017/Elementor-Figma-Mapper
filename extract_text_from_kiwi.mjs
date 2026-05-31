// Extract a SLIM, matching-friendly view of a Figma file from the decoded
// scenegraph: titles (largest text), page names, descriptive sub-paragraphs,
// and named (non-generic) frames. Drops navigation labels, page numbers,
// and per-glyph noise that's irrelevant to topic matching.
//
// Usage: node extract_text_from_kiwi.mjs <frames_decoded.json>

import { readFileSync } from 'fs';

const path = process.argv[2];
if (!path) { console.error('Usage: node extract_text_from_kiwi.mjs <frames_decoded.json>'); process.exit(1); }

const frames = JSON.parse(readFileSync(path, 'utf-8'));
if (!Array.isArray(frames)) { console.error('Expected top-level array'); process.exit(1); }

// Collect text nodes with their fontSize so we can rank
const textNodes = []; // { text, fontSize, name }
const frameNames = new Set();
const pageNames = new Set();
const typeCount = {};

const GENERIC_FRAME_RE = /^(Group|Frame|Rectangle|Ellipse|Line|Vector|Component|Instance|Slice|Image)\s*\d*$/i;

for (const f of frames) {
  const d = f?.decoded;
  if (!d || !d.nodeChanges) continue;
  for (const n of d.nodeChanges) {
    typeCount[n.type] = (typeCount[n.type] || 0) + 1;

    if (n.type === 'TEXT') {
      const txt = (n.textData?.characters ?? n.characters ?? '').toString();
      const cleaned = txt.replace(/\s+/g, ' ').trim();
      if (cleaned.length >= 3 && cleaned.length <= 800) {
        textNodes.push({
          text: cleaned,
          fontSize: typeof n.fontSize === 'number' ? n.fontSize : 0,
          name: n.name || '',
        });
      }
    } else if (n.type === 'CANVAS' && typeof n.name === 'string' && n.name.trim()) {
      pageNames.add(n.name.trim());
    } else if (['FRAME','COMPONENT','SECTION','SYMBOL'].includes(n.type) && typeof n.name === 'string') {
      const nm = n.name.trim();
      // Skip generic auto-named layers
      if (nm.length > 0 && nm.length < 120 && !GENERIC_FRAME_RE.test(nm)) {
        frameNames.add(nm);
      }
    }
  }
}

// De-duplicate by text, keeping the max fontSize seen for each unique string
const byText = new Map();
for (const t of textNodes) {
  const key = t.text.toLowerCase();
  const prev = byText.get(key);
  if (!prev || t.fontSize > prev.fontSize) byText.set(key, t);
}
const ranked = [...byText.values()].sort((a, b) => b.fontSize - a.fontSize);

// Drop very common nav/UI labels that add noise across every file
const NAV_DROP = new Set(['home','about','parents','next','prev','back','go back','menu','main menu','close','skip to content']);
const filtered = ranked.filter(t => {
  const lc = t.text.toLowerCase().trim();
  if (NAV_DROP.has(lc)) return false;
  if (/^\d{1,3}$/.test(lc)) return false;            // raw page numbers "1","2","12"
  if (/^p[1-9]\d?$/i.test(lc)) return false;          // "p1","p2"
  if (/^[a-z]$/i.test(lc)) return false;              // single letters
  return true;
});

// Keep up to 30 most-prominent texts. Always include any with fontSize >= 28
// (large titles) PLUS the highest-ranked remaining items up to the limit.
const TITLE_FONT_THRESHOLD = 28;
const TARGET_COUNT = 30;
const titles = filtered.filter(t => t.fontSize >= TITLE_FONT_THRESHOLD);
const rest = filtered.filter(t => t.fontSize < TITLE_FONT_THRESHOLD);
const picked = [...titles, ...rest.slice(0, Math.max(0, TARGET_COUNT - titles.length))];
const finalTexts = picked.slice(0, TARGET_COUNT).map(t => t.text);

const finalFrames = [...frameNames].slice(0, 25);
const finalPages = [...pageNames];

const out = {
  node_changes_total: Object.values(typeCount).reduce((a, b) => a + b, 0),
  text_nodes_found: textNodes.length,
  unique_texts: finalTexts.length,
  unique_frames: finalFrames.length,
  unique_pages: finalPages.length,
  texts: finalTexts,
  frames: finalFrames,
  pages: finalPages,
};
process.stdout.write(JSON.stringify(out, null, 2));
