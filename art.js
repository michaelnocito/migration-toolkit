/* art.js — cover and thumbnail for the toolkit products.

   Reuses the headless-Chrome helper from the guide-book builder so the store
   artwork sits on the same shelf as the ten books rather than looking like a
   different seller.

     node art.js
*/
const fs = require('fs');
const path = require('path');
const { openChrome } = require('C:/Users/Mike/Projects/analyst-prep-kit/tools/build-guidebook.js');

const OUT = path.join(__dirname, 'dist');

const ITEMS = [
  { id: 'gate-sheet', title: 'Migration Gate Sign-off Sheet',
    counts: '8 gates \u00b7 1 sheet \u00b7 Excel and Smartsheet' },
  { id: 'toolkit', title: 'The Data Migration Toolkit',
    counts: '10 working sheets \u00b7 blank and worked example' },
];

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function art(item, square) {
  const w = square ? 1000 : 1600;
  const h = square ? 1000 : 900;
  return '<!doctype html><html><head><meta charset="utf-8"><style>' +
    'html,body{margin:0;padding:0}' +
    `body{width:${w}px;height:${h}px;background:#fbfbfc;` +
    'font-family:"Segoe UI",Helvetica,Arial,sans-serif;color:#1c1c1e;' +
    `display:flex;flex-direction:column;justify-content:center;padding:0 ${square ? 80 : 110}px;` +
    'box-sizing:border-box;position:relative;overflow:hidden}' +
    '.band{position:absolute;left:0;right:0;bottom:0;height:26px;background:#3b6ef0}' +
    '.kicker{font-size:26px;letter-spacing:.22em;text-transform:uppercase;color:#3b6ef0;' +
    'margin:0 0 46px;font-weight:600}' +
    `h1{font-size:${square ? 70 : 88}px;line-height:1.06;margin:0;font-weight:700;letter-spacing:-.02em}` +
    '.rule{width:130px;height:9px;background:#3b6ef0;margin:52px 0}' +
    '.counts{font-size:32px;color:#55555c;margin:0}' +
    `.by{position:absolute;left:${square ? 80 : 110}px;bottom:92px;font-size:26px;color:#85858c}` +
    '</style></head><body>' +
    '<p class="kicker">The Analyst Prep Kit</p>' +
    '<h1>' + esc(item.title) + '</h1>' +
    '<div class="rule"></div>' +
    '<p class="counts">' + esc(item.counts) + '</p>' +
    '<p class="by">Michael Nocito</p>' +
    '<div class="band"></div>' +
    '</body></html>';
}

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  const chrome = await openChrome();
  try {
    for (const item of ITEMS) {
      fs.writeFileSync(path.join(OUT, 'cover-' + item.id + '.png'),
        await chrome.png(art(item, false), 1600, 900));
      fs.writeFileSync(path.join(OUT, 'thumb-' + item.id + '.png'),
        await chrome.png(art(item, true), 1000, 1000));
      console.log('cover-' + item.id + '.png  and  thumb-' + item.id + '.png');
    }
  } finally {
    chrome.close();
  }
})();
