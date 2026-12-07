'use strict';
/* The Tutorial (src/tutorial.html) is a demo that wears the tool's look: its first style block is
   a copy of the one in src/index.html. Run this after changing the styles there:
     node tests/sync-tutorial.js
   The browser checks fail while the two differ. */
const fs = require('fs');
const path = require('path');
const src = path.join(__dirname, '..', 'src');
const tool = fs.readFileSync(path.join(src, 'index.html'), 'utf8');
const css = tool.slice(tool.indexOf('<style>') + 7, tool.indexOf('</style>'));
const file = path.join(src, 'tutorial.html');
const page = fs.readFileSync(file, 'utf8');
const open = '<style id="toolStyles">';
const from = page.indexOf(open) + open.length, to = page.indexOf('</style>', from);
if (from < open.length || to < 0) { console.error('tutorial.html has no toolStyles block'); process.exit(1); }
if (page.slice(from, to) === css) { console.log('The tutorial already has the tool\'s styles.'); process.exit(0); }
fs.writeFileSync(file, page.slice(0, from) + css + page.slice(to));
console.log('Copied the tool\'s styles into src/tutorial.html.');
