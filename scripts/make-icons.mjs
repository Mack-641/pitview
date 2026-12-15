// Builds the app icon (SVG and a 1024px PNG for `tauri icon`) from assets/mascot.svg.
// Needs rsvg-convert (librsvg) on PATH for the PNG step.
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';

const mascot = readFileSync(new URL('../assets/mascot.svg', import.meta.url), 'utf8');
// Icon = the head alone (suite rule), so drop the document prop too.
const inner = mascot.replace(/<metadata>[\s\S]*?<\/metadata>/g, '').replace(/<g id="doc"[^>]*>[\s\S]*?<\/g>/, '').replace(/^[\s\S]*?<svg[^>]*>/, '').replace(/<\/svg>\s*$/, '');
const icon = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024">
  <rect x="24" y="24" width="976" height="976" rx="216" fill="#FBF0E0" stroke="#46607A" stroke-width="28"/>
  <svg x="92" y="92" width="840" height="840" viewBox="66 84 380 380">${inner}</svg>
</svg>
`;
writeFileSync(new URL('../assets/icon.svg', import.meta.url), icon);
mkdirSync(new URL('../public', import.meta.url), { recursive: true });
writeFileSync(new URL('../public/favicon.svg', import.meta.url), icon);
mkdirSync(new URL('../src-tauri/icons', import.meta.url), { recursive: true });
try {
  execFileSync('rsvg-convert', ['-w', '1024', '-h', '1024', '-o', 'src-tauri/icons/source.png', 'assets/icon.svg']);
  console.log('Wrote src-tauri/icons/source.png');
} catch {
  console.log('rsvg-convert not found: export assets/icon.svg to src-tauri/icons/source.png (1024x1024) yourself.');
}
