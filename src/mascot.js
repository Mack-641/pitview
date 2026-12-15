// The LiteOffice mascot: an original drawing of a blue-grey pitbull in reading glasses,
// holding up a document. Drawn to the suite rules in the notes app's SUITE.md.
import rawSvg from '../assets/mascot.svg?raw';

// Drop any <metadata> block (file tools may add provenance data) before inlining.
const mascotSvg = rawSvg.replace(/<metadata>[\s\S]*?<\/metadata>/g, '').replace(/\s+xmlns:c2pa="[^"]*"/, '');

let uid = 0;
// Each copy gets its own gradient ids so several mascots can share a page.
function withUniqueIds(svg) {
  const n = ++uid;
  return svg.replace(/id="(\w+)"/g, `id="$1-${n}"`).replace(/url\(#(\w+)\)/g, `url(#$1-${n})`);
}

export function mascot() {
  return withUniqueIds(mascotSvg);
}

// Head only, for small places such as the title bar.
export function mascotHead() {
  const head = mascotSvg.replace(/<g id="doc"[^>]*>[\s\S]*?<\/g>/, ''); // the document prop
  return withUniqueIds(head.replace('viewBox="0 0 512 512"', 'viewBox="66 84 380 380"'));
}

export function mountMascots(root = document) {
  root.querySelectorAll('[data-mascot]').forEach((el) => { el.innerHTML = mascot(); });
  root.querySelectorAll('[data-mascot-head]').forEach((el) => { el.innerHTML = mascotHead(); });
}
