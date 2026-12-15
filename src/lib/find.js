// Find in rendered text. Matches may span several text nodes (Word splits words into runs),
// so the search runs over the joined text and then marks each piece.
export class DomFinder {
  constructor(root) {
    this.root = root;
    this.groups = []; // one array of <mark> elements per match
    this.capped = false; // true when the search stopped at 5,000 matches
    this.index = -1;
  }

  clear() {
    const parents = new Set();
    this.root.querySelectorAll('mark.find-hit').forEach((m) => {
      parents.add(m.parentNode);
      m.replaceWith(document.createTextNode(m.textContent));
    });
    parents.forEach((p) => p.normalize());
    this.groups = [];
    this.index = -1;
  }

  search(query) {
    this.clear();
    if (!query) return 0;
    const nodes = [];
    const walker = document.createTreeWalker(this.root, NodeFilter.SHOW_TEXT, {
      acceptNode: (n) => (n.nodeValue && !n.parentElement?.closest('style,script,svg') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT),
    });
    let full = '';
    while (walker.nextNode()) {
      nodes.push({ node: walker.currentNode, start: full.length });
      full += walker.currentNode.nodeValue;
    }
    const fold = (s) => s.toLocaleLowerCase();
    const hay = fold(full).length === full.length ? fold(full) : full;
    const needle = fold(query).length === query.length ? fold(query) : query;

    const matches = [];
    for (let i = hay.indexOf(needle); i >= 0 && matches.length < 5000; i = hay.indexOf(needle, i + needle.length)) {
      matches.push([i, i + needle.length]);
    }
    this.capped = matches.length >= 5000;
    if (!matches.length) return 0;

    // Work out which slice of each text node belongs to which match.
    const pieces = new Map();
    let n = 0;
    matches.forEach(([s, e], mi) => {
      while (n < nodes.length && nodes[n].start + nodes[n].node.nodeValue.length <= s) n++;
      for (let k = n; k < nodes.length && nodes[k].start < e; k++) {
        const { node, start } = nodes[k];
        const a = Math.max(s, start) - start;
        const b = Math.min(e, start + node.nodeValue.length) - start;
        if (b > a) {
          if (!pieces.has(node)) pieces.set(node, []);
          pieces.get(node).push([a, b, mi]);
        }
      }
    });

    this.groups = matches.map(() => []);
    pieces.forEach((list, node) => {
      const text = node.nodeValue;
      const frag = document.createDocumentFragment();
      let last = 0;
      for (const [a, b, mi] of list) {
        if (a > last) frag.append(text.slice(last, a));
        const mark = document.createElement('mark');
        mark.className = 'find-hit';
        mark.textContent = text.slice(a, b);
        this.groups[mi].push(mark);
        frag.append(mark);
        last = b;
      }
      if (last < text.length) frag.append(text.slice(last));
      node.replaceWith(frag);
    });
    return this.groups.length;
  }

  step(dir = 1) {
    if (!this.groups.length) return -1;
    this.groups[this.index]?.forEach((m) => m.classList.remove('active'));
    this.index = (this.index + dir + this.groups.length) % this.groups.length;
    const group = this.groups[this.index];
    group.forEach((m) => m.classList.add('active'));
    group[0].scrollIntoView({ block: 'center', inline: 'nearest' });
    return this.index;
  }
}
