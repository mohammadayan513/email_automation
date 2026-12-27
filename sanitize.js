/* Allow-list HTML cleaner for the pasted signature. Needs a DOMParser (browser, or jsdom in tests). */
const Sanitize = (() => {
  const OK = new Set(['B', 'STRONG', 'I', 'EM', 'U', 'BR', 'P', 'DIV', 'SPAN', 'A', 'FONT', 'UL', 'OL', 'LI', 'SUB', 'SUP']);
  const DROP = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'NOSCRIPT', 'TEMPLATE', 'SVG', 'MATH']);
  const SP = new Set(['color', 'font-weight', 'font-style', 'font-size', 'font-family', 'text-decoration', 'text-align', 'line-height']);
  function clean(html, Parser) {
    const doc = new (Parser || DOMParser)().parseFromString('<body>' + String(html || '') + '</body>', 'text/html'), out = doc.createElement('div');
    (function walk(src, dst) {
      for (const n of [...src.childNodes]) {
        if (n.nodeType === 3) { dst.appendChild(doc.createTextNode(n.nodeValue)); continue; }
        if (n.nodeType !== 1) continue;
        const t = n.tagName.toUpperCase();
        if (!OK.has(t)) { if (!DROP.has(t)) walk(n, dst); continue; }
        const e = doc.createElement(t);
        if (t === 'A') { const h = n.getAttribute('href') || ''; if (/^(https?:|mailto:)/i.test(h)) { e.setAttribute('href', h); e.setAttribute('target', '_blank'); } }
        if (t === 'FONT') for (const a of ['color', 'size', 'face']) { const v = n.getAttribute(a); if (v && /^[\w#, -]{1,40}$/.test(v)) e.setAttribute(a, v); }
        const st = (n.getAttribute('style') || '').split(';').map(x => x.trim()).filter(Boolean).map(d => { const i = d.indexOf(':'); return [d.slice(0, i).trim().toLowerCase(), d.slice(i + 1).trim()]; })
          .filter(([k, v]) => SP.has(k) && !/url\(|expression|javascript|[<>]/i.test(v));
        if (st.length) e.setAttribute('style', st.map(([k, v]) => k + ':' + v).join(';'));
        walk(n, e); dst.appendChild(e);
      }
    })(doc.body, out);
    return out.innerHTML;
  }
  return { clean, version: '11' };
})();
if (typeof module !== 'undefined') module.exports = Sanitize;
