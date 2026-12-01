"""Measure a deck in headless Chrome for the native PPTX build (used by build_pptx.py and check_pptx.py).

Chrome lays every slide out; the script below walks the DOM and writes, per slide, a display list
in paint order: boxes (fill, borders, radius, clip polygon) with the text they hold (paragraphs,
runs, line height, line count), tables (cells, fills, borders, padding), images and diagrams (the
<svg> box plus the dg-spec JSON that dg.py put inside it). build_pptx.py turns that list into
PowerPoint shapes, so no CSS pattern is re-implemented in Python.

    python pptx_measure.py "<deck>.html" [out.json]      # dump the list (debugging)

The deck is not modified: a copy with <base href> pointing at the deck folder is written to a temp
folder and opened as ?preview=1. Old decks with their own studio.js work, because the script
travels with this file.
"""
import html
import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from chrome import HEADLESS  # noqa: E402

PROBE = r"""
<script>
(function () {
  var NOTE = '.notes, aside.notes, script, style, template';
  var K = 1, OX = 0, OY = 0;
  function px(v) { var n = parseFloat(v); return isNaN(n) ? 0 : n; }
  function r2(v) { return Math.round(v * 100) / 100; }
  function rc(r) { return {x: r2((r.left - OX) / K), y: r2((r.top - OY) / K), w: r2(r.width / K), h: r2(r.height / K)}; }
  function color(c) {
    if (!c) return null;
    var m = c.match(/rgba?\(([^)]+)\)/), p, a;
    if (m) { p = m[1].split(/[ ,\/]+/).map(parseFloat); a = p.length > 3 ? p[3] : 1; }
    else {
      m = c.match(/color\(srgb ([^)]+)\)/); if (!m) return null;
      p = m[1].split(/[ \/]+/).map(parseFloat); a = p.length > 3 ? p[3] : 1;
      p = [p[0] * 255, p[1] * 255, p[2] * 255];
    }
    if (!(a > 0)) return null;
    return {c: '#' + p.slice(0, 3).map(function (v) { return ('0' + Math.round(v).toString(16)).slice(-2); }).join('').toUpperCase(), a: r2(a)};
  }
  function coord(s, dim) {
    s = s.trim();
    if (/^calc\(/.test(s)) s = s.slice(5, -1);
    s = s.replace(/(-?[\d.]+)%/g, function (_, n) { return '(' + (parseFloat(n) / 100 * dim) + ')'; }).replace(/(-?[\d.]+)px/g, '($1)');
    if (!/^[\d\s+\-*/().e]+$/.test(s)) return NaN;
    try { return Function('return (' + s + ')')(); } catch (e) { return NaN; }
  }
  function poly(str, w, h) {
    var m = str.match(/^polygon\((.*)\)$/); if (!m) return null;
    var pts = [], bad = false;
    m[1].split(/,(?![^(]*\))/).forEach(function (pair) {
      var t = pair.trim().replace(/^(nonzero|evenodd)\s*/, '').match(/calc\([^)]*\)|[^\s]+/g);
      if (!t || t.length !== 2) { bad = true; return; }
      var x = coord(t[0], w), y = coord(t[1], h);
      if (isNaN(x) || isNaN(y)) bad = true;
      pts.push([r2(x), r2(y)]);
    });
    return bad || pts.length < 3 ? null : pts;
  }
  function radius(v, r) {
    var a = String(v).split(' ')[0];
    return /%$/.test(a) ? parseFloat(a) / 100 * Math.min(r.w, r.h) : px(a);
  }
  function deco(cs, r) {
    var bg = color(cs.backgroundColor);
    var sides = ['Top', 'Right', 'Bottom', 'Left'].map(function (s) {
      var w = px(cs['border' + s + 'Width']), st = cs['border' + s + 'Style'], c = color(cs['border' + s + 'Color']);
      return (w > 0 && st !== 'none' && st !== 'hidden' && c) ? {w: w, c: c.c, a: c.a, s: st} : null;
    });
    var bgi = cs.backgroundImage && cs.backgroundImage !== 'none' && /url\(/.test(cs.backgroundImage)
      ? {img: cs.backgroundImage, size: cs.backgroundSize, pos: cs.backgroundPosition} : null;
    var clip = cs.clipPath && /^polygon/.test(cs.clipPath) ? poly(cs.clipPath, r.w, r.h) : null;
    if (!bg && !sides.some(Boolean) && !bgi) return null;
    return {bg: bg, sides: sides, clip: clip, bgi: bgi,
            rad: Math.max(radius(cs.borderTopLeftRadius, r), radius(cs.borderTopRightRadius, r),
                          radius(cs.borderBottomLeftRadius, r), radius(cs.borderBottomRightRadius, r))};
  }
  function cbox(el, cs) {      /* content box, in slide px */
    var r = rc(el.getBoundingClientRect());
    var l = px(cs.borderLeftWidth) + px(cs.paddingLeft), t = px(cs.borderTopWidth) + px(cs.paddingTop);
    var rr = px(cs.borderRightWidth) + px(cs.paddingRight), b = px(cs.borderBottomWidth) + px(cs.paddingBottom);
    return {x: r2(r.x + l), y: r2(r.y + t), w: r2(r.w - l - rr), h: r2(r.h - t - b)};
  }
  function skipEl(el) { return el.matches(NOTE) || el.closest('.notes, aside.notes'); }
  function phint(el) { var p = el.parentElement; return p && typeof p.className === 'string' ? p.tagName.toLowerCase() + '.' + p.className.trim().split(/\s+/).join('.') : ''; }
  function hint(el) {
    var c = (typeof el.className === 'string' && el.className.trim()) ? '.' + el.className.trim().split(/\s+/).join('.') : '';
    return el.tagName.toLowerCase() + c;
  }

  /* ---- inline content of one element: text segments, block children, absolutely placed children ---- */
  function analyse(el) {
    var order = [], abs = [], seg = null;
    var dsp = getComputedStyle(el).display, flex = /flex|grid/.test(dsp);
    function inl(item) { if (!seg) { seg = {items: [], hasText: false, atomics: []}; order.push({seg: seg}); } seg.items.push(item); }
    function visit(node, sEl) {
      for (var i = 0; i < node.childNodes.length; i++) {
        var n = node.childNodes[i];
        if (n.nodeType === 3) {
          if (!n.textContent.length) continue;
          if (flex && node === el && !n.textContent.trim()) continue;
          inl({text: n, el: sEl}); if (n.textContent.trim()) seg.hasText = true; continue;
        }
        if (n.nodeType !== 1 || skipEl(n)) continue;
        var tag = n.tagName.toLowerCase(), cs = getComputedStyle(n);
        if (cs.display === 'none') continue;
        if (tag === 'br') { inl({br: true}); continue; }
        if (cs.position === 'absolute' || cs.position === 'fixed') { abs.push(n); continue; }
        var media = tag === 'svg' || tag === 'img' || tag === 'table';
        if (cs.display === 'inline' && !media) {
          var padded = px(cs.paddingLeft) >= 4 && color(cs.backgroundColor);   /* chip inside a sentence */
          if (padded) inl({pad: n});
          visit(n, n);
          if (padded) inl({pad: n});
          continue;
        }
        if (/^inline-/.test(cs.display) && !media) { inl({atomic: n}); seg.atomics.push(n); continue; }
        seg = null; order.push({block: n});
      }
    }
    visit(el, el);
    order = order.filter(function (o) { return o.block || o.seg.hasText || o.seg.atomics.length; });
    return {order: order, abs: abs, flex: flex};
  }
  var CV = document.createElement('canvas').getContext('2d');
  function baseOf(cs, lh) {      /* baseline below the top of the line box, as Chrome sets it */
    try {
      CV.font = cs.fontStyle + ' ' + cs.fontWeight + ' ' + cs.fontSize + ' ' + cs.fontFamily;
      var m = CV.measureText('Hg'), a = m.fontBoundingBoxAscent, d = m.fontBoundingBoxDescent;
      return a > 0 ? r2((lh - (a + d)) / 2 + a) : null;
    } catch (e) { return null; }
  }
  function fam(cs) { return cs.fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, ''); }
  function runStyle(el, base) {
    var cs = getComputedStyle(el), c = color(cs.color) || {c: '#000000', a: 1};
    var o = {f: fam(cs), sz: r2(px(cs.fontSize)), w: parseInt(cs.fontWeight, 10) || 400, c: c.c};
    if (c.a < 1) o.a = c.a;
    if (cs.fontStyle === 'italic') o.i = 1;
    if (px(cs.letterSpacing)) o.ls = r2(px(cs.letterSpacing));
    if (/underline/.test(cs.textDecorationLine || '')) o.u = 1;
    if (el !== base) {
      var e = el, bg = null;
      while (e && e !== base && !bg) { bg = color(getComputedStyle(e).backgroundColor); e = e.parentElement; }
      if (bg) o.hl = bg.c;
    }
    return o;
  }
  function lineRects(nodes) {       /* [{top,bottom,left,right,h}] one per rendered line */
    var rects = [];
    nodes.forEach(function (n) {
      var rg = document.createRange();
      if (n.nodeType === 3) rg.selectNodeContents(n); else rg.selectNode(n);
      var list = rg.getClientRects();
      for (var i = 0; i < list.length; i++) if (list[i].width > 0.4 && list[i].height > 0.4) rects.push(rc(list[i]));
    });
    rects.sort(function (a, b) { return (a.y + a.h / 2) - (b.y + b.h / 2); });
    var lines = [];
    rects.forEach(function (r) {
      var L = lines[lines.length - 1], mid = r.y + r.h / 2;
      if (L && mid < L.bottom - 0.2 * (L.bottom - L.top) && mid > L.top - 0.5 * r.h) {
        if (r.h > L.h) { L.h = r.h; L.top = r.y; L.bottom = r.y + r.h; }
        L.left = Math.min(L.left, r.x); L.right = Math.max(L.right, r.x + r.w);
      } else lines.push({top: r.y, bottom: r.y + r.h, left: r.x, right: r.x + r.w, h: r.h});
    });
    return lines;
  }
  function lineStarts(nodes) {     /* the first characters of every wrapped line (not the first line) */
    var chars = [], out = [];
    nodes.forEach(function (n) {
      if (n.nodeType !== 3) return;
      var t = n.textContent, rg = document.createRange();
      for (var k = 0; k < t.length; k++) {
        if (/\s/.test(t.charAt(k))) continue;
        rg.setStart(n, k); rg.setEnd(n, k + 1);
        var rs = rg.getClientRects(), r = rs.length ? rs[0] : null;
        chars.push({c: t.charAt(k), m: r && r.width > 0.3 ? r.top + r.height / 2 : null, h: r ? r.height : 0});
      }
    });
    var prev = null;
    for (var i = 0; i < chars.length; i++) {
      var ch = chars[i]; if (ch.m === null) continue;
      if (prev !== null && ch.m > prev + ch.h * 0.6) out.push(chars.slice(i, i + 10).map(function (x) { return x.c; }).join(''));
      prev = ch.m;
    }
    return out;
  }
  function dot(el) {            /* a round ::before marker (status dot) -> colour */
    var ps = getComputedStyle(el, '::before');
    if (!ps.content || ps.content === 'none' || ps.content === 'normal') return null;
    var bg = color(ps.backgroundColor);
    return bg && px(ps.width) > 0 && px(ps.width) <= 40 ? {c: bg.c, w: px(ps.width)} : null;
  }
  function para(seg, base) {    /* one paragraph from a text segment of element base */
    var cs = getComputedStyle(base), runs = [], nodes = [], pre = /pre/.test(cs.whiteSpace), sp = true;
    function add(text, st) {
      if (!pre) {
        text = text.replace(/[ \t\r\n\f]+/g, ' ');
        if (sp && text.charAt(0) === ' ') text = text.slice(1);
        if (!text) return;
        sp = text.charAt(text.length - 1) === ' ';
      }
      if (cs.textTransform === 'uppercase' || getComputedStyle(st._el).textTransform === 'uppercase') text = text.toUpperCase();
      var o = {}; for (var k in st) if (k !== '_el') o[k] = st[k];
      if (st._nb) text = text.replace(/ /g, '\u00a0');
      o.s = text; runs.push(o);
    }
    function styleOf(el) { var s = runStyle(el, base); s._el = el; if (getComputedStyle(el).whiteSpace === 'nowrap' && el !== base) s._nb = 1; return s; }
    function padRun(el) {        /* the side padding of a chip set inside a sentence: one highlighted space */
      var ps = styleOf(el); if (!ps.hl) { var bgc = color(getComputedStyle(el).backgroundColor); if (bgc) ps.hl = bgc.c; }
      if (ps.hl) { runs.push({s: ' ', f: ps.f, sz: ps.sz, w: ps.w, c: ps.c, hl: ps.hl}); sp = true; }
    }
    function atom(a) {
      var d = dot(a), st = styleOf(a), acs = getComputedStyle(a);
      var chip = px(acs.paddingLeft) >= 4 && color(acs.backgroundColor);
      if (chip) padRun(a);
      if (d) { var ds = {}; for (var k in st) ds[k] = st[k]; ds.c = d.c; ds.dot = d.w; delete ds.hl; delete ds._nb; add('\u25cf', ds); sp = false; add(' ', st); sp = true; }
      (function rec(node, sEl) {
        for (var i = 0; i < node.childNodes.length; i++) {
          var n = node.childNodes[i];
          if (n.nodeType === 3) { add(n.textContent, styleOf(sEl)); nodes.push(n); }
          else if (n.nodeType === 1 && !skipEl(n) && getComputedStyle(n).display !== 'none') rec(n, n);
        }
      })(a, a);
      if (chip) padRun(a);
    }
    seg.items.forEach(function (it) {
      if (it.br) { runs.push({br: 1}); sp = true; }
      else if (it.atomic) atom(it.atomic);
      else if (it.pad) padRun(it.pad);
      else { add(it.text.textContent, styleOf(it.el)); nodes.push(it.text); }
    });
    while (runs.length && !runs[runs.length - 1].br && !pre) {
      var last = runs[runs.length - 1]; last.s = last.s.replace(/ +$/, '');
      if (last.s) break; runs.pop();
    }
    var lines = lineRects(nodes.filter(function (n) { return n.textContent.trim(); }));
    if (!lines.length || !runs.length) return null;
    var lh = cs.lineHeight === 'normal' ? lines[0].h : px(cs.lineHeight);
    var first = lines[0], last2 = lines[lines.length - 1], cb = cbox(base, cs);
    var p = {runs: runs, lines: lines.length, lh: r2(lh),
             top: r2(first.top - (lh - first.h) / 2), bottom: r2(last2.bottom + (lh - last2.h) / 2),
             inkL: r2(Math.min.apply(null, lines.map(function (l) { return l.left; }))),
             inkR: r2(Math.max.apply(null, lines.map(function (l) { return l.right; }))),
             l: cb.x, r: r2(cb.x + cb.w), fs: r2(px(cs.fontSize)), base: baseOf(cs, lh),
             algn: {center: 'ctr', right: 'r', end: 'r', '-webkit-center': 'ctr', '-webkit-right': 'r'}[cs.textAlign] || 'l'};
    if (cs.whiteSpace === 'nowrap') p.nowrap = 1;
    if (lines.length > 1) p.starts = lineStarts(nodes);
    if (cs.display === 'list-item' && cs.listStyleType !== 'none') {
      var mk = color(getComputedStyle(base, '::marker').color);
      var num = /decimal|alpha|roman/.test(cs.listStyleType);
      p.bullet = {c: mk ? mk.c : null, num: num ? 1 + [].filter.call(base.parentElement.children, function (x) { return x.tagName === 'LI'; }).indexOf(base) : 0};
    }
    return p;
  }
  function allParas(el) {        /* every paragraph under el, in order (table cells) */
    var out = [], a = analyse(el);
    a.order.forEach(function (o) {
      if (o.seg) { var p = para(o.seg, el); if (p) out.push(p); }
      else if (!/^(svg|img|table)$/i.test(o.block.tagName)) out = out.concat(allParas(o.block));
    });
    return out;
  }
  function pseudo(el, which, ops) {
    var ps = getComputedStyle(el, which), content = ps.content;
    if (!content || content === 'none' || content === 'normal' || ps.display === 'none') return;
    var cs = getComputedStyle(el), er = rc(el.getBoundingClientRect());
    var bb = ps.boxSizing === 'border-box';
    var extraW = bb ? 0 : px(ps.paddingLeft) + px(ps.paddingRight) + px(ps.borderLeftWidth) + px(ps.borderRightWidth);
    var extraH = bb ? 0 : px(ps.paddingTop) + px(ps.paddingBottom) + px(ps.borderTopWidth) + px(ps.borderBottomWidth);
    var w = px(ps.width) + extraW, h = px(ps.height) + extraH, x, y;
    if (ps.position === 'absolute' || ps.position === 'fixed') {
      var cbEl = el; while (cbEl && getComputedStyle(cbEl).position === 'static') cbEl = cbEl.parentElement;
      if (!cbEl) return;
      var cr = rc(cbEl.getBoundingClientRect()), ccs = getComputedStyle(cbEl);
      if (ps.left === 'auto' || ps.top === 'auto') return;
      x = cr.x + px(ccs.borderLeftWidth) + px(ps.left) + px(ps.marginLeft);
      y = cr.y + px(ccs.borderTopWidth) + px(ps.top) + px(ps.marginTop);
      var m = (ps.transform || '').match(/matrix\(([^)]+)\)/);
      if (m) { var t = m[1].split(',').map(parseFloat); x += t[4]; y += t[5]; }
    } else if (/flex/.test(cs.display)) {
      var cb = cbox(el, cs), row = !/column/.test(cs.flexDirection);
      if (!row) return;
      x = which === '::before' ? cb.x + px(ps.marginLeft) : cb.x + cb.w - w - px(ps.marginRight);
      y = /center/.test(cs.alignItems) ? cb.y + (cb.h - h) / 2 : cb.y;
    } else return;
    if (w <= 0 && h <= 0) return;
    var r = {x: r2(x), y: r2(y), w: r2(w), h: r2(h)};
    var d = deco(ps, r), text = null;
    var str = content.match(/^"(.*)"$/), cnt = /counter\(/.test(content);
    var label = cnt ? String(1 + [].filter.call(el.parentElement.children, function (s) { return s.tagName === el.tagName; }).indexOf(el))
      : (str ? str[1] : '');
    if (label) {
      var c = color(ps.color) || {c: '#000000'};
      text = {paras: [{runs: [{s: label, f: fam(ps), sz: r2(px(ps.fontSize)), w: parseInt(ps.fontWeight, 10) || 400, c: c.c}],
                       lines: 1, lh: r2(Math.min(h || px(ps.fontSize) * 1.3, px(ps.fontSize) * 1.3)), algn: 'ctr', center: 1}], cb: r, mid: 1};
    }
    if (!d && !text) return;
    ops.push({t: 'box', r: r, deco: d, text: text, hint: hint(el) + which, ph: phint(el), pseudo: 1});
  }
  function plainPara(c, title) {   /* c is an undecorated block holding one run of text -> its paragraph */
    if (c === title || /^(svg|img|table|hr)$/i.test(c.tagName)) return null;
    var cs = getComputedStyle(c);
    if (cs.position === 'absolute' || deco(cs, rc(c.getBoundingClientRect()))) return null;
    var b = getComputedStyle(c, '::before').content, a = getComputedStyle(c, '::after').content;
    if ((b && b !== 'none' && b !== 'normal') || (a && a !== 'none' && a !== 'normal')) return null;
    var an = analyse(c);
    if (an.abs.length || an.order.length !== 1 || !an.order[0].seg || !an.order[0].seg.hasText) return null;
    if (an.flex) return null;
    return para(an.order[0].seg, c);
  }
  function stack(el, an, title) {  /* all children are plain text blocks (or plain lists) stacked vertically */
    if (an.abs.length || !an.order.length) return null;
    var paras = [];
    for (var i = 0; i < an.order.length; i++) {
      var o = an.order[i]; if (!o.block) return null;
      var c = o.block, p = plainPara(c, title);
      if (p) { paras.push(p); continue; }
      if (!/^(ul|ol)$/i.test(c.tagName) || deco(getComputedStyle(c), rc(c.getBoundingClientRect()))) return null;
      var lis = analyse(c); if (lis.abs.length || !lis.order.length) return null;
      for (var j = 0; j < lis.order.length; j++) {
        var q = lis.order[j].block ? plainPara(lis.order[j].block, title) : null;
        if (!q) return null; paras.push(q);
      }
    }
    var cb = cbox(el, getComputedStyle(el));
    for (var k = 0; k < paras.length; k++) {
      if (k && paras[k].top < paras[k - 1].bottom - 1.5) return null;
      if (paras[k].l < cb.x - 1 || paras[k].r > cb.x + cb.w + 1) return null;
    }
    return paras;
  }
  function table(tbl, r) {
    var rows = [];
    [].forEach.call(tbl.rows, function (tr) {
      var trcs = getComputedStyle(tr), cells = [];
      [].forEach.call(tr.cells, function (td) {
        var cs = getComputedStyle(td), bg = color(cs.backgroundColor) || color(trcs.backgroundColor);
        var d = deco(cs, rc(td.getBoundingClientRect())) || {sides: [null, null, null, null]};
        cells.push({r: rc(td.getBoundingClientRect()), bg: bg, sides: d.sides, span: td.colSpan || 1, rspan: td.rowSpan || 1,
                    pad: [px(cs.paddingTop), px(cs.paddingRight), px(cs.paddingBottom), px(cs.paddingLeft)],
                    va: cs.verticalAlign, paras: allParas(td), hint: hint(td)});
      });
      rows.push({r: rc(tr.getBoundingClientRect()), cells: cells});
    });
    return {t: 'table', r: r, rows: rows, hint: hint(tbl)};
  }
  function walk(el, ops, ctx) {
    if (skipEl(el)) return;
    var cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden') return;
    var r = rc(el.getBoundingClientRect()), tag = el.tagName.toLowerCase();
    if (tag === 'svg') {
      var md = el.querySelector('metadata.dg-spec'), vb = el.viewBox && el.viewBox.baseVal, ti = el.querySelector('title');
      ops.push({t: 'svg', r: r, par_: ctx.par, vb: vb && vb.width ? [vb.x, vb.y, vb.width, vb.height] : null,
                par: el.getAttribute('preserveAspectRatio') || '', spec: md ? md.textContent : null, title: ti ? ti.textContent : ''});
      return;
    }
    if (tag === 'img') { if (r.w > 0 && r.h > 0) ops.push({t: 'img', r: r, par_: ctx.par, src: el.currentSrc || el.src, hint: hint(el)}); return; }
    if (tag === 'table') { var tb = table(el, r); tb.par_ = ctx.par; ops.push(tb); return; }
    var d = deco(cs, r), an = analyse(el), root = el === ctx.root, isTitle = el === ctx.title;
    var one = an.order.length === 1 && an.order[0].seg && an.order[0].seg.hasText;
    if (one && !root) {
      var p = para(an.order[0].seg, el);
      ops.push({t: 'box', r: r, deco: d, hint: hint(el), ph: phint(el), par_: ctx.par, title: isTitle ? 1 : 0,
                text: p ? {paras: [p], cb: cbox(el, cs), flex: an.flex ? 1 : 0, inline: /^inline/.test(cs.display) ? 1 : 0} : null});
      pseudo(el, '::before', ops); an.abs.forEach(function (c) { walk(c, ops, ctx); }); pseudo(el, '::after', ops);
      return;
    }
    var st = (!root && !isTitle && (d || an.order.length > 1)) ? stack(el, an, ctx.title) : null;
    if (st) {
      ops.push({t: 'box', r: r, deco: d, hint: hint(el), ph: phint(el), par_: ctx.par, text: {paras: st, cb: cbox(el, cs), stack: 1}});
      return;
    }
    var sub = ctx;
    if (d || root) {
      if (d && !root) sub = {root: ctx.root, title: ctx.title, par: ops.length};
      ops.push({t: 'box', r: r, deco: d, hint: hint(el), ph: phint(el), par_: ctx.par, root: root ? 1 : 0, text: null});
    }
    pseudo(el, '::before', ops);
    an.order.forEach(function (o) {
      if (o.block) { walk(o.block, ops, sub); return; }
      if (!o.seg.hasText) { o.seg.atomics.forEach(function (a) { walk(a, ops, sub); }); return; }
      var p = para(o.seg, el); if (!p) return;
      var blockish = !an.flex && an.order.length === 1;
      var cb = blockish ? cbox(el, cs) : {x: p.inkL, y: p.top, w: r2(p.inkR - p.inkL), h: r2(p.bottom - p.top)};
      ops.push({t: 'box', r: cb, deco: null, hint: hint(el) + '#text', ph: phint(el), par_: sub.par, text: {paras: [p], cb: cb, flex: blockish ? 0 : 1, loose: blockish ? 0 : 1}});
    });
    an.abs.forEach(function (c) { walk(c, ops, sub); });
    pseudo(el, '::after', ops);
  }
  function run() {
    var slides = [].slice.call(document.querySelectorAll('.deck > .slide')), out = [];
    slides.forEach(function (box, i) {
      slides.forEach(function (b) { b.classList.remove('is-active'); b.style.display = 'none'; });
      box.classList.add('is-active'); box.style.display = ''; box.style.transition = 'none';
      box.style.opacity = '1'; box.style.transform = 'none';
      var R = box.getBoundingClientRect();
      K = R.width / box.offsetWidth || 1; OX = R.left; OY = R.top;
      var ops = [], title = box.querySelector('h1, h2');
      if (title && skipEl(title)) title = null;
      walk(box, ops, {root: box, title: title, par: -1});
      out.push({n: i + 1, w: box.offsetWidth, h: box.offsetHeight, cls: box.className, dataTitle: box.getAttribute('data-title') || '',
                bg: color(getComputedStyle(box).backgroundColor), ops: ops});
    });
    var fonts = []; if (document.fonts) document.fonts.forEach(function (f) { if (f.status === 'loaded') fonts.push(f.family + ' ' + f.weight); });
    var pre = document.createElement('pre'); pre.id = 'SSPPTX';
    pre.textContent = JSON.stringify({slides: out, fonts: fonts, paper: color(getComputedStyle(document.querySelector('.deck') || document.body).backgroundColor)});
    document.body.appendChild(pre);
  }
  window.addEventListener('load', function () {
    var go = function () { setTimeout(function () { try { run(); } catch (e) {
      var pre = document.createElement('pre'); pre.id = 'SSPPTX'; pre.textContent = JSON.stringify({error: String(e && e.stack || e)}); document.body.appendChild(pre); } }, 700); };
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(go); else go();
  });
})();
</script>
"""


def measure(deck):
    """Return {"slides": [...], "fonts": [...]} for a deck HTML file."""
    deck = Path(deck).resolve()
    src = deck.read_text(encoding="utf-8")
    base = f'<base href="{deck.parent.as_uri()}/">'
    src = re.sub(r"(<head[^>]*>)", lambda m: m.group(1) + base, src, count=1) if re.search(r"<head[^>]*>", src) else base + src
    if "</body>" in src:
        i = src.rindex("</body>")
        src = src[:i] + PROBE + src[i:]
    else:
        src += PROBE
    with tempfile.TemporaryDirectory() as tmp:
        probe = Path(tmp) / "measure.html"
        probe.write_text(src, encoding="utf-8")
        res = subprocess.run([*HEADLESS, "--hide-scrollbars", "--allow-file-access-from-files", "--window-size=1920,1080",
                              "--virtual-time-budget=9000", "--dump-dom", probe.as_uri() + "?preview=1"],
                             capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
    m = re.search(r'<pre id="SSPPTX">(.*?)</pre>', res.stdout or "", re.S)
    if not m:
        raise SystemExit("could not measure the deck in Chrome (the probe did not run)")
    data = json.loads(html.unescape(m.group(1)))
    if "error" in data:
        raise SystemExit("measuring failed in Chrome: " + data["error"])
    return data


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    d = measure(sys.argv[1])
    out = json.dumps(d, ensure_ascii=False, indent=1)
    if len(sys.argv) > 2:
        Path(sys.argv[2]).write_text(out, encoding="utf-8")
        print(f"{len(d['slides'])} slides, {sum(len(s['ops']) for s in d['slides'])} items -> {sys.argv[2]}")
    else:
        sys.stdout.buffer.write(out.encode("utf-8"))
