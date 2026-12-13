/* Hungarian / English switch for the Client Hub.
 *
 * The same rules as lang.js on the Balaton Park microsites (Events, Gifts):
 *   - the English stays where it is, in the page;
 *   - Hungarian lives in hu.js as a table keyed by the English string itself, so a wording change in the page
 *     never needs a key renamed: a string with no Hungarian simply stays English until the table catches up;
 *   - the visitor's browser language decides unless they press the flag, and that press is remembered;
 *   - ?lang=hu or ?lang=en on the address wins over both, so a link can land in one language.
 *
 * What the Hub needs on top of that:
 *   - the Hub writes text while it runs (the code check's messages, the calendar, the files window),
 *     so the page is watched and new English is translated as it appears;
 *   - while the admin's EDIT mode is on, the page is always English, because "Copy full HTML to save"
 *     copies what is on screen and the saved page must stay the English one;
 *   - the button is the main website's flag: the flag of the language you would switch to.
 *
 * It sends nothing and stores one thing: the chosen language ("bpc-lang").
 */
(function (global) {
  'use strict';

  var STORE = 'bpc-lang';
  var HU = global.BPC_HU || {};
  var RULES = global.BPC_HU_RULES || [];
  // furniture a sentence may carry inside it
  var INLINE = { STRONG: 1, EM: 1, B: 1, I: 1, SUP: 1, SUB: 1, U: 1, SMALL: 1, BR: 1, SPAN: 1, A: 1 };
  // never translated: names, addresses, file names from Drive, the admin's own tools
  var SKIP = 'script,style,noscript,svg,[data-no-i18n],.lang-btn,#clientLabel,.file-name,#filesName,.contact-name,.edit-help,.edit-toggle';
  // an element holding any of these is never rebuilt: only its loose text is changed
  var KEEP = '[data-edit],[id],svg,img,picture,video,button,input,select,textarea';
  var ATTRS = ['aria-label', 'title', 'placeholder', 'alt'];
  var LETTER = /[A-Za-zÀ-ſ]/;

  function norm(s) { return String(s).replace(/\s+/g, ' ').trim(); }
  function plain(s) { return s.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ').replace(/&quot;/g, '"'); }
  function html(s) { return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

  // One piece of plain English to Hungarian, or null. A key may carry %n where a number sits.
  function word(en) {
    var k = norm(en);
    if (!k) return null;
    if (Object.prototype.hasOwnProperty.call(HU, k)) return HU[k];
    for (var i = 0; i < RULES.length; i++) {
      var m = RULES[i][0].exec(k);
      if (m) return RULES[i][1](m);
    }
    var n = k.match(/^(.*?)(\d+)(.*)$/);
    if (n && Object.prototype.hasOwnProperty.call(HU, n[1] + '%n' + n[3])) return HU[n[1] + '%n' + n[3]].replace('%n', n[2]);
    return null;
  }

  // The inside of an element: the whole of it if the table has it, otherwise text by text between its tags.
  function inner(en) {
    var k = norm(en);
    if (Object.prototype.hasOwnProperty.call(HU, k)) return HU[k];
    var changed = false;
    var out = en.split(/(<[^>]+>)/).map(function (part) {
      if (!part || part.charAt(0) === '<' || !LETTER.test(part)) return part;
      var tr = word(plain(part));
      if (tr === null) return part;
      changed = true;
      return part.match(/^\s*/)[0] + html(tr) + part.match(/\s*$/)[0];
    }).join('');
    return changed ? out : null;
  }

  function inlineOnly(el) {
    var all = el.getElementsByTagName('*');
    for (var i = 0; i < all.length; i++) if (!INLINE[all[i].tagName]) return false;
    return true;
  }
  function whole(el) { return inlineOnly(el) && !el.querySelector(KEEP); }

  // What a piece of text is translated as: the sentence's element where that is safe to rebuild, else the text alone.
  function unitOf(node) {
    var p = node.parentElement;
    if (!p || p.closest(SKIP)) return null;
    var edit = p.closest('[data-edit]');
    if (edit) return inlineOnly(edit) ? edit : node;
    var u = p;
    while (INLINE[u.tagName] && u.parentElement && u.parentElement !== document.body && whole(u.parentElement)) u = u.parentElement;
    return whole(u) ? u : node;
  }

  var lang = 'en';
  var state = new WeakMap();     // element or text node -> { en, shown }
  var attrState = new WeakMap(); // element -> { name: { en, shown } }
  var watching = null;

  function editing() { return document.body.classList.contains('editing'); }
  function hu() { return lang === 'hu' && !editing(); }

  function put(unit) {
    var isEl = unit.nodeType === 1;
    var now = isEl ? unit.innerHTML : unit.nodeValue;
    var st = state.get(unit);
    if (!st) { st = { en: now, shown: now }; state.set(unit, st); }
    else if (now !== st.shown) st.en = now;            // the page wrote new English here
    var tr = hu() ? (isEl ? (unit.getAttribute('data-hu') || inner(st.en)) : word(st.en)) : null;
    if (isEl) {
      var next = tr === null ? st.en : tr;
      if (unit.innerHTML !== next) unit.innerHTML = next;
      st.shown = unit.innerHTML;
    } else {
      var text = tr === null ? st.en : st.en.match(/^\s*/)[0] + tr + st.en.match(/\s*$/)[0];
      if (unit.nodeValue !== text) unit.nodeValue = text;
      st.shown = text;
    }
  }

  function putAttrs(el) {
    if (el.closest(SKIP)) return;
    var st = attrState.get(el);
    for (var i = 0; i < ATTRS.length; i++) {
      var a = ATTRS[i], v = el.getAttribute(a);
      if (v === null || !LETTER.test(v)) continue;
      if (!st) { st = {}; attrState.set(el, st); }
      if (!st[a]) st[a] = { en: v, shown: v };
      else if (v !== st[a].shown) st[a].en = v;
      var tr = hu() ? word(st[a].en) : null;
      var next = tr === null ? st[a].en : tr;
      if (v !== next) el.setAttribute(a, next);
      st[a].shown = next;
    }
  }

  function scan(root) {
    if (!root || !root.isConnected) return;
    var done = [];
    var texts = [];
    if (root.nodeType === 3) texts.push(root);
    else {
      var walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
      var n;
      while ((n = walker.nextNode())) texts.push(n);
    }
    // a changed text may belong to a sentence whose element sits above the changed part
    texts.forEach(function (t) {
      if (!t.isConnected) return;
      if (!LETTER.test(t.nodeValue) && !state.has(t)) return;
      var u = unitOf(t);
      if (!u || done.indexOf(u) !== -1) return;
      done.push(u);
      put(u);
    });
    if (root.nodeType === 1) {
      putAttrs(root);
      var withAttrs = root.querySelectorAll('[aria-label],[title],[placeholder],[alt]');
      for (var i = 0; i < withAttrs.length; i++) putAttrs(withAttrs[i]);
    }
  }

  function apply() {
    if (watching) watching.disconnect();
    scan(document.body);
    document.documentElement.lang = hu() ? 'hu' : 'en';
    document.documentElement.setAttribute('data-lang', lang);
    watch();
  }

  // The Hub writes into the page while it runs: translate what appears, leave our own writing alone.
  function watch() {
    if (!watching) {
      watching = new MutationObserver(function (records) {
        var bodyClass = false, roots = [];
        records.forEach(function (r) {
          if (r.type === 'attributes') { if (r.target === document.body) bodyClass = true; return; }
          if (roots.indexOf(r.target) === -1) roots.push(r.target);
        });
        if (!bodyClass && !roots.length) return;       // a class changed somewhere else: nothing to read
        watching.disconnect();
        if (bodyClass) scan(document.body);            // EDIT mode went on or off
        else roots.forEach(scan);
        document.documentElement.lang = hu() ? 'hu' : 'en';
        watch();
      });
    }
    watching.observe(document.body, { childList: true, characterData: true, subtree: true, attributes: true, attributeFilter: ['class'] });
  }

  function saved() { try { return localStorage.getItem(STORE); } catch (e) { return null; } }
  function fromQuery() {
    var m = /[?&]lang=(hu|en)(?![a-z])/i.exec(location.search);
    return m ? m[1].toLowerCase() : null;
  }
  function initial() {
    var q = fromQuery();
    if (q) { try { localStorage.setItem(STORE, q); } catch (e) {} return q; }
    var s = saved();
    if (s === 'hu' || s === 'en') return s;
    var nav = (navigator.language || navigator.userLanguage || 'en').toLowerCase();
    return nav.indexOf('hu') === 0 ? 'hu' : 'en';
  }

  function set(next) {
    lang = next === 'hu' ? 'hu' : 'en';
    try { localStorage.setItem(STORE, lang); } catch (e) {}
    apply();
  }

  document.addEventListener('click', function (e) {
    var b = e.target && e.target.closest ? e.target.closest('.lang-btn') : null;
    if (b) set(lang === 'hu' ? 'en' : 'hu');
  });

  // The programme page (program.balatonpark.com) has the same two languages since 13 Dec 2026: its card opens it in
  // the language the Hub is shown in. The card's own link and click record stay as they are (Roy, 13 Dec).
  document.addEventListener('click', function (e) {
    var a = e.target && e.target.closest ? e.target.closest('a[href="https://program.balatonpark.com"]') : null;
    if (!a || e.defaultPrevented || e.metaKey || e.ctrlKey || e.shiftKey || e.button) return;
    e.preventDefault();
    window.open('https://program.balatonpark.com/?lang=' + lang, '_blank', 'noopener');
  });

  lang = initial();
  apply();

  // Used by the check that lists what still has no Hungarian.
  global.BPC_LANG = {
    get lang() { return lang; },
    set: set,
    missing: function () {
      var out = [], seen = {};
      var walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null), n;
      while ((n = walker.nextNode())) {
        if (!LETTER.test(n.nodeValue)) continue;
        var u = unitOf(n);
        if (!u) continue;
        var st = state.get(u);
        var en = st ? st.en : (u.nodeType === 1 ? u.innerHTML : u.nodeValue);
        var tr = u.nodeType === 1 ? inner(en) : word(en);
        var k = norm(en);
        if (tr === null && !seen[k]) { seen[k] = 1; out.push(k); }
      }
      return out;
    }
  };
})(window);
