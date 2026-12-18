// トップページ「テーマで見る」の語句検索
(function () {
  const input = document.getElementById('theme-search');
  if (!input) return;
  const list = document.getElementById('theme-cards');
  const cards = [...list.querySelectorAll('.card')];
  cards.forEach((c) => { const a = c.querySelector('a'); a.dataset.base = a.getAttribute('href'); });
  const count = document.getElementById('theme-count');
  const noHit = document.getElementById('theme-no-hit');
  let index = null;      // { id: [{h, a, t}] }
  let loading = null;

  function load() {
    if (!loading) {
      loading = fetch('data/theme-search.json')
        .then((r) => r.json())
        .then((data) => {
          index = {};
          data.forEach((d) => { index[d.id] = d.s; });
        })
        .catch(() => { index = {}; });
    }
    return loading;
  }

  const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  function snippet(text, word) {
    const i = text.toLowerCase().indexOf(word);
    const start = Math.max(0, i - 30);
    const end = Math.min(text.length, i + word.length + 50);
    const before = (start > 0 ? '…' : '') + text.slice(start, i);
    const hit = text.slice(i, i + word.length);
    const after = text.slice(i + word.length, end) + (end < text.length ? '…' : '');
    return esc(before) + '<mark>' + esc(hit) + '</mark>' + esc(after);
  }

  function run() {
    const words = input.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
    let hits = 0;
    cards.forEach((c) => {
      const old = c.querySelector('.card-hit');
      if (old) old.remove();
      const link = c.querySelector('a');
      link.setAttribute('href', link.dataset.base);
      if (!words.length) { c.hidden = false; return; }
      const secs = (index && index[c.dataset.id]) || [];
      const all = (c.textContent + ' ' + secs.map((s) => s.h + ' ' + s.t).join(' ')).toLowerCase();
      const ok = words.every((w) => all.includes(w));
      c.hidden = !ok;
      if (!ok) return;
      hits++;
      // 見出し・説明にない語は、本文の該当箇所を少し見せる
      const w = words[0];
      if (c.textContent.toLowerCase().includes(w)) return;
      const sec = secs.find((s) => (s.h + ' ' + s.t).toLowerCase().includes(w));
      if (!sec) return;
      const inText = sec.t.toLowerCase().includes(w);
      if (sec.a) link.setAttribute('href', link.dataset.base + '#' + sec.a);
      const div = document.createElement('span');
      div.className = 'card-hit';
      div.innerHTML = (sec.h ? '<span class="card-hit-sec">' + esc(sec.h) + '</span>' : '') +
        (inText ? snippet(sec.t, w) : '');
      link.appendChild(div);
    });
    count.hidden = !words.length || hits === 0;
    count.textContent = hits + '件のテーマが見つかりました / ' + hits + ' themes';
    noHit.hidden = !words.length || hits > 0;
  }

  input.addEventListener('focus', load, { once: true });
  input.addEventListener('input', () => {
    if (index) run();
    else { run(); load().then(run); }
  });
})();
