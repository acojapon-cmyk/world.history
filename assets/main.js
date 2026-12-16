// メインページ：検索とエリア別／年代順の切り替え
(function () {
  const byArea = document.getElementById('by-area');
  const byTime = document.getElementById('by-time');
  const timeline = byTime.querySelector('.timeline');
  const search = document.getElementById('search');
  const btnArea = document.getElementById('view-area');
  const btnTime = document.getElementById('view-time');
  const noHit = document.getElementById('no-hit');

  const modern = document.body.dataset.mode === 'modern';
  const bucket = (y) => {
    if (modern) {
      if (y <= 1800) return '1800年以前 / Before 1801';
      if (y <= 1900) return '1801〜1900年 / 1801–1900';
      if (y <= 1945) return '1901〜1945年 / 1901–1945';
      return '1946年〜 / 1946 onward';
    }
    if (y <= -3000) return '紀元前3000年より前 / Before 3000 BC';
    if (y < 0) {
      const hi = Math.ceil(-y / 1000) * 1000;
      return hi === 1000 ? '紀元前1000年〜紀元前後 / 1000 BC – AD 1' : `紀元前${hi}〜${hi - 1000}年 / ${hi}–${hi - 1000} BC`;
    }
    if (y <= 500) return '紀元後1〜500年 / AD 1–500';
    if (y <= 1000) return '501〜1000年 / 501–1000';
    if (y <= 1500) return '1001〜1500年 / 1001–1500';
    return '1501年〜 / 1501 onward';
  };

  // 年代順リストをエリア別カードから作る
  const cards = [...byArea.querySelectorAll('.card')];
  const sorted = cards
    .map((c) => ({ c, y: Number(c.dataset.start) }))
    .sort((a, b) => a.y - b.y);
  let last = null;
  sorted.forEach(({ c, y }) => {
    const b = bucket(y);
    if (b !== last) {
      const li = document.createElement('li');
      li.className = 'year-mark';
      li.textContent = b;
      timeline.appendChild(li);
      last = b;
    }
    const clone = c.cloneNode(true);
    clone.classList.add('area-' + c.dataset.area);
    timeline.appendChild(clone);
  });

  function setView(v) {
    const time = v === 'time';
    byArea.hidden = time;
    byTime.hidden = !time;
    btnArea.classList.toggle('active', !time);
    btnTime.classList.toggle('active', time);
    document.body.classList.toggle('time-view', time);
    try { localStorage.setItem('view', v); } catch (e) {}
    filter();
  }

  function filter() {
    const q = search.value.trim().toLowerCase();
    const scope = byTime.hidden ? byArea : byTime;
    let hits = 0;
    scope.querySelectorAll('.card').forEach((c) => {
      const ok = !q || c.textContent.toLowerCase().includes(q);
      c.hidden = !ok;
      if (ok) hits++;
    });
    byArea.querySelectorAll('.area').forEach((s) => {
      s.hidden = !s.querySelector('.card:not([hidden])');
    });
    timeline.querySelectorAll('.year-mark').forEach((m) => { m.hidden = !!q; });
    noHit.hidden = hits > 0;
  }

  btnArea.addEventListener('click', () => setView('area'));
  btnTime.addEventListener('click', () => setView('time'));
  search.addEventListener('input', filter);
  let saved = 'area';
  try { saved = localStorage.getItem('view') || 'area'; } catch (e) {}
  setView(saved);
})();
