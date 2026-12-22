{
const all = (s, from = document) => [...from.querySelectorAll(s)];
const one = s => document.querySelector(s);
const plain = s => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();

// Menu on small screens
const menu = one('#menu'), links = one('#links');
menu.addEventListener('click', () => menu.setAttribute('aria-expanded', links.classList.toggle('open')));

// Publications: search box, topic buttons and year bars work together
const box = one('#q');
if (box) {
  const list = all('.list .pub').map(el => ({ el, text: plain(el.textContent + ' ' + el.dataset.year + ' ' + el.dataset.topics), topics: el.dataset.topics.split(',').map(t => t.trim()) }));
  const picked = { year: null, topic: null };
  const show = () => {
    const words = plain(box.value).split(/\s+/).filter(Boolean);
    let n = 0;
    for (const p of list) {
      const ok = words.every(w => p.text.includes(w)) && (!picked.year || p.el.dataset.year === picked.year) && (!picked.topic || p.topics.includes(picked.topic));
      p.el.hidden = !ok;
      n += ok;
    }
    for (const y of all('.list .year')) y.hidden = !y.querySelector('.pub:not([hidden])');
    for (const b of all('.finder [data-year]')) b.setAttribute('aria-pressed', b.dataset.year === picked.year);
    for (const b of all('.finder [data-topic]')) b.setAttribute('aria-pressed', b.dataset.topic === picked.topic);
    const on = words.length || picked.year || picked.topic;
    one('#count').textContent = n ? `${n} publication${n === 1 ? '' : 's'}${on ? ' found' : ''}` : 'Nothing matches. Try fewer words or clear the filters.';
    one('#clear').hidden = !on;
  };
  box.addEventListener('input', show);
  for (const kind of ['year', 'topic'])
    for (const b of all(`.finder [data-${kind}]`))
      b.addEventListener('click', () => { picked[kind] = picked[kind] === b.dataset[kind] ? null : b.dataset[kind]; show(); });
  one('#clear').addEventListener('click', () => { box.value = ''; picked.year = picked.topic = null; show(); box.focus(); });
}

// Media: show one kind of story
for (const b of all('.kinds button'))
  b.addEventListener('click', () => {
    const on = b.getAttribute('aria-pressed') !== 'true';
    for (const x of all('.kinds button')) x.setAttribute('aria-pressed', on && x === b);
    for (const s of all('.story', b.closest('.band'))) s.hidden = on && s.dataset.kind !== b.dataset.kind;
  });

// Photo strips and enlarged photos
for (const b of all('[data-move]'))
  b.addEventListener('click', () => { const s = b.closest('.gallery').querySelector('.strip'); s.scrollBy({ left: b.dataset.move * s.clientWidth * .8 }); });
const zoom = one('#zoom');
for (const a of all('[data-zoom]'))
  a.addEventListener('click', e => {
    e.preventDefault();
    zoom.querySelector('img').src = a.getAttribute('href');
    zoom.querySelector('img').alt = a.querySelector('img').alt;
    zoom.querySelector('p').textContent = a.nextElementSibling?.textContent || '';
    zoom.showModal();
  });
zoom.addEventListener('click', e => { if (e.target.tagName !== 'IMG') zoom.close(); });

// The one-file preview switches pages by address (#team); the real site has real pages
const views = all('.view');
if (views.length) {
  const go = () => {
    const id = location.hash.slice(1) || 'home';
    if (!views.some(v => v.id === id)) return;
    for (const v of views) v.hidden = v.id !== id;
    for (const a of all('#links a')) a.toggleAttribute('aria-current', a.getAttribute('href') === '#' + id);
    links.classList.remove('open'); menu.setAttribute('aria-expanded', false);
    scrollTo(0, 0);
  };
  addEventListener('hashchange', go);
  go();
}
}
