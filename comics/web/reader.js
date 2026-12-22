const episodes = {
  '01': { folder: '01-ang-lawa', tl: 'Ang lawa', en: 'The Lake', fr: 'Le lac' },
  '02': {
    folder: '02-ang-mga-unang-tao',
    tl: 'Ang mga unang tao',
    en: 'The First People',
    fr: 'Les premiers habitants',
  },
  '03': { folder: '03-ang-plakang-tanso', tl: 'Ang plakang tanso', en: 'The Copper Plate', fr: 'La plaque de cuivre' },
  '04': { folder: '04-ang-batang-si-pepe', tl: 'Ang batang si Pepe', en: 'Pepe the Schoolboy', fr: 'Pepe, écolier à Biñan' },
  '05': { folder: '05-ang-baha', tl: 'Ang baha', en: 'The Flood', fr: 'La crue' },
  '06': { folder: '06-ang-digmaan', tl: 'Ang digmaan', en: 'The War', fr: 'La guerre' },
  '07': { folder: '07-ang-orasan', tl: 'Ang orasan', en: 'The Clock', fr: 'L’horloge' },
  '08': { folder: '08-sa-palengke', tl: 'Sa palengke', en: 'At the Market', fr: 'Au marché' },
  '09': { folder: '09-ang-unang-tren', tl: 'Ang unang tren', en: 'The First Train', fr: 'Le premier train' },
  '10': { folder: '10-sa-dating-tubuhan', tl: 'Sa dating tubuhan', en: 'In the Old Cane Fields', fr: 'Les champs de canne' },
  '11': { folder: '11-ang-baklad', tl: 'Ang baklad', en: 'The Fish Pen', fr: 'L’enclos à poissons' },
  '12': { folder: '12-ang-mapa-natin', tl: 'Ang mapa natin', en: 'Our Map', fr: 'Notre carte' },
};
const params = new URLSearchParams(location.search);
const issue = Object.hasOwn(episodes, params.get('episode')) ? params.get('episode') : '01';
if (params.has('episode') && params.get('episode') !== issue) {
  params.set('episode', issue);
  params.delete('page');
  history.replaceState(null, '', '?' + params + location.hash);
}
const folder = './episodes/' + episodes[issue].folder + '/';
const revision = new URL(import.meta.url).search;
const ui = {
  tl: {
    lang: 'Wika',
    speech: 'Mga salita',
    pdf: 'I-download ang PDF',
    share: 'Kopyahin ang link',
    copied: 'Nakopya na ang link',
    prev: 'Nakaraan',
    next: 'Susunod',
    first: 'Basahin muli',
    page: 'Pahina',
    close: 'Isara',
    zoom: 'Palakihin ang larawan',
    hint: 'Pumili ng larawan para mabasa ang teksto sa mas malaking titik.',
    episodes: 'Mga kuwento',
    continue: 'Susunod na kuwento',
  },
  en: {
    lang: 'Language',
    speech: 'Speech bubbles',
    pdf: 'Download PDF',
    share: 'Copy link',
    copied: 'Link copied',
    prev: 'Previous',
    next: 'Next',
    first: 'Read again',
    page: 'Page',
    close: 'Close',
    zoom: 'Enlarge panel',
    hint: 'Select a panel to read the dialogue in larger type.',
    episodes: 'Episodes',
    continue: 'Next episode',
  },
  fr: {
    lang: 'Langue',
    speech: 'Bulles',
    pdf: 'Télécharger le PDF',
    share: 'Copier le lien',
    copied: 'Lien copié',
    prev: 'Précédente',
    next: 'Suivante',
    first: 'Relire',
    page: 'Planche',
    close: 'Fermer',
    zoom: 'Agrandir la case',
    hint: 'Sélectionnez une case pour lire le texte en grand.',
    episodes: 'Épisodes',
    continue: 'Épisode suivant',
  },
};

const $ = (selector) => document.querySelector(selector);
const svg = (tag, attrs) => {
  const node = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, v);
  return node;
};
const json = async (path) => {
  const response = await fetch(path);
  if (!response.ok) throw new Error(path + ' ' + response.status);
  return response.json();
};
const languages = Object.keys(ui);
const measure = document.createElement('canvas').getContext('2d');
const dialog = $('#detail');
let book, editions, translations, descriptions, palette, page, language, labels, strings, noticeTimer;

// Follow the same four rounded sides as bubble() in build_comic.py.
function balloonPath([x, y, w, h], [tx, ty]) {
  const radius = Math.min(w * 0.3, h * 0.46);
  const dx = (tx - x - w / 2) / w,
    dy = (ty - y - h / 2) / h;
  const side = Math.abs(dy) >= Math.abs(dx) ? (dy < 0 ? 0 : 2) : dx > 0 ? 1 : 3;
  const corners = [
    [x, y],
    [x + w, y],
    [x + w, y + h],
    [x, y + h],
  ];
  let d = 'M' + [x + radius, y];
  corners.forEach(([ax, ay], i) => {
    const [bx, by] = corners[(i + 1) % 4];
    const ux = Math.sign(bx - ax),
      uy = Math.sign(by - ay);
    if (i === side) {
      const length = ux ? w : h;
      const spread = Math.min(13, length / 2 - radius);
      const offset = ((tx - ax) * ux + (ty - ay) * uy) * 0.55 + length * 0.225;
      const pos = Math.max(radius + spread, Math.min(length - radius - spread, offset));
      d += ' L' + [ax + ux * (pos - spread), ay + uy * (pos - spread)] + ' L' + [tx, ty];
      d += ' L' + [ax + ux * (pos + spread), ay + uy * (pos + spread)];
    }
    d += ' L' + [bx - ux * radius, by - uy * radius];
    d += ' a' + [radius, radius, 0, 0, 1, (ux - uy) * radius, (uy + ux) * radius];
  });
  return d + ' Z';
}

function drawLine(group, item) {
  const value = strings[item.key];
  const { box, to, kind } = typeof value === 'string' ? item : { ...item, ...value };
  const inscription = kind === 'inscription';
  const text = value.text ?? value;
  const [x, y, w, h] = box;
  const cx = x + w / 2,
    cy = y + h / 2;
  if (to) {
    group.append(
      svg('path', {
        d: balloonPath(box, to),
        fill: palette.balloon,
        stroke: palette.ink,
        'stroke-width': 3.1,
        'stroke-linejoin': 'round',
      }),
    );
  } else if (!inscription) {
    const fill = kind === 'place' ? palette.ochre : palette.paper;
    group.append(svg('rect', { x: x + 4, y: y + 4, width: w, height: h, fill: palette.ink }));
    group.append(svg('rect', { x, y, width: w, height: h, fill, stroke: palette.ink, 'stroke-width': 2.6 }));
  }
  const lines = text.split('\n');
  const widest = Math.max(...lines.map((s) => measure.measureText(s).width)) / 100;
  const size = Math.min(
    inscription ? item.size : to ? 30 : 26,
    (w - (inscription ? 0 : to ? 42 : 30)) / widest,
    (h - (inscription ? 0 : to ? 24 : 10)) / (1.1 * lines.length),
  );
  lines.forEach((s, i) => {
    const line = svg('text', {
      x: cx,
      y: cy + size * (0.32 + 1.1 * (i - (lines.length - 1) / 2)),
      'text-anchor': 'middle',
      'font-size': size,
    });
    if (inscription) line.setAttribute('fill', palette.paper);
    line.textContent = s;
    group.append(line);
  });
}

function artwork(name, thumbnail = false) {
  return folder + 'web/' + name.replace(/\.png$/, thumbnail ? '-thumb.webp' : '.webp') + revision;
}

function panelButton(panel, number) {
  const [x, y, w, h] = panel.rect;
  const button = document.createElement('button');
  button.dataset.panel = panel.id;
  button.className = 'panel' + (w > 600 ? ' wide' : '');
  const description = descriptions[language].images[number];
  const drawing = svg('svg', { viewBox: '0 0 ' + w + ' ' + h, class: 'drawing', 'aria-hidden': 'true' });
  const src = panel.art ?? book.pages[page].art;
  const rect = panel.art ? { x: 0, y: 0, width: w, height: h } : { x: -x, y: -y, width: 1024, height: 1536 };
  const art = svg('image', { ...rect, href: artwork(src), preserveAspectRatio: 'none' });
  art.addEventListener('error', () => art.setAttribute('href', folder + 'panels/' + src + revision), { once: true });
  const group = svg('g', { class: 'lettering' });
  panel.lines.forEach((line) => drawLine(group, line));
  drawing.append(art, group);
  button.append(drawing);
  const words = panel.lines.map(({ key, to }) => {
    const name = key.split('.')[1];
    const p = document.createElement('p');
    if (to && name) {
      const b = document.createElement('b');
      const speaker = descriptions[language].speakers?.[name] ?? name[0].toUpperCase() + name.slice(1);
      b.textContent = speaker + ' ';
      p.append(b);
    }
    p.append((strings[key].text ?? strings[key]).replaceAll('\n', ' '));
    return p;
  });
  button.setAttribute('aria-label', [labels.zoom, description, ...words.map((p) => p.textContent)].join(' '));
  button.title = labels.zoom;
  function showDetail() {
    dialog.dataset.panel = panel.id;
    $('#enlarged').replaceChildren(drawing.cloneNode(true));
    $('#words').replaceChildren(...words);
    dialog.setAttribute('aria-label', description);
  }
  if (dialog.open && dialog.dataset.panel === panel.id) showDetail();
  button.addEventListener('click', () => {
    showDetail();
    dialog.showModal();
  });
  return button;
}

function labelButton(selector, title) {
  $(selector).title = title;
  $(selector).setAttribute('aria-label', title);
}

function render() {
  $('#notice').textContent = '';
  labels = ui[language];
  strings = translations[language];
  document.documentElement.lang = language;
  document.title = strings.title + ' · ' + book.series;
  const picker = $('#issue');
  picker.setAttribute('aria-label', labels.episodes);
  picker.replaceChildren(
    ...Object.keys(episodes).sort().map((id) => {
      const option = new Option(id + ' · ' + episodes[id][language], id);
      if (id === issue) {
        option.textContent = strings.issue + ' ' + book.number;
        option.selected = true;
      }
      return option;
    }),
  );
  $('#episode').textContent = strings.title;
  $('#hint').textContent = labels.hint;
  for (const picker of document.querySelectorAll('.languages')) {
    picker.setAttribute('aria-label', labels.lang);
  }
  for (const button of document.querySelectorAll('.languages button')) {
    button.setAttribute('aria-pressed', button.lang === language);
  }
  $('#pdf').href = folder + book.slug + '-' + language + '.pdf';
  for (const [id, label] of Object.entries({
    pdf: labels.pdf,
    share: labels.share,
    close: labels.close,
    speech: labels.speech,
  })) {
    labelButton('#' + id, label);
  }
  $('#chapters').setAttribute('aria-label', labels.page);
  [...$('#chapters').children].forEach((btn, i) => {
    btn.lastElementChild.textContent = descriptions[language].scenes[i];
    if (page === i) btn.setAttribute('aria-current', 'page');
    else btn.removeAttribute('aria-current');
  });
  const currentButton = $('#chapters [aria-current]');
  const menu = $('#chapters');
  if (
    currentButton.offsetTop < menu.scrollTop ||
    currentButton.offsetTop + currentButton.offsetHeight > menu.scrollTop + menu.clientHeight
  ) {
    menu.scrollTop = currentButton.offsetTop - (menu.clientHeight - currentButton.offsetHeight) / 2;
  }
  const current = book.pages[page];
  const start = book.pages.slice(0, page).reduce((n, p) => n + p.panels.length, 0);
  $('#art').replaceChildren(...current.panels.map((panel, i) => panelButton(panel, start + i)));
  const edition = editions[language] ?? editions.en;
  const target = current.book[edition.edition];
  const head = document.createElement('strong');
  head.textContent = edition.label.replace('{chapter}', current.book.chapter).replace('{page}', target);
  const note = document.createElement('a');
  note.href = edition.url + '#page=' + target;
  note.target = '_blank';
  note.rel = 'noopener';
  note.append(head, strings[current.footer + '.note']);
  $('#note').replaceChildren(note);
  $('#continuation').replaceChildren();
  const series = Object.keys(episodes).sort();
  const following = series[series.indexOf(issue) + 1];
  if (following && page === book.pages.length - 1) {
    const link = document.createElement('a');
    link.className = 'continue';
    link.href = '?episode=' + following + '&lang=' + language;
    link.textContent = labels.continue + ' · ' + episodes[following][language] + ' →';
    $('#continuation').append(link);
  }
  $('#prev').disabled = page === 0;
  $('#prev span').textContent = labels.prev;
  $('#next span').textContent = page === book.pages.length - 1 ? labels.first : labels.next;
  $('#position').textContent = labels.page + ' ' + (page + 1) + ' / ' + book.pages.length;
  $('.pager').hidden = false;
}

function chooseLanguage(lang) {
  if (language === lang) return;
  language = lang;
  try {
    localStorage.setItem('binan-lang', lang);
  } catch {
    /* private browsing */
  }
  const url = new URL(location.href);
  url.searchParams.set('lang', language);
  history.replaceState(null, '', url);
  render();
}

function go(index) {
  if (index < 0 || index >= book.pages.length || index === page) return;
  page = index;
  const url = new URL(location.href);
  url.searchParams.set('page', page + 1);
  history.replaceState(null, '', url);
  render();
  window.scrollTo(0, 0);
}

async function share() {
  const url = new URL(location.href);
  url.searchParams.set('lang', language);
  url.searchParams.set('page', page + 1);
  try {
    await navigator.clipboard.writeText(url.href);
    $('#notice').textContent = labels.copied;
    clearTimeout(noticeTimer);
    noticeTimer = setTimeout(() => {
      $('#notice').textContent = '';
    }, 2000);
  } catch {
    window.prompt(labels.share, url.href);
  }
}

async function init() {
  const [story, colors, texts, details, books] = await Promise.all([
    json(folder + 'dialogues.json' + revision),
    json('./bible/palette.json'),
    Promise.all(languages.map((lang) => json(folder + 'translations/' + lang + '.json?v=4'))),
    json(folder + 'reader.json' + revision),
    json('./references/editions.json'),
    document.fonts.load('700 100px Comic'),
  ]);
  book = story;
  editions = books;
  descriptions = details;
  palette = colors;
  translations = Object.fromEntries(languages.map((lang, i) => [lang, texts[i]]));
  measure.font = '700 100px Comic';
  let saved;
  try {
    saved = localStorage.getItem('binan-lang');
  } catch {
    /* storage disabled */
  }
  language = [params.get('lang'), saved, navigator.language.split('-')[0], 'tl'].find((l) =>
    languages.includes(l),
  );
  const requested = Number(params.get('page'));
  page = Number.isInteger(requested) && requested >= 1 && requested <= book.pages.length ? requested - 1 : 0;
  book.pages.forEach(({ art }, i) => {
    const button = document.createElement('button');
    const preview = document.createElement('span');
    preview.className = 'thumb';
    preview.style.backgroundImage = 'url("' + artwork(art, true) + '")';
    const number = document.createElement('b');
    number.textContent = i + 1;
    preview.append(number);
    button.append(preview, document.createElement('span'));
    button.addEventListener('click', () => go(i));
    $('#chapters').append(button);
  });
  dialog.querySelector('form').prepend($('.languages').cloneNode(true));
  render();
  $('#status').textContent = '';
  $('article').setAttribute('aria-busy', 'false');
  for (const button of document.querySelectorAll('.languages button')) {
    button.addEventListener('click', () => chooseLanguage(button.lang));
  }
  $('#share').addEventListener('click', share);
  $('#issue').addEventListener('change', (event) => {
    const url = new URL(location.href);
    url.searchParams.set('episode', event.target.value);
    url.searchParams.set('lang', language);
    url.searchParams.delete('page');
    event.target.value = issue;
    location.assign(url);
  });
  $('#speech').addEventListener('click', (event) => {
    const silent = document.body.classList.toggle('silent');
    event.currentTarget.setAttribute('aria-pressed', !silent);
  });
  $('#prev').addEventListener('click', () => go(page - 1));
  $('#next').addEventListener('click', () => go((page + 1) % book.pages.length));
  dialog.addEventListener('click', (event) => {
    if (event.target === dialog) dialog.close();
  });
  dialog.addEventListener('close', () => {
    const opener = [...$('#art').children].find((button) => button.dataset.panel === dialog.dataset.panel);
    opener?.focus({ preventScroll: true });
  });
  document.addEventListener('keydown', (event) => {
    if (dialog.open || event.altKey || event.ctrlKey || event.metaKey) return;
    if (event.key === 'ArrowLeft') go(page - 1);
    if (event.key === 'ArrowRight') go(page + 1);
  });
}

init().catch((error) => {
  console.error(error);
  $('#status').textContent = 'Hindi mabuksan ang komiks. / Cannot open the comic. / Lecture indisponible.';
  $('article').setAttribute('aria-busy', 'false');
});
