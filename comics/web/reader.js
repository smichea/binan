const folder = './episodes/00-ang-nawawalang-daan/';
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
    scenes: ['Sa may lawa', 'Ang plaka', 'Ang bapor'],
    images: [
      'Nakatayo sina Lira at Igo sa tabi ng lawa.',
      'Itinuturo ng daliri ang asul sa mapa.',
      'Natawa si Igo.',
      'Ipinakita ni Lira ang larawan ng isang plaka.',
      'Lulan ng bangka ang mga sagwan, banga at basket.',
      'Inuukitan ang isang plakang tanso.',
      'Niyakap ng isang ina ang anak niya.',
      'May tanong si Igo tungkol sa plaka.',
      'Naghihintay ang batang si Rizal sa pantalan.',
      'Kumakaway siya mula sa bapor.',
      'Gumuguhit ng puting daan sa tubig ang bapor.',
      'Gumuhit si Lira ng pulang linya sa lawa sa mapa.',
    ],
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
    scenes: ['The lakeshore', 'The copper plate', 'The steamboat'],
    images: [
      'Lira and Igo look out over the lake.',
      'A finger points to the blue on the map.',
      'Igo laughs.',
      'Lira shows him a picture of a copper plate.',
      'Paddlers carry jars and baskets across the lake.',
      'A hand engraves the copper.',
      'A mother hugs her child.',
      'Igo has a question about the plate.',
      'Young Rizal waits at the landing.',
      'He waves from the steamer.',
      'The wake traces a white path over the water.',
      'Lira draws a dashed red line across the lake on her map.',
    ],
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
    scenes: ['Au bord du lac', 'La plaque de cuivre', 'Le bateau à vapeur'],
    images: [
      'Lira et Igo contemplent le lac.',
      'Un doigt montre le bleu de la carte.',
      'Igo rit.',
      'Lira lui montre une image de la plaque.',
      'Des bateliers transportent des jarres et des paniers.',
      'Une main grave le cuivre.',
      'Une mère serre son enfant dans ses bras.',
      'Igo interroge Lira sur la plaque.',
      'Le jeune Rizal attend sur le ponton.',
      'Il salue depuis le bateau.',
      'Le sillage trace un chemin blanc sur le lac.',
      'Lira dessine un trait rouge en pointillés sur sa carte.',
    ],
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
let book, translations, palette, page, language, labels, strings, noticeTimer;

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
  } else {
    const fill = kind === 'place' ? palette.ochre : palette.paper;
    group.append(svg('rect', { x: x + 4, y: y + 4, width: w, height: h, fill: palette.ink }));
    group.append(svg('rect', { x, y, width: w, height: h, fill, stroke: palette.ink, 'stroke-width': 2.6 }));
  }
  const lines = text.split('\n');
  const widest = Math.max(...lines.map((s) => measure.measureText(s).width)) / 100;
  const size = Math.min(
    to ? 30 : 26,
    (w - (to ? 42 : 30)) / widest,
    (h - (to ? 24 : 10)) / (1.1 * lines.length),
  );
  lines.forEach((s, i) => {
    const line = svg('text', {
      x: cx,
      y: cy + size * (0.32 + 1.1 * (i - (lines.length - 1) / 2)),
      'text-anchor': 'middle',
      'font-size': size,
    });
    line.textContent = s;
    group.append(line);
  });
}

function artwork(name) {
  return folder + 'web/' + name.replace(/\.png$/, '.webp');
}

function panelButton(panel, number) {
  const [x, y, w, h] = panel.rect;
  const button = document.createElement('button');
  button.dataset.panel = panel.id;
  button.className = 'panel' + (w > 600 ? ' wide' : '');
  const description = labels.images[number];
  const drawing = svg('svg', { viewBox: '0 0 ' + w + ' ' + h, class: 'drawing', 'aria-hidden': 'true' });
  const src = panel.art ?? book.pages[page].art;
  const rect = panel.art ? { x: 0, y: 0, width: w, height: h } : { x: -x, y: -y, width: 1024, height: 1536 };
  const art = svg('image', { ...rect, href: artwork(src), preserveAspectRatio: 'none' });
  art.addEventListener('error', () => art.setAttribute('href', folder + 'panels/' + src), { once: true });
  const group = svg('g', { class: 'lettering' });
  panel.lines.forEach((line) => drawLine(group, line));
  drawing.append(art, group);
  button.append(drawing);
  const words = panel.lines.map(({ key }) => {
    const name = key.split('.')[1];
    const speaker = ['lira', 'igo'].includes(name) ? name[0].toUpperCase() + name.slice(1) : '';
    const p = document.createElement('p');
    if (speaker) {
      const b = document.createElement('b');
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
  labels = ui[language];
  strings = translations[language];
  document.documentElement.lang = language;
  document.title = strings.title + ' · ' + book.series;
  $('#issue').textContent = strings.issue + ' ' + book.number;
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
    btn.lastElementChild.textContent = labels.scenes[i];
    if (page === i) btn.setAttribute('aria-current', 'page');
    else btn.removeAttribute('aria-current');
  });
  const current = book.pages[page];
  const start = book.pages.slice(0, page).reduce((n, p) => n + p.panels.length, 0);
  $('#art').replaceChildren(...current.panels.map((panel, i) => panelButton(panel, start + i)));
  const head = document.createElement('strong');
  head.textContent = strings[current.footer + '.head'];
  const note = document.createElement(current.credit_url ? 'a' : 'span');
  if (current.credit_url) note.href = current.credit_url;
  note.textContent = strings[current.footer + '.note'];
  $('#note').replaceChildren(head, note);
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
  const [story, colors, texts] = await Promise.all([
    json(folder + 'dialogues.json'),
    json('./bible/palette.json'),
    Promise.all(languages.map((lang) => json(folder + 'translations/' + lang + '.json'))),
    document.fonts.load('700 100px Comic'),
  ]);
  book = story;
  palette = colors;
  translations = Object.fromEntries(languages.map((lang, i) => [lang, texts[i]]));
  measure.font = '700 100px Comic';
  const params = new URLSearchParams(location.search);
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
    preview.style.backgroundImage = 'url("' + artwork(art) + '")';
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
