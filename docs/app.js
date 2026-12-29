'use strict';
const DEPOT = 'hbenguemalet/Excel_Melorata', BRANCHE = 'main';
const API = `https://api.github.com/repos/${DEPOT}/contents/`;
const DELAI_ENVOI = 15000;           // regroupe les notes : un seul envoi après 15 s sans rien toucher

// ------------------------------------------------------------------ outils
const $ = s => document.querySelector(s);
function el(tag, props = {}, ...enfants) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (v === undefined || v === null || v === false) continue;
    if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v === true ? '' : v);
  }
  e.append(...enfants.flat().filter(x => x !== null && x !== undefined && x !== false));
  return e;
}
const lire = (k, d) => { try { return JSON.parse(localStorage.getItem('notes.' + k)) ?? d; } catch { return d; } };
const ecrire = (k, v) => localStorage.setItem('notes.' + k, JSON.stringify(v));
// Même règle que cle() dans bot_musique.py
const cle = t => {
  const brut = String(t).trim().toLowerCase();
  return brut.normalize('NFKD').replace(/[^a-z0-9]/g, '') || brut;
};
const cleArtiste = t => cle(String(t).replace(/[[\]:*?/\\]/g, '').trim().slice(0, 31));
const fr = (n, d = 2) => n.toLocaleString('fr-FR', { maximumFractionDigits: d });
const moyenne = l => l.length ? l.reduce((a, b) => a + b, 0) / l.length : null;
const moyAlbum = a => moyenne(a.sons.filter(s => s.note !== null).map(s => s.note));
const nbNotes = a => a.sons.filter(s => s.note !== null).length;
const couleur = n => n >= 9 ? '#36b336' : n >= 8 ? '#92d050' : n >= 7 ? '#ade255' : n >= 5.5 ? '#ffff00' : n >= 4 ? '#ffc000' : '#ff6b5e';
const pastille = (n, classe = '') => n === null
  ? el('span', { class: `note vide ${classe}` }, '–')
  : el('span', { class: `note ${classe}`, style: `background:${couleur(n)}` }, fr(n));

// ------------------------------------------------------------------ données : CSV du dépôt + mes modifs locales
function csv(txt) {
  const lignes = [], t = txt.replace(/^\uFEFF/, '');
  let l = [], c = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const x = t[i];
    if (q) { if (x !== '"') c += x; else if (t[i + 1] === '"') { c += x; i++; } else q = false; }
    else if (x === '"') q = true;
    else if (x === ';') { l.push(c); c = ''; }
    else if (x === '\n') { l.push(c); lignes.push(l); l = []; c = ''; }
    else if (x !== '\r') c += x;
  }
  if (c || l.length) { l.push(c); lignes.push(l); }
  const h = lignes.shift() || [];
  return lignes.map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}
const num = v => v === '' || v === undefined ? null : Number(v.replace(',', '.'));

function base() {
  const b = lire('csv', null);
  if (!b) return [];
  const artistes = new Map(csv(b.dim_artiste).map(a => [a.artiste_id, a.artiste]));
  const albums = new Map(csv(b.dim_album).map(a => [a.album_id, {
    artiste: artistes.get(a.artiste_id), titre: a.album, annee: num(a.annee), style: a.style, sons: [],
  }]));
  for (const s of csv(b.fait_son)) albums.get(s.album_id)?.sons.push({
    titre: s.titre, note: num(s.note), featuring: s.featuring, favori: s.favori === '1',
  });
  return [...albums.values()];
}

const memeAlbum = (a, ev) => cleArtiste(a.artiste) === cleArtiste(ev.artiste) && cle(a.titre) === cle(ev.album);
function trouverSon(albums, ev) {
  const c = albums.filter(a => memeAlbum(a, ev));
  const a = c.find(a => a.titre === ev.album && a.sons.length === ev.nb_titres) || c.find(a => a.sons.length === ev.nb_titres) || c[0];
  if (!a) return null;
  const s = a.sons[ev.piste - 1];
  return s && cle(s.titre) === cle(ev.titre) ? s : a.sons.find(s => cle(s.titre) === cle(ev.titre)) || null;
}
const dejaFait = (albums, ev) => {
  if (ev.type === 'album') return albums.some(a => memeAlbum(a, ev));
  const s = trouverSon(albums, ev);
  return !!s && s.note === ev.note && s.favori === ev.favori;
};
const evenementsLocaux = () => [...lire('envoyes', []), ...lire('lots', []).flatMap(l => l.evenements), ...lire('file', [])];

let ALBUMS = [];
// Retrouve l'orthographe de l'Excel (« Patti LaBelle » → « Pati Labelle »), comme trouver_feuille() du bot
function artisteExcel(nom) {
  const x = cleArtiste(nom);
  let best = nom, score = 0.85;
  for (const n of new Set(ALBUMS.map(a => a.artiste))) {
    const y = cleArtiste(n);
    if (x === y) return n;
    let l = Array(y.length + 1).fill(0);          // plus longue sous-suite commune
    for (const c of x) { const m = [0]; for (let j = 1; j <= y.length; j++) m[j] = c === y[j - 1] ? l[j - 1] + 1 : Math.max(l[j], m[j - 1]); l = m; }
    const ratio = 2 * l[y.length] / (x.length + y.length);
    if (ratio >= score) { score = ratio; best = n; }
  }
  return best;
}
function construire() {
  const albums = base();
  for (const ev of evenementsLocaux()) {
    if (ev.type === 'album') {
      if (!albums.some(a => memeAlbum(a, ev))) albums.push({
        artiste: ev.artiste, titre: ev.album, annee: ev.annee, style: ev.genre,
        sons: ev.titres.map(t => ({ titre: t.titre, featuring: t.featuring, note: null, favori: false })),
      });
    } else {
      const s = trouverSon(albums, ev);
      if (s) { s.note = ev.note; s.favori = ev.favori; }
    }
  }
  const vus = {};
  for (const a of albums) {
    const k = `${cleArtiste(a.artiste)}|${cle(a.titre)}`;
    vus[k] = (vus[k] || 0) + 1;
    a.id = encodeURIComponent(`${k}|${vus[k]}`);
  }
  ALBUMS = albums;
}

// ------------------------------------------------------------------ GitHub
const entetes = accept => {
  const h = { Accept: accept }, j = lire('jeton', '');
  if (j) h.Authorization = `Bearer ${j}`;
  return h;
};

async function charger() {
  const noms = ['dim_artiste', 'dim_album', 'fait_son'];
  const r = await Promise.all(noms.map(n => fetch(`${API}powerbi/${n}.csv?ref=${BRANCHE}`,
    { headers: entetes('application/vnd.github.raw+json'), cache: 'no-store' })));
  const ko = r.find(x => !x.ok);
  if (ko) throw new Error(ko.status === 401 ? 'Jeton GitHub refusé ou expiré : vois Réglages' : `Lecture GitHub impossible (${ko.status})`);
  const t = await Promise.all(r.map(x => x.text()));
  ecrire('csv', Object.fromEntries(noms.map((n, i) => [n, t[i]])));
  const b = base();
  ecrire('envoyes', lire('envoyes', []).filter(ev => !dejaFait(b, ev)));   // le bot les a écrites : plus besoin de les garder
  construire();
}

const b64 = txt => {
  let s = '';
  for (const o of new TextEncoder().encode(txt)) s += String.fromCharCode(o);
  return btoa(s);
};

let minuterie, envoiEnCours = false, message = '';
function planifier() { clearTimeout(minuterie); minuterie = setTimeout(envoyer, DELAI_ENVOI); etat(); }

async function envoyer() {
  clearTimeout(minuterie);
  if (envoiEnCours || !lire('jeton', '')) return etat();
  const file = lire('file', []);
  if (file.length) {                 // le lot est enregistré avant l'envoi : rien n'est perdu si l'appli se ferme
    ecrire('lots', [...lire('lots', []), { id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`, evenements: file }]);
    ecrire('file', []);
  }
  if (!lire('lots', []).length) return etat();
  envoiEnCours = true; message = ''; etat();
  try {
    for (let lot; (lot = lire('lots', [])[0]);) {
      let r;
      for (let essai = 0; essai < 4; essai++) {
        r = await fetch(`${API}notes_mobile/attente/${lot.id}.json`, {
          method: 'PUT', keepalive: true, headers: entetes('application/vnd.github+json'),
          body: JSON.stringify({ message: 'Envoi depuis le téléphone', branch: BRANCHE, content: b64(JSON.stringify({ evenements: lot.evenements }, null, 1)) }),
        });
        if (r.status !== 409) break;   // 409 : le bot publiait au même moment
        await new Promise(ok => setTimeout(ok, 1500 * (essai + 1)));
      }
      if (!r.ok && r.status !== 422) { // 422 : ce lot est déjà arrivé lors d'un essai précédent
        throw new Error(r.status === 401 ? 'Jeton GitHub refusé ou expiré : vois Réglages'
          : r.status === 403 || r.status === 404 ? 'Le jeton n’a pas le droit d’écrire : vois Réglages' : `Envoi refusé (${r.status})`);
      }
      const maintenant = Date.now();
      ecrire('envoyes', [...lire('envoyes', []), ...lot.evenements.map(e => ({ ...e, envoye: maintenant }))]);
      ecrire('lots', lire('lots', []).filter(l => l.id !== lot.id));
    }
    for (const s of [60, 120, 240]) setTimeout(() => actualiser(), s * 1000);
  } catch (e) {
    message = e instanceof TypeError ? 'Pas de connexion' : e.message;
  } finally { envoiEnCours = false; etat(); }
  if (!message && lire('file', []).length) planifier();
}

const RETARD = 30 * 60 * 1000;
const enRetard = () => lire('envoyes', []).filter(e => Date.now() - e.envoye > RETARD);
function etat() {
  const n = lire('file', []).length + lire('lots', []).reduce((s, l) => s + l.evenements.length, 0);
  const b = $('#etat');
  b.textContent = envoiEnCours ? 'Envoi…'
    : n && !lire('jeton', '') ? `${n} à envoyer · connecte GitHub dans Réglages`
    : message ? `${message}${n ? ` · ${n} à envoyer` : ''}`
    : n ? `${n} à envoyer · envoyer maintenant`
    : enRetard().length ? `${enRetard().length} pas encore dans l’Excel · voir` : '';
  b.hidden = !b.textContent;
}
$('#etat').addEventListener('click', () => {
  if (!lire('jeton', '') || /Réglages|voir$/.test($('#etat').textContent)) location.hash = '#/reglages';
  else envoyer();
});

function ajouterEvenement(ev) {
  if (ev.type === 'note') {          // une nouvelle note remplace la précédente du même titre
    const autre = e => !(e.type === 'note' && e.piste === ev.piste && e.nb_titres === ev.nb_titres && e.titre === ev.titre && memeAlbum({ artiste: e.artiste, titre: e.album }, ev));
    ecrire('file', lire('file', []).filter(autre));
    ecrire('envoyes', lire('envoyes', []).filter(autre));
  }
  ecrire('file', [...lire('file', []), { ...ev, le: new Date().toISOString() }]);
  construire();
  planifier();
}

async function actualiser() {
  try { await charger(); if (!message.startsWith('Le jeton')) message = ''; }
  catch (e) { message = e instanceof TypeError ? 'Hors connexion' : e.message; }
  etat();
  if (!$('#feuille').open && !/ajouter|reglages/.test(location.hash)) afficher(true);
}

// ------------------------------------------------------------------ Apple Music
function apple(endpoint, params) {
  return new Promise((ok, ko) => {
    const url = `https://itunes.apple.com/${endpoint}?${new URLSearchParams({ country: 'fr', ...params })}`;
    const f = el('iframe', { sandbox: 'allow-scripts', hidden: true, src: `jsonp.html#${encodeURIComponent(url)}` });
    const fin = (g, v) => { removeEventListener('message', recu); clearTimeout(t); f.remove(); g(v); };
    const recu = e => {
      if (e.source !== f.contentWindow) return;
      if (Array.isArray(e.data?.resultats)) fin(ok, e.data.resultats); else fin(ko, new Error('Apple Music ne répond pas'));
    };
    const t = setTimeout(() => fin(ko, new Error('Apple Music ne répond pas')), 15000);
    addEventListener('message', recu);
    document.body.append(f);
  });
}
// Mêmes nettoyages que bot_musique.py
const RE_FEAT = /\s*[([](?:feat\.?|ft\.?|featuring|with|avec)\s+([^)\]]+)[)\]]/gi;
const nettoyerAlbum = n => n.replace(/\s+-\s+(Single|EP)$/, '').trim();
const separer = t => t.split(/,|&| et | and | x /).map(x => x.trim()).filter(Boolean);
function pistesApple(res, artiste) {
  return res.filter(t => t.wrapperType === 'track' && t.kind === 'song')
    .sort((a, b) => (a.discNumber || 1) - (b.discNumber || 1) || (a.trackNumber || 0) - (b.trackNumber || 0))
    .map(t => {
      let feat = [...t.trackName.matchAll(RE_FEAT)].map(m => m[1].trim()).join(', ');
      if (!feat && cle(t.artistName || '') !== cle(artiste)) feat = separer(t.artistName || '').filter(a => cle(a) !== cle(artiste)).join(', ');
      return { titre: t.trackName.replace(RE_FEAT, '').trim(), featuring: feat || null };
    });
}

// ------------------------------------------------------------------ écrans
const FILTRES = {
  tous: ['Tous', () => true],
  cours: ['En cours', a => nbNotes(a) > 0 && nbNotes(a) < a.sons.length],
  noter: ['À noter', a => nbNotes(a) === 0],
  notes: ['Notés', a => a.sons.length > 0 && nbNotes(a) === a.sons.length],
};
const recherche = { texte: '', filtre: 'tous', ajout: '', resultats: null };

const ligneAlbum = (a, rang) => el('li', {}, el('a', { class: 'ligne', href: `#/album/${a.id}` },
  rang && el('span', { class: 'rang' }, String(rang)),
  el('span', { class: 'texte' }, el('strong', {}, a.titre),
    el('small', {}, [a.artiste, a.annee, `${nbNotes(a)}/${a.sons.length}`].filter(Boolean).join(' · '))),
  pastille(moyAlbum(a))));

function vueAlbums() {
  const liste = el('ul', { class: 'liste' }), compte = el('p', { class: 'doux', role: 'status' });
  const maj = () => {
    const q = recherche.texte.trim() ? cle(recherche.texte) : '';
    const r = ALBUMS.filter(FILTRES[recherche.filtre][1]).filter(a => !q || cle(a.artiste + a.titre).includes(q) || cle(a.titre).includes(q));
    liste.replaceChildren(...r.map(a => ligneAlbum(a)));
    compte.textContent = ALBUMS.length ? `${r.length} album${r.length > 1 ? 's' : ''}` : 'Chargement de tes albums…';
  };
  const filtres = Object.entries(FILTRES).map(([k, [nom]]) => el('button', {
    type: 'button', 'aria-pressed': String(k === recherche.filtre),
    onclick: e => {
      recherche.filtre = k;
      filtres.forEach(b => b.setAttribute('aria-pressed', String(b === e.currentTarget)));
      maj();
    },
  }, nom));
  maj();
  return [el('h1', {}, 'Mes albums'),
    el('input', { id: 'q', type: 'search', placeholder: 'Artiste ou album', 'aria-label': 'Chercher dans mes albums', value: recherche.texte, oninput: e => { recherche.texte = e.target.value; maj(); } }),
    el('div', { class: 'filtres' }, filtres), compte, liste];
}

function vueAlbum(id) {
  const a = ALBUMS.find(x => x.id === id);
  if (!a) return [el('a', { class: 'retour', href: '#/albums' }, '← Albums'), el('p', {}, ALBUMS.length ? 'Album introuvable.' : 'Chargement…')];
  return [el('a', { class: 'retour', href: '#/albums' }, '← Albums'),
    el('div', { class: 'tete' }, el('div', {}, el('h1', {}, a.titre)), pastille(moyAlbum(a))),
    el('p', { class: 'doux' }, [a.artiste, a.annee, a.style, `${nbNotes(a)}/${a.sons.length} notés`].filter(Boolean).join(' · ')),
    el('ul', { class: 'liste' }, a.sons.map((s, i) => el('li', {}, el('button', { type: 'button', class: 'ligne', onclick: () => ouvrirNote(id, i) },
      el('span', { class: 'rang' }, String(i + 1)),
      el('span', { class: 'texte' }, el('strong', {}, s.titre, s.favori && el('span', { class: 'etoile', 'aria-label': 'favori' }, ' ★')), s.featuring && el('small', {}, s.featuring)),
      pastille(s.note)))))];
}

function ouvrirNote(id, i) {
  const a = ALBUMS.find(x => x.id === id), s = a.sons[i], d = $('#feuille');
  let note = s.note, favori = s.favori;
  const valider = suivant => {
    if (note !== s.note || favori !== s.favori) ajouterEvenement({
      type: 'note', artiste: a.artiste, album: a.titre, nb_titres: a.sons.length, piste: i + 1, titre: s.titre, note, favori,
    });
    if (suivant && i + 1 < a.sons.length) ouvrirNote(id, i + 1); else d.close();
  };
  const dessiner = () => {
    const ent = note === null ? null : Math.floor(note), q = note === null ? null : note - ent;
    const bouton = (txt, actif, clic, off) => el('button', { type: 'button', 'aria-pressed': String(actif), disabled: off, onclick: () => { clic(); dessiner(); } }, txt);
    d.replaceChildren(
      el('h2', {}, s.titre),
      el('p', { class: 'doux' }, `${a.titre} · titre ${i + 1} sur ${a.sons.length}`),
      pastille(note, 'choisie'),
      el('div', { class: 'grille' },
        Array.from({ length: 11 }, (_, n) => bouton(String(n), ent === n, () => { note = n; })),
        el('button', { type: 'button', 'aria-label': 'Favori', 'aria-pressed': String(favori), onclick: () => { favori = !favori; dessiner(); } }, favori ? '★' : '☆')),
      el('div', { class: 'grille quarts' }, [0, .25, .5, .75].map(x => bouton(x ? `+ ${fr(x)}` : 'pile', q === x, () => { note = ent + x; }, note === null || (ent === 10 && x > 0)))),
      el('div', { class: 'bas' },
        el('button', { type: 'button', disabled: note === null, onclick: () => { note = null; dessiner(); } }, 'Effacer'),
        el('button', { type: 'button', onclick: () => valider(false) }, 'OK'),
        i + 1 < a.sons.length && el('button', { type: 'button', class: 'fort', onclick: () => valider(true) }, 'Titre suivant')));
  };
  dessiner();
  if (!d.open) d.showModal();
}
$('#feuille').addEventListener('close', () => afficher(true));
$('#feuille').addEventListener('click', e => { if (e.target === e.currentTarget) e.currentTarget.close(); });

function vueAjouter() {
  const info = el('p', { class: 'doux', role: 'status' }), liste = el('ul', { class: 'liste' });
  const existe = r => ALBUMS.find(a => memeAlbum(a, { artiste: artisteExcel(r.artistName), album: nettoyerAlbum(r.collectionName) }));
  const montrer = () => {
    const res = recherche.resultats;
    if (!res) return;
    info.textContent = res.length ? '' : 'Aucun album trouvé.';
    liste.replaceChildren(...res.map(r => {
      const deja = existe(r);
      return el('li', {}, el('button', { type: 'button', class: 'ligne', onclick: () => deja ? (location.hash = `#/album/${deja.id}`) : ajouter(r) },
        el('img', { src: r.artworkUrl100, alt: '', loading: 'lazy' }),
        el('span', { class: 'texte' }, el('strong', {}, r.collectionName),
          el('small', {}, [r.artistName, (r.releaseDate || '').slice(0, 4), `${r.trackCount} titres`].filter(Boolean).join(' · '))),
        el('span', { class: 'doux' }, deja ? 'Ouvrir' : 'Ajouter')));
    }));
  };
  const ajouter = async r => {
    info.textContent = `Ajout de ${r.collectionName}…`;
    try {
      const titres = pistesApple(await apple('lookup', { id: r.collectionId, entity: 'song', limit: 200 }), r.artistName);
      if (!titres.length) throw new Error('Apple Music ne donne pas les titres de cet album');
      const ev = { type: 'album', artiste: artisteExcel(r.artistName), album: nettoyerAlbum(r.collectionName), annee: Number((r.releaseDate || '').slice(0, 4)) || null, genre: r.primaryGenreName || null, titres };
      if (!existe(r)) ajouterEvenement(ev);
      location.hash = `#/album/${existe(r).id}`;
    } catch (e) { info.textContent = e.message; }
  };
  const chercher = async e => {
    e.preventDefault();
    if (!recherche.ajout.trim()) return;
    document.activeElement?.blur();
    info.textContent = 'Recherche…'; liste.replaceChildren();
    try {
      const lien = recherche.ajout.match(/music\.apple\.com\/\S*?\/album\/(?:[^/\s]+\/)?(\d+)/);
      recherche.resultats = (await (lien ? apple('lookup', { id: lien[1] })
        : apple('search', { term: recherche.ajout, entity: 'album', limit: 40 }))).filter(r => r.collectionName && r.artistName);
      montrer();
    } catch (err) { info.textContent = `${err.message}. Réessaie dans une minute, ou colle ici le lien de l’album copié depuis Apple Music.`; }
  };
  montrer();
  return [el('h1', {}, 'Ajouter un album'),
    el('form', { onsubmit: chercher },
      el('input', { id: 'qa', type: 'search', enterkeyhint: 'search', placeholder: 'Artiste, album ou lien Apple Music', 'aria-label': 'Chercher sur Apple Music', value: recherche.ajout, oninput: e => { recherche.ajout = e.target.value; } }),
      el('div', { class: 'actions' }, el('button', { class: 'fort' }, 'Chercher sur Apple Music'))),
    info, liste];
}

function vueTops() {
  const notes = ALBUMS.filter(a => moyAlbum(a) !== null), art = new Map();
  for (const a of notes) art.set(a.artiste, [...(art.get(a.artiste) || []), moyAlbum(a)]);
  const artistes = [...art].map(([nom, m]) => ({ nom, n: m.length, m: moyenne(m) })).sort((a, b) => b.m - a.m).slice(0, 20);
  return [el('h1', {}, 'Tops'), el('h2', {}, 'Albums'),
    el('ul', { class: 'liste' }, [...notes].sort((a, b) => moyAlbum(b) - moyAlbum(a)).slice(0, 20).map((a, i) => ligneAlbum(a, i + 1))),
    el('h2', {}, 'Artistes'),
    el('ul', { class: 'liste' }, artistes.map((a, i) => el('li', {}, el('div', { class: 'ligne' }, el('span', { class: 'rang' }, String(i + 1)),
      el('span', { class: 'texte' }, el('strong', {}, a.nom), el('small', {}, `${a.n} album${a.n > 1 ? 's' : ''} noté${a.n > 1 ? 's' : ''}`)), pastille(a.m)))))];
}

function vueReglages() {
  const jeton = lire('jeton', ''), retard = enRetard();
  const [proprio, nom] = DEPOT.split('/');
  const creer = `https://github.com/settings/personal-access-tokens/new?${new URLSearchParams({ name: 'Appli notes', target_name: proprio, expires_in: '365', contents: 'write' })}`;
  const champ = el('input', { id: 'jeton', type: 'password', autocomplete: 'off', placeholder: 'github_pat_…', 'aria-label': 'Jeton GitHub' });
  const info = el('p', { role: 'status' }, jeton ? 'Téléphone connecté à GitHub.' : 'Pas encore connecté.');
  return [el('h1', {}, 'Réglages'), info,
    retard.length > 0 && el('div', {}, el('h2', {}, 'Pas encore dans l’Excel'),
      el('p', { class: 'doux' }, 'Envoyé il y a plus de 30 minutes, mais l’Excel affiche autre chose. Soit le bot a échoué, soit tu as changé la note sur ton PC.'),
      el('ul', { class: 'liste' }, retard.map(e => el('li', {}, el('div', { class: 'ligne' }, el('span', { class: 'texte' }, el('strong', {}, e.titre || e.album), el('small', {}, `${e.artiste} · ${e.album}`)), e.type === 'note' && pastille(e.note))))),
      el('div', { class: 'actions' },
        el('button', { type: 'button', class: 'fort', onclick: () => {
          ecrire('envoyes', lire('envoyes', []).filter(e => Date.now() - e.envoye <= RETARD));
          ecrire('file', [...retard.map(({ envoye, ...e }) => e), ...lire('file', [])]);
          envoyer(); afficher();
        } }, 'Renvoyer'),
        el('button', { type: 'button', onclick: () => {
          ecrire('envoyes', lire('envoyes', []).filter(e => Date.now() - e.envoye <= RETARD));
          construire(); etat(); afficher();
        } }, 'Garder l’Excel'))),
    el('h2', {}, 'Envoyer vers Melorata'),
    el('ol', {}, el('li', {}, el('a', { href: `https://github.com/${DEPOT}/raw/${BRANCHE}/Artistes.xlsx`, target: '_blank', rel: 'noopener' }, 'Télécharge l’Excel à jour')),
      el('li', {}, el('a', { href: 'https://melorata.com/import', target: '_blank', rel: 'noopener' }, 'Ouvre l’import Melorata'), ' et choisis ce fichier.')),
    el('p', { class: 'doux' }, 'Tes dernières notes y sont quelques minutes après leur envoi.'),
    el('h2', {}, jeton ? 'Changer le jeton' : 'Connecter GitHub'),
    el('ol', {}, el('li', {}, el('a', { href: creer, target: '_blank', rel: 'noopener' }, 'Crée un jeton GitHub')),
      el('li', {}, `Dans « Repository access », choisis « Only select repositories » puis ${nom}.`),
      el('li', {}, 'Dans « Permissions », vérifie que « Contents » est sur « Read and write ».'),
      el('li', {}, 'Génère le jeton, copie-le et colle-le ici.')),
    el('form', { onsubmit: async e => {
      e.preventDefault();
      const v = champ.value.trim();
      if (!v) return;
      const ancien = lire('jeton', '');
      ecrire('jeton', v); info.textContent = 'Vérification…';
      try { await charger(); message = ''; await envoyer(); afficher(); }
      catch (err) { ecrire('jeton', ancien); info.textContent = err instanceof TypeError ? 'Pas de connexion' : 'GitHub refuse ce jeton. Vérifie que tu l’as copié en entier.'; }
      etat();
    } }, champ, el('div', { class: 'actions' }, el('button', { class: 'fort' }, 'Enregistrer'),
      jeton && el('button', { type: 'button', onclick: () => { ecrire('jeton', ''); etat(); afficher(); } }, 'Déconnecter'))),
    el('p', { class: 'doux' }, 'Le jeton reste dans ce téléphone et n’est envoyé qu’à GitHub.')];
}

function afficher(garder) {
  const [, page = 'albums', id] = location.hash.split('/');
  const y = scrollY, q = document.activeElement?.id === 'q';
  if (garder === true && q) return;          // ne pas couper une recherche en cours
  const vue = { albums: vueAlbums, album: () => vueAlbum(id), ajouter: vueAjouter, tops: vueTops, reglages: vueReglages }[page] || vueAlbums;
  $('#vue').replaceChildren(...vue().filter(Boolean));
  for (const a of document.querySelectorAll('#nav a')) {
    if (a.hash === `#/${page === 'album' ? 'albums' : page}`) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current');
  }
  scrollTo(0, garder === true ? y : 0);
}

addEventListener('hashchange', () => { if ($('#feuille').open) $('#feuille').close(); afficher(); });
addEventListener('online', envoyer);
document.addEventListener('visibilitychange', () => { envoyer(); if (!document.hidden) actualiser(); });
construire(); afficher(); etat(); envoyer(); actualiser();
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
