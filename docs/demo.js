'use strict';

/** @param {string} selector */
function $(selector) {
  const node = document.querySelector(selector);
  if (!(node instanceof HTMLElement)) throw Error(selector);
  return node;
}
const sv = document.documentElement.lang === 'sv';
const audio = new Audio();
const play = $('#play');
const seek = /** @type {HTMLInputElement} */ ($('#seek'));
const share = $('#share');
const copy = $('#copy');
const field = /** @type {HTMLInputElement} */ ($('#url'));
const buttons = [$('#podcast'), $('#reels')];
const preferred = new URLSearchParams(location.search).get('preset');
let preset = preferred === 'reels' ? 'reels' : 'podcast';
let frame = 0;
let preview = true;

/** @param {string} name */
function select(name) {
  preset = name;
  for (const button of buttons) {
    button.setAttribute('aria-pressed', String(button.id === name));
  }
  const query = name === 'reels' ? '?preset=reels' : '';
  const locale = new URL(sv ? './' : 'sv/', document.baseURI);
  locale.search = query;
  $('#language').setAttribute('href', locale.href);
  const link = new URL(sv ? 'sv/' : './', document.baseURI);
  link.search = query;
  if (location.origin === link.origin && location.protocol === 'https:') {
    history.replaceState(null, '', link.href);
  }
  $('#srt').setAttribute('href', 'https://github.com/delarc0/resolve-whisper/blob/main/examples/' + name + '.srt');
  $('#srt').textContent = (name === 'reels' ? 'Reels' : 'Podcast') + ' SRT';
  $('#notice').textContent = '';
  field.hidden = true;
  show(preview ? 1.50 : audio.currentTime);
}

/** @param {number} t */
function show(t) {
  seek.value = String(t);
  $('.deck').style.setProperty('--time', (100 * t / +seek.max) + '%');
  $('output').textContent = t.toFixed(2) + ' s';
  let text = '';
  for (const button of buttons) {
    for (const block of button.querySelectorAll('i')) {
      const active = button.id === preset && t >= Number(block.dataset.start) && t < Number(block.dataset.end);
      block.classList.toggle('current', active);
      if (active) text = block.textContent || '';
    }
  }
  if ($('#caption').textContent !== text) $('#caption').textContent = text;
}

function tick() {
  show(audio.currentTime);
  if (!audio.paused) frame = requestAnimationFrame(tick);
}

function transport() {
  cancelAnimationFrame(frame);
  play.classList.toggle('active', !audio.paused);
  play.textContent = (audio.paused ? play.dataset.play : play.dataset.pause) || '';
  if (!preview) tick();
}

function fallback() {
  audio.pause();
  $('#player').hidden = true;
  $('#fallback').hidden = false;
  copy.hidden = share.hidden = true;
}

async function toggle() {
  if (!audio.paused) return audio.pause();
  if (preview || audio.ended || audio.currentTime >= Number(seek.max)) audio.currentTime = 0;
  preview = false;
  try {
    await audio.play();
  } catch (error) {
    if (!(error instanceof DOMException && error.name === 'AbortError')) fallback();
  }
}

/** @param {boolean} native */
async function send(native) {
  const url = new URL(sv ? 'sv/' : './', document.baseURI);
  if (preset === 'reels') url.searchParams.set('preset', 'reels');
  try {
    if (native) {
      await navigator.share({ title: document.title, url: url.href });
      return;
    }
    await navigator.clipboard.writeText(url.href);
    $('#notice').textContent = sv ? 'Länken har kopierats.' : 'Link copied.';
  } catch (error) {
    if (error instanceof DOMException && error.name === 'AbortError') return;
    field.hidden = false;
    field.value = url.href;
    field.focus();
    field.select();
  }
}

async function setup() {
  const [response, clip] = await Promise.all([fetch('sample.json'), fetch('swedish.wav')]);
  if (!response.ok || !clip.ok) return fallback();
  /** @type {{duration: number, peaks: number[], reels: [number, number, string][], podcast: [number, number, string][]}} */
  const data = await response.json();
  for (const button of buttons) {
    for (const [start, end, text] of data[button.id === 'reels' ? 'reels' : 'podcast']) {
      const block = document.createElement('i');
      block.textContent = text;
      block.dataset.start = String(start);
      block.dataset.end = String(end);
      block.style.left = start / data.duration * 100 + '%';
      block.style.width = (end - start) / data.duration * 100 + '%';
      if (end - start < 0.4) block.className = 'tight';
      button.querySelector('span')?.append(block);
    }
    button.onclick = () => select(button.id);
  }
  const canvas = /** @type {HTMLCanvasElement} */ ($('canvas'));
  const ctx = canvas.getContext('2d');
  if (!ctx) return fallback();
  ctx.fillStyle = '#63eeb1';
  const step = canvas.width / data.peaks.length;
  data.peaks.forEach((v, i) => {
    const height = Math.max(2, 100 * Math.pow(v / 100, 0.66));
    ctx.fillRect(i * step, (100 - height) / 2, step - 0.6, height);
  });
  seek.max = String(data.duration);
  seek.oninput = () => {
    preview = false;
    audio.currentTime = +seek.value;
    show(audio.currentTime);
  };
  share.onclick = () => send(true);
  copy.onclick = () => send(false);
  play.onclick = $('#screen').onclick = toggle;
  audio.onplay = audio.onpause = audio.onended = transport;
  audio.onerror = fallback;
  // Buffer the 120 KB excerpt so scrubbing also works without byte-range responses.
  audio.src = URL.createObjectURL(await clip.blob());
  select(preset);
  transport();
  $('#fallback').hidden = true;
  share.hidden = typeof navigator.share !== 'function';
  copy.hidden = $('#player').hidden = false;
}
setup().catch(fallback);
