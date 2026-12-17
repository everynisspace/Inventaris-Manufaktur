const API_URL = "https://script.google.com/macros/s/AKfycbwQJtfgUJYS63iyh3z_hUzOu1Ga7oYeu9NhjKsG80PO13p0aQhhpq39JFITX0dgbWA/exec";

const $ = s => document.querySelector(s);
const COLS = [['nama','Nama Barang'],['merek','Merek'],['spesifikasi','Spesifikasi'],['jumlah','Jumlah'],['satuan','Satuan'],
  ['lokasi','Lokasi'],['ruang','Ruang'],['kondisi','Kondisi'],['unit','Unit']];
const CATS = ['Satuan','Ruang','Lokasi','Unit'];
const FILTERS = ['ruang','lokasi','unit','kondisi'];
let items = [], settings = [], submit;

// h() selalu memakai textContent, sehingga input pengguna aman ditampilkan
function h(tag, props, ...kids) {
  const e = Object.assign(document.createElement(tag), props);
  e.append(...kids);
  return e;
}
const sum = a => a.reduce((t, x) => t + Number(x.jumlah || 0), 0);
const options = k => k === 'kondisi' ? ['Layak','Tidak Layak']
  : settings.filter(s => s.kategori.toLowerCase() === k).map(s => s.nama);
const badge = v => h('span', {className: 'badge' + (v === 'Layak' ? '' : ' no'), textContent: v});

function toast(msg, bad) {
  const t = $('#toast');
  t.textContent = msg; t.className = bad ? 'bad' : ''; t.hidden = false;
  clearTimeout(t.timer);
  t.timer = setTimeout(() => t.hidden = true, 5000);
}

async function api(action, data) {
  if (!navigator.onLine) throw new Error('Tidak ada koneksi internet');
  const c = new AbortController(), timer = setTimeout(() => c.abort(), 30000);
  try {
    // text/plain menghindari preflight CORS yang tidak didukung Apps Script
    const res = await fetch(data ? API_URL : API_URL + '?action=' + action, data
      ? {method: 'POST', headers: {'Content-Type': 'text/plain;charset=utf-8'}, body: JSON.stringify({action, ...data}), signal: c.signal}
      : {signal: c.signal});
    const json = await res.json().catch(() => { throw new Error('Respons server tidak valid. Periksa URL dan izin deployment'); });
    if (!json.success) throw new Error(json.message);
    return json.data;
  } catch (e) {
    if (e.name === 'AbortError') throw new Error('Server tidak merespons. Muat ulang untuk memastikan data tersimpan');
    throw e;
  } finally { clearTimeout(timer); }
}

async function load() {
  $('#loading').hidden = false;
  try {
    [items, settings] = await Promise.all([api('getItems'), api('getSettings')]);
    items.sort((a, b) => String(a.nama).localeCompare(String(b.nama), 'id'));
    render();
  } catch (e) { toast('Gagal memuat: ' + e.message, true); }
  finally { $('#loading').hidden = true; }
}

function filtered(box) {
  return items.filter(x => [...$(box).querySelectorAll('select')].every(s => !s.value || String(x[s.name]) === s.value));
}
function makeFilters(box, draw) {
  const old = Object.fromEntries([...$(box).querySelectorAll('select')].map(s => [s.name, s.value]));
  $(box).replaceChildren(...FILTERS.map(k => {
    const s = h('select', {name: k, ariaLabel: 'Filter ' + k, onchange: draw},
      new Option('Semua ' + k, ''), ...options(k).map(v => new Option(v)));
    s.value = options(k).includes(old[k]) ? old[k] : '';
    return s;
  }), h('button', {type: 'button', className: 'ghost', textContent: 'Reset Filter', onclick: () => {
    $(box).querySelectorAll('select').forEach(s => s.value = '');
    if (box === '#filters') $('#search').value = '';
    draw();
  }}));
}

function table(list, actions) {
  if (!list.length) return h('p', {className: 'card', textContent: items.length
    ? 'Tidak ada barang yang cocok. Ubah pencarian atau filter.' : 'Belum ada data. Tambahkan barang di menu Barang.'});
  const head = ['No', ...COLS.map(c => c[1]), ...(actions ? ['Aksi'] : [])];
  return h('table', {},
    h('thead', {}, h('tr', {}, ...head.map(t => h('th', {textContent: t})))),
    h('tbody', {}, ...list.map((x, i) => h('tr', {},
      h('td', {className: 'no', textContent: i + 1}),
      ...COLS.map(([k]) => {
        if (k === 'kondisi') return h('td', {className: k}, badge(x[k]));
        const td = h('td', {className: k, textContent: String(x[k] ?? '').trim() || '-'});
        td.dataset.label = COLS.find(c => c[0] === k)[1];
        if (k === 'jumlah') td.append(h('span', {className: 'mobile', textContent: ' ' + x.satuan}));
        return td;
      }),
      ...(actions ? [h('td', {className: 'aksi'},
        h('button', {className: 'ghost', textContent: 'Edit', onclick: () => editItem(x)}), ' ',
        h('button', {className: 'danger', textContent: 'Hapus', onclick: e => remove(e.target, 'deleteItem', x.id, x.nama)}))] : [])
    ))));
}

const drawItems = () => {
  const q = $('#search').value.toLowerCase();
  $('#table').replaceChildren(table(filtered('#filters').filter(x => `${x.nama} ${x.merek} ${x.spesifikasi}`.toLowerCase().includes(q)), true));
};
const drawReport = () => {
  const list = filtered('#rfilters');
  $('#summary').textContent = `Total barang: ${sum(list)} | Layak: ${sum(list.filter(x => x.kondisi === 'Layak'))} | Tidak Layak: ${sum(list.filter(x => x.kondisi !== 'Layak'))}`;
  $('#date').textContent = 'Tanggal Cetak: ' + new Date().toLocaleDateString('id-ID', {dateStyle: 'long'});
  $('#rtable').replaceChildren(table(list));
};

function render() {
  const good = sum(items.filter(x => x.kondisi === 'Layak')), total = sum(items);
  const rooms = [...new Set(items.map(x => x.ruang))];
  $('#stats').replaceChildren(...[['Total Barang', total], ['Barang Layak', good], ['Barang Tidak Layak', total - good], ['Total Ruang', rooms.length]]
    .map(([t, n]) => h('div', {className: 'card stat'}, t, h('b', {textContent: n}))));
  $('#rooms').replaceChildren(...rooms.map(r => {
    const n = sum(items.filter(x => x.ruang === r)), fill = h('div');
    fill.style.width = (total ? n / total * 100 : 0) + '%';
    return h('div', {}, `${r}: ${n}`, h('div', {className: 'track'}, fill));
  }));
  const p = total ? good / total * 100 : 0;
  $('#donut').style.background = total ? `conic-gradient(#16a34a ${p}%,#dc2626 0)` : '#E2E8F0';
  $('#legend').replaceChildren(badge('Layak'), ` ${good}  `, badge('Tidak Layak'), ` ${total - good}`);
  $('#recent').replaceChildren(...[...items].sort((a, b) => String(b.updatedAt).localeCompare(String(a.updatedAt))).slice(0, 5)
    .map(x => h('li', {}, h('span', {textContent: `${x.nama} (${x.ruang})`}), h('span', {textContent: `${x.jumlah} ${x.satuan}`}))));
  makeFilters('#filters', drawItems);
  makeFilters('#rfilters', drawReport);
  drawItems(); drawReport();
  $('#settings').replaceChildren(...CATS.map(k => h('div', {className: 'card'},
    h('h2', {textContent: k}),
    h('ul', {}, ...settings.filter(s => s.kategori === k).map(s => h('li', {},
      h('span', {textContent: s.nama}),
      h('span', {},
        h('button', {className: 'ghost', textContent: 'Edit', onclick: () => editSetting(k, s)}), ' ',
        h('button', {className: 'danger', textContent: 'Hapus', onclick: e => remove(e.target, 'deleteSetting', s.id, s.nama)}))))),
    h('p', {}, h('button', {textContent: '+ Tambah ' + k, onclick: () => editSetting(k)})))));
}

function openModal(title, fields, action, extra) {
  $('#mtitle').textContent = title;
  $('#err').textContent = '';
  $('#fields').replaceChildren(...fields);
  submit = () => api(action, {...extra, ...Object.fromEntries(new FormData($('#modal form')))});
  $('#modal').showModal();
}
function editItem(x) {
  const field = (k, label) => {
    let input;
    if (['satuan','ruang','lokasi','unit','kondisi'].includes(k))
      input = h('select', {name: k, required: true}, new Option('Pilih ' + label, ''), ...options(k).map(v => new Option(v)));
    else if (k === 'spesifikasi') input = h('textarea', {name: k, maxLength: 500});
    else input = h('input', {name: k, required: k !== 'merek', ...(k === 'jumlah' ? {type: 'number', min: 0, step: 1} : {maxLength: 200})});
    input.value = x?.[k] ?? '';
    return h('label', {}, label, input);
  };
  // ID dibuat sekali per form agar klik Simpan ulang tidak menggandakan barang
  openModal(x ? 'Edit Barang' : 'Tambah Barang', COLS.map(c => field(...c)),
    x ? 'updateItem' : 'addItem', {id: x?.id || crypto.randomUUID()});
}
function editSetting(k, s) {
  openModal((s ? 'Edit ' : 'Tambah ') + k, [h('label', {}, 'Nama pilihan', h('input', {name: 'nama', required: true, value: s?.nama || ''}))],
    s ? 'updateSetting' : 'addSetting', {id: s?.id, kategori: k});
}
async function remove(button, action, id, name) {
  if (!confirm(`Hapus "${name}"?`)) return;
  button.disabled = true;
  try { await api(action, {id}); toast('Berhasil dihapus'); await load(); }
  catch (e) { toast(e.message, true); }
  finally { button.disabled = false; }
}

$('#modal form').onsubmit = async e => {
  e.preventDefault();
  const b = $('#save');
  b.disabled = true; b.textContent = 'Menyimpan…';
  try { await submit(); $('#modal').close(); toast('Berhasil disimpan'); await load(); }
  catch (err) { $('#err').textContent = err.message; }
  finally { b.disabled = false; b.textContent = 'Simpan'; }
};
$('#cancel').onclick = () => $('#modal').close();
$('#add').onclick = () => editItem();
$('#search').oninput = drawItems;
$('#reload').onclick = load;
$('#print').onclick = () => window.print();
window.addEventListener('offline', () => toast('Koneksi internet terputus', true));

function route() {
  const page = ['barang','laporan','setting'].includes(location.hash.slice(1)) ? location.hash.slice(1) : 'dashboard';
  document.querySelectorAll('section').forEach(s => s.classList.toggle('on', s.id === page));
  document.querySelectorAll('nav a').forEach(a => a.classList.toggle('on', a.hash === '#' + page));
  $('#title').textContent = page[0].toUpperCase() + page.slice(1);
}
window.addEventListener('hashchange', route);
route();
window.lucide?.createIcons();
load();