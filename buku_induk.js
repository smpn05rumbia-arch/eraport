/* =====================================================================
   BUKU INDUK SISWA - modul LONTARA 5 Rumbia (khusus operator/admin)
   Dimuat sebelum app.js; memakai fungsi bersama dari app.js saat dijalankan.
   ===================================================================== */
const BI = {
  dimuat: false, memuat: false, galat: null,
  siswa: [], semester: [], pengaturan: {},
  cari: '', status: 'aktif', rinci: 'ALL', akhir: 'ALL', kelas: 'ALL', tahun: 'ALL',
  buka: null, bagian: 'biodata', detail: null, draf: {}
};

const BI_STATUS = {
  aktif: ['Aktif', 'ok'], perlu_konfirmasi: ['Perlu dikonfirmasi', 'warn'], lulus: ['Lulus', 'tag'],
  pindah: ['Pindah', 'wait'], keluar: ['Keluar', 'wait'], dibatalkan: ['Dibatalkan', 'err']
};
const biOrtu = (x, nm) => [
  ['nama_' + x, 'Nama ' + nm], ['nik_' + x, 'NIK ' + nm], ['tahun_lahir_' + x, 'Tahun lahir ' + nm],
  ['pendidikan_' + x, 'Pendidikan ' + nm], ['pekerjaan_' + x + '_id_str', 'Pekerjaan ' + nm], ['penghasilan_' + x, 'Penghasilan ' + nm]
];
/* Nilai dari Dapodik dipakai lebih dulu dan terkunci. Yang kosong menjadi isian sekolah. */
const BI_BAGIAN = [
  ['A. Keterangan Diri Siswa', [
    ['nama', 'Nama lengkap'], ['nama_panggilan', 'Nama panggilan'], ['nipd', 'NIS'], ['nisn', 'NISN'], ['nik', 'NIK'], ['no_kk', 'Nomor KK'],
    ['no_akta', 'Nomor akta lahir'], ['jenis_kelamin', 'Jenis kelamin', ['L', 'P']], ['tempat_lahir', 'Tempat lahir'], ['tanggal_lahir', 'Tanggal lahir', 'date'],
    ['agama_id_str', 'Agama'], ['kewarganegaraan', 'Kewarganegaraan'], ['anak_keberapa', 'Anak ke-'], ['jumlah_saudara', 'Jumlah saudara'], ['bahasa_rumah', 'Bahasa sehari-hari di rumah']]],
  ['B. Tempat Tinggal', [
    ['alamat_jalan', 'Alamat'], ['rt', 'RT'], ['rw', 'RW'], ['dusun', 'Dusun'], ['desa_kelurahan', 'Desa/Kelurahan'], ['kecamatan', 'Kecamatan'],
    ['kabupaten_kota', 'Kabupaten/Kota'], ['kode_pos', 'Kode pos'], ['nomor_telepon_seluler', 'Nomor HP'], ['nomor_telepon_rumah', 'Telepon rumah'], ['email', 'Email'],
    ['tinggal_dengan', 'Tinggal dengan'], ['jarak_sekolah', 'Jarak ke sekolah']]],
  ['C. Kesehatan', [
    ['golongan_darah', 'Golongan darah'], ['tinggi_badan', 'Tinggi badan (cm)'], ['berat_badan', 'Berat badan (kg)'],
    ['kebutuhan_khusus', 'Kebutuhan khusus'], ['riwayat_penyakit', 'Penyakit yang pernah diderita']]],
  ['D. Ayah Kandung', biOrtu('ayah', 'ayah')],
  ['E. Ibu Kandung', biOrtu('ibu', 'ibu')],
  ['F. Wali', biOrtu('wali', 'wali')],
  ['G. Penerimaan di Sekolah Ini', [
    ['sekolah_asal', 'Sekolah asal'], ['jenis_pendaftaran_id_str', 'Jenis pendaftaran'], ['tanggal_masuk_sekolah', 'Tanggal diterima', 'date'],
    ['diterima_kelas', 'Diterima di kelas'], ['no_ijazah_sd', 'Nomor ijazah SD/MI'], ['tanggal_ijazah_sd', 'Tanggal ijazah SD/MI', 'date'], ['alasan_pindah_masuk', 'Alasan pindah (jika pindahan)']]],
  ['H. Beasiswa dan Prestasi', [['beasiswa', 'Beasiswa', 'area'], ['prestasi', 'Prestasi', 'area'], ['catatan', 'Catatan', 'area']]]
];
const BI_AKHIR = [
  ['tanggal_akhir', 'Tanggal lulus/keluar', 'date'], ['alasan_akhir', 'Alasan'], ['no_ijazah', 'Nomor ijazah'], ['sekolah_tujuan', 'Melanjutkan/pindah ke']
];
const BI_FIELD = [...BI_BAGIAN.flatMap(b => b[1]), ...BI_AKHIR];
const BI_LABEL = Object.fromEntries(BI_FIELD.map(([k, l]) => [k, l]));
const BI_WAJIB = ['nama', 'nipd', 'nisn', 'nik', 'jenis_kelamin', 'tempat_lahir', 'tanggal_lahir', 'agama_id_str', 'alamat_jalan', 'desa_kelurahan', 'kecamatan',
  'nama_ayah', 'pekerjaan_ayah_id_str', 'nama_ibu', 'pekerjaan_ibu_id_str', 'sekolah_asal', 'tanggal_masuk_sekolah'];

/* ---------------- util ---------------- */
const biTeks = (v) => v == null ? '' : (typeof v === 'object' ? JSON.stringify(v) : bersihkan(String(v)));
function biIsi(k, v){
  let t = biTeks(v);
  if (/^(null|-|\[\]|\{\})$/i.test(t)) return '';
  if (t === '0' && ['tinggi_badan', 'berat_badan', 'anak_keberapa', 'rt', 'rw'].includes(k)) return '';
  if (/^tanggal_/.test(k)) t = biTanggal(t);
  if (k === 'jenis_kelamin') t = /^l/i.test(t) ? 'L' : (/^p/i.test(t) ? 'P' : '');
  return t;
}
/* Mengembalikan yyyy-mm-dd; teks yang tidak dikenali dibiarkan apa adanya. */
function biTanggal(t){
  let m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0');
  m = t.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/);
  if (m && +m[2] <= 12) return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
  const bln = ['jan', 'feb', 'mar', 'apr', 'mei', 'jun', 'jul', 'agu', 'sep', 'okt', 'nov', 'des'];
  m = t.match(/^(\d{1,2})\s+([a-z]+)\s+(\d{4})$/i);
  const i = m ? bln.indexOf(m[2].slice(0, 3).toLowerCase()) : -1;
  return i >= 0 ? m[3] + '-' + String(i + 1).padStart(2, '0') + '-' + m[1].padStart(2, '0') : t;
}
function biTglIndo(t){
  const m = String(t || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? (+m[3]) + ' ' + ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'][+m[2] - 1] + ' ' + m[1] : (t || '');
}
const biHariIni = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const biEsc = (t) => String(t == null ? '' : t).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const biNilai = (s, k) => biIsi(k, s.data_pokok && s.data_pokok[k]) || biIsi(k, s.pelengkap && s.pelengkap[k]);
const biTerkunci = (s, k) => !!biIsi(k, s.data_pokok && s.data_pokok[k]);
function biKelengkapan(s){
  const kosong = BI_WAJIB.filter(k => !biNilai(s, k)).map(k => BI_LABEL[k]);
  if (!s.ada_foto) kosong.push('Foto');
  return { kosong, persen: Math.round(100 * (1 - kosong.length / (BI_WAJIB.length + 1))) };
}
function biPeriode(){
  const d = new Date(), th = d.getMonth() >= 6 ? d.getFullYear() : d.getFullYear() - 1;
  return { ta: th + '/' + (th + 1), smt: d.getMonth() >= 6 ? 1 : 2 };
}
const biTaValid = (t) => { const m = String(t).match(/^(\d{4})\/(\d{4})$/); return !!m && +m[2] === +m[1] + 1; };
const biKunci = (x) => x.siswa_id + '|' + x.tahun_ajaran + '|' + x.semester;
const biUrutSmt = (a, b) => a.tahun_ajaran.localeCompare(b.tahun_ajaran) || a.semester - b.semester;
const biBadge = (st) => h('span', { class: 'badge ' + BI_STATUS[st][1] }, BI_STATUS[st][0]);
function biInputPeriode(p){
  const ta = h('input', { type: 'text', value: p.ta, placeholder: '2026/2027' });
  const smt = h('select', {}, h('option', { value: '1', selected: +p.smt === 1 }, '1 (Ganjil)'), h('option', { value: '2', selected: +p.smt === 2 }, '2 (Genap)'));
  return { ta, smt, el: [h('div', {}, h('label', { class: 'f' }, 'Tahun ajaran'), ta), h('div', {}, h('label', { class: 'f' }, 'Semester'), smt)],
    baca(){ const t = ta.value.trim(); if (!biTaValid(t)) throw new Error('Tahun ajaran harus berformat 2026/2027.'); return { ta: t, smt: +smt.value }; } };
}
/* Kolom ringkas (untuk daftar & pencarian) selalu diturunkan dari data lengkap. */
function biTurunan(s){
  s.nama = biNilai(s, 'nama'); s.nis = biNilai(s, 'nipd'); s.nisn = biNilai(s, 'nisn'); s.jk = biNilai(s, 'jenis_kelamin');
  const th = +biNilai(s, 'tanggal_masuk_sekolah').slice(0, 4); s.tahun_masuk = th > 1900 ? th : null;
  return s;
}
function biSiswaBaru(isi){
  return Object.assign({ id: crypto.randomUUID(), peserta_didik_id: null, kelas: '', tingkat: null, status: 'aktif', data_pokok: {}, pelengkap: {}, sinkron_pada: null }, isi);
}
function biBeda(lama, baru){
  const out = [];
  for (const [k, label] of BI_FIELD){
    const a = lama ? biNilai(lama, k) : '', b = biNilai(baru, k);
    if (a !== b) out.push({ f: label, l: a, b });
  }
  if (lama && lama.kelas !== baru.kelas) out.push({ f: 'Kelas', l: lama.kelas, b: baru.kelas });
  if (lama && lama.status !== baru.status) out.push({ f: 'Status', l: BI_STATUS[lama.status][0], b: BI_STATUS[baru.status][0] });
  return out;
}
/* Baris siap kirim; `dasar` mencegah perubahan perangkat lain tertimpa. */
function biKirim(s){
  const o = {};
  ['id', 'peserta_didik_id', 'nama', 'nis', 'nisn', 'jk', 'kelas', 'tingkat', 'tahun_masuk', 'status', 'data_pokok', 'pelengkap', 'sinkron_pada'].forEach(k => { o[k] = s[k] == null ? null : s[k]; });
  if ('foto' in s) o.foto = s.foto;
  if (s.diubah_pada) o.dasar = s.diubah_pada;
  return o;
}

/* ---------------- penyimpanan ---------------- */
const BI_KOLOM = 'id,peserta_didik_id,nama,nis,nisn,jk,kelas,tingkat,tahun_masuk,status,data_pokok,pelengkap,ada_foto,sinkron_pada,dibuat_pada,diubah_pada';
async function biSemua(buat){
  const out = [];
  for (let i = 0; ; i += 500){
    const { data, error } = await buat().range(i, i + 499);
    if (error) throw error;
    out.push(...data);
    if (data.length < 500) return out;
  }
}
const biSupa = {
  async muat(){
    const [siswa, semester, set] = await Promise.all([
      biSemua(() => sb.from('erapor_bi_siswa').select(BI_KOLOM).order('id')),
      biSemua(() => sb.from('erapor_bi_semester').select('siswa_id,tahun_ajaran,semester,tingkat,kelas,diubah_pada').order('siswa_id').order('tahun_ajaran').order('semester')),
      sb.from('erapor_bi_pengaturan').select('isi').eq('id', 1).maybeSingle()
    ]);
    if (set.error) throw set.error;
    return { siswa, semester, pengaturan: (set.data && set.data.isi) || {} };
  },
  async foto(ids){
    const out = {};
    for (let i = 0; i < ids.length; i += 40){
      const { data, error } = await sb.from('erapor_bi_siswa').select('id,foto').in('id', ids.slice(i, i + 40));
      if (error) throw error;
      data.forEach(x => { out[x.id] = x.foto; });
    }
    return out;
  },
  async semester(ids){
    const out = [];
    for (let i = 0; i < ids.length; i += 40)
      out.push(...await biSemua(() => sb.from('erapor_bi_semester').select('*').in('siswa_id', ids.slice(i, i + 40)).order('siswa_id').order('tahun_ajaran').order('semester')));
    return out;
  },
  async riwayat(id){
    const { data, error } = await sb.from('erapor_bi_riwayat').select('*').eq('siswa_id', id).order('id', { ascending: false }).limit(200);
    if (error) throw error;
    return data;
  },
  async semuaRiwayat(){ return biSemua(() => sb.from('erapor_bi_riwayat').select('*').order('id')); },
  async simpan(p){ const { error } = await sb.rpc('erapor_bi_simpan', { p }); if (error) throw error; }
};
const biLokal = {
  _d(){ return Object.assign({ siswa: [], semester: [], riwayat: [], pengaturan: {} }, LS.get('demo_bi', {})); },
  async muat(){ const d = this._d(); return { siswa: d.siswa.map(({ foto, ...s }) => ({ ...s, ada_foto: !!foto })), semester: d.semester, pengaturan: d.pengaturan }; },
  async foto(ids){ return Object.fromEntries(this._d().siswa.filter(s => ids.includes(s.id)).map(s => [s.id, s.foto || null])); },
  async semester(ids){ const set = new Set(ids); return this._d().semester.filter(x => set.has(x.siswa_id)); },
  async riwayat(id){ return this._d().riwayat.filter(r => r.siswa_id === id).reverse().slice(0, 200); },
  async semuaRiwayat(){ return this._d().riwayat; },
  async simpan(p){
    const d = this._d(), now = new Date().toISOString();
    for (const { dasar, ...e } of (p.siswa || [])){
      const i = d.siswa.findIndex(s => s.id === e.id);
      const baris = { dibuat_pada: now, ...(i >= 0 ? d.siswa[i] : {}), ...e, diubah_pada: now };
      if (i >= 0) d.siswa[i] = baris; else d.siswa.push(baris);
    }
    for (const { dasar, ...e } of (p.semester || [])){
      const i = d.semester.findIndex(x => biKunci(x) === biKunci(e));
      const baris = { kelas: '', wali: '', nilai: [], kehadiran: {}, keputusan: '', ...(i >= 0 ? d.semester[i] : {}), ...e, diubah_pada: now };
      if (i >= 0) d.semester[i] = baris; else d.semester.push(baris);
    }
    (p.riwayat || []).forEach(r => d.riwayat.push({ id: d.riwayat.length + 1, waktu: now, oleh_nama: S.profil.nama, ...r }));
    if (p.pengaturan) d.pengaturan = p.pengaturan;
    if (!LS.set('demo_bi', d)) throw new Error('Penyimpanan browser penuh. Perubahan tidak disimpan.');
  }
};
/* Bila sesi login berakhir, Supabase menjawab "permission denied". Terjemahkan dan tawarkan login ulang di tempat. */
for (const [k, f] of Object.entries(biSupa)) biSupa[k] = async (...a) => {
  try { return await f(...a); }
  catch (e){
    if (!/^(42501|PGRST301|PGRST302|PGRST303)$/.test(e.code || '') && !/permission denied|jwt/i.test(e.message || '')) throw e;
    const { data } = await sb.auth.getSession().catch(() => ({ data: {} }));
    if (data && data.session && !/^PGRST30/.test(e.code || '')) throw new Error('Akun ini tidak mendapat izin dari Supabase (' + e.message + '). Pastikan role-nya operator, lalu jalankan ulang buku_induk_supabase.sql di SQL Editor.');
    biLoginUlang();
    throw new Error('Sesi login sudah berakhir. Login kembali, lalu ulangi langkah tadi.');
  }
};
function biLoginUlang(){
  if (document.getElementById('bi-login-ulang')) return;
  const u = h('input', { type: 'text', autocomplete: 'username', 'aria-label': 'Username' }), p = h('input', { type: 'password', autocomplete: 'current-password', 'aria-label': 'Kata sandi' }), err = h('p', { class: 'msg err', hidden: true });
  const masuk = h('button', { type: 'submit', class: 'primary' }, 'Login');
  const f = h('form', { id: 'bi-login-ulang', onsubmit: async (e) => {
    e.preventDefault(); masuk.disabled = true; err.hidden = true;
    try {
      await store.login(u.value, p.value);
      const user = await store.sesi();
      if (!user || user.id !== S.user.id){ location.reload(); return; }
      m.close();
      if (!BI.dimuat || BI.galat){ BI.galat = null; BI.dimuat = false; if (S.tab === 'bukuinduk') render(); }
      toast('Login berhasil. Ulangi langkah terakhir Anda.');
    } catch (x){ err.textContent = x.message || x; err.hidden = false; masuk.disabled = false; }
  } }, h('p', { class: 'msg info' }, 'Sesi login sudah berakhir. Login dengan akun yang sama; isian yang belum disimpan tetap ada.'), h('label', { class: 'f' }, 'Username'), u, h('label', { class: 'f', style: 'margin-top:10px' }, 'Kata sandi'), p, err, h('div', { style: 'margin-top:14px;text-align:right' }, masuk));
  const m = bukaModal('Login Kembali', [f]);
  u.focus();
}
const biStore = () => DEMO ? biLokal : biSupa;

async function biMuat(){
  BI.memuat = true; BI.galat = null;
  try {
    Object.assign(BI, await biStore().muat());
    BI.siswa.sort((a, b) => a.nama.localeCompare(b.nama));
    BI.dimuat = true;
    if (BI.buka) await biMuatDetail(BI.buka);
  } catch (e){ console.error(e); BI.galat = e; }
  BI.memuat = false;
}
async function biMuatDetail(id){
  const [foto, semester, riwayat] = await Promise.all([biStore().foto([id]), biStore().semester([id]), biStore().riwayat(id)]);
  BI.detail = { id, foto: foto[id], semester: semester.sort(biUrutSmt), riwayat };
}
async function biSimpan(p, pesan){
  await biStore().simpan(p);
  await biMuat();
  if (BI.galat) throw BI.galat;
  if (S.tab === 'bukuinduk') render();
  toast(pesan);
}
/* Bungkus tombol: cegah klik ganda dan tampilkan kesalahan. */
function biTombol(kelas, ic, teks, fn){
  const b = h('button', { type: 'button', class: kelas }, ic ? ikon(ic) : null, teks);
  b.onclick = async () => { if (b.disabled) return; b.disabled = true; try { await aman(fn); } finally { b.disabled = false; } };
  return b;
}

/* ---------------- halaman ---------------- */
function renderBukuInduk(app){
  if (BI.galat){
    const m = String(BI.galat.message || BI.galat), belum = /PGRST205|PGRST202|42P01/.test(BI.galat.code || '') || /schema cache|does not exist/i.test(m);
    app.append(h('div', { class: 'card' },
      h('h2', {}, belum ? 'Tabel buku induk belum disiapkan' : 'Buku induk gagal dimuat'),
      belum ? h('ol', { style: 'margin:8px 0 14px 18px;line-height:1.8' },
        h('li', {}, 'Buka file ', h('b', {}, 'buku_induk_supabase.sql'), ' di folder aplikasi, lalu salin semua isinya.'),
        h('li', {}, 'Buka Supabase, pilih proyek aplikasi ini, lalu menu ', h('b', {}, 'SQL Editor'), '.'),
        h('li', {}, 'Tempel dan klik ', h('b', {}, 'Run'), '. Cukup sekali.')) : h('p', { class: 'msg err' }, m),
      h('button', { class: 'primary', onclick: () => { BI.galat = null; BI.dimuat = false; render(); } }, ikon('refresh-cw'), 'Coba lagi')));
    return;
  }
  if (!BI.dimuat){
    app.append(h('div', { class: 'card empty' }, 'Memuat buku induk…'));
    if (!BI.memuat) biMuat().then(() => { if (S.tab === 'bukuinduk') render(); });
    return;
  }
  const s = BI.buka && BI.siswa.find(x => x.id === BI.buka);
  if (s && BI.detail && BI.detail.id === s.id) return biHalamanDetail(app, s);
  biHalamanDaftar(app);
}

/* Kelompok daftar. BI.status menyimpan kelompok yang dibuka, BI.rinci saringan status di dalamnya. */
const BI_KELOMPOK = {
  aktif: ['Aktif', ['aktif']], lulus: ['Alumni', ['lulus']], berhenti: ['Pindah / Keluar', ['pindah', 'keluar']],
  perlu_konfirmasi: ['Perlu dikonfirmasi', ['perlu_konfirmasi']], ALL: ['Semua', ['aktif', 'perlu_konfirmasi', 'lulus', 'pindah', 'keluar']]
};
const biTahunAkhir = (s) => (/(?:19|20)\d\d/.exec(biNilai(s, 'tanggal_akhir')) || [''])[0];
function biBukaKelompok(k){ BI.status = k; BI.rinci = BI.akhir = BI.kelas = BI.tahun = 'ALL'; render(); }

function biHalamanDaftar(app){
  const jml = (st) => BI.siswa.filter(s => s.status === st).length;
  if (BI.status === 'perlu_konfirmasi' && !jml('perlu_konfirmasi')){ BI.status = 'aktif'; BI.kelas = BI.tahun = 'ALL'; }
  const grup = BI_KELOMPOK[BI.status], isiGrup = BI.siswa.filter(s => grup[1].includes(s.status));
  const adaAkhir = BI.status === 'lulus' || BI.status === 'berhenti', lblAkhir = BI.status === 'lulus' ? 'Lulus' : 'Keluar';
  const kelas = [...new Set(isiGrup.map(s => s.kelas).filter(Boolean))].sort();
  const tahun = [...new Set(isiGrup.map(s => s.tahun_masuk).filter(Boolean))].sort((a, b) => b - a);
  const akhir = new Map(); if (adaAkhir) isiGrup.forEach(s => { const t = biTahunAkhir(s); akhir.set(t, (akhir.get(t) || 0) + 1); });
  /* Pilihan yang sudah tidak ada lagi (misalnya setelah status diubah) dikembalikan ke semua. */
  if (BI.kelas !== 'ALL' && !kelas.includes(BI.kelas)) BI.kelas = 'ALL';
  if (BI.tahun !== 'ALL' && !tahun.some(t => String(t) === BI.tahun)) BI.tahun = 'ALL';
  if (!adaAkhir || (BI.akhir !== 'ALL' && !akhir.has(BI.akhir === '-' ? '' : BI.akhir))) BI.akhir = 'ALL';
  const q = bersihkan(BI.cari).toLowerCase(), cocok = (s) => !q || (s.nama + ' ' + s.nis + ' ' + s.nisn).toLowerCase().includes(q);
  const dasar = BI.rinci === 'ALL' ? isiGrup : BI.siswa.filter(s => s.status === BI.rinci);
  const tampil = dasar.filter(s => (BI.kelas === 'ALL' || s.kelas === BI.kelas) && (BI.tahun === 'ALL' || String(s.tahun_masuk) === BI.tahun) &&
    (BI.akhir === 'ALL' || biTahunAkhir(s) === (BI.akhir === '-' ? '' : BI.akhir)) && cocok(s));
  const diLuar = q && !tampil.length && BI.status !== 'ALL' ? BI.siswa.filter(s => s.status !== 'dibatalkan' && cocok(s)).length : 0;
  const aktif = BI.siswa.filter(s => s.status === 'aktif');
  const rata = aktif.length ? Math.round(aktif.reduce((t, s) => t + biKelengkapan(s).persen, 0) / aktif.length) : 0;
  const kpi = (label, val, sub, ic, warna) => h('div', { class: 'kpi-card' },
    h('div', {}, h('div', { class: 'kpi-label' }, label), h('div', { class: 'kpi-val' }, String(val)), h('div', { class: 'kpi-sub' }, sub)), h('div', { class: 'kpi-icon ' + warna }, ikon(ic)));
  const pilih = (kunci, opsi) => h('select', { style: 'width:auto;padding:6.5px 10px;font-size:12.5px', onchange: (e) => { BI[kunci] = e.target.value; render(); } },
    opsi.map(([v, l]) => h('option', { value: v, selected: BI[kunci] === String(v) }, l)));

  app.append(...[
    h('div', { class: 'kpi-grid' },
      kpi('Tercatat', BI.siswa.length - jml('dibatalkan'), 'Semua siswa di buku induk', 'book-user', 'blue'),
      kpi('Aktif', jml('aktif'), 'Sedang bersekolah', 'users', 'teal'),
      kpi('Lulus / Pindah / Keluar', jml('lulus') + ' / ' + jml('pindah') + ' / ' + jml('keluar'), 'Tetap tersimpan', 'archive', 'indigo'),
      kpi('Kelengkapan', rata + '%', 'Rata-rata siswa aktif', 'list-checks', rata >= 90 ? 'ok' : 'amber')),
    jml('perlu_konfirmasi') ? h('p', { class: 'msg info' }, jml('perlu_konfirmasi') + ' siswa tidak lagi ditemukan di Dapodik. Buka datanya dan tentukan: lulus, pindah, keluar, atau tetap aktif. ',
      h('button', { class: 'sm', onclick: () => biBukaKelompok('perlu_konfirmasi') }, 'Tampilkan')) : null,
    BI.siswa.length && biKopKurang(BI.pengaturan).length ? h('p', { class: 'msg info' }, 'Kop lembar cetak belum lengkap: ' + biKopKurang(BI.pengaturan).join(', ') + '. ', biTombol('sm', null, 'Lengkapi', biModalPengaturan)) : null,
    h('div', { class: 'card' },
      h('div', { class: 'card-head' },
        h('div', {}, h('h2', {}, 'Buku Induk Siswa (' + tampil.length + ' siswa)'), h('p', { class: 'hint', style: 'margin:0' }, 'Klik nama siswa untuk melengkapi data dan mencetak lembarnya.')),
        h('div', { class: 'row' },
          biTombol('sm primary', 'download', 'Tarik dari Dapodik', biTarik),
          biTombol('sm', 'graduation-cap', 'Arsipkan Nilai', biModalArsip),
          biTombol('sm', 'award', 'Luluskan Kelas 9', biModalLulus))),
      h('div', { class: 'row', role: 'group', 'aria-label': 'Kelompok siswa', style: 'gap:8px;margin-bottom:12px' },
        Object.entries(BI_KELOMPOK).map(([k, [l, st]]) => { const n = BI.siswa.filter(s => st.includes(s.status)).length, on = BI.status === k;
          return k === 'perlu_konfirmasi' && !n ? null : h('button', { type: 'button', class: on ? 'primary' : '', 'aria-pressed': on ? 'true' : 'false', 'data-kelompok': k, onclick: () => biBukaKelompok(k) },
            l + ' ', h('b', { style: 'font-variant-numeric:tabular-nums' }, String(n))); }).filter(Boolean)),
      h('div', { class: 'progres-toolbar' },
        h('div', { class: 'row', style: 'gap:8px' },
          h('input', { id: 'cari-bi', type: 'text', class: 'progres-search', placeholder: 'Cari nama, NIS, atau NISN…', value: BI.cari, oninput: (e) => { BI.cari = e.target.value; renderKeepFocus('cari-bi'); } }),
          BI.status === 'berhenti' ? pilih('rinci', [['ALL', 'Pindah dan keluar'], ['pindah', 'Pindah'], ['keluar', 'Keluar']]) : null,
          BI.status === 'ALL' ? pilih('rinci', [['ALL', 'Semua status'], ...Object.entries(BI_STATUS).map(([k, v]) => [k, v[0]])]) : null,
          adaAkhir ? pilih('akhir', [['ALL', 'Semua tahun ' + lblAkhir.toLowerCase()], ...[...akhir].filter(([t]) => t).sort((a, b) => b[0] - a[0]).map(([t, n]) => [t, lblAkhir + ' ' + t + ' (' + n + ')']),
            ...(akhir.has('') ? [['-', 'Tahun belum diisi (' + akhir.get('') + ')']] : [])]) : null,
          pilih('kelas', [['ALL', 'Semua kelas'], ...kelas.map(k => [k, k])]),
          pilih('tahun', [['ALL', 'Semua tahun masuk'], ...tahun.map(t => [t, 'Masuk ' + t])])),
        h('div', { class: 'row' },
          biTombol('sm', 'printer', 'Cetak yang tampil', () => biCetak(tampil)),
          biTombol('sm', 'file-spreadsheet', 'Ekspor Excel', () => biEkspor(tampil)))),
      tampil.length ? h('div', { class: 'tpwrap' }, h('table', { class: 'tbl-compact' },
        h('thead', {}, h('tr', {}, ['No', 'Nama Siswa', 'NIS', 'NISN', 'L/P', adaAkhir ? 'Kelas terakhir' : 'Kelas', 'Masuk', ...(adaAkhir ? ['Tanggal ' + lblAkhir.toLowerCase()] : []), 'Status', 'Kelengkapan'].map(t => h('th', {}, t)))),
        h('tbody', {}, tampil.map((s, i) => { const l = biKelengkapan(s); return h('tr', {},
          h('td', { class: 'n' }, i + 1),
          h('td', {}, h('button', { class: 'ghost sm', style: 'color:var(--brand);font-weight:600;padding:2px 0;text-align:left', onclick: () => biBuka(s.id) }, s.nama)),
          h('td', {}, s.nis || '-'), h('td', {}, s.nisn || '-'), h('td', {}, s.jk || '-'), h('td', {}, s.kelas || '-'), h('td', {}, s.tahun_masuk || '-'),
          adaAkhir ? h('td', {}, biNilai(s, 'tanggal_akhir') ? biTglIndo(biNilai(s, 'tanggal_akhir')) : '-') : null,
          h('td', {}, biBadge(s.status)),
          h('td', { title: l.kosong.length ? 'Belum terisi: ' + l.kosong.join(', ') : 'Lengkap' }, h('div', { class: 'prog-wrap' },
            h('div', { class: 'prog-bar' }, h('div', { class: 'prog-fill ' + (l.persen >= 90 ? 'ok' : (l.persen >= 60 ? 'mid' : 'zero')), style: 'width:' + l.persen + '%' })), h('span', { class: 'cnt' }, l.persen + '%')))); }))))
        : h('p', { class: 'empty' }, diLuar ? ['Tidak ada di ' + grup[0] + ' dengan saringan ini, tetapi ada ' + diLuar + ' siswa yang cocok di Semua. ', h('button', { class: 'sm', onclick: () => biBukaKelompok('ALL') }, 'Lihat di Semua')] :
          BI.siswa.length ? (isiGrup.length ? 'Tidak ada siswa yang cocok dengan saringan ini.' : 'Belum ada siswa di kelompok ' + grup[0] + '.') : 'Buku induk masih kosong. Klik Tarik dari Dapodik untuk mengisinya.')),
    h('div', { class: 'card' },
      h('h2', {}, 'Data Lama, Cadangan, dan Kop'),
      h('p', { class: 'hint', style: 'margin-bottom:12px' }, 'File Excel dengan susunan kolom apa pun dapat dipakai; arti setiap kolom dipilih saat impor.'),
      h('div', { class: 'row' },
        biTombol('sm', 'user-plus', 'Tambah Siswa Manual', biModalTambah),
        biTombol('sm', 'upload', 'Impor Biodata Alumni (Excel)', () => pilihFileTunggal(f => aman(() => biImporSiswa(f), 'Impor gagal:'))),
        biTombol('sm', 'upload', 'Impor Nilai / Leger (Excel)', () => pilihFileTunggal(f => aman(() => biImporNilai(f), 'Impor gagal:'))),
        biTombol('sm', 'spell-check', 'Rapikan Nama Mapel', biModalMapel),
        biTombol('sm', 'images', 'Unggah Foto Massal (ZIP)', biFotoMassal),
        biTombol('sm', 'settings', 'Kop & Kepala Sekolah', biModalPengaturan),
        biTombol('sm', 'save', 'Cadangkan Buku Induk', biCadangkan),
        biTombol('sm', 'rotate-ccw', 'Pulihkan Cadangan', biPulihkan),
        biTombol('sm ghost', 'refresh-cw', 'Muat Ulang', async () => { await biMuat(); render(); })))
  ].filter(Boolean));
}
async function biBuka(id){
  await aman(async () => { await biMuatDetail(id); BI.buka = id; BI.bagian = 'biodata'; render(); window.scrollTo(0, 0); });
}

function biInput(k, tipe, val, ubah){
  const o = { oninput: (e) => ubah(e.target.value) };
  if (Array.isArray(tipe)) return h('select', { onchange: (e) => ubah(e.target.value) }, h('option', { value: '' }, '(kosong)'), tipe.map(t => h('option', { value: t, selected: t === val }, t)));
  if (tipe === 'area') return h('textarea', { ...o, style: 'min-height:70px' }, val);
  const dateOk = tipe === 'date' && (!val || /^\d{4}-\d\d-\d\d$/.test(val));
  return h('input', { ...o, type: dateOk ? 'date' : 'text', value: val, style: 'width:100%;padding:9px 12px;border:1px solid var(--line-strong);border-radius:var(--radius-md);background:var(--field);color:var(--ink);font:inherit' });
}

function biHalamanDetail(app, s){
  const D = BI.detail, l = biKelengkapan(s), draf = BI.draf[s.id] || (BI.draf[s.id] = {});
  const info = h('span', { class: 'status' });
  const segarInfo = () => { const n = Object.keys(draf).length; info.textContent = n ? n + ' isian belum disimpan' : ''; };
  segarInfo();
  const simpanBiodata = async () => {
    if (!Object.keys(draf).length){ toast('Tidak ada perubahan.'); return; }
    const baru = { ...s, pelengkap: { ...s.pelengkap } };
    for (const [k, v] of Object.entries(draf)){ const t = biIsi(k, v); if (t) baru.pelengkap[k] = t; else delete baru.pelengkap[k]; }
    biTurunan(baru);
    if (!baru.nama) throw new Error('Nama siswa wajib diisi.');
    const kembar = baru.nisn && BI.siswa.find(x => x.id !== s.id && x.nisn === baru.nisn && x.status !== 'dibatalkan');
    if (kembar) throw new Error('NISN ' + baru.nisn + ' sudah dipakai ' + kembar.nama + '.');
    const beda = biBeda(s, baru);
    if (beda.length) await biStoreSiswa(baru, 'Biodata diubah', beda, 'Biodata ' + baru.nama + ' disimpan.', () => { delete BI.draf[s.id]; });
    else { delete BI.draf[s.id]; render(); toast('Tidak ada perubahan.'); }
  };

  app.append(h('div', { class: 'card' },
    h('div', { class: 'row', style: 'gap:16px;align-items:flex-start' },
      h('div', { style: 'width:90px;text-align:center' },
        D.foto && /^data:image\//.test(D.foto) ? h('img', { src: D.foto, alt: 'Foto ' + s.nama, style: 'width:90px;height:120px;object-fit:cover;border-radius:8px;border:1px solid var(--line)' })
          : h('div', { style: 'width:90px;height:120px;border:1px dashed var(--line-strong);border-radius:8px;display:grid;place-items:center;color:var(--muted);font-size:12px' }, 'Foto 3×4'),
        biTombol('sm ghost', null, D.foto ? 'Ganti foto' : 'Unggah', () => biUnggahFoto(s))),
      h('div', { class: 'grow' },
        h('h2', { style: 'font-size:19px' }, s.nama),
        h('div', { class: 'row', style: 'margin-bottom:8px' }, biBadge(s.status), h('span', { class: 'stat-pill' }, 'NIS ', h('b', {}, s.nis || '-')), h('span', { class: 'stat-pill' }, 'NISN ', h('b', {}, s.nisn || '-')),
          h('span', { class: 'stat-pill' }, 'Kelas ', h('b', {}, s.kelas || '-')), h('span', { class: 'stat-pill' }, 'Lengkap ', h('b', {}, l.persen + '%'))),
        l.kosong.length ? h('p', { class: 'hint', style: 'margin:0' }, 'Belum terisi: ' + l.kosong.join(', ')) : null),
      h('div', { class: 'row' },
        h('button', { class: 'sm', onclick: () => { BI.buka = null; render(); } }, ikon('arrow-left'), 'Kembali'),
        biTombol('sm', 'user-cog', 'Ubah Status', () => biModalStatus(s)),
        biTombol('sm primary', 'printer', 'Cetak Lembar', () => biCetak([s])))),
    h('div', { class: 'chips', style: 'margin-top:14px' }, [['biodata', 'Biodata'], ['nilai', 'Riwayat Kelas & Nilai (' + D.semester.length + ')'], ['riwayat', 'Riwayat Perubahan']].map(([k, t]) =>
      h('button', { class: 'chip', 'aria-pressed': BI.bagian === k, onclick: () => { BI.bagian = k; render(); } }, t)))));

  if (BI.bagian === 'biodata'){
    app.append(h('div', { class: 'card' },
      h('div', { class: 'card-head' }, h('p', { class: 'hint', style: 'margin:0' }, 'Isian bertanda Dapodik terkunci; perbaiki di Dapodik lalu tarik ulang.'), h('div', { class: 'row' }, info, biTombol('primary', 'check', 'Simpan Biodata', simpanBiodata))),
      [...BI_BAGIAN, ...(['lulus', 'pindah', 'keluar'].includes(s.status) ? [['I. Akhir Pendidikan di Sekolah Ini', BI_AKHIR]] : [])].map(([judul, f]) => h('section', { style: 'margin-bottom:20px' },
        h('h2', { style: 'border-bottom:1px solid var(--line);padding-bottom:6px;margin-bottom:12px' }, judul),
        h('div', { style: 'display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:12px 14px' }, f.map(([k, label, tipe]) => {
          const kunci = biTerkunci(s, k), val = k in draf ? draf[k] : biNilai(s, k);
          const inp = kunci ? h('input', { type: 'text', value: /^tanggal_/.test(k) ? biTglIndo(val) : val, readonly: true, style: 'background:var(--bg-subtle)' })
            : biInput(k, tipe, val, (v) => { if (biIsi(k, v) === biNilai(s, k)) delete draf[k]; else draf[k] = v; segarInfo(); });
          inp.id = 'bi-' + k;
          return h('div', { style: tipe === 'area' ? 'grid-column:1/-1' : '' }, h('label', { class: 'f', for: 'bi-' + k }, label, kunci ? h('span', { style: 'color:var(--teal);margin-left:6px;text-transform:none' }, 'Dapodik') : null), inp);
        })))),
      h('div', { class: 'row', style: 'justify-content:flex-end' }, biTombol('primary', 'check', 'Simpan Biodata', simpanBiodata))));
  } else if (BI.bagian === 'nilai'){
    app.append(h('div', { class: 'card' },
      h('div', { class: 'card-head' }, h('h2', {}, 'Riwayat Kelas dan Nilai'), h('div', { class: 'row' }, biTombol('sm', 'spell-check', 'Rapikan Nama Mapel', biModalMapel), biTombol('sm', 'plus', 'Tambah Semester', () => biModalSemester(s, null)))),
      D.semester.length ? null : h('p', { class: 'empty' }, 'Belum ada riwayat kelas.'),
      D.semester.map(x => h('section', { style: 'margin-bottom:18px' },
        h('div', { class: 'row', style: 'justify-content:space-between;margin-bottom:8px' },
          h('div', {}, h('b', {}, x.tahun_ajaran + ' • Semester ' + x.semester + ' • ' + (x.kelas || 'kelas belum diisi')),
            h('span', { class: 'sub-muted' }, ['Wali: ' + (x.wali || '-'), Object.keys(x.kehadiran).length ? 'Sakit ' + (x.kehadiran.sakit || 0) + ', izin ' + (x.kehadiran.izin || 0) + ', alpa ' + (x.kehadiran.alpa || 0) : 'Kehadiran belum diisi', x.keputusan].filter(Boolean).join(' • '))),
          biTombol('sm', 'pencil', 'Ubah', () => biModalSemester(s, x))),
        x.nilai.length ? tabelSederhana(['Mata Pelajaran', 'Nilai', 'Capaian'], x.nilai.map(n => [n.mapel, n.nilai, n.deskripsi || '-'])) : h('p', { class: 'hint' }, 'Nilai belum diarsipkan.')))));
  } else {
    app.append(h('div', { class: 'card' }, h('h2', {}, 'Riwayat Perubahan'),
      D.riwayat.length ? tabelSederhana(['Waktu', 'Oleh', 'Perubahan'], D.riwayat.map(r => [new Date(r.waktu).toLocaleString('id-ID'), r.oleh_nama || '-',
        h('div', {}, h('b', {}, r.aksi), (r.perubahan || []).map(p => h('div', { style: 'font-size:12.5px' }, p.f + ': ', h('span', { style: 'color:var(--muted)' }, p.l || '(kosong)'), ' → ' + (p.b || '(kosong)'))))])) : h('p', { class: 'empty' }, 'Belum ada perubahan.')));
  }
}
async function biStoreSiswa(baru, aksi, beda, pesan, sesudah){
  await biStore().simpan({ siswa: [biKirim(baru)], riwayat: [{ siswa_id: baru.id, aksi, perubahan: beda }] });
  if (sesudah) sesudah();
  await biMuat();
  if (S.tab === 'bukuinduk') render();
  toast(pesan);
}

/* ---------------- foto, status, tambah, semester ---------------- */
/* Memotong ke 3x4 dan mengecilkan (300x400 JPG) agar hemat penyimpanan. */
async function biFoto34(blob){
  const url = URL.createObjectURL(blob), img = new Image();
  try {
    img.src = url;
    try { await img.decode(); } catch (e){ throw new Error('bukan foto yang dapat dibaca (gunakan JPG atau PNG)'); }
    const c = document.createElement('canvas'); c.width = 300; c.height = 400;
    const g = c.getContext('2d'), k = Math.max(300 / img.width, 400 / img.height);
    g.fillStyle = '#fff'; g.fillRect(0, 0, 300, 400);
    /* Foto yang terlalu tinggi dipotong lebih banyak dari bawah supaya kepala tidak terpotong. */
    g.drawImage(img, (300 - img.width * k) / 2, (400 - img.height * k) * 0.25, img.width * k, img.height * k);
    return c.toDataURL('image/jpeg', 0.82);
  } finally { URL.revokeObjectURL(url); }
}
function biUnggahFoto(s){
  bukaFilePicker({ accept: 'image/jpeg,image/png,image/webp', onSelect: ([f]) => aman(async () => {
    const foto = await biFoto34(f).catch(e => { throw new Error('File ' + e.message + '.'); });
    await biStoreSiswa({ ...s, foto }, 'Foto diperbarui', [], 'Foto disimpan.');
  }, 'Foto gagal disimpan:') });
}
/* Nama file -> siswa: NISN 10 digit di mana pun dalam nama, NISN tanpa nol depan, atau NIS persis. */
function biSiswaDariNama(nama){
  const L = BI.siswa.filter(s => s.status !== 'dibatalkan'), dasar = nama.replace(/\.[^.]+$/, '').trim(), angka = dasar.match(/\d+/g) || [];
  const satu = (f) => { const x = L.filter(f); return x.length === 1 ? x[0] : null; };
  for (const a of angka) if (a.length === 10){ const s = satu(x => x.nisn === a); if (s) return s; }
  for (const a of angka) if (a.length >= 7 && a.length < 10){ const s = satu(x => x.nisn === a.padStart(10, '0')); if (s) return s; }
  return satu(x => x.nis && x.nis === dasar);
}
function biFotoMassal(){
  if (!BI.siswa.length) throw new Error('Buku induk masih kosong. Tarik data dari Dapodik dulu.');
  bukaFilePicker({ accept: '.zip,application/zip,image/jpeg,image/png,image/webp', multiple: true, onSelect: (files) => aman(() => biProsesFoto(files), 'Unggah foto gagal:') });
}
async function biProsesFoto(files){
  const daftar = [], catatan = [], gambar = /\.(jpe?g|png|webp)$/i, MAKS = 20 * 1024 * 1024;
  toast('Membaca foto…', false, true);
  for (const f of files){
    if (!/\.zip$/i.test(f.name)){
      if (!gambar.test(f.name)) catatan.push(f.name + ': bukan JPG, PNG, atau WEBP.');
      else if (f.size > MAKS) catatan.push(f.name + ': lebih dari 20 MB.');
      else daftar.push({ nama: f.name, baca: async () => f });
      continue;
    }
    if (!window.JSZip) throw new Error('Pustaka ZIP belum termuat. Periksa koneksi internet.');
    let zip; try { zip = await JSZip.loadAsync(f); } catch (e){ throw new Error(/encrypt/i.test(e.message || '') ? f.name + ' memakai kata sandi. Buat ZIP tanpa kata sandi.' : f.name + ' bukan ZIP yang valid.'); }
    for (const z of Object.values(zip.files)){
      const nama = z.name.split(/[\\/]/).pop();
      if (z.dir || !nama || nama.startsWith('.') || /^__MACOSX/.test(z.name) || /^(thumbs\.db|desktop\.ini)$/i.test(nama)) continue;
      if (!gambar.test(nama)) catatan.push(nama + ': bukan JPG, PNG, atau WEBP.');
      else if (z._data && z._data.uncompressedSize > MAKS) catatan.push(nama + ': lebih dari 20 MB.');
      else daftar.push({ nama, baca: () => z.async('blob') });
    }
  }
  if (daftar.length > 2000) throw new Error('Terlalu banyak foto (' + daftar.length + '). Bagi menjadi maksimal 2.000 foto per unggahan.');
  const hasil = [], pakai = new Map();
  for (const [i, d] of daftar.entries()){
    if (i % 10 === 0) toast('Menyiapkan foto ' + (i + 1) + ' dari ' + daftar.length + '…', false, true);
    const s = biSiswaDariNama(d.nama);
    if (!s){ catatan.push(d.nama + ': NISN tidak ditemukan di buku induk.'); continue; }
    if (pakai.has(s.id)){ catatan.push(d.nama + ': ' + s.nama + ' sudah memakai ' + pakai.get(s.id) + '.'); continue; }
    try { hasil.push({ s, nama: d.nama, foto: await biFoto34(await d.baca()) }); pakai.set(s.id, d.nama); }
    catch (e){ catatan.push(d.nama + ': ' + (e.message || 'tidak dapat dibaca') + '.'); }
  }
  document.querySelectorAll('.toast').forEach(t => t.remove());
  if (!hasil.length) throw new Error('Tidak ada foto yang cocok. ' + (catatan[0] || '') + ' Beri nama file dengan NISN, misalnya 0123456789.jpg.');
  hasil.sort((a, b) => a.s.kelas.localeCompare(b.s.kelas) || a.s.nama.localeCompare(b.s.nama));
  const lama = hasil.filter(x => x.s.ada_foto).length, ganti = h('input', { type: 'checkbox' }), grid = h('div', { style: 'display:grid;grid-template-columns:repeat(auto-fill,minmax(112px,1fr));gap:12px' });
  const dipakai = () => hasil.filter(x => ganti.checked || !x.s.ada_foto);
  const sisa = BI.siswa.filter(s => s.status === 'aktif' && !s.ada_foto && !pakai.has(s.id)), jumlah = h('b', {});
  const gambarGrid = () => { jumlah.textContent = String(dipakai().length); grid.replaceChildren(...hasil.map(x => { const lewat = x.s.ada_foto && !ganti.checked; return h('div', { style: 'text-align:center;font-size:12px;line-height:1.35' + (lewat ? ';opacity:.45' : '') },
    h('img', { src: x.foto, alt: 'Foto ' + x.s.nama, loading: 'lazy', style: 'width:90px;height:120px;object-fit:cover;border-radius:8px;border:1px solid var(--line)' }),
    h('div', { style: 'font-weight:600' }, x.s.nama), h('div', { style: 'color:var(--muted)' }, x.s.kelas || '-'), h('div', { style: 'color:var(--muted);overflow-wrap:anywhere' }, x.nama), x.s.ada_foto ? h('div', {}, lewat ? 'Dilewati' : 'Mengganti') : null); })); };
  ganti.onchange = gambarGrid; gambarGrid();
  const m = bukaModal('Periksa Foto Siswa', [
    h('div', { class: 'stats-strip' }, h('span', { class: 'stat-pill' }, 'Akan disimpan ', jumlah), h('span', { class: 'stat-pill' }, 'Sudah punya foto ', h('b', {}, String(lama))), h('span', { class: 'stat-pill' }, 'Tidak dipakai ', h('b', {}, String(catatan.length))), h('span', { class: 'stat-pill' }, 'Siswa aktif tanpa foto setelah ini ', h('b', {}, String(sisa.length)))),
    lama ? h('label', { class: 'msg info', style: 'display:flex;gap:8px;cursor:pointer' }, ganti, h('span', {}, 'Ganti juga foto ' + lama + ' siswa yang sudah punya foto')) : null,
    catatan.length ? h('details', { class: 'msg err', open: catatan.length <= 8 }, h('summary', {}, catatan.length + ' file tidak dipakai'), catatan.map(t => h('div', { style: 'overflow-wrap:anywhere' }, t))) : null,
    sisa.length ? h('details', { style: 'margin-bottom:12px' }, h('summary', { style: 'cursor:pointer' }, 'Lihat siswa aktif yang belum punya foto'), sisa.map(s => h('div', { style: 'font-size:12.5px' }, s.nama + ' — ' + (s.kelas || '-') + ' — ' + (s.nisn || 'tanpa NISN')))) : null, grid],
  [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan Foto', async () => {
    const kirim = dipakai(); let n = 0;
    if (!kirim.length) throw new Error('Tidak ada foto yang akan disimpan. Centang pilihan ganti bila ingin mengganti foto lama.');
    try {
      for (let i = 0; i < kirim.length; i += 20){
        const b = kirim.slice(i, i + 20);
        toast('Menyimpan foto ' + (i + b.length) + ' dari ' + kirim.length + '…', false, true);
        await biStore().simpan({ siswa: b.map(x => biKirim({ ...x.s, foto: x.foto })), riwayat: b.map(x => ({ siswa_id: x.s.id, aksi: x.s.ada_foto ? 'Foto diganti (massal)' : 'Foto ditambahkan (massal)', perubahan: [] })) });
        n += b.length;
      }
    } catch (e){
      m.close(); await biMuat(); render();
      throw new Error(n + ' dari ' + kirim.length + ' foto tersimpan, lalu terhenti: ' + (e.message || e) + ' Unggah ulang file yang sama; yang sudah tersimpan akan dilewati.');
    }
    await biMuat(); m.close(); render(); toast(n + ' foto siswa disimpan.');
  })], true);
}
function biModalStatus(s){
  const sel = h('select', {}, Object.entries(BI_STATUS).filter(([k]) => k !== 'perlu_konfirmasi' || s.status === k).map(([k, v]) => h('option', { value: k, selected: k === s.status }, v[0])));
  const isi = {}, inp = BI_AKHIR.map(([k, lbl, t]) => { isi[k] = biNilai(s, k); return h('div', {}, h('label', { class: 'f' }, lbl), biInput(k, t, isi[k], v => { isi[k] = v; })); });
  const m = bukaModal('Ubah Status — ' + s.nama, [h('div', { style: 'margin-bottom:12px' }, h('label', { class: 'f' }, 'Status'), sel), h('div', { class: 'grid2' }, inp),
    h('p', { class: 'hint' }, 'Tanggal wajib untuk lulus, pindah, dan keluar. Alasan wajib untuk pindah dan keluar. Pakai Dibatalkan hanya untuk data yang salah input.')],
  [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan Status', async () => {
    const st = sel.value, akhir = ['lulus', 'pindah', 'keluar'].includes(st);
    if (akhir && !/^\d{4}-\d\d-\d\d$/.test(biIsi('tanggal_akhir', isi.tanggal_akhir))) throw new Error('Tanggal wajib diisi.');
    if (['pindah', 'keluar'].includes(st) && !bersihkan(isi.alasan_akhir)) throw new Error('Alasan wajib diisi.');
    const baru = { ...s, status: st, pelengkap: { ...s.pelengkap } };
    BI_AKHIR.forEach(([k]) => { const t = biIsi(k, isi[k]); if (t && akhir) baru.pelengkap[k] = t; else delete baru.pelengkap[k]; });
    await biStoreSiswa(baru, 'Status diubah', biBeda(s, baru), 'Status ' + s.nama + ' disimpan.', () => m.close());
  })]);
}
function biModalTambah(){
  const isi = {}, f = ['nama', 'nipd', 'nisn', 'jenis_kelamin', 'tempat_lahir', 'tanggal_lahir', 'tanggal_masuk_sekolah'];
  const kelas = h('input', { type: 'text', placeholder: 'KELAS 7' });
  const m = bukaModal('Tambah Siswa Manual', [h('p', { class: 'msg info' }, 'Untuk siswa yang tidak ada di Dapodik. Siswa aktif sebaiknya ditarik dari Dapodik.'),
    h('div', { class: 'grid2' }, f.map(k => { const d = BI_FIELD.find(x => x[0] === k); return h('div', {}, h('label', { class: 'f' }, d[1]), biInput(k, d[2], '', v => { isi[k] = v; })); }), h('div', {}, h('label', { class: 'f' }, 'Kelas'), kelas))],
  [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Tambah', async () => {
    const s = biSiswaBaru({ kelas: normKelas(kelas.value) });
    if (s.kelas) s.tingkat = deteksiTingkat(s.kelas);
    for (const [k, v] of Object.entries(isi)){ const t = biIsi(k, v); if (t) s.pelengkap[k] = t; }
    biTurunan(s);
    if (!s.nama) throw new Error('Nama siswa wajib diisi.');
    const kembar = BI.siswa.find(x => x.status !== 'dibatalkan' && ((s.nisn && x.nisn === s.nisn) || (normNama(x.nama) === normNama(s.nama) && biNilai(x, 'tanggal_lahir') === biNilai(s, 'tanggal_lahir'))));
    if (kembar) throw new Error('Siswa ini tampaknya sudah ada: ' + kembar.nama + ' (NISN ' + (kembar.nisn || '-') + ').');
    await biStoreSiswa(s, 'Ditambahkan manual', biBeda(null, s), s.nama + ' ditambahkan.', () => m.close());
  })]);
}
function biModalSemester(s, x){
  const p = biInputPeriode(x ? { ta: x.tahun_ajaran, smt: x.semester } : biPeriode());
  if (x){ p.ta.readOnly = true; p.smt.disabled = true; }
  const teks = (v, ph) => h('input', { type: 'text', value: v || '', placeholder: ph || '' }), had = (x && x.kehadiran) || {};
  const kelas = teks(x ? x.kelas : s.kelas), wali = teks(x && x.wali), kep = teks(x && x.keputusan, 'Naik ke kelas 8');
  const [sk, iz, al] = ['sakit', 'izin', 'alpa'].map(k => h('input', { type: 'number', min: 0, value: had[k] || 0 }));
  const tb = h('tbody', {});
  const baris = (n) => { const tr = h('tr', {}); tr.biAsal = n; tr.append(h('td', {}, teks(n.mapel)), h('td', { style: 'width:90px' }, h('input', { type: 'number', min: 0, max: 100, value: n.nilai })), h('td', {}, teks(n.deskripsi)),
    h('td', {}, h('button', { type: 'button', class: 'sm ghost danger', title: 'Hapus baris', onclick: () => tr.remove() }, '×'))); tb.append(tr); };
  (x && x.nilai.length ? x.nilai : S.mapel.map(m => ({ mapel: m.nama, nilai: '', deskripsi: '' }))).forEach(baris);
  const kotak = (l, el) => h('div', {}, h('label', { class: 'f' }, l), el);
  const m = bukaModal((x ? 'Ubah' : 'Tambah') + ' Semester — ' + s.nama, [
    h('div', { style: 'display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:12px' }, p.el, kotak('Kelas', kelas), kotak('Wali kelas', wali), kotak('Sakit (hari)', sk), kotak('Izin (hari)', iz), kotak('Alpa (hari)', al), kotak('Keputusan', kep)),
    h('div', { class: 'tpwrap', style: 'max-height:44vh' }, h('table', { class: 'tbl-compact' }, h('thead', {}, h('tr', {}, ['Mata Pelajaran', 'Nilai', 'Capaian', ''].map(t => h('th', {}, t)))), tb)),
    h('button', { type: 'button', class: 'sm', style: 'margin-top:8px', onclick: () => baris({ mapel: '', nilai: '', deskripsi: '' }) }, '+ Mata pelajaran')
  ], [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan', async () => {
    const { ta, smt } = p.baca();
    if (!x && BI.detail.semester.some(z => z.tahun_ajaran === ta && z.semester === smt)) throw new Error('Semester itu sudah ada. Gunakan tombol Ubah.');
    const nilai = [];
    for (const tr of tb.children){
      const [a, b, c] = [...tr.querySelectorAll('input')].map(i => i.value.trim());
      if (b === '') continue;
      if (!a) throw new Error('Ada nilai tanpa nama mata pelajaran.');
      if (isNaN(+b) || +b < 0 || +b > 100) throw new Error('Nilai ' + a + ' harus 0–100.');
      if (nilai.some(n => normNama(n.mapel) === normNama(a))) throw new Error('Mata pelajaran ' + a + ' tercatat dua kali.');
      nilai.push({ mapel: a, nilai: +b, deskripsi: c });
    }
    const kh = { sakit: Math.max(0, +sk.value || 0), izin: Math.max(0, +iz.value || 0), alpa: Math.max(0, +al.value || 0) };
    const kls = normKelas(kelas.value);
    const baru = { siswa_id: s.id, tahun_ajaran: ta, semester: smt, tingkat: kls ? deteksiTingkat(kls) : null, kelas: kls, wali: bersihkan(wali.value), keputusan: bersihkan(kep.value), nilai, kehadiran: kh, dasar: x ? x.diubah_pada : null };
    const beda = biBedaNilai(x ? x.nilai : [], nilai);
    [['Kelas', 'kelas'], ['Wali kelas', 'wali'], ['Keputusan', 'keputusan']].forEach(([f, k]) => { const l = (x && x[k]) || ''; if (l !== baru[k]) beda.push({ f, l, b: baru[k] }); });
    ['sakit', 'izin', 'alpa'].forEach(k => { if ((+had[k] || 0) !== kh[k]) beda.push({ f: 'Kehadiran ' + k, l: String(had[k] || 0), b: String(kh[k]) }); });
    await biStore().simpan({ semester: [baru], riwayat: [{ siswa_id: s.id, aksi: 'Semester ' + ta + ' / ' + smt + ' diubah', perubahan: beda }] });
    await biMuat(); m.close(); render(); toast('Semester disimpan.');
  })], true);
}
function biBedaNilai(lama, baru){
  const L = new Map(lama.map(n => [normNama(n.mapel), n])), out = [];
  baru.forEach(n => { const a = L.get(normNama(n.mapel)); if (!a || +a.nilai !== +n.nilai) out.push({ f: 'Nilai ' + n.mapel, l: a ? String(a.nilai) : '', b: String(n.nilai) }); L.delete(normNama(n.mapel)); });
  L.forEach(a => out.push({ f: 'Nilai ' + a.mapel, l: String(a.nilai), b: '' }));
  return out;
}
function biGabungNilai(lama, baru){
  const M = new Map(lama.map(n => [normNama(n.mapel), n]));
  baru.forEach(n => { const a = M.get(normNama(n.mapel)); M.set(normNama(n.mapel), { ...n, deskripsi: n.deskripsi || (a && a.deskripsi) || '' }); });
  return [...M.values()];
}

/* ---------------- tarik dari Dapodik ---------------- */
function biRencana(pd, rombel, periode){
  const kelasOf = new Map();
  rombel.filter(r => String(r.jenis_rombel) === '1').forEach(r => (r.anggota_rombel || []).forEach(a => kelasOf.set(a.peserta_didik_id,
    { kelas: normKelas(r.nama), tingkat: Number(r.tingkat_pendidikan_id) || deteksiTingkat(r.nama), wali: biTeks(r.ptk_id_str) })));
  const byId = new Map(BI.siswa.filter(s => s.peserta_didik_id).map(s => [s.peserta_didik_id, s]));
  const nisnDb = new Map(); BI.siswa.filter(s => !s.peserta_didik_id && s.nisn && s.status !== 'dibatalkan').forEach(s => nisnDb.set(s.nisn, nisnDb.has(s.nisn) ? null : s));
  const R = { baru: [], berubah: [], sama: 0, hilang: [], kosong: 0, kembali: [], semester: [], lewat: 0 }, ada = new Set(), kini = new Date().toISOString();
  for (const raw of pd){
    const pid = biTeks(raw.peserta_didik_id);
    if (!pid || !biTeks(raw.nama)){ R.lewat++; continue; }
    if (ada.has(pid)) continue;
    ada.add(pid);
    const r = { ...raw }; if (!biTeks(r.nama_ibu) && biTeks(r.nama_ibu_kandung)) r.nama_ibu = r.nama_ibu_kandung;
    const lama = byId.get(pid) || nisnDb.get(biIsi('nisn', r.nisn)) || null;
    const pokok = { ...(lama ? lama.data_pokok : {}) };
    for (const [k, v] of Object.entries(r)){ if (biIsi(k, v)) pokok[k] = v; else if (lama && BI_LABEL[k] && biIsi(k, pokok[k])) R.kosong++; }
    const kl = kelasOf.get(pid) || (biTeks(r.nama_rombel) ? { kelas: normKelas(r.nama_rombel), tingkat: Number(r.tingkat_pendidikan_id) || deteksiTingkat(r.nama_rombel), wali: '' } : null);
    const s = lama ? { ...lama } : biSiswaBaru({});
    Object.assign(s, { peserta_didik_id: pid, data_pokok: pokok, sinkron_pada: kini });
    if (kl){ s.kelas = kl.kelas; s.tingkat = kl.tingkat; }
    if (s.status === 'perlu_konfirmasi') s.status = 'aktif';
    else if (lama && lama.status !== 'aktif') R.kembali.push(s);
    biTurunan(s);
    const beda = biBeda(lama, s);
    if (lama && !lama.peserta_didik_id) beda.unshift({ f: 'Ditautkan ke Dapodik', l: '', b: 'cocok lewat NISN' });
    if (!lama) R.baru.push({ s, beda }); else if (beda.length) R.berubah.push({ s, beda }); else R.sama++;
    if (kl) R.semester.push({ s, kl });
  }
  R.hilang = BI.siswa.filter(s => s.peserta_didik_id && s.status === 'aktif' && !ada.has(s.peserta_didik_id));
  return R;
}
async function biTarik(){
  const st = await cekStatusBridge();
  if (!st || !st.configured) return bukaModalDapodik();
  toast('Menarik data dari Dapodik…', false, true);
  const [pd, rombel] = [await ambilDapodik('getPesertaDidik'), await ambilDapodik('getRombonganBelajar')];
  const sekolah = (await ambilDapodik('getSekolah').catch(() => []))[0] || null;
  await biMuat(); if (BI.galat) throw BI.galat;
  if (!pd.length) throw new Error('Dapodik tidak mengirim data siswa. Tidak ada yang diubah.');
  document.querySelectorAll('.toast').forEach(t => t.remove());
  const sm = (rombel.map(r => biTeks(r.semester_id)).find(x => /^\d{4}[12]$/.test(x))) || '';
  const per = sm ? { ta: sm.slice(0, 4) + '/' + (+sm.slice(0, 4) + 1), smt: +sm[4] } : biPeriode();
  const R = biRencana(pd, rombel), p = biInputPeriode(per);
  const banyakHilang = R.hilang.length > 5 && R.hilang.length > BI.siswa.filter(s => s.status === 'aktif').length * 0.4;
  const pil = (l, n) => h('span', { class: 'stat-pill' }, l + ' ', h('b', {}, String(n)));
  const rinci = (j, isi, buka) => isi.length ? h('details', { style: 'margin-top:12px', open: !!buka }, h('summary', { style: 'cursor:pointer;font-weight:600' }, j + ' (' + isi.length + ')'), h('div', { style: 'margin-top:8px' }, isi)) : null;
  const m = bukaModal('Periksa Data dari Dapodik', [
    h('div', { class: 'stats-strip' }, pil('Baru', R.baru.length), pil('Berubah', R.berubah.length), pil('Sama', R.sama), pil('Tidak ditemukan', R.hilang.length)),
    h('div', { class: 'grid2' }, p.el),
    h('p', { class: 'hint' }, sm ? 'Periode dibaca dari Dapodik.' : 'Dapodik tidak mengirim periode; diisi menurut tanggal hari ini. Pastikan sudah benar.'),
    banyakHilang ? h('p', { class: 'msg err' }, 'Banyak siswa tidak ditemukan. Bila Dapodik baru dipasang ulang atau berganti semester, pastikan datanya sudah lengkap sebelum menyimpan.') : null,
    R.kosong ? h('p', { class: 'msg info' }, R.kosong + ' isian kini kosong di Dapodik. Nilai lama di buku induk tetap dipertahankan.') : null,
    R.kembali.length ? h('p', { class: 'msg info' }, 'Masih ada di Dapodik tetapi berstatus lulus/pindah/keluar (status tidak diubah): ' + R.kembali.map(s => s.nama).join(', ')) : null,
    R.lewat ? h('p', { class: 'msg err' }, R.lewat + ' baris tanpa ID atau nama dilewati.') : null,
    rinci('Berubah', R.berubah.map(({ s, beda }) => h('div', { style: 'padding:7px 0;border-bottom:1px solid var(--line)' }, h('b', {}, s.nama), beda.map(b => h('div', { style: 'font-size:12.5px' }, b.f + ': ', h('span', { style: 'color:var(--muted)' }, b.l || '(kosong)'), ' → ' + (b.b || '(kosong)'))))), true),
    rinci('Tidak ditemukan, akan ditandai Perlu dikonfirmasi', R.hilang.map(s => h('div', {}, s.nama + ' — ' + (s.kelas || '-'))), true),
    rinci('Baru', R.baru.map(({ s }) => h('div', {}, s.nama + ' — ' + (s.kelas || 'tanpa kelas'))))
  ], [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan ke Buku Induk', async () => {
    const { ta, smt } = p.baca();
    const infoGuru = await simpanGuruDapodik();
    const siswa = [...R.baru, ...R.berubah].map(x => biKirim(x.s));
    const riwayat = [...R.baru.map(x => ({ siswa_id: x.s.id, aksi: 'Ditarik dari Dapodik', perubahan: x.beda })), ...R.berubah.map(x => ({ siswa_id: x.s.id, aksi: 'Diperbarui dari Dapodik', perubahan: x.beda }))];
    R.hilang.forEach(s => { const n = { ...s, status: 'perlu_konfirmasi' }; siswa.push(biKirim(n)); riwayat.push({ siswa_id: s.id, aksi: 'Tidak ditemukan di Dapodik', perubahan: biBeda(s, n) }); });
    const adaSmt = new Map(BI.semester.map(x => [biKunci(x), x])), semester = [];
    R.semester.forEach(({ s, kl }) => {
      const x = { siswa_id: s.id, tahun_ajaran: ta, semester: smt, tingkat: kl.tingkat, kelas: kl.kelas }; if (kl.wali) x.wali = kl.wali;
      const l = adaSmt.get(biKunci(x));
      if (!l || l.kelas !== x.kelas) semester.push(x);
    });
    const muatan = { siswa, semester, riwayat };
    if (sekolah && !BI.pengaturan.nama_sekolah) muatan.pengaturan = { ...biKopDapodik(sekolah), ...Object.fromEntries(Object.entries(BI.pengaturan).filter(([, v]) => v)) };
    if (!siswa.length && !semester.length && !muatan.pengaturan){ m.close(); toast('Tidak ada perubahan. Buku induk sudah sesuai Dapodik.' + infoGuru); return; }
    await biStore().simpan(muatan);
    await biMuat(); m.close(); render();
    toast('Buku induk diperbarui: ' + R.baru.length + ' baru, ' + R.berubah.length + ' berubah, ' + R.hilang.length + ' perlu dikonfirmasi.' + infoGuru);
  })], true);
}

/* ---------------- arsip nilai dari e-Rapor ini ---------------- */
function biCari(nisn, nis, nama, kelas){
  const L = BI.siswa.filter(s => s.status !== 'dibatalkan');
  const satu = (f) => { const x = L.filter(f); return x.length === 1 ? x[0] : null; };
  if (nisn){ const s = satu(s => s.nisn === nisn); if (s) return { s, lewat: 'NISN' }; }
  if (nis){ const s = satu(s => s.nis === nis && (!nama || normNama(s.nama) === normNama(nama))); if (s) return { s, lewat: 'NIS' }; }
  if (nama){
    const cocok = (s) => normNama(s.nama) === normNama(nama) && !(nisn && s.nisn && nisn !== s.nisn);
    const s = (kelas && satu(s => cocok(s) && s.kelas === kelas)) || satu(cocok);
    if (s) return { s, lewat: 'nama' };
  }
  return null;
}
async function biModalArsip(){
  if (!S.rombelList.length) throw new Error('Belum ada Master Kelas. Unggah dulu lewat Master & Cadangan.');
  if (!BI.siswa.length) throw new Error('Buku induk masih kosong. Tarik data dari Dapodik dulu.');
  await muatSemuaTPAdmin();
  const per = biPeriode();
  const selR = h('select', {}, S.rombelList.map(r => h('option', { value: r.id }, r.nama_kelas + ' (Semester ' + r.semester + ')')));
  const ta = h('input', { type: 'text', value: per.ta }), hasil = h('div', { style: 'margin-top:14px' });
  let siap = null;
  const tinjau = () => {
    siap = null; hasil.replaceChildren();
    const r = S.rombelList.find(x => String(x.id) === selR.value), t = ta.value.trim();
    if (!biTaValid(t)){ hasil.append(h('p', { class: 'msg err' }, 'Tahun ajaran harus berformat 2026/2027.')); return; }
    const kelas = normKelas(r.nama_kelas), baris = [], gagal = [], beda = [];
    for (const a of (r.siswa_list || [])){
      const c = biCari(bersihkan(a.nisn), '', a.nama, kelas);
      if (!c){ gagal.push(a.nama); continue; }
      const rekap = ambilRekapNilaiSiswa({ pesertaId: a.pesertaId, nisn: a.nisn, nama: a.nama }, r);
      const isi = rekap.filter(x => x.rec && x.rec.nilai !== '' && x.rec.nilai != null && !isNaN(+x.rec.nilai));
      const lama = BI.semester.find(x => x.siswa_id === c.s.id && x.tahun_ajaran === t && x.semester === +r.semester);
      if (lama && lama.kelas && lama.kelas !== kelas) beda.push(a.nama + ' (' + lama.kelas + ')');
      baris.push({ ...c, jumlah: isi.length, total: rekap.length, takValid: isi.filter(x => !x.valid.ok).length, nilai: isi.map(x => ({ mapel: x.mapel.nama, nilai: +x.rec.nilai, deskripsi: x.tpMeta.length ? x.desc.ringkas : '' })) });
    }
    const ada = baris.filter(b => b.jumlah), viaNama = baris.filter(b => b.lewat === 'nama');
    hasil.append(...[
      h('div', { class: 'stats-strip' }, h('span', { class: 'stat-pill' }, 'Siap diarsipkan ', h('b', {}, String(ada.length))), h('span', { class: 'stat-pill' }, 'Tanpa nilai ', h('b', {}, String(baris.length - ada.length))), h('span', { class: 'stat-pill' }, 'Tidak ada di buku induk ', h('b', {}, String(gagal.length)))),
      gagal.length ? h('p', { class: 'msg err' }, 'Dilewati karena tidak ditemukan di buku induk: ' + gagal.join(', ')) : null,
      viaNama.length ? h('p', { class: 'msg info' }, 'Dicocokkan lewat nama, bukan NISN. Periksa: ' + viaNama.map(b => b.s.nama).join(', ')) : null,
      beda.length ? h('p', { class: 'msg err' }, 'Kelas tidak sesuai riwayat pada tahun ajaran ini. Periksa tahun ajaran: ' + beda.join(', ')) : null,
      tabelSederhana(['Siswa', 'Mapel terisi', 'Catatan'], baris.map(b => [b.s.nama, b.jumlah + ' dari ' + b.total, b.jumlah < b.total ? 'Belum lengkap' : (b.takValid ? b.takValid + ' nilai belum valid di e-Rapor' : 'Lengkap')]))].filter(Boolean));
    siap = { r, t, kelas, ada };
  };
  selR.onchange = tinjau; ta.oninput = tinjau;
  const m = bukaModal('Arsipkan Nilai ke Buku Induk', [
    h('p', { class: 'hint', style: 'margin-top:0' }, 'Menyalin nilai dan capaian dari menu penilaian aplikasi ini. Setelah diarsipkan, nilai di buku induk tidak ikut berubah bila nilai diisi untuk semester berikutnya.'),
    h('div', { class: 'grid2' }, h('div', {}, h('label', { class: 'f' }, 'Kelas'), selR), h('div', {}, h('label', { class: 'f' }, 'Tahun ajaran nilai tersebut'), ta)), hasil],
  [h('button', { type: 'button', onclick: () => m.close() }, 'Tutup'), biTombol('primary', 'archive', 'Arsipkan Nilai', async () => {
    if (!siap) throw new Error('Periksa tahun ajaran.');
    if (!siap.ada.length) throw new Error('Belum ada nilai yang dapat diarsipkan di kelas ini.');
    const n = await biSimpanNilai(siap.ada.map(b => ({ s: b.s, nilai: b.nilai })), siap.t, +siap.r.semester, siap.kelas, 'Nilai diarsipkan dari e-Rapor');
    m.close(); render(); toast(n ? 'Nilai ' + n + ' siswa ' + siap.kelas + ' diarsipkan.' : 'Tidak ada perubahan nilai.');
  })], true);
  tinjau();
}
/* daftar: [{ s, nilai:[], kehadiran?, wali?, kelas?, ta?, smt?, tingkat?, ganti? }]. Mapel yang tidak ada di daftar baru
   dipertahankan, kecuali ganti = true. Semua periode disimpan dalam satu transaksi. */
async function biSimpanNilai(daftar, ta, smt, kelas, aksi){
  const lama = new Map((await biStore().semester([...new Set(daftar.map(d => d.s.id))])).map(x => [biKunci(x), x]));
  const semester = [], riwayat = [];
  for (const d0 of daftar){
    const d = { ...d0, nilai: [] };
    d0.nilai.forEach(n => { const mapel = biAlias(n.mapel); if (!d.nilai.some(z => normNama(z.mapel) === normNama(mapel))) d.nilai.push({ ...n, mapel }); });
    const x = { siswa_id: d.s.id, tahun_ajaran: d.ta || ta, semester: d.smt || smt }, l = lama.get(biKunci(x));
    const nilai = biGabungNilai(l && !d.ganti ? l.nilai : [], d.nilai), beda = biBedaNilai(l ? l.nilai : [], nilai);
    const hadir = d.kehadiran && { ...(l ? l.kehadiran : {}), ...d.kehadiran };
    if (hadir) Object.keys(d.kehadiran).forEach(k => { const a = l && l.kehadiran[k]; if (String(a == null ? '' : a) !== String(hadir[k])) beda.push({ f: 'Kehadiran ' + k, l: a == null ? '' : String(a), b: String(hadir[k]) }); });
    if (d.wali && d.wali !== (l && l.wali)) beda.push({ f: 'Wali kelas', l: (l && l.wali) || '', b: d.wali });
    if (l && !beda.length && JSON.stringify(nilai) === JSON.stringify(l.nilai)) continue;
    const kls = d.kelas || (l && l.kelas) || kelas;
    Object.assign(x, { nilai, kelas: kls, tingkat: d.tingkat || (kls ? deteksiTingkat(kls) : null), dasar: l ? l.diubah_pada : null });
    if (hadir) x.kehadiran = hadir;
    if (d.wali) x.wali = d.wali;
    semester.push(x); riwayat.push({ siswa_id: d.s.id, aksi: aksi + ' (' + x.tahun_ajaran + ' semester ' + x.semester + ')', perubahan: beda });
  }
  if (semester.length){ await biStore().simpan({ semester, riwayat }); await biMuat(); }
  return new Set(semester.map(x => x.siswa_id)).size;
}

/* ---------------- rapikan nama mapel ---------------- */
const biAlias = (nama) => (BI.pengaturan.mapel_alias || {})[biNorm(nama)] || nama;
const BI_SINGKATAN = {
  pai: 'pendidikan agama islam', 'pai bp': 'pendidikan agama islam', pp: 'pendidikan pancasila', 'p pancasila': 'pendidikan pancasila', 'b indo': 'bahasa indonesia', 'b indonesia': 'bahasa indonesia', bindo: 'bahasa indonesia', bin: 'bahasa indonesia',
  mtk: 'matematika', mat: 'matematika', ipa: 'ilmu pengetahuan alam', ips: 'ilmu pengetahuan sosial', 'b ing': 'bahasa inggris', 'b inggris': 'bahasa inggris', bing: 'bahasa inggris',
  pjok: 'pendidikan jasmani', itk: 'informatika', inf: 'informatika', tik: 'informatika', kka: 'koding dan kecerdasan artifisial', sbdp: 'seni budaya dan prakarya', sbk: 'seni budaya', sr: 'seni rupa', 'b mks': 'muatan lokal bahasa', 'b daerah': 'muatan lokal bahasa'
};
async function biModalMapel(){
  if (!BI.semester.length) throw new Error('Belum ada nilai di buku induk.');
  toast('Membaca nama mapel…', false, true);
  await biMuat(); if (BI.galat) throw BI.galat;
  const data = await biStore().semester(BI.siswa.map(s => s.id)), M = new Map();
  document.querySelectorAll('.toast').forEach(t => t.remove());
  data.forEach(x => x.nilai.forEach(n => { let m = M.get(n.mapel); if (!m) M.set(n.mapel, m = { nama: n.mapel, n: 0, per: new Set() }); m.n++; m.per.add(x.tahun_ajaran + ' smt ' + x.semester); }));
  if (!M.size) throw new Error('Belum ada nilai di buku induk.');
  const daftar = [...M.values()].sort((a, b) => a.nama.localeCompare(b.nama)), resmi = new Set(S.mapel.map(m => biNorm(m.nama)));
  const inti = (t) => biNorm(t.replace(/\([^)]*\)/g, ' ')), bobot = (m) => (resmi.has(biNorm(m.nama)) ? 1e6 : 0) + m.n;
  /* Saran hanya untuk singkatan yang dikenal dan nama yang sama di luar tanda kurung. */
  const saran = (m) => {
    const k = biNorm(m.nama), pj = BI_SINGKATAN[k], sg = S.mapel.find(x => x.singkat && biNorm(x.singkat) === k);
    const c = daftar.filter(x => x !== m && ((sg && biNorm(x.nama) === biNorm(sg.nama)) || (pj && biNorm(x.nama).startsWith(pj)) || (inti(x.nama) === inti(m.nama) && bobot(x) > bobot(m))));
    return c.length === 1 ? c[0].nama : (c.length ? c.sort((a, b) => bobot(b) - bobot(a))[0].nama : '');
  };
  const pilih = {}, keputusan = {}, disarankan = new Set();
  daftar.forEach(m => { const t = saran(m); if (t){ pilih[m.nama] = t; disarankan.add(m.nama); } });
  const tujuan = (nama) => { const lewat = new Set(); while (pilih[nama]){ if (lewat.has(nama)) throw new Error('Pilihan berputar: ' + [...lewat].join(' → ') + '. Tentukan satu nama tujuan.'); lewat.add(nama); nama = pilih[nama]; } return nama; };
  const siswa = new Map(BI.siswa.map(s => [s.id, s]));
  const hitung = () => {
    const ubah = [], bentrok = []; let pindah = 0;
    for (const x of data){
      const hasil = [], catat = []; let kena = false;
      for (const n of x.nilai){
        const t = tujuan(n.mapel), i = hasil.findIndex(z => normNama(z.mapel) === normNama(t));
        if (t !== n.mapel){ kena = true; pindah++; catat.push({ f: 'Nama mapel', l: n.mapel + ' (' + n.nilai + ')', b: t }); }
        if (i < 0){ hasil.push({ ...n, mapel: t, asal: n.mapel }); continue; }
        kena = true;
        const a = hasil[i];
        if (+a.nilai === +n.nilai){ a.deskripsi = a.deskripsi || n.deskripsi; continue; }
        const id = biKunci(x) + '|' + normNama(t), utama = n.mapel === t ? n : a, lain = utama === n ? a : n;
        const pakai = keputusan[id] === 'lain' ? lain : utama;
        bentrok.push({ id, x, t, utama, lain }); catat.push({ f: 'Nilai ' + t, l: a.asal + ' ' + a.nilai + ' / ' + n.mapel + ' ' + n.nilai, b: String(pakai.nilai) });
        hasil[i] = { ...pakai, mapel: t, asal: pakai.asal || pakai.mapel, deskripsi: pakai.deskripsi || '' };
      }
      if (kena) ubah.push({ x, nilai: hasil.map(({ asal, ...z }) => z), catat });
    }
    return { ubah, bentrok, pindah };
  };
  const tabel = h('div', {}), ring = h('div', { style: 'margin-top:12px' });
  const opsiNama = () => [...new Set([...daftar.map(m => m.nama), ...Object.values(pilih)])].sort((a, b) => a.localeCompare(b));
  const ringkas = () => {
    let H; try { H = hitung(); } catch (e){ ring.replaceChildren(h('p', { class: 'msg err' }, e.message)); return; }
    const unik = [...new Map(H.bentrok.map(b => [b.id, b])).values()];
    ring.replaceChildren(h('div', { class: 'stats-strip' }, h('span', { class: 'stat-pill' }, 'Nama digabung ', h('b', {}, String(Object.keys(pilih).length))), h('span', { class: 'stat-pill' }, 'Nilai dipindahkan ', h('b', {}, String(H.pindah))), h('span', { class: 'stat-pill' }, 'Nilai bentrok ', h('b', {}, String(unik.length)))),
      unik.length ? h('div', {}, h('p', { class: 'msg err' }, 'Siswa berikut punya dua nilai berbeda untuk mapel yang sama di semester yang sama. Pilih nilai yang benar.'),
        tabelSederhana(['Siswa', 'Semester', 'Mapel', 'Nilai yang dipakai'], unik.map(b => [siswa.get(b.x.siswa_id).nama, b.x.tahun_ajaran + ' / ' + b.x.semester, b.t,
          h('select', { 'aria-label': 'Nilai ' + siswa.get(b.x.siswa_id).nama + ' ' + b.t, onchange: (e) => { keputusan[b.id] = e.target.value; ringkas(); } }, h('option', { value: 'utama', selected: keputusan[b.id] !== 'lain' }, b.utama.nilai + ' (dari ' + (b.utama.asal || b.utama.mapel) + ')'), h('option', { value: 'lain', selected: keputusan[b.id] === 'lain' }, b.lain.nilai + ' (dari ' + (b.lain.asal || b.lain.mapel) + ')'))]))) : '');
  };
  const gambar = () => {
    tabel.replaceChildren(tabelSederhana(['Nama mapel tersimpan', 'Dipakai di', 'Gabungkan ke'], daftar.map(m => [h('div', {}, h('b', {}, m.nama), pilih[m.nama] && disarankan.has(m.nama) ? h('span', { class: 'badge tag', style: 'margin-left:6px' }, 'Saran') : null),
      h('span', { class: 'status' }, m.n + ' nilai • ' + [...m.per].sort().join(', ')),
      h('select', { 'aria-label': 'Gabungkan ' + m.nama + ' ke', style: 'min-width:230px', onchange: (e) => {
        let v = e.target.value;
        if (v === '*'){ v = bersihkan(prompt('Nama baru untuk "' + m.nama + '":', m.nama) || ''); if (v === m.nama) v = ''; }
        if (v) pilih[m.nama] = v; else delete pilih[m.nama];
        disarankan.delete(m.nama); gambar();
      } }, h('option', { value: '' }, 'Biarkan'), opsiNama().filter(n => n !== m.nama).map(n => h('option', { value: n, selected: pilih[m.nama] === n }, n)), h('option', { value: '*' }, 'Ketik nama lain…'))])));
    ringkas();
  };
  gambar();
  const m = bukaModal('Rapikan Nama Mapel', [h('p', { class: 'hint', style: 'margin-top:0' }, 'Pilih nama tujuan untuk mapel yang sebenarnya sama. Berlaku untuk semua siswa dan semester, dan diingat untuk impor serta arsip nilai berikutnya. Periksa yang bertanda Saran.'), tabel, ring],
    [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Gabungkan', async () => {
      const kunci = Object.keys(pilih);
      if (!kunci.length) throw new Error('Belum ada nama yang digabungkan.');
      const H = hitung(), alias = { ...(BI.pengaturan.mapel_alias || {}) };
      kunci.forEach(k => { alias[biNorm(k)] = tujuan(k); });
      Object.keys(alias).forEach(k => { const t = daftar.find(x => x.nama === alias[k] && pilih[x.nama]); if (t) alias[k] = tujuan(t.nama); });
      kunci.forEach(k => { delete alias[biNorm(tujuan(k))]; });
      for (let i = 0; i < H.ubah.length || i === 0; i += 300){
        const b = H.ubah.slice(i, i + 300);
        await biStore().simpan({ semester: b.map(u => ({ siswa_id: u.x.siswa_id, tahun_ajaran: u.x.tahun_ajaran, semester: u.x.semester, tingkat: u.x.tingkat, nilai: u.nilai, dasar: u.x.diubah_pada })),
          riwayat: b.map(u => ({ siswa_id: u.x.siswa_id, aksi: 'Nama mapel dirapikan (' + u.x.tahun_ajaran + ' semester ' + u.x.semester + ')', perubahan: u.catat })), ...(i === 0 ? { pengaturan: { ...BI.pengaturan, mapel_alias: alias } } : {}) });
      }
      await biMuat(); m.close(); render(); toast(H.pindah + ' nilai dirapikan ke ' + new Set(kunci.map(tujuan)).size + ' mapel.');
    })], true);
}

/* ---------------- kelulusan kelas 9 ---------------- */
async function biModalLulus(){
  await biMuat(); if (BI.galat) throw BI.galat;
  const semua = BI.siswa.filter(s => ['aktif', 'perlu_konfirmasi'].includes(s.status) && (s.tingkat || (s.kelas ? deteksiTingkat(s.kelas) : 0)) === 9)
    .sort((a, b) => a.kelas.localeCompare(b.kelas) || a.nama.localeCompare(b.nama));
  if (!semua.length) throw new Error('Tidak ada siswa kelas 9 yang aktif. Tarik dari Dapodik dulu bila kelasnya belum diperbarui.');
  const isiSmt = new Map();
  (await biStore().semester(semua.map(s => s.id))).forEach(x => { if (x.nilai.length) isiSmt.set(x.siswa_id, (isiSmt.get(x.siswa_id) || 0) + 1); });
  const rombel = [...new Set(semua.map(s => s.kelas))], sel = h('select', { 'aria-label': 'Rombel' }, h('option', { value: '' }, 'Semua kelas 9 (' + semua.length + ' siswa)'), rombel.map(k => h('option', { value: k }, k + ' (' + semua.filter(s => s.kelas === k).length + ' siswa)')));
  const tgl = h('input', { type: 'date', 'aria-label': 'Tanggal lulus', style: 'width:100%;padding:9px 12px;border:1px solid var(--line-strong);border-radius:var(--radius-md);background:var(--field);color:var(--ink);font:inherit' });
  const jumlah = h('b', {}), cekSemua = h('input', { type: 'checkbox', 'aria-label': 'Centang semua' }), badan = h('tbody', {});
  const baris = semua.map((s, i) => {
    const b = { s, cek: h('input', { type: 'checkbox', checked: true, 'aria-label': 'Luluskan ' + s.nama }), no: h('input', { type: 'text', value: biNilai(s, 'no_ijazah'), placeholder: 'Boleh menyusul', 'aria-label': 'Nomor ijazah ' + s.nama }) }, n = isiSmt.get(s.id) || 0;
    b.cek.onchange = () => hitung();
    b.tr = h('tr', {}, h('td', { style: 'text-align:center' }, b.cek), h('td', { style: 'font-weight:600' }, s.nama, s.status === 'perlu_konfirmasi' ? h('span', { class: 'sub-muted' }, 'Perlu dikonfirmasi: pastikan bukan pindah') : null), h('td', {}, s.kelas), h('td', {}, s.nisn || '-'), h('td', {}, h('span', { class: 'badge ' + (n >= 6 ? 'ok' : 'warn') }, n + ' dari 6')), h('td', {}, b.no));
    badan.append(b.tr); return b;
  });
  const tampak = () => baris.filter(b => !sel.value || b.s.kelas === sel.value), dipilih = () => tampak().filter(b => b.cek.checked);
  const hitung = () => { const t = tampak(), n = dipilih().length; jumlah.textContent = n + ' dari ' + t.length; cekSemua.checked = n === t.length; cekSemua.indeterminate = n > 0 && n < t.length; };
  sel.onchange = () => { baris.forEach(b => { b.tr.hidden = !!sel.value && b.s.kelas !== sel.value; }); hitung(); };
  cekSemua.onchange = () => { tampak().forEach(b => { b.cek.checked = cekSemua.checked; }); hitung(); };
  hitung();
  const kurang = baris.filter(b => (isiSmt.get(b.s.id) || 0) < 6).length;
  const m = bukaModal('Luluskan Siswa Kelas 9', [h('p', { class: 'hint', style: 'margin-top:0' }, 'Hapus centang siswa yang tidak lulus; statusnya tetap Aktif.'),
    h('div', { class: 'grid2', style: 'margin-bottom:10px' }, h('div', {}, h('label', { class: 'f' }, 'Rombel'), sel), h('div', {}, h('label', { class: 'f' }, 'Tanggal lulus'), tgl)),
    kurang ? h('p', { class: 'msg info' }, kurang + ' siswa belum memiliki nilai 6 semester di buku induk. Tetap bisa diluluskan; nilainya dapat dilengkapi kemudian lewat arsip atau impor leger.') : null,
    h('p', { style: 'margin:0 0 8px' }, 'Akan diluluskan: ', jumlah, ' siswa'),
    h('div', { class: 'tpwrap', style: 'max-height:46vh' }, h('table', { class: 'tbl-compact' }, h('thead', {}, h('tr', {}, h('th', { style: 'text-align:center' }, cekSemua), ['Nama', 'Rombel', 'NISN', 'Semester bernilai', 'Nomor ijazah'].map(t => h('th', {}, t)))), badan))],
    [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'award', 'Luluskan yang Dicentang', async () => {
      const pilih = dipilih();
      if (!tgl.value) throw new Error('Tanggal lulus wajib diisi.');
      if (!pilih.length) throw new Error('Belum ada siswa yang dicentang.');
      if (!confirm('Tandai ' + pilih.length + ' siswa ' + (sel.value || 'kelas 9') + ' lulus pada ' + biTglIndo(tgl.value) + '?')) return;
      const siswa = [], riwayat = [];
      pilih.forEach(({ s, no }) => { const n = { ...s, status: 'lulus', pelengkap: { ...s.pelengkap, tanggal_akhir: tgl.value } }; if (bersihkan(no.value)) n.pelengkap.no_ijazah = bersihkan(no.value);
        siswa.push(biKirim(n)); riwayat.push({ siswa_id: s.id, aksi: 'Diluluskan', perubahan: biBeda(s, n) }); });
      await biStore().simpan({ siswa, riwayat });
      await biMuat(); m.close(); render(); toast(pilih.length + ' siswa kelas 9 ditandai lulus.');
    })], true);
}

/* ---------------- impor Excel dengan pemetaan kolom ---------------- */
function biBacaExcel(buf){
  if (!window.XLSX) throw new Error('Pustaka Excel belum termuat. Periksa koneksi internet.');
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  return wb.SheetNames.map(nama => {
    const ws = wb.Sheets[nama], rng = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null, rows = [];
    if (rng) for (let r = rng.s.r; r <= Math.min(rng.e.r, rng.s.r + 5000); r++){
      const b = [];
      for (let c = rng.s.c; c <= Math.min(rng.e.c, rng.s.c + 120); c++){
        const x = ws[XLSX.utils.encode_cell({ r, c })];
        let v = '';
        if (x && x.v != null && x.t !== 'e'){
          if (x.t === 'n' && x.w && /[\/\-]|[a-z]{3}/i.test(x.w) && !/^-?[\d.,]+(e[+-]?\d+)?%?$/i.test(x.w)){ const d = XLSX.SSF.parse_date_code(x.v); v = d ? d.y + '-' + String(d.m).padStart(2, '0') + '-' + String(d.d).padStart(2, '0') : x.w; }
          else if (x.t === 'n') v = Number.isInteger(x.v) ? (/^0\d+$/.test(x.w || '') ? x.w : x.v.toFixed(0)) : String(x.v);
          else v = bersihkan(String(x.v));
        }
        b.push({ v, angka: !!x && x.t === 'n' });
      }
      rows.push({ no: r + 1, sel: b });
    }
    /* Sel gabungan: isi sel pertamanya dicatat di seluruh kotak (g) agar judul bertingkat terbaca. */
    (rng && ws['!merges'] || []).forEach(m => {
      const asal = rows[m.s.r - rng.s.r] && rows[m.s.r - rng.s.r].sel[m.s.c - rng.s.c];
      if (!asal || !asal.v) return;
      for (let r = m.s.r; r <= m.e.r; r++) for (let c = m.s.c; c <= m.e.c; c++){ const x = rows[r - rng.s.r] && rows[r - rng.s.r].sel[c - rng.s.c]; if (x) x.g = asal.v; }
    });
    return { nama, rows };
  }).filter(s => s.rows.some(r => r.sel.some(c => c.v)));
}
const biNorm = (t) => bersihkan(t).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const BI_TEBAK = {
  nama: ['nama', 'nama siswa', 'nama lengkap', 'nama peserta didik', 'peserta didik'], nipd: ['nis', 'nipd', 'no induk', 'nomor induk', 'nis lokal'], nisn: ['nisn'], nik: ['nik', 'nik siswa'],
  jenis_kelamin: ['jk', 'l p', 'lp', 'jenis kelamin', 'kelamin'], agama_id_str: ['agama'], tanggal_lahir: ['tanggal lahir', 'tgl lahir'], alamat_jalan: ['alamat', 'jalan'], desa_kelurahan: ['desa', 'kelurahan', 'desa kelurahan'],
  nama_ayah: ['ayah', 'nama ayah'], nama_ibu: ['ibu', 'nama ibu', 'nama ibu kandung'], nama_wali: ['wali', 'nama wali'], pekerjaan_ayah_id_str: ['pekerjaan ayah'], pekerjaan_ibu_id_str: ['pekerjaan ibu'],
  nomor_telepon_seluler: ['hp', 'no hp', 'nomor hp', 'telepon'], sekolah_asal: ['sekolah asal', 'asal sekolah', 'asal sd'], tanggal_masuk_sekolah: ['tanggal masuk', 'tgl masuk', 'tanggal diterima', 'diterima tanggal'],
  no_ijazah: ['no ijazah', 'nomor ijazah', 'no seri ijazah'], tanggal_akhir: ['tanggal lulus', 'tgl lulus', 'tanggal keluar'], _kelas: ['kelas', 'rombel', 'rombel saat ini', 'nama rombel', 'kelas terakhir'],
  _wali: ['wali kelas'], sakit: ['sakit', 's'], izin: ['izin', 'ijin', 'i'], alpa: ['alpa', 'alpha', 'tanpa keterangan', 'a'], _mapel: ['mapel', 'mata pelajaran', 'nama mapel'], _nilai: ['nilai', 'nilai akhir', 'nilai rapor'], _desk: ['deskripsi', 'capaian', 'capaian kompetensi']
};
/* Menampilkan isi file, meminta arti tiap kolom, lalu memanggil lanjut(baris, peta). */
function biPetakan(judul, buf, sasaran, profilKey, tebakLain, atas, lanjut){
  const lembar = biBacaExcel(buf);
  if (!lembar.length) throw new Error('File Excel kosong.');
  const selL = h('select', {}, lembar.map((l, i) => h('option', { value: i }, l.nama))), inpH = h('input', { type: 'number', min: 1 }), wadah = h('div', { style: 'margin-top:12px' });
  let peta = [], rows = [], hIdx = 0;
  const profil = () => LS.get(profilKey, {});
  const sidik = (hd) => hd.map(biNorm).join('|');
  const gambar = () => {
    const hd = rows[hIdx] ? rows[hIdx].sel.map(c => c.v || c.g || '') : [], simpanan = profil()[sidik(hd)];
    const dipakai = new Set();
    peta = hd.map((t, i) => {
      const n = biNorm(t);
      let k = simpanan ? simpanan[i] : '';
      if (!simpanan && n){
        k = (sasaran.find(([kk, l]) => (BI_TEBAK[kk] || []).includes(n) || biNorm(l) === n) || [''])[0];
        if (!k && tebakLain) k = tebakLain(t, n);
      }
      if (k && !k.startsWith('mapel:') && dipakai.has(k)) k = '';
      if (k && !sasaran.some(x => x[0] === k) && !k.startsWith('mapel:')) k = '';
      dipakai.add(k); return k || '';
    });
    const contoh = rows.slice(hIdx + 1).filter(r => r.sel.some(c => c.v)).slice(0, 3);
    wadah.replaceChildren(simpanan ? h('p', { class: 'msg ok' }, 'Susunan kolom ini pernah dipakai; pilihan sebelumnya diterapkan.') : null || '',
      h('div', { class: 'tpwrap', style: 'max-height:42vh' }, h('table', { class: 'tbl-compact' }, h('thead', {}, h('tr', {}, ['Judul kolom di file', 'Contoh isi', 'Artinya'].map(t => h('th', {}, t)))),
        h('tbody', {}, hd.map((t, i) => (!t && !contoh.some(r => r.sel[i].v)) ? null : h('tr', {}, h('td', {}, t || '(tanpa judul)'), h('td', { class: 'status' }, contoh.map(r => r.sel[i].v).filter(Boolean).join(' | ').slice(0, 70) || '-'),
          h('td', {}, h('select', { 'aria-label': 'Arti kolom ' + (t || i + 1), style: 'min-width:220px', onchange: (e) => { peta[i] = e.target.value; } }, h('option', { value: '' }, '(abaikan)'),
            sasaran.map(([k, l]) => h('option', { value: k, selected: peta[i] === k }, l)), tebakLain && t ? h('option', { value: 'mapel:' + (peta[i].startsWith('mapel:') ? peta[i].slice(6) : t), selected: peta[i].startsWith('mapel:') }, 'Nilai mapel: ' + (peta[i].startsWith('mapel:') ? peta[i].slice(6) : t)) : null))))))));
  };
  const gantiLembar = () => {
    rows = lembar[+selL.value].rows;
    const skor = rows.slice(0, 25).map(r => r.sel.filter(c => c.v && Object.values(BI_TEBAK).some(l => l.includes(biNorm(c.v)))).length);
    hIdx = Math.max(0, skor.indexOf(Math.max(...skor)));
    inpH.value = rows[hIdx].no; gambar();
  };
  selL.onchange = gantiLembar;
  inpH.onchange = () => { const i = rows.findIndex(r => r.no === +inpH.value); if (i >= 0){ hIdx = i; gambar(); } };
  gantiLembar();
  const m = bukaModal(judul, [h('div', { class: 'grid2', style: 'margin-bottom:10px' }, atas || [], h('div', {}, h('label', { class: 'f' }, 'Lembar Excel'), selL), h('div', {}, h('label', { class: 'f' }, 'Judul kolom ada di baris'), inpH)), wadah],
    [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'arrow-right', 'Periksa Data', async () => {
      const pakai = peta.filter(k => k), ganda = pakai.find((k, i) => pakai.indexOf(k) !== i);
      if (ganda) throw new Error('Dua kolom memiliki arti yang sama: ' + ((sasaran.find(x => x[0] === ganda) || [0, ganda])[1]) + '.');
      if (!pakai.some(k => ['nama', 'nisn', 'nipd'].includes(k))) throw new Error('Pilih minimal satu kolom Nama, NIS, atau NISN.');
      const data = rows.slice(hIdx + 1).filter(r => r.sel.some(c => c.v)).map(r => { const o = { _no: r.no, _angka: {} }; peta.forEach((k, i) => { if (k && r.sel[i]){ o[k] = r.sel[i].v; o._angka[k] = r.sel[i].angka; } }); return o; })
        .filter(o => o.nama || o.nisn || o.nipd);
      if (!data.length) throw new Error('Tidak ada baris data di bawah judul kolom.');
      data.forEach(o => { if (o.nisn && o._angka.nisn && /^\d{7,9}$/.test(o.nisn)) o.nisn = o.nisn.padStart(10, '0'); });
      if (await lanjut(data, peta) !== false){ const P = profil(); P[sidik(rows[hIdx].sel.map(c => c.v || c.g || ''))] = peta.slice(); LS.set(profilKey, P); m.close(); }
    })], true);
}
async function biImporSiswa(file){
  const isiFile = biBacaExcel(await file.arrayBuffer());
  if (biBacaLeger(isiFile) || biBacaLegerSemester(isiFile)) throw new Error('Ini file leger nilai. Gunakan tombol Impor Nilai / Leger (Excel).');
  const sas = [...BI_FIELD.map(([k, l]) => [k, l]), ['_kelas', 'Kelas terakhir']];
  biPetakan('Impor Siswa Lama', await file.arrayBuffer(), sas, 'bi_profil_siswa', null, null, (data) => {
    const stAwal = h('select', {}, ['lulus', 'pindah', 'keluar', 'aktif'].map(k => h('option', { value: k }, BI_STATUS[k][0])));
    const masalah = [], terlihat = new Map();
    const baris = data.map(o => {
      const isi = {};
      BI_FIELD.forEach(([k]) => { const t = biIsi(k, o[k]); if (t) isi[k] = t; });
      ['nik', 'no_kk', 'nik_ayah', 'nik_ibu', 'nik_wali'].forEach(k => { if (isi[k] && o._angka[k] && isi[k].length >= 16){ delete isi[k]; masalah.push('Baris ' + o._no + ': ' + BI_LABEL[k] + ' tersimpan sebagai angka di Excel sehingga digit akhirnya tidak dapat dipercaya; dikosongkan.'); } });
      ['tanggal_lahir', 'tanggal_akhir', 'tanggal_masuk_sekolah'].forEach(k => { if (isi[k] && !/^\d{4}-\d\d-\d\d$/.test(isi[k])) masalah.push('Baris ' + o._no + ': ' + BI_LABEL[k] + ' "' + isi[k] + '" tidak dikenali; disimpan sebagai teks.'); });
      if (!isi.nama){ masalah.push('Baris ' + o._no + ': nama kosong, dilewati.'); return null; }
      const id = isi.nisn || normNama(isi.nama) + '|' + (isi.tanggal_lahir || '');
      if (terlihat.has(id)){ masalah.push('Baris ' + o._no + ': sama dengan baris ' + terlihat.get(id) + ', dilewati.'); return null; }
      terlihat.set(id, o._no);
      const L = BI.siswa.filter(s => s.status !== 'dibatalkan');
      const pasti = (isi.nisn && L.find(s => s.nisn === isi.nisn)) || null, duga = pasti || L.find(s => normNama(s.nama) === normNama(isi.nama) && !(s.nisn && isi.nisn)) || null;
      const sel = h('select', { 'aria-label': 'Tindakan untuk ' + isi.nama }, duga ? h('option', { value: 'isi', selected: !!pasti }, 'Lengkapi yang kosong') : null, pasti ? null : h('option', { value: 'baru', selected: !duga }, 'Tambah sebagai siswa baru'), h('option', { value: 'lewat', selected: !!duga && !pasti }, 'Lewati'));
      return { o, isi, duga, pasti, sel };
    }).filter(Boolean);
    if (!baris.length) throw new Error('Tidak ada baris yang dapat diimpor. ' + (masalah[0] || ''));
    const ragu = baris.filter(b => b.duga && !b.pasti).length;
    const m = bukaModal('Periksa Sebelum Impor', [
      h('div', { class: 'stats-strip' }, h('span', { class: 'stat-pill' }, 'Baru ', h('b', {}, String(baris.filter(b => !b.duga).length))), h('span', { class: 'stat-pill' }, 'Sudah ada (NISN sama) ', h('b', {}, String(baris.filter(b => b.pasti).length))), h('span', { class: 'stat-pill' }, 'Nama sama, perlu diputuskan ', h('b', {}, String(ragu)))),
      h('div', { style: 'max-width:300px;margin-bottom:10px' }, h('label', { class: 'f' }, 'Status untuk siswa baru'), stAwal),
      masalah.length ? h('details', { class: 'msg err' }, h('summary', {}, masalah.length + ' catatan pada file'), masalah.map(t => h('div', {}, t))) : null,
      tabelSederhana(['Baris', 'Nama di file', 'NISN', 'Sudah ada di buku induk', 'Tindakan'], baris.map(b => [b.o._no, b.isi.nama, b.isi.nisn || '-', b.duga ? b.duga.nama + ' (' + (b.duga.nisn || 'tanpa NISN') + ', ' + BI_STATUS[b.duga.status][0] + ')' : '-', b.sel]))],
    [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan Impor', async () => {
      const siswa = [], riwayat = [], dipakai = new Set();
      for (const b of baris){
        if (b.sel.value === 'lewat') continue;
        const kls = normKelas(b.o._kelas || '');
        if (b.sel.value === 'isi'){
          if (dipakai.has(b.duga.id)) throw new Error('Dua baris melengkapi siswa yang sama: ' + b.duga.nama + '. Lewati salah satunya.');
          dipakai.add(b.duga.id);
          const n = { ...b.duga, pelengkap: { ...b.duga.pelengkap } };
          for (const [k, v] of Object.entries(b.isi)) if (!biNilai(n, k)) n.pelengkap[k] = v;
          if (!n.kelas && kls){ n.kelas = kls; n.tingkat = deteksiTingkat(kls); }
          biTurunan(n); const beda = biBeda(b.duga, n);
          if (beda.length){ siswa.push(biKirim(n)); riwayat.push({ siswa_id: n.id, aksi: 'Dilengkapi dari Excel', perubahan: beda }); }
        } else {
          const n = biTurunan(biSiswaBaru({ status: stAwal.value, pelengkap: b.isi, kelas: kls, tingkat: kls ? deteksiTingkat(kls) : null }));
          siswa.push(biKirim(n)); riwayat.push({ siswa_id: n.id, aksi: 'Diimpor dari Excel', perubahan: biBeda(null, n) });
        }
      }
      if (!siswa.length) throw new Error('Tidak ada data yang perlu disimpan.');
      await biStore().simpan({ siswa, riwayat });
      m.close(); BI.status = 'ALL'; BI.rinci = BI.akhir = 'ALL'; await biMuat(); render(); toast(siswa.length + ' data siswa disimpan dari Excel.');
    })], true);
  });
}
function biMapel(n){
  const tetap = (BI.pengaturan.mapel_alias || {})[n]; if (tetap) return tetap;
  const alias = { mtk: 'matematika', mat: 'matematika', bindo: 'bahasa indonesia', 'b indonesia': 'bahasa indonesia', 'b indo': 'bahasa indonesia', 'b inggris': 'bahasa inggris', 'b ing': 'bahasa inggris', ipa: 'ilmu pengetahuan alam', ips: 'ilmu pengetahuan sosial' };
  const cari = (x) => { const m = S.mapel.find(m => biNorm(m.nama) === x || (m.singkat && biNorm(m.singkat) === x)); return m ? m.nama : ''; };
  return cari(n) || cari(alias[n] || n) || (S.mapel.find(m => alias[n] && biNorm(m.nama).startsWith(alias[n])) || {}).nama || '';
}

/* Periode, kelas, dan daftar singkatan mapel dari kepala/kaki file e-Rapor. */
function biInfoFile(rows){
  let ta = '', smt = 0, kelas = '';
  rows.slice(0, 12).forEach(r => {
    const t = r.sel.map(c => c.v).join(' '), y = t.match(/(20\d{2})\s*\/\s*(20\d{2})/), g = t.match(/\b(GANJIL|GENAP)\b/i);
    if (y && !ta && +y[2] === +y[1] + 1) ta = y[1] + '/' + y[2];
    if (g && !smt) smt = /ganjil/i.test(g[1]) ? 1 : 2;
    const j = r.sel.findIndex(c => /^kelas\s*:?$/i.test(c.v));
    if (j >= 0 && !kelas) kelas = normKelas((r.sel.slice(j + 1).find(c => c.v) || { v: '' }).v.replace(/^\s*:\s*/, ''));
  });
  return { ta, smt, kelas };
}
/* ---------- Leger e-Rapor per semester: singkatan mapel di bawah "MATA PELAJARAN", kepanjangannya di bawah tabel ---------- */
function biBacaLegerSemester(lembar){
  for (const { rows } of lembar){
    const a = rows.slice(0, 30).findIndex(r => r.sel.some(c => /^mata pelajaran$/i.test(c.v)) && r.sel.some(c => BI_TEBAK.nama.includes(biNorm(c.v))));
    if (a < 0) continue;
    const mulai = rows.findIndex((r, i) => i > a && r.sel.some((c, j) => /^\d+$/.test(c.v) && biNorm(rows[a].sel[j].v) === 'no'));
    if (mulai < 0) continue;
    const singkat = {};
    rows.slice(mulai).forEach(r => { const isi = r.sel.filter(c => c.v); const m = isi.length === 1 && isi[0].v.match(/^([^:]{1,15}?)\s*:\s*(.+)$/); if (m) singkat[biNorm(m[1])] = bersihkan(m[2]); });
    const id = {}, kolom = [], hadir = {};
    rows[a].sel.forEach((c, i) => {
      const n = biNorm(c.v || c.g || '');
      if (n === 'no') id.no = i;
      ['nama', 'nisn', 'nipd'].forEach(k => { if (id[k] == null && BI_TEBAK[k].includes(n)) id[k] = i; });
      const bawah = rows.slice(a + 1, mulai).map(r => r.sel[i].v).filter(Boolean);
      if (n === 'mata pelajaran' && bawah.length){ const t = bawah[0], k = biNorm(t); if (/^(rata|rerata|jumlah|jml|total|peringkat|rank)/.test(k)) return; kolom.push({ i, smt: 1, mapel: singkat[k] ? (biMapel(biNorm(singkat[k])) || singkat[k]) : (biMapel(k) || t) }); }
      else bawah.forEach(t => ['sakit', 'izin', 'alpa'].forEach(k => { if (BI_TEBAK[k].includes(biNorm(t))) hadir[k] = i; }));
    });
    if (!kolom.length || id.no == null) continue;
    const siswa = [];
    for (const r of rows.slice(mulai)){
      if (!/^\d+$/.test(r.sel[id.no].v)) break;
      const v = (k) => id[k] == null ? '' : r.sel[id[k]].v;
      let nisn = biIsi('nisn', v('nisn')); if (/^\d{7,9}$/.test(nisn)) nisn = nisn.padStart(10, '0');
      if (v('nama')) siswa.push({ no: r.no, nama: biTeks(v('nama')), nisn, nis: biIsi('nipd', v('nipd')), sel: r.sel });
    }
    if (siswa.length) return { ...biInfoFile(rows), satu: true, kolom, hadir, siswa };
  }
  return null;
}

/* ---------- Leger e-Rapor "SEMESTER 1 S.D 6": baris mapel (sel gabungan), di bawahnya Smt1..Smt6 + rerata ---------- */
function biBacaLeger(lembar){
  const smtDari = (c) => { const m = biNorm(c.v).match(/^(?:smt|sem|smstr|semester) ?([1-6])$/); return m ? +m[1] : 0; };
  for (const { rows } of lembar){
    const h = rows.slice(0, 30).findIndex(r => r.sel.filter(smtDari).length >= 2);
    if (h < 1) continue;
    const kolom = [], id = {};
    rows[h].sel.forEach((c, i) => {
      const atas = rows.slice(Math.max(0, h - 4), h).map(r => r.sel[i].v || r.sel[i].g || '').reverse();
      const smt = smtDari(c);
      if (smt){ const m = atas.find(t => t && !/^mata pelajaran$/i.test(t)); if (m) kolom.push({ i, smt, mapel: biMapel(biNorm(m)) || m }); return; }
      const n = biNorm(c.v || c.g || atas.find(Boolean) || '');
      ['nama', 'nisn', 'nipd'].forEach(k => { if (id[k] == null && BI_TEBAK[k].includes(n)) id[k] = i; });
    });
    if (!kolom.length || (id.nama == null && id.nisn == null)) continue;
    const { kelas } = biInfoFile(rows);
    const ambil = (r, k) => id[k] == null ? '' : r.sel[id[k]].v;
    const siswa = rows.slice(h + 1).map(r => {
      let nisn = biIsi('nisn', ambil(r, 'nisn')); if (/^\d{7,9}$/.test(nisn)) nisn = nisn.padStart(10, '0');
      return { no: r.no, nama: biTeks(ambil(r, 'nama')), nisn, nis: biIsi('nipd', ambil(r, 'nipd')), sel: r.sel };
    }).filter(x => x.nama && (x.nisn || x.nis || kolom.some(k => x.sel[k.i].v !== '')));
    if (siswa.length) return { kelas, kolom, siswa };
  }
  return null;
}
/* Untuk alumni: tahun masuk kelas 7 = tahun lulus dikurangi 3. Dipakai bila lebih dari separuh siswa di file sepakat. */
function biTahunKelas7(list){
  const suara = new Map();
  list.forEach(s => { const t = s.status === 'lulus' && biTahunAkhir(s) ? +biTahunAkhir(s) - 3 : 0; if (t) suara.set(t, (suara.get(t) || 0) + 1); });
  const [t, n] = [...suara].sort((a, b) => b[1] - a[1])[0] || [0, 0];
  return n > list.length / 2 ? t : 0;
}
function biImporLeger(L){
  const masalah = [], lewatNama = [], cocok = [], terpakai = new Set();
  for (const x of L.siswa){
    const c = biCari(x.nisn, x.nis, x.nama, L.kelas);
    if (!c){ masalah.push('Baris ' + x.no + ': ' + x.nama + ' tidak ditemukan di buku induk, dilewati.'); continue; }
    if (terpakai.has(c.s.id)){ masalah.push('Baris ' + x.no + ': ' + c.s.nama + ' muncul dua kali, baris ini dilewati.'); continue; }
    terpakai.add(c.s.id); if (c.lewat === 'nama') lewatNama.push(c.s.nama);
    const smt = {};
    L.kolom.forEach(k => {
      const t = String(x.sel[k.i].v).replace(',', '.').trim(); if (t === '' || t === '-') return;
      if (isNaN(+t) || +t < 0 || +t > 100){ masalah.push('Baris ' + x.no + ': nilai ' + k.mapel + ' Smt ' + k.smt + ' "' + t + '" tidak valid, dilewati.'); return; }
      (smt[k.smt] = smt[k.smt] || []).push({ mapel: k.mapel, nilai: +t, deskripsi: '' });
    });
    let hadir = null;
    Object.entries(L.hadir || {}).forEach(([k, i]) => { const t = x.sel[i].v; if (t === '' || t === '-') return; if (/^\d+$/.test(t)) (hadir = hadir || {})[k] = +t; else masalah.push('Baris ' + x.no + ': ' + k + ' "' + t + '" tidak valid, dilewati.'); });
    cocok.push({ s: c.s, smt, hadir });
  }
  const isi = [1, 2, 3, 4, 5, 6].filter(n => cocok.some(c => c.smt[n] || (L.satu && n === 1 && c.hadir)));
  if (L.satu) cocok.forEach(c => { if (c.hadir && !c.smt[1]) c.smt[1] = []; });
  if (!isi.length) throw new Error('Tidak ada nilai yang dapat diimpor. ' + (masalah[0] || ''));
  const tk = L.kelas ? deteksiTingkat(L.kelas) : 7, thKini = +biPeriode().ta.slice(0, 4), awal = biTahunKelas7(cocok.map(c => c.s)) || thKini - (tk - 7);
  const inp = h('input', { type: 'text', value: L.satu ? L.ta : awal + '/' + (awal + 1), placeholder: '2025/2026', 'aria-label': L.satu ? 'Tahun ajaran nilai' : 'Tahun ajaran saat kelas 7' }), info = h('div', {}), wadah = h('div', { style: 'margin-top:14px' });
  const cek = h('input', { type: 'checkbox' }), cekTeks = h('span', {}), cekBox = h('label', { class: 'msg info', style: 'display:flex;gap:8px;align-items:flex-start;cursor:pointer' }, cek, cekTeks);
  const selS = h('select', { 'aria-label': 'Semester nilai' }, L.smt ? null : h('option', { value: '' }, 'Pilih semester'), [1, 2].map(n => h('option', { value: n, selected: L.smt === n }, n === 1 ? '1 (Ganjil)' : '2 (Genap)')));
  const periode = (n) => { if (L.satu) return { ta: inp.value.trim(), smt: +selS.value, tingkat: tk }; const t = +inp.value.trim().slice(0, 4) + Math.floor((n - 1) / 2); return { ta: t + '/' + (t + 1), smt: n % 2 ? 1 : 2, tingkat: 7 + Math.floor((n - 1) / 2) }; };
  const masuk = cocok.map(c => c.s.tahun_masuk).filter(Boolean);
  let lamaRinci = null;
  const gambar = () => {
    info.replaceChildren(); wadah.replaceChildren(); cekBox.style.display = 'none'; cek.checked = false;
    if (!biTaValid(inp.value.trim())){ info.append(h('p', { class: 'msg err' }, 'Tahun ajaran harus berformat 2026/2027.')); return; }
    if (L.satu && !selS.value){ info.append(h('p', { class: 'msg err' }, 'Semester tidak tertulis di file. Pilih semester nilai ini.')); return; }
    if (L.satu && L.ta && (L.ta !== inp.value.trim() || L.smt && L.smt !== +selS.value)) info.append(h('p', { class: 'msg err' }, 'Berbeda dengan judul file: ' + L.ta + (L.smt ? ' semester ' + L.smt : '') + '.'));
    const beda = masuk.filter(t => t !== +inp.value.trim().slice(0, 4) - (L.satu ? tk - 7 : 0)).length;
    if (masuk.length && beda > masuk.length / 2) info.append(h('p', { class: 'msg err' }, beda + ' dari ' + masuk.length + ' siswa tercatat masuk pada tahun yang tidak sesuai. Periksa tahun ajarannya.'));
    const mapelFile = new Set(L.kolom.map(k => normNama(k.mapel))), sisa = new Set();
    isi.forEach(n => { const p = periode(n); cocok.filter(c => c.smt[n]).forEach(c => ((lamaRinci.get(biKunci({ siswa_id: c.s.id, tahun_ajaran: p.ta, semester: p.smt })) || {}).nilai || []).forEach(x => { if (!mapelFile.has(normNama(x.mapel))) sisa.add(x.mapel); })); });
    if (sisa.size){
      cekBox.style.display = 'flex'; cek.checked = [...sisa].every(m => /^(smt|sem|semester|rerata|rata|mata pelajaran|nama|nisn?|no)\b|^smt\d|^\d+$/i.test(m));
      cekTeks.textContent = 'Hapus mapel yang tersimpan sebelumnya tetapi tidak ada di file ini: ' + [...sisa].join(', ') + '. Centang bila itu sisa impor yang salah.';
    }
    isi.forEach(n => {
      const p = periode(n), ada = cocok.filter(c => c.smt[n]), mapel = [...new Set(L.kolom.filter(k => k.smt === n).map(k => k.mapel))].filter(m => ada.some(c => c.smt[n].some(x => x.mapel === m)));
      wadah.append(h('details', { open: n === isi[isi.length - 1], style: 'margin-bottom:12px' }, h('summary', { style: 'cursor:pointer;font-weight:600' }, (L.satu ? (L.kelas || 'Nilai') : 'Smt' + n) + ' → ' + p.ta + ' semester ' + p.smt + ' (' + ada.length + ' siswa, ' + mapel.length + ' mapel)'),
        h('div', { style: 'margin-top:8px' }, tabelSederhana(['Siswa', ...mapel, ...(L.satu ? Object.keys(L.hadir) : [])], ada.map(c => [c.s.nama, ...mapel.map(m => { const x = c.smt[n].find(z => z.mapel === m); return x ? x.nilai : '-'; }), ...(L.satu ? Object.keys(L.hadir).map(k => c.hadir && c.hadir[k] != null ? c.hadir[k] : '-') : [])])))));
    });
  };
  inp.oninput = gambar; selS.onchange = gambar;
  const m = bukaModal('Impor Leger e-Rapor' + (L.kelas ? ' — ' + L.kelas : ''), [
    h('div', { class: 'stats-strip' }, h('span', { class: 'stat-pill' }, 'Siswa cocok ', h('b', {}, cocok.length + ' dari ' + L.siswa.length)), h('span', { class: 'stat-pill' }, 'Mapel ', h('b', {}, String(new Set(L.kolom.map(k => k.mapel)).size))), L.satu ? null : h('span', { class: 'stat-pill' }, 'Semester terisi ', h('b', {}, isi.map(n => 'Smt' + n).join(', ')))),
    L.satu ? h('div', { class: 'grid2' }, h('div', {}, h('label', { class: 'f' }, 'Tahun ajaran nilai'), inp), h('div', {}, h('label', { class: 'f' }, 'Semester nilai'), selS))
      : h('div', { style: 'max-width:320px' }, h('label', { class: 'f' }, 'Tahun ajaran saat kelas 7 (Smt1)'), inp),
    h('p', { class: 'hint', style: 'margin-bottom:10px' }, (L.satu ? (L.ta && L.smt ? 'Tahun ajaran dan semester dibaca dari judul file. ' : '') + 'Kelas adalah kelas siswa pada semester itu, bukan kelas sekarang. Cocokkan' : 'Smt1–2 = kelas 7, Smt3–4 = kelas 8, Smt5–6 = kelas 9. Kolom rerata tidak diimpor. Cocokkan') + ' tabel di bawah dengan file Anda sebelum menyimpan.'),
    info, cekBox,
    masalah.length ? h('details', { class: 'msg err', open: true }, h('summary', {}, masalah.length + ' catatan pada file'), masalah.map(t => h('div', {}, t))) : null,
    lewatNama.length ? h('p', { class: 'msg info' }, 'Dicocokkan lewat nama saja. Periksa: ' + lewatNama.join(', ')) : null, wadah],
  [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan Nilai', async () => {
    if (!lamaRinci) throw new Error('Data lama masih dimuat. Coba lagi sebentar.');
    if (!biTaValid(inp.value.trim())) throw new Error('Tahun ajaran harus berformat 2026/2027.');
    if (L.satu && !selS.value) throw new Error('Pilih semester nilai ini.');
    const mapelFile = new Set(L.kolom.map(k => normNama(k.mapel))), daftar = [];
    cocok.forEach(c => isi.forEach(n => {
      if (!c.smt[n]) return;
      const p = periode(n), l = lamaRinci.get(biKunci({ siswa_id: c.s.id, tahun_ajaran: p.ta, semester: p.smt })), nilai = c.smt[n].slice();
      /* Saat membersihkan, mapel sah yang kebetulan kosong di file dan capaian lama tetap dipertahankan. */
      if (cek.checked && l) l.nilai.forEach(x => { const i = nilai.findIndex(z => normNama(z.mapel) === normNama(x.mapel)); if (i >= 0) nilai[i] = { ...nilai[i], deskripsi: x.deskripsi || '' }; else if (mapelFile.has(normNama(x.mapel))) nilai.push(x); });
      daftar.push({ s: c.s, nilai, ...(c.hadir ? { kehadiran: c.hadir } : {}), ...p, kelas: p.tingkat === tk ? L.kelas : '', ganti: cek.checked });
    }));
    const n = await biSimpanNilai(daftar, '', 0, '', 'Nilai diimpor dari leger e-Rapor');
    m.close(); render(); toast(n ? 'Nilai ' + n + ' siswa disimpan dari leger.' : 'Tidak ada perubahan nilai.');
  })], true);
  info.append(h('p', { class: 'hint' }, 'Memuat nilai yang sudah tersimpan…'));
  biStore().semester(cocok.map(c => c.s.id)).then(d => { lamaRinci = new Map(d.map(x => [biKunci(x), x])); gambar(); }).catch(e => { m.close(); toast('Impor gagal: ' + (e.message || e), true); });
}
async function biImporNilai(file){
  if (!BI.siswa.length) throw new Error('Buku induk masih kosong. Tambahkan siswanya dulu.');
  const buf = await file.arrayBuffer(), isi = biBacaExcel(buf), leger = biBacaLeger(isi) || biBacaLegerSemester(isi);
  if (leger) return biImporLeger(leger);
  const f = isi.length ? biInfoFile(isi[0].rows) : {}, kini = biPeriode();
  const p = biInputPeriode({ ta: f.ta || kini.ta, smt: f.smt || kini.smt }), kelas = h('input', { type: 'text', value: f.kelas || '', placeholder: 'KELAS 7 (jika tidak ada di file)' });
  const sas = [['nama', 'Nama siswa'], ['nisn', 'NISN'], ['nipd', 'NIS'], ['_kelas', 'Kelas'], ['_wali', 'Wali kelas'], ['sakit', 'Sakit (hari)'], ['izin', 'Izin (hari)'], ['alpa', 'Alpa (hari)'],
    ['_mapel', 'Nama mapel (satu baris per mapel)'], ['_nilai', 'Nilai (satu baris per mapel)'], ['_desk', 'Deskripsi (satu baris per mapel)']];
  biPetakan('Impor Nilai Lama', buf, sas, 'bi_profil_nilai', (t, n) => { const m = biMapel(n); return m ? 'mapel:' + m : ''; }, [...p.el, h('div', {}, h('label', { class: 'f' }, 'Kelas'), kelas)], (data, peta) => {
    const { ta, smt } = p.baca(), panjang = peta.includes('_mapel') && peta.includes('_nilai'), kolom = peta.filter(k => k.startsWith('mapel:'));
    if (!panjang && !kolom.length && !peta.some(k => ['sakit', 'izin', 'alpa'].includes(k))) throw new Error('Belum ada kolom yang diartikan sebagai nilai mapel.');
    if (panjang && kolom.length) throw new Error('Pilih salah satu: satu kolom per mapel, atau satu baris per mapel.');
    const M = new Map(), masalah = [], nama = [];
    for (const o of data){
      const c = biCari(biIsi('nisn', o.nisn), biIsi('nipd', o.nipd), biTeks(o.nama), normKelas(o._kelas || kelas.value));
      if (!c){ masalah.push('Baris ' + o._no + ': ' + (o.nama || o.nisn || o.nipd) + ' tidak ditemukan di buku induk, dilewati.'); continue; }
      let d = M.get(c.s.id);
      if (d && !panjang){ masalah.push('Baris ' + o._no + ': ' + c.s.nama + ' muncul dua kali, baris ini dilewati.'); continue; }
      if (!d){ d = { s: c.s, nilai: [], kelas: normKelas(o._kelas || kelas.value) }; M.set(c.s.id, d); if (c.lewat === 'nama') nama.push(c.s.nama); }
      const tambah = (mapel, v, desk) => {
        const t = String(v == null ? '' : v).replace(',', '.').trim(); if (t === '' || t === '-') return;
        if (isNaN(+t) || +t < 0 || +t > 100){ masalah.push('Baris ' + o._no + ': nilai ' + mapel + ' "' + v + '" tidak valid, dilewati.'); return; }
        if (d.nilai.some(n => normNama(n.mapel) === normNama(mapel))){ masalah.push('Baris ' + o._no + ': ' + mapel + ' untuk ' + c.s.nama + ' tercatat dua kali, dilewati.'); return; }
        d.nilai.push({ mapel, nilai: +t, deskripsi: biTeks(desk) });
      };
      if (panjang){ if (biTeks(o._mapel)) tambah(biMapel(biNorm(o._mapel)) || biTeks(o._mapel), o._nilai, o._desk); }
      else kolom.forEach(k => tambah(k.slice(6), o[k]));
      ['sakit', 'izin', 'alpa'].forEach(k => { if (/^\d+$/.test(o[k] || '')){ d.kehadiran = d.kehadiran || {}; d.kehadiran[k] = +o[k]; } });
      if (biTeks(o._wali)) d.wali = biTeks(o._wali);
    }
    const daftar = [...M.values()].filter(d => d.nilai.length || d.kehadiran);
    if (!daftar.length) throw new Error('Tidak ada nilai yang dapat diimpor. ' + (masalah[0] || ''));
    const m = bukaModal('Periksa Nilai — ' + ta + ' Semester ' + smt, [
      masalah.length ? h('details', { class: 'msg err', open: true }, h('summary', {}, masalah.length + ' catatan pada file'), masalah.map(t => h('div', {}, t))) : null,
      nama.length ? h('p', { class: 'msg info' }, 'Dicocokkan lewat nama saja. Periksa: ' + nama.join(', ')) : null,
      tabelSederhana(['Siswa', 'Kelas', 'Nilai'], daftar.map(d => [d.s.nama, d.kelas || '-', d.nilai.map(n => n.mapel + ' ' + n.nilai).join(', ') || 'Kehadiran saja']))],
    [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan Nilai', async () => {
      const n = await biSimpanNilai(daftar, ta, smt, '', 'Nilai diimpor dari Excel');
      m.close(); render(); toast(n ? 'Nilai ' + n + ' siswa disimpan.' : 'Tidak ada perubahan nilai.');
    })], true);
  });
}

/* ---------------- pengaturan, ekspor, cadangan ---------------- */
const BI_KOP = [
  ['baris1', 'Baris 1 (pemerintah daerah)', 'PEMERINTAH KABUPATEN …'], ['baris2', 'Baris 2 (dinas)', 'DINAS PENDIDIKAN …'], ['nama_sekolah', 'Nama sekolah'], ['npsn', 'NPSN'], ['nss', 'NSS'],
  ['alamat', 'Alamat', 'Jalan, desa, kecamatan'], ['kabupaten', 'Kabupaten/Kota'], ['provinsi', 'Provinsi'], ['kode_pos', 'Kode pos'], ['telepon', 'Telepon'], ['email', 'Email'], ['website', 'Website']
];
const BI_TTD = [['jabatan', 'Jabatan penanda tangan', 'Kepala Sekolah'], ['kepala', 'Nama kepala sekolah beserta gelar'], ['nip', 'NIP kepala sekolah'], ['tempat_ttd', 'Tempat tanda tangan', 'Rumbia']];
/* Dipakai selama barisnya belum pernah diisi; bila sengaja dikosongkan, baris tidak dicetak. */
const BI_KOP_AWAL = { baris1: 'PEMERINTAH KABUPATEN JENEPONTO', baris2: 'DINAS PENDIDIKAN DAN KEBUDAYAAN' };
const biKopKurang = (P) => [['nama_sekolah', 'nama sekolah'], ['alamat', 'alamat'], ['kepala', 'nama kepala sekolah'], ['nip', 'NIP kepala sekolah']].filter(([k]) => !P[k]).map(x => x[1]);
function biKopDapodik(d){
  const kab = biTeks(d.kabupaten_kota), nama = kab.replace(/^(kab\.?|kabupaten|kota)\s+/i, '');
  return { baris1: nama ? ('PEMERINTAH ' + (/^kota/i.test(kab) ? 'KOTA ' : 'KABUPATEN ') + nama).toUpperCase() : '', nama_sekolah: biTeks(d.nama), npsn: biTeks(d.npsn), nss: biTeks(d.nss),
    alamat: [d.alamat_jalan, d.desa_kelurahan, d.kecamatan].map(biTeks).filter(Boolean).join(', '), kabupaten: kab, provinsi: biTeks(d.provinsi), kode_pos: biTeks(d.kode_pos),
    telepon: biTeks(d.nomor_telepon), email: biTeks(d.email), website: biTeks(d.website).replace(/^https?:\/\//i, '') };
}
/* Nama kolom jabatan berbeda antarversi Dapodik, jadi seluruh kolom teks jabatan/jenis/tugas diperiksa. */
function biCariKepsek(gtk){
  const cocok = (g) => Object.entries(g).some(([k, v]) => /jenis_ptk|jabatan|tugas/i.test(k) && /kepala sekolah/i.test(typeof v === 'object' ? JSON.stringify(v) : String(v || '')) && !/wakil/i.test(typeof v === 'object' ? JSON.stringify(v) : String(v)));
  return gtk.filter(cocok);
}
const biLogoSah = (t) => /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/.test(t || '');
/* Urutan: pemerintah daerah, dinas, nama sekolah (ketiganya 14pt tebal), alamat, lalu satu baris kecil NPSN & kontak. */
function biKopHtml(asal){
  const P = { ...BI_KOP_AWAL, ...asal }, e = (k) => biEsc(P[k]);
  const logo = (k) => '<span class="lg">' + (biLogoSah(P[k]) ? '<img src="' + P[k] + '" alt="">' : '') + '</span>', ada = biLogoSah(P.logo_kiri) || biLogoSah(P.logo_kanan);
  const alamat = [e('alamat'), e('kabupaten') || (P.alamat ? '' : 'Kabupaten Jeneponto'), e('provinsi'), P.kode_pos && 'Kode Pos ' + e('kode_pos')].filter(Boolean).join(', ');
  const kontak = [P.npsn && 'NPSN ' + e('npsn'), P.nss && 'NSS ' + e('nss'), P.telepon && 'Telp. ' + e('telepon'), e('email'), e('website')].filter(Boolean).join(' • ');
  return '<div class="kop' + (ada ? ' kl' : '') + '">' + (ada ? logo('logo_kiri') : '') + '<div class="kt">' + (P.baris1 ? '<div class="k1">' + e('baris1') + '</div>' : '') + (P.baris2 ? '<div class="k1">' + e('baris2') + '</div>' : '') +
    '<b>' + (e('nama_sekolah') || 'UPT SMP Negeri Satap 5 Rumbia') + '</b>' + (alamat ? '<div>' + alamat + '</div>' : '') + (kontak ? '<div class="k3">' + kontak + '</div>' : '') + '</div>' + (ada ? logo('logo_kanan') : '') + '</div>';
}
async function biBacaLogo(f){
  const url = URL.createObjectURL(f), img = new Image();
  try {
    img.src = url; try { await img.decode(); } catch (e){ throw new Error('Logo tidak dapat dibaca. Gunakan PNG atau JPG.'); }
    const k = Math.min(1, 260 / Math.max(img.width, img.height)), c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(img.width * k)); c.height = Math.max(1, Math.round(img.height * k)); c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
    return c.toDataURL('image/png');
  } finally { URL.revokeObjectURL(url); }
}
function biModalPengaturan(){
  const P = { ...BI_KOP_AWAL, ...BI.pengaturan }, masukan = {}, usul = {};
  const fr = h('iframe', { title: 'Pratinjau kop', style: 'width:100%;height:178px;border:1px solid var(--line);border-radius:8px;background:#fff' });
  const lihat = () => { fr.srcdoc = '<!doctype html><meta charset="utf-8"><style>' + BI_CSS + 'body{background:#fff!important;padding:12px 18px!important}.t{text-align:right;font-size:9.5pt}</style>' + biKopHtml(P) +
    '<div class="t">' + (biEsc(P.jabatan) || 'Kepala Sekolah') + ': <b>' + (biEsc(P.kepala) || '(belum diisi)') + '</b> — NIP ' + (biEsc(P.nip) || '(belum diisi)') + '</div>'; };
  const kotak = ([k, l, ph]) => { const i = masukan[k] = h('input', { type: 'text', 'aria-label': l, value: P[k] || '', placeholder: ph || '', oninput: (e) => { P[k] = bersihkan(e.target.value); usul[k].replaceChildren(); lihat(); } }); usul[k] = h('div', { style: 'font-size:12px;margin-top:3px' });
    return h('div', {}, h('label', { class: 'f' }, l), i, usul[k]); };
  /* Isian kosong diisi langsung; yang berbeda hanya ditawarkan. */
  const terapkan = (data, paksa) => { let n = 0; Object.entries(data).forEach(([k, v]) => { if (!v || !masukan[k]) return; usul[k].replaceChildren(); if (P[k] === v) return;
    const pakai = () => { P[k] = v; masukan[k].value = v; usul[k].replaceChildren(); lihat(); };
    if (!P[k] || paksa){ pakai(); n++; } else usul[k].append('Di Dapodik: ' + v + ' ', h('button', { type: 'button', class: 'sm ghost', style: 'padding:0 6px;color:var(--brand)', onclick: pakai }, 'Pakai')); }); lihat(); return n; };
  const gtkBox = h('div', { style: 'margin-bottom:10px' });
  const tarik = async () => {
    const st = await cekStatusBridge();
    if (!st) throw new Error('Tarik dari Dapodik hanya bisa di komputer sekolah lewat Jalankan_Eraport_Dapodik.bat. Di sini isian dapat diketik manual.');
    if (!st.configured) throw new Error('Token Dapodik belum diisi. Buka Data Siswa > Tarik dari Dapodik untuk mengaturnya.');
    const sk = (await ambilDapodik('getSekolah'))[0];
    if (sk) terapkan(biKopDapodik(sk));
    let gtk = [], galat = ''; try { gtk = (await ambilDapodik('getGtk')).filter(g => biTeks(g.nama)); } catch (e){ galat = e.message || String(e); }
    if (!gtk.length){ gtkBox.replaceChildren(h('p', { class: 'msg err' }, 'Data GTK tidak terbaca, jadi kepala sekolah perlu diketik manual. ' + galat)); return; }
    gtk.sort((a, b) => biTeks(a.nama).localeCompare(biTeks(b.nama)));
    const data = (g) => ({ kepala: biTeks(g.nama), nip: biIsi('nip', g.nip) }), calon = biCariKepsek(gtk), satu = calon.length === 1 ? calon[0] : null;
    const sel = h('select', { 'aria-label': 'Pilih kepala sekolah dari Dapodik', onchange: (e) => { if (e.target.value !== '') pilih(gtk[+e.target.value], true); } }, h('option', { value: '' }, 'Pilih nama…'), gtk.map((g, i) => h('option', { value: i, selected: g === satu }, biTeks(g.nama))));
    const nipKosong = h('div', { class: 'hint' });
    const pilih = (g, paksa) => { terapkan(data(g), paksa); if (paksa && !data(g).nip){ P.nip = ''; masukan.nip.value = ''; lihat(); } nipKosong.textContent = data(g).nip ? '' : 'NIP tidak terisi di Dapodik untuk nama ini. Ketik manual, atau tulis "-" bila tidak ada.'; };
    gtkBox.replaceChildren(h('div', { class: 'msg info' }, h('label', { class: 'f' }, 'Kepala sekolah dari Dapodik'), sel, h('div', { class: 'hint' }, satu ? 'Ditemukan otomatis dari jabatan di Dapodik. Pastikan sudah benar.' : (calon.length ? 'Ada ' + calon.length + ' orang berjabatan kepala sekolah: ' + calon.map(g => biTeks(g.nama)).join(', ') + '. Pilih salah satu.' : 'Dapodik tidak menandai siapa kepala sekolahnya. Pilih namanya dari daftar.')), nipKosong));
    if (satu) pilih(satu, false);
    toast('Data sekolah ditarik. Periksa, tambahkan gelar bila perlu, lalu simpan.');
  };
  const logo = (k, l) => { const w = h('div', {}), isi = () => { w.replaceChildren(h('label', { class: 'f' }, l), h('div', { class: 'row' }, biLogoSah(P[k]) ? h('img', { src: P[k], alt: l, style: 'height:48px;max-width:70px;object-fit:contain' }) : h('span', { class: 'status' }, 'Belum ada'),
      h('button', { type: 'button', class: 'sm', 'aria-label': 'Unggah ' + l, onclick: () => bukaFilePicker({ accept: 'image/png,image/jpeg,image/webp', onSelect: ([f]) => aman(async () => { P[k] = await biBacaLogo(f); isi(); lihat(); }) }) }, P[k] ? 'Ganti' : 'Unggah'),
      P[k] ? h('button', { type: 'button', class: 'sm ghost danger', onclick: () => { delete P[k]; isi(); lihat(); } }, 'Hapus') : null)); }; isi(); return w; };
  const judul = (t) => h('h2', { style: 'font-size:14px;margin:16px 0 8px' }, t);
  const m = bukaModal('Kop dan Kepala Sekolah', [
    h('div', { class: 'row', style: 'justify-content:space-between;margin-bottom:10px' }, h('p', { class: 'hint', style: 'margin:0;flex:1 1 300px' }, 'Dipakai di lembar cetak buku induk. Isian yang masih kosong diisi dari Dapodik; yang sudah Anda isi tidak ditimpa.'), biTombol('sm primary', 'download', 'Isi dari Dapodik', tarik)),
    fr, judul('Kepala sekolah'), gtkBox, h('div', { class: 'grid2' }, BI_TTD.map(kotak)), judul('Kop sekolah'), h('div', { class: 'grid2' }, BI_KOP.map(kotak)), judul('Logo'), h('div', { class: 'grid2' }, logo('logo_kiri', 'Logo kiri (kabupaten)'), logo('logo_kanan', 'Logo kanan (sekolah)'))],
    [h('button', { type: 'button', onclick: () => m.close() }, 'Batal'), biTombol('primary', 'check', 'Simpan', async () => {
      const nip = (P.nip || '').replace(/\s/g, '');
      if (/^\d+$/.test(nip) && nip.length !== 18 && !confirm('NIP biasanya 18 digit, yang diisi ' + nip.length + ' digit. Tetap simpan?')) return;
      await biSimpan({ pengaturan: P }, 'Kop dan kepala sekolah disimpan.'); m.close();
    })], true);
  lihat();
}
function biEkspor(list){
  if (!window.XLSX) throw new Error('Pustaka Excel belum termuat.');
  if (!list.length) throw new Error('Tidak ada siswa untuk diekspor.');
  const rows = list.map((s, i) => { const o = { No: i + 1, Status: BI_STATUS[s.status][0], Kelas: s.kelas }; BI_FIELD.forEach(([k, l]) => { o[l] = biNilai(s, k); }); return o; });
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Buku Induk');
  XLSX.writeFile(wb, 'buku_induk_' + biHariIni() + '.xlsx');
  toast(rows.length + ' siswa diekspor. File memuat NIK; simpan dengan aman.');
}
async function biCadangkan(){
  await biMuat(); if (BI.galat) throw BI.galat;
  const ids = BI.siswa.map(s => s.id), [foto, semester, riwayat] = [await biStore().foto(ids), await biStore().semester(ids), await biStore().semuaRiwayat()];
  const data = { jenis: 'buku_induk', versi: 1, waktu: new Date().toISOString(), siswa: BI.siswa.map(s => ({ ...s, foto: foto[s.id] || null })), semester, riwayat, pengaturan: BI.pengaturan };
  const a = h('a', { href: URL.createObjectURL(new Blob([JSON.stringify(data)], { type: 'application/json' })), download: 'cadangan_buku_induk_' + biHariIni() + '.json' });
  document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  toast('Cadangan ' + data.siswa.length + ' siswa diunduh. Simpan di perangkat lain dengan aman.');
}
function biPulihkan(){
  bukaFilePicker({ accept: '.json,application/json', onSelect: ([f]) => aman(async () => {
    let d; try { d = JSON.parse(await f.text()); } catch (e){ throw new Error('File bukan cadangan yang valid.'); }
    if (!d || d.jenis !== 'buku_induk' || !Array.isArray(d.siswa) || !Array.isArray(d.semester)) throw new Error('File ini bukan cadangan buku induk.');
    if (!confirm('Pulihkan ' + d.siswa.length + ' siswa dari cadangan ' + new Date(d.waktu).toLocaleString('id-ID') + '? Data siswa yang sama akan diganti dengan isi cadangan. Siswa yang tidak ada di cadangan tidak berubah.')) return;
    const smt = new Map(); d.semester.forEach(x => { const { diubah_pada, ...y } = x; smt.set(x.siswa_id, [...(smt.get(x.siswa_id) || []), y]); });
    for (let i = 0; i < d.siswa.length; i += 50){
      const b = d.siswa.slice(i, i + 50);
      toast('Memulihkan ' + (i + b.length) + ' dari ' + d.siswa.length + '…', false, true);
      await biStore().simpan({ siswa: b.map(s => { const o = biKirim({ foto: null, ...s }); delete o.dasar; return o; }), semester: b.flatMap(s => smt.get(s.id) || []), riwayat: b.map(s => ({ siswa_id: s.id, aksi: 'Dipulihkan dari cadangan', perubahan: [] })) });
    }
    await biSimpan(d.pengaturan ? { pengaturan: d.pengaturan } : {}, 'Buku induk dipulihkan.');
  }, 'Pemulihan gagal:') });
}

/* ---------------- lembar cetak A4 ---------------- */
const BI_CSS = `@page{size:A4;margin:10mm 14mm}*{box-sizing:border-box}body{margin:0;font:10.5pt/1.24 Arial,Helvetica,sans-serif;color:#000;background:#fff}
.lembar{page-break-after:always;break-after:page}.lembar:last-child{page-break-after:auto;break-after:auto}
.kop{text-align:center;border-bottom:3px double #000;padding-bottom:4px;margin-bottom:5px}.kop b{font-size:14pt;text-transform:uppercase}.kop div{font-size:9.5pt}.kop .k1{font-size:14pt;font-weight:700;line-height:1.2;text-transform:uppercase}.kop .k3{font-size:8.5pt}.kop b{display:block;line-height:1.2}.kop.kl{display:grid;grid-template-columns:22mm 1fr 22mm;align-items:center}.lg img{max-width:20mm;max-height:22mm}
h1{font-size:12.5pt;text-align:center;margin:4px 0 1px}.no{text-align:center;margin-bottom:4px}h2{font-size:10.5pt;margin:6px 0 2px;background:#eee;padding:2px 6px;-webkit-print-color-adjust:exact;print-color-adjust:exact;break-after:avoid}
.dua{display:grid;grid-template-columns:1fr 1fr;column-gap:18px}.dua div{display:grid;grid-template-columns:42% 58%;break-inside:avoid;padding:.6px 0}.dua .p{grid-column:1/-1;grid-template-columns:21% 79%}
.dua span:last-child{overflow-wrap:anywhere}.dua span:last-child:before{content:": "}
.atas{display:grid;grid-template-columns:1fr 30mm;gap:10px}.atas .dua{grid-template-columns:1fr}.foto{width:30mm;height:40mm;border:1px solid #000;display:grid;place-items:center;font-size:9pt;margin-top:9px}.foto img{width:100%;height:100%;object-fit:cover}
table{width:100%;border-collapse:collapse;font-size:9.5pt}th,td{border:1px solid #000;padding:2.5px 4px}th{background:#eee;-webkit-print-color-adjust:exact;print-color-adjust:exact}td.a{text-align:center}tr{break-inside:avoid}
.ttd{width:72mm;margin:18px 0 0 auto;break-inside:avoid}.ttd p{margin:0}.ttd .j{height:20mm}
@media screen{body{background:#dde3ea;padding:14px}.lembar{background:#fff;max-width:210mm;margin:0 auto 14px;padding:12mm 14mm;box-shadow:0 2px 10px #0003}}`;
function biLembar(s, smt, foto, P){
  const v = (k) => { const t = biNilai(s, k); if (k === 'jenis_kelamin') return t === 'L' ? 'Laki-laki' : (t === 'P' ? 'Perempuan' : ''); return /^tanggal_/.test(k) ? biTglIndo(t) : t; };
  const grup = (f, p) => '<div class="dua">' + f.map(([k, l, t]) => '<div' + (t === 'area' || k === 'alamat_jalan' ? ' class="p"' : '') + '><span>' + biEsc(l) + '</span><span>' + (biEsc(v(k)) || '-') + '</span></div>').join('') + '</div>';
  const kop = biKopHtml(P);
  const mapel = new Map(); smt.forEach((x, i) => x.nilai.forEach(n => { const k = normNama(n.mapel); if (!mapel.has(k)) mapel.set(k, { nama: n.mapel, v: {} }); mapel.get(k).v[i] = n.nilai; }));
  const rata = smt.map(x => x.nilai.length ? (x.nilai.reduce((t, n) => t + +n.nilai, 0) / x.nilai.length).toFixed(1).replace('.', ',') : '-');
  const br = (l, f) => '<tr><td></td><td>' + l + '</td>' + smt.map((x, i) => '<td class="a">' + biEsc(f(x, i)) + '</td>').join('') + '</tr>';
  const nilai = smt.length ? '<table><thead><tr><th style="width:8mm">No</th><th>Mata Pelajaran</th>' + smt.map(x => '<th>' + biEsc(x.kelas || '-') + '<br>Smt ' + x.semester + '<br>' + biEsc(x.tahun_ajaran) + '</th>').join('') + '</tr></thead><tbody>' +
    [...mapel.values()].map((m, i) => '<tr><td class="a">' + (i + 1) + '</td><td>' + biEsc(m.nama) + '</td>' + smt.map((x, j) => '<td class="a">' + (m.v[j] == null ? '-' : biEsc(String(m.v[j]).replace('.', ','))) + '</td>').join('') + '</tr>').join('') +
    br('<b>Rata-rata</b>', (x, i) => rata[i]) + ['sakit', 'izin', 'alpa'].map(k => br(k[0].toUpperCase() + k.slice(1) + ' (hari)', x => x.kehadiran[k] == null ? '-' : x.kehadiran[k])).join('') + br('Wali kelas', x => x.wali || '-') + br('Keputusan', x => x.keputusan || '-') + '</tbody></table>' : '<p>Belum ada riwayat kelas.</p>';
  const akhir = ['lulus', 'pindah', 'keluar'].includes(s.status);
  const [A, ...lain] = BI_BAGIAN.slice(0, 6), foto2 = foto && /^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(foto) ? '<img src="' + foto + '" alt="">' : 'Foto 3×4';
  return '<section class="lembar">' + kop + '<h1>LEMBAR BUKU INDUK SISWA</h1><div class="no">NIS: <b>' + (biEsc(s.nis) || '-') + '</b> &nbsp; NISN: <b>' + (biEsc(s.nisn) || '-') + '</b></div>' +
    '<div class="atas"><div><h2>' + A[0] + '</h2>' + grup(A[1].filter(f => !['nipd', 'nisn'].includes(f[0]))) + '</div><div class="foto">' + foto2 + '</div></div>' + lain.map(([j, f]) => '<h2>' + j + '</h2>' + grup(f)).join('') + '</section>' +
    '<section class="lembar"><div class="no" style="text-align:left"><b>' + biEsc(s.nama) + '</b> &nbsp;•&nbsp; NIS ' + (biEsc(s.nis) || '-') + ' &nbsp;•&nbsp; NISN ' + (biEsc(s.nisn) || '-') + '</div>' + BI_BAGIAN.slice(6).map(([j, f]) => '<h2>' + j + '</h2>' + grup(f)).join('') +
    '<h2>I. Riwayat Kelas, Nilai, dan Kehadiran</h2>' + nilai + '<h2>J. Akhir Pendidikan di Sekolah Ini</h2><div class="dua"><div><span>Status</span><span>' + BI_STATUS[s.status][0] + '</span></div></div>' + (akhir ? grup(BI_AKHIR) : '') +
    '<div class="ttd"><p>' + biEsc(P.tempat_ttd || 'Rumbia') + ', ' + biTglIndo(biHariIni()) + '</p><p>' + (biEsc(P.jabatan) || 'Kepala Sekolah') + ',</p><div class="j"></div><p><b><u>' + (biEsc(P.kepala) || '..............................................') + '</u></b></p><p>NIP ' + (biEsc(P.nip) || '........................................') + '</p></div></section>';
}
async function biCetak(list){
  if (!list.length) throw new Error('Tidak ada siswa untuk dicetak.');
  if (list.length > 60 && !confirm('Menyiapkan ' + list.length + ' siswa (sekitar ' + list.length * 2 + ' halaman). Lanjutkan?')) return;
  const ids = list.map(s => s.id), [foto, smt] = await Promise.all([biStore().foto(ids), biStore().semester(ids)]);
  const html = '<!doctype html><html lang="id"><head><meta charset="utf-8"><title>Buku Induk' + (list.length === 1 ? ' - ' + biEsc(list[0].nama) : '') + '</title><style>' + BI_CSS + '</style></head><body>' +
    list.map(s => biLembar(s, smt.filter(x => x.siswa_id === s.id).sort(biUrutSmt), foto[s.id], BI.pengaturan)).join('') + '</body></html>';
  const fr = h('iframe', { title: 'Pratinjau lembar buku induk', style: 'width:100%;height:66vh;border:1px solid var(--line);border-radius:8px;background:#fff' });
  fr.srcdoc = html;
  const m = bukaModal('Pratinjau Cetak (' + list.length + ' siswa)', [fr], [h('span', { class: 'status', style: 'margin-right:auto;align-self:center' }, 'Untuk PDF, pilih "Simpan sebagai PDF" pada jendela cetak.'),
    h('button', { type: 'button', onclick: () => m.close() }, 'Tutup'), h('button', { type: 'button', class: 'primary', onclick: () => { fr.contentWindow.focus(); fr.contentWindow.print(); } }, ikon('printer'), 'Cetak / Simpan PDF')], true);
}
