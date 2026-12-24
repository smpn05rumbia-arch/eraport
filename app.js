const CONFIG = {
  SUPABASE_URL: "https://nzxjrvtmfulpafuabwgm.supabase.co",
  SUPABASE_ANON_KEY: "sb_publishable_PeKzehl-gecaXoyoCG_g5w_q9t0gimc"
};
const DEMO = !CONFIG.SUPABASE_URL || !CONFIG.SUPABASE_ANON_KEY;
const AUTH_DOMAIN = "@smpn5rumbia.local";
function toAuthEmail(u){
  const clean = String(u || '').trim().toLowerCase().replace(/[^a-z0-9._-]/g, '');
  return clean ? clean + AUTH_DOMAIN : '';
}

const MAKS_KARAKTER = 100;

/* ---------------- util ---------------- */
function h(tag, props, ...kids){
  const el = document.createElement(tag);
  for (const [k,v] of Object.entries(props || {})){
    if (k === 'class') el.className = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k.startsWith('aria-') && typeof v === 'boolean') el.setAttribute(k, String(v));
    else if (v === true) el.setAttribute(k, '');
    else if (v !== false && v != null) el.setAttribute(k, v);
  }
  for (const kid of kids.flat()){
    if (kid == null || kid === false) continue;
    el.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
  }
  return el;
}
const $ = (s) => document.querySelector(s);
let toastTimer;
function toast(text, err, sticky){
  document.querySelectorAll('.toast').forEach(t => t.remove());
  const t = h('div', {class: 'toast' + (err ? ' err' : ''), role: 'status'}, text);
  document.body.append(t);
  clearTimeout(toastTimer);
  if (!sticky) toastTimer = setTimeout(() => t.remove(), err ? 6500 : 3500);
}

function bukaFilePicker({ accept, multiple, onSelect }){
  const inp = $('#global-file-picker');
  inp.value = '';
  inp.accept = accept || '*/*';
  inp.multiple = !!multiple;
  inp.onchange = () => {
    const files = inp.files ? [...inp.files] : [];
    inp.onchange = null;
    if (files.length) onSelect(files);
  };
  inp.click();
}

const LS = {
  get(k, d){ try { const v = JSON.parse(localStorage.getItem(k)); return v == null ? d : v; } catch { return d; } },
  set(k, v){ try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch { toast('Penyimpanan browser penuh. Gunakan fitur Cadangkan Data (.json).', true); return false; } }
};
function bufToB64(buf){
  const b = new Uint8Array(buf); let s = '';
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
  return btoa(s);
}
function b64ToBuf(b64){
  const s = atob(b64); const b = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) b[i] = s.charCodeAt(i);
  return b.buffer;
}
const xmlEsc = (t) => String(t).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
  .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const xmlUnesc = (t) => String(t).replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
const bersihkan = (t) => String(t || '').replace(/\s+/g, ' ').trim();
const normNama = (t) => bersihkan(t).toLowerCase().replace(/[.,]/g, '');
const normKelas = (t) => bersihkan(t).toUpperCase().replace(/\s+/g, ' ');

function idxToCol(n){
  let s = '';
  while (n > 0){ const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function deteksiTingkat(namaKelas){
  const s = normKelas(namaKelas);
  if (/\b(IX|9)\b/.test(s) || /KELAS\s*9/.test(s)) return 9;
  if (/\b(VIII|8)\b/.test(s) || /KELAS\s*8/.test(s)) return 8;
  return 7;
}

/* ---------------- baca XML umum e-Rapor (.xlsx) ---------------- */
function bacaSST(sst){
  return [...sst.matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m =>
    xmlUnesc([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join('')));
}
async function bukaXlsx(buf){
  if (!window.JSZip) throw new Error('Pustaka JSZip belum termuat. Periksa koneksi internet.');
  let zip;
  try { zip = await JSZip.loadAsync(buf); } catch { throw new Error('File bukan .xlsx yang valid.'); }
  const fs = zip.file('xl/worksheets/sheet1.xml'), fss = zip.file('xl/sharedStrings.xml');
  if (!fs || !fss) throw new Error('Struktur file tidak dikenali sebagai format dari e-Rapor.');
  return { zip, sheet: await fs.async('string'), sst: await fss.async('string') };
}
function bacaSel(sheet, strings, ref){
  const m = sheet.match(new RegExp('<c r="' + ref + '"([^>]*?)(?:/>|>([\\s\\S]*?)</c>)'));
  if (!m) return '';
  const attrs = m[1] || '', inner = m[2] || '';
  const v = (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
  if (v == null) return '';
  if (/\bt="s"/.test(attrs)) return strings[+v] || '';
  return v;
}
function setSel(xml, ref, isi){
  const re = new RegExp('<c r="' + ref + '"([^>]*?)(?:/>|>[\\s\\S]*?</c>)');
  if (!re.test(xml)) throw new Error('Sel ' + ref + ' tidak ada di template.');
  return xml.replace(re, (all, attrs) => {
    const s = (attrs.match(/\bs="(\d+)"/) || [])[1];
    const st = s != null ? ' s="' + s + '"' : '';
    if (isi == null) return '<c r="' + ref + '"' + st + '/>';
    if (isi.num != null) return '<c r="' + ref + '"' + st + '><v>' + isi.num + '</v></c>';
    return '<c r="' + ref + '"' + st + ' t="s"><v>' + isi.sst + '</v></c>';
  });
}

/* ---------------- 1. TEMPLATE TP e-Rapor (.xlsx) ---------------- */
const BARIS_AWAL_TP = 4;
async function infoTemplateTP(buf){
  const { sheet, sst } = await bukaXlsx(buf);
  const strings = bacaSST(sst);
  const judul = bacaSel(sheet, strings, 'A1');
  if (!/^FORMAT IMPORT TP/i.test(judul)) throw new Error('Ini bukan template TP dari e-Rapor (judul "FORMAT IMPORT TP" tidak ditemukan).');
  const kode = bacaSel(sheet, strings, 'C2');
  if (!kode) throw new Error('Kode mapel (sel C2) tidak ditemukan di template.');
  const nama = (judul.match(/FORMAT IMPORT TP\s+(.*?)\s*,?\s*JENJANG/i) || [])[1] || ('Mapel ' + kode);
  const kapasitas = [...sheet.matchAll(/<c r="A(\d+)"[^>]*><v>\d+<\/v>/g)].filter(m => +m[1] >= BARIS_AWAL_TP).length;
  return { kode: String(kode), nama: bersihkan(nama), kapasitas };
}
async function isiTemplateTP(buf, rows){
  const info = await infoTemplateTP(buf);
  if (rows.length > info.kapasitas) throw new Error('Template hanya memuat ' + info.kapasitas + ' TP, sedangkan ada ' + rows.length + '.');
  const { zip, sheet, sst } = await bukaXlsx(buf);
  let xml = sheet, n = +(sst.match(/uniqueCount="(\d+)"/) || [])[1];
  if (!Number.isFinite(n)) n = bacaSST(sst).length;
  const baru = [], cache = new Map();
  const idx = (t) => {
    if (cache.has(t)) return cache.get(t);
    baru.push('<si><t xml:space="preserve">' + xmlEsc(t) + '</t></si>');
    const i = n + baru.length - 1; cache.set(t, i); return i;
  };
  for (let i = 0; i < info.kapasitas; i++){
    const r = BARIS_AWAL_TP + i, t = rows[i];
    xml = setSel(xml, 'B' + r, t ? { num: t.tingkat } : null);
    xml = setSel(xml, 'C' + r, t ? { sst: idx('D') } : null);
    xml = setSel(xml, 'D' + r, t ? { num: t.semester } : null);
    xml = setSel(xml, 'E' + r, t ? { sst: idx(t.teks) } : null);
  }
  let sst2 = sst.replace('</sst>', baru.join('') + '</sst>')
    .replace(/uniqueCount="\d+"/, 'uniqueCount="' + (n + baru.length) + '"');
  const cm = sst2.match(/\scount="(\d+)"/);
  if (cm) sst2 = sst2.replace(/\scount="\d+"/, ' count="' + (+cm[1] + rows.length * 2) + '"');
  zip.file('xl/worksheets/sheet1.xml', xml);
  zip.file('xl/sharedStrings.xml', sst2);
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

/* ---------------- 2. MASTER ROMBEL & FORMAT NILAI e-Rapor (.xlsx) ---------------- */
async function bacaMasterRombel(buf){
  const { sheet, sst } = await bukaXlsx(buf);
  const strings = bacaSST(sst);
  const judul = bacaSel(sheet, strings, 'A1');
  if (!/^FORMAT IMPORT NILAI RAPOR/i.test(judul)) {
    throw new Error('File harus berupa Format Import Nilai dari e-Rapor (judul "FORMAT IMPORT NILAI RAPOR" tidak ditemukan).');
  }
  const kodeMapel = String(bacaSel(sheet, strings, 'D2') || '').trim();
  const rombelId = String(bacaSel(sheet, strings, 'C2') || '').trim();
  if (!rombelId) throw new Error('ID Rombel (sel C2) tidak ditemukan.');

  const namaKelasMatch = judul.match(/,\s*KELAS\s+(.*)$/i);
  const namaKelas = namaKelasMatch ? normKelas(namaKelasMatch[1]) : ('ROMBEL ' + rombelId.slice(0, 6));
  const tingkat = deteksiTingkat(namaKelas);

  const tpMetaAsal = [];
  for (let c = 8; c <= 45; c++){
    const col = idxToCol(c);
    const label6 = bersihkan(bacaSel(sheet, strings, col + '6'));
    if (label6 === 'TR' || !label6) break;
    const uuid = bersihkan(bacaSel(sheet, strings, col + '4'));
    const teks = bersihkan(bacaSel(sheet, strings, col + '5'));
    tpMetaAsal.push({ col, uuid, kode: label6, teks });
  }

  const siswaList = [];
  let semester = 1;
  for (let r = 7; r <= 120; r++){
    const noStr = bacaSel(sheet, strings, 'A' + r);
    const nama = bersihkan(bacaSel(sheet, strings, 'F' + r));
    if (!noStr || !nama || !/^\d+$/.test(String(noStr).trim())) break;
    if (r === 7){
      const semVal = +bacaSel(sheet, strings, 'D7');
      if (semVal === 1 || semVal === 2) semester = semVal;
    }
    const anggotaId = bersihkan(bacaSel(sheet, strings, 'B' + r));
    const pesertaId = bersihkan(bacaSel(sheet, strings, 'C' + r));
    const nisn = bersihkan(bacaSel(sheet, strings, 'E' + r));
    const nilaiRaw = bacaSel(sheet, strings, 'G' + r);
    const nilai = nilaiRaw !== '' && !isNaN(+nilaiRaw) ? +nilaiRaw : '';
    const tp = {};
    for (const m of tpMetaAsal){
      const v = bersihkan(bacaSel(sheet, strings, m.col + r)).toUpperCase();
      tp[m.col] = (v === 'T' || v === 'R') ? v : '';
    }
    siswaList.push({ row: r, no: +noStr, anggotaId, pesertaId, nisn, nama, nilai, tp });
  }
  if (!siswaList.length) throw new Error('Daftar siswa mulai baris 7 tidak ditemukan.');

  return { rombelId, namaKelas, tingkat, semester, kodeMapelAsal: kodeMapel, tpMetaAsal, siswaList };
}

/* ---------------- 3. PARSER REFERENSI ADMIN e-RAPOR (.xlsx) ---------------- */
function bacaSheetRows(buf){
  if (!window.XLSX) throw new Error('Pustaka SheetJS (XLSX) belum termuat. Periksa koneksi internet.');
  const wb = XLSX.read(buf, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
}

function parseDaftarPembelajaran(buf){
  const rows = bacaSheetRows(buf);
  const hasil = [];
  for (const r of rows){
    const no = String(r[0] || '').trim();
    if (!/^\d+$/.test(no)) continue;
    const mapelNama = bersihkan(r[1]);
    const tkRaw = bersihkan(r[2]);
    const guruNama = bersihkan(r[3]);
    if (!mapelNama || !tkRaw) continue;
    const parts = tkRaw.split('/');
    const tingkat = parts.length > 1 ? (+parts[0].trim() || deteksiTingkat(parts[1])) : deteksiTingkat(tkRaw);
    const namaKelas = normKelas(parts.length > 1 ? parts[1] : tkRaw);
    hasil.push({ mapelNama, tingkat, namaKelas, guruNama });
  }
  if (!hasil.length) throw new Error('Data pada file Daftar Pembelajaran tidak terbaca.');
  return hasil;
}

function parseDaftarMapelSingkat(buf){
  const rows = bacaSheetRows(buf);
  const hasil = [];
  for (const r of rows){
    const no = String(r[0] || '').trim();
    if (!/^\d+$/.test(no)) continue;
    const nama = bersihkan(r[1]);
    const singkat = bersihkan(r[2]);
    if (nama) hasil.push({ nama, singkat });
  }
  if (!hasil.length) throw new Error('Data mata pelajaran tidak terbaca.');
  return hasil;
}

function parseDaftarSiswaAktif(buf){
  const rows = bacaSheetRows(buf);
  const hasil = [];
  for (const r of rows){
    const no = String(r[0] || '').trim();
    if (!/^\d+$/.test(no)) continue;
    const nama = bersihkan(r[1]);
    const nis = bersihkan(r[2]);
    const nisn = bersihkan(r[3]);
    const jk = bersihkan(r[4]);
    const ttl = bersihkan(r[5]);
    const agama = bersihkan(r[6]);
    const tingkat = +r[7] || deteksiTingkat(r[8]);
    const namaKelas = normKelas(r[8]);
    if (nama && namaKelas) hasil.push({ no: +no, nama, nis, nisn, jk, ttl, agama, tingkat, namaKelas });
  }
  if (!hasil.length) throw new Error('Data siswa aktif tidak terbaca.');
  return hasil;
}

function resolveTpMeta(mapel, rombel, tpMapel, khususMapel){
  const tpCocok = tpMapel
    .filter(t => t.tingkat === rombel.tingkat && t.semester === rombel.semester && bersihkan(t.teks))
    .sort((a, b) => a.id - b.id);

  const uuidByIndex = (khususMapel && khususMapel.tp_meta) || [];

  if (tpCocok.length){
    return tpCocok.map((t, idx) => {
      const teksClean = bersihkan(t.teks);
      const matchByText = uuidByIndex.find(u => normNama(u.teks) === normNama(teksClean));
      const matchByPos = uuidByIndex[idx];
      const uuid = (matchByText && matchByText.uuid) || (matchByPos && matchByPos.uuid) || ('tp-' + t.id);
      return {
        col: idxToCol(8 + idx),
        uuid,
        kode: 'TP.' + rombel.tingkat + rombel.semester + (idx + 1),
        teks: teksClean
      };
    });
  }
  if (uuidByIndex.length){
    return uuidByIndex;
  }
  return [];
}

async function eksporExcelNilaiMapel(bufMaster, mapel, rombel, tpMeta, nilaiMap){
  const { zip, sheet, sst } = await bukaXlsx(bufMaster);
  let xml = sheet, n = +(sst.match(/uniqueCount="(\d+)"/) || [])[1];
  if (!Number.isFinite(n)) n = bacaSST(sst).length;
  const baru = [], cache = new Map();
  const idx = (t) => {
    if (cache.has(t)) return cache.get(t);
    baru.push('<si><t xml:space="preserve">' + xmlEsc(t) + '</t></si>');
    const i = n + baru.length - 1; cache.set(t, i); return i;
  };

  if (!mapel.kode_erapor || String(mapel.kode_erapor).startsWith('TEMP_')){
    throw new Error('Kode e-Rapor untuk mapel "' + mapel.nama + '" belum tersedia. Unggah Template TP e-Rapor untuk mapel ini terlebih dahulu.');
  }

  const judulBaru = 'FORMAT IMPORT NILAI RAPOR ' + mapel.nama.toUpperCase() + ', KELAS ' + rombel.nama_kelas;
  xml = setSel(xml, 'A1', { sst: idx(judulBaru) });
  xml = setSel(xml, 'D2', { num: +mapel.kode_erapor });

  const jmlTP = tpMeta.length;
  const colTR = idxToCol(8 + jmlTP);
  const colOP = idxToCol(8 + jmlTP + 1);
  const colNILAI = idxToCol(8 + jmlTP + 2);
  const lastTpCol = idxToCol(8 + jmlTP - 1);

  for (let i = 0; i < 32; i++){
    const cIdx = 8 + i;
    const col = idxToCol(cIdx);
    if (!new RegExp('<c r="' + col + '6"').test(xml)) break;

    if (i < jmlTP){
      const m = tpMeta[i];
      xml = setSel(xml, col + '4', { sst: idx(m.uuid || ('tp-' + (i + 1))) });
      xml = setSel(xml, col + '5', { sst: idx(m.teks) });
      xml = setSel(xml, col + '6', { sst: idx(m.kode) });
    } else if (i === jmlTP){
      xml = setSel(xml, col + '4', null);
      xml = setSel(xml, col + '5', null);
      xml = setSel(xml, col + '6', { sst: idx('TR') });
    } else if (i === jmlTP + 1){
      xml = setSel(xml, col + '4', null);
      xml = setSel(xml, col + '5', null);
      xml = setSel(xml, col + '6', { sst: idx('OP') });
    } else if (i === jmlTP + 2){
      xml = setSel(xml, col + '4', null);
      xml = setSel(xml, col + '5', null);
      xml = setSel(xml, col + '6', { sst: idx('NILAI') });
    } else {
      xml = setSel(xml, col + '4', null);
      xml = setSel(xml, col + '5', null);
      xml = setSel(xml, col + '6', null);
    }
  }

  for (const s of rombel.siswa_list){
    const rec = nilaiMap[s.pesertaId] || nilaiMap[s.nisn] || { nilai: '', tp: {} };
    const valNilai = (rec.nilai !== '' && rec.nilai != null && !isNaN(+rec.nilai)) ? Math.round(+rec.nilai) : null;
    xml = setSel(xml, 'G' + s.row, valNilai != null ? { num: valNilai } : null);

    for (let i = 0; i < 32; i++){
      const cIdx = 8 + i;
      const col = idxToCol(cIdx);
      if (!new RegExp('<c r="' + col + s.row + '"').test(xml)) break;

      if (i < jmlTP){
        const m = tpMeta[i];
        const st = (rec.tp && (rec.tp[m.col] === 'T' || rec.tp[m.col] === 'R')) ? rec.tp[m.col] : null;
        xml = setSel(xml, col + s.row, st ? { sst: idx(st) } : null);
      } else if (i === jmlTP){
        const fTR = 'COUNTIF(H' + s.row + ':' + lastTpCol + s.row + ',"R")';
        xml = xml.replace(new RegExp('<c r="' + col + s.row + '"([^>]*?)(?:/>|>[\\s\\S]*?</c>)'), (all, attrs) => {
          const st = (attrs.match(/\bs="(\d+)"/) || [])[1];
          return '<c r="' + col + s.row + '"' + (st ? ' s="' + st + '"' : '') + '><f>' + fTR + '</f></c>';
        });
      } else if (i === jmlTP + 1){
        const fOP = 'COUNTIF(H' + s.row + ':' + lastTpCol + s.row + ',"T")';
        xml = xml.replace(new RegExp('<c r="' + col + s.row + '"([^>]*?)(?:/>|>[\\s\\S]*?</c>)'), (all, attrs) => {
          const st = (attrs.match(/\bs="(\d+)"/) || [])[1];
          return '<c r="' + col + s.row + '"' + (st ? ' s="' + st + '"' : '') + '><f>' + fOP + '</f></c>';
        });
      } else if (i === jmlTP + 2){
        const fVal = 'IF(G' + s.row + '="","",IF(G' + s.row + '=100,IF(' + colTR + s.row + '&gt;0,"Tidak Valid",IF((' + colTR + s.row + '+' + colOP + s.row + ')&gt;0,"Valid","Tidak Valid")),IF(' + colTR + s.row + '=0,"Tidak Valid",IF((' + colTR + s.row + '+' + colOP + s.row + ')&gt;0,"Valid","Tidak Valid"))))';
        xml = xml.replace(new RegExp('<c r="' + col + s.row + '"([^>]*?)(?:/>|>[\\s\\S]*?</c>)'), (all, attrs) => {
          const st = (attrs.match(/\bs="(\d+)"/) || [])[1];
          return '<c r="' + col + s.row + '"' + (st ? ' s="' + st + '"' : '') + ' t="str"><f>' + fVal + '</f></c>';
        });
      } else {
        xml = setSel(xml, col + s.row, null);
      }
    }
  }

  let sst2 = sst;
  if (baru.length){
    sst2 = sst2.replace('</sst>', baru.join('') + '</sst>')
      .replace(/uniqueCount="\d+"/, 'uniqueCount="' + (n + baru.length) + '"');
    const cm = sst2.match(/\scount="(\d+)"/);
    if (cm) sst2 = sst2.replace(/\scount="\d+"/, ' count="' + (+cm[1] + baru.length) + '"');
  }
  zip.file('xl/worksheets/sheet1.xml', xml);
  zip.file('xl/sharedStrings.xml', sst2);
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function cekValidasiSiswa(rec, tpMeta){
  const n = rec ? rec.nilai : '';
  if (n === '' || n == null || isNaN(+n)) return { ok: false, kosong: true, teks: 'Belum diisi' };
  const num = +n;
  if (!Number.isInteger(num) || num < 1 || num > 100) return { ok: false, teks: 'Nilai harus 1–100' };
  if (!tpMeta.length) return { ok: false, teks: 'TP mapel ini belum ada' };
  let jmlT = 0, jmlR = 0;
  for (const m of tpMeta){
    const v = rec.tp ? rec.tp[m.col] : '';
    if (v === 'T') jmlT++;
    else if (v === 'R') jmlR++;
  }
  if (jmlT + jmlR === 0) return { ok: false, teks: 'Pilih min. 1 TP (T/R)' };
  if (num === 100 && jmlR > 0) return { ok: false, teks: 'Nilai 100 tidak boleh ada R' };
  if (num < 100 && jmlR === 0) return { ok: false, teks: 'Nilai <100 wajib min. 1 R' };
  return { ok: true, teks: 'Valid' };
}

/* ---------------- penyimpanan: DEMO (browser lokal) ---------------- */
async function hashSandi(t){
  const teks = 'uji-lokal:' + String(t || '');
  try {
    const d = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(teks));
    return [...new Uint8Array(d)].map(b => b.toString(16).padStart(2, '0')).join('');
  } catch (e){ return teks; }
}
const AKUN_AWAL_LOKAL = { username: 'operator', sandi: 'operator123' };
const bersihUsername = (u) => String(u || '').trim().toLowerCase().replace(/[^a-z0-9._-]/g, '');

const demoStore = {
  /* Akun uji lokal: hanya tersimpan di browser ini, bukan sistem login yang aman. */
  async _akun(){
    let a = LS.get('demo_akun', null);
    if (!Array.isArray(a) || !a.length){
      a = [{ id: 'u_operator', username: AKUN_AWAL_LOKAL.username, nama: 'Operator Lokal', role: 'operator', sandi: await hashSandi(AKUN_AWAL_LOKAL.sandi) }];
      LS.set('demo_akun', a);
    }
    return a;
  },
  async sesi(){
    const id = LS.get('demo_sesi', null);
    if (!id) return null;
    const a = (await this._akun()).find(x => x.id === id);
    return a ? { id: a.id, email: a.username + '@lokal' } : null;
  },
  async profil(uid){
    const a = (await this._akun()).find(x => x.id === uid);
    return a ? { id: a.id, nama: a.nama, role: a.role } : { id: uid, nama: 'Guru Mapel', role: 'guru' };
  },
  async login(username, sandi){
    const u = bersihUsername(username);
    if (!u) throw new Error('Username wajib diisi.');
    const a = (await this._akun()).find(x => x.username === u);
    if (!a || a.sandi !== await hashSandi(sandi)) throw new Error('Username atau kata sandi salah.');
    LS.set('demo_sesi', a.id);
  },
  async keluar(){ try { localStorage.removeItem('demo_sesi'); } catch (e) {} },

  _m(){ return LS.get('demo_mapel', []); },
  async daftarMapel(){ return this._m().map(({ template_b64, ...m }) => m).sort((a, b) => a.nama.localeCompare(b.nama)); },
  async simpanTemplate(buf, info){
    const all = this._m();
    let m = all.find(x => String(x.kode_erapor) === String(info.kode)) || all.find(x => normNama(x.nama) === normNama(info.nama));
    if (!m){ m = { id: 'm' + info.kode, kode_erapor: info.kode, nama: info.nama, singkat: '' }; all.push(m); }
    m.kode_erapor = info.kode;
    m.nama = info.nama;
    m.template_b64 = bufToB64(buf);
    if (!LS.set('demo_mapel', all)) throw new Error('Gagal menyimpan template di browser.');
    return m.id;
  },
  async upsertMapelReferensi(list){
    const all = this._m();
    for (const item of list){
      let m = all.find(x => normNama(x.nama) === normNama(item.nama));
      if (!m){
        m = { id: 'm_' + normNama(item.nama).replace(/[^a-z0-9]/g, '_'), kode_erapor: 'TEMP_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6), nama: item.nama, singkat: item.singkat || '' };
        all.push(m);
      } else if (item.singkat) {
        m.singkat = item.singkat;
      }
    }
    LS.set('demo_mapel', all);
  },
  async ambilTemplate(mapel){ const m = this._m().find(x => x.id === mapel.id); if (!m || !m.template_b64) throw new Error('Template TP e-Rapor untuk mapel ini belum diunggah.'); return b64ToBuf(m.template_b64); },

  _t(){ return LS.get('demo_tp', []); },
  async daftarTP(mapelId){ return this._t().filter(t => t.mapel_id === mapelId); },
  async semuaTP(){ return this._t(); },
  async tambahTP(mapelId, tingkat, semester){
    const all = this._t(); const id = (LS.get('demo_seq', 0) || 0) + 1; LS.set('demo_seq', id);
    const t = { id, mapel_id: mapelId, tingkat, semester, teks: '', ditandai_hapus: false, alasan_hapus: '' };
    all.push(t); LS.set('demo_tp', all); return t;
  },
  async ubahTP(t){
    const all = this._t(); const i = all.findIndex(x => x.id === t.id);
    if (i >= 0){
      all[i] = {
        id: t.id,
        mapel_id: t.mapel_id,
        tingkat: t.tingkat,
        semester: t.semester,
        teks: t.teks,
        ditandai_hapus: !!t.ditandai_hapus,
        alasan_hapus: t.alasan_hapus || ''
      };
      LS.set('demo_tp', all);
    }
  },
  async tandaiHapusTP(id, ditandai, alasan){
    const all = this._t(); const i = all.findIndex(x => x.id === id);
    if (i >= 0){
      all[i].ditandai_hapus = !!ditandai;
      all[i].alasan_hapus = ditandai ? bersihkan(alasan || 'Ditandai oleh guru') : '';
      LS.set('demo_tp', all);
      return all[i];
    }
    return null;
  },
  async hapusTP(id){ LS.set('demo_tp', this._t().filter(t => t.id !== id)); },

  _r(){ return LS.get('demo_rombel', []); },
  async daftarRombel(){ return this._r().map(({ template_b64, ...r }) => r).sort((a, b) => a.tingkat - b.tingkat || a.nama_kelas.localeCompare(b.nama_kelas)); },
  async simpanMasterRombel(buf, info){
    const all = this._r();
    const key = info.rombelId + '_s' + info.semester;
    let r = all.find(x => x.id === key);
    if (!r){ r = { id: key, rombel_id: info.rombelId, semester: info.semester }; all.push(r); }
    r.nama_kelas = info.namaKelas;
    r.tingkat = info.tingkat;
    r.siswa_list = info.siswaList.map(({ nilai, tp, ...s }) => s);
    r.template_b64 = bufToB64(buf);
    if (!LS.set('demo_rombel', all)) throw new Error('Gagal menyimpan data kelas di browser.');

    const mapelCocok = this._m().find(m => String(m.kode_erapor) === String(info.kodeMapelAsal));
    if (mapelCocok && info.tpMetaAsal.length){
      const existing = await this.ambilNilaiMapelRombel(mapelCocok.id, key);
      const nilaiMap = existing.nilai_map || {};
      for (const s of info.siswaList){
        if (!nilaiMap[s.pesertaId] && (s.nilai !== '' || Object.values(s.tp).some(Boolean))){
          nilaiMap[s.pesertaId] = { nilai: s.nilai, tp: s.tp };
        }
      }
      await this.simpanNilaiMapelRombel(mapelCocok.id, key, nilaiMap, info.tpMetaAsal);
    }
    return key;
  },
  async hapusRombel(id){
    LS.set('demo_rombel', this._r().filter(r => r.id !== id));
    LS.set('demo_nilai_mapel', this._nm().filter(n => n.rombel_key !== id));
  },
  async ambilTemplateRombel(rombelKey){
    const r = this._r().find(x => x.id === rombelKey);
    if (!r || !r.template_b64) throw new Error('Kerangka file Excel kelas tidak ditemukan.');
    return b64ToBuf(r.template_b64);
  },

  _nm(){ return LS.get('demo_nilai_mapel', []); },
  async semuaNilaiMapel(){ return this._nm(); },
  async ambilNilaiMapelRombel(mapelId, rombelKey){
    return this._nm().find(x => x.mapel_id === mapelId && x.rombel_key === rombelKey) || { mapel_id: mapelId, rombel_key: rombelKey, nilai_map: {}, tp_meta: null };
  },
  async simpanNilaiMapelRombel(mapelId, rombelKey, nilaiMap, tpMeta){
    const all = this._nm();
    let rec = all.find(x => x.mapel_id === mapelId && x.rombel_key === rombelKey);
    if (!rec){ rec = { mapel_id: mapelId, rombel_key: rombelKey, nilai_map: {}, tp_meta: null }; all.push(rec); }
    rec.nilai_map = nilaiMap;
    if (tpMeta !== undefined) rec.tp_meta = tpMeta;
    LS.set('demo_nilai_mapel', all);
  },

  _pb(){ return LS.get('demo_pembelajaran', []); },
  async daftarPembelajaran(){
    const rows = this._pb();
    let changed = false;
    rows.forEach((r, i) => { if (!r.id){ r.id = 'pb_' + i + '_' + Date.now().toString(36); changed = true; } });
    if (changed) LS.set('demo_pembelajaran', rows);
    return rows;
  },
  async simpanPembelajaran(rows){ LS.set('demo_pembelajaran', rows); },
  async ubahGuruPembelajaran(id, guruNama){
    const all = this._pb();
    const item = all.find(x => String(x.id) === String(id));
    if (item){ item.guruNama = bersihkan(guruNama); item.guru_nama = item.guruNama; LS.set('demo_pembelajaran', all); }
  },
  async tambahPembelajaran(p){
    const all = this._pb();
    const id = 'pb_' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
    const baru = { id, mapelNama: bersihkan(p.mapelNama), mapel_nama: bersihkan(p.mapelNama), tingkat: +p.tingkat || 7, namaKelas: normKelas(p.namaKelas), nama_kelas: normKelas(p.namaKelas), guruNama: bersihkan(p.guruNama), guru_nama: bersihkan(p.guruNama) };
    all.push(baru); LS.set('demo_pembelajaran', all); return baru;
  },
  async hapusPembelajaran(id){ LS.set('demo_pembelajaran', this._pb().filter(x => String(x.id) !== String(id))); },

  _sr(){ return LS.get('demo_siswa_ref', []); },
  async daftarSiswaRef(){ return this._sr(); },
  async simpanSiswaRef(rows){ LS.set('demo_siswa_ref', rows); },
  async simpanGuruRef(rows){ LS.set('demo_guru_ref', rows); },
  async tambahSiswaRef(s){
    const all = this._sr();
    const id = 'sr_' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
    const baru = {
      id,
      nama: bersihkan(s.nama),
      nis: bersihkan(s.nis),
      nisn: bersihkan(s.nisn),
      jk: bersihkan(s.jk).toUpperCase(),
      tingkat: +s.tingkat || deteksiTingkat(s.namaKelas || s.nama_kelas),
      nama_kelas: normKelas(s.namaKelas || s.nama_kelas),
      namaKelas: normKelas(s.namaKelas || s.nama_kelas)
    };
    all.push(baru); LS.set('demo_siswa_ref', all); return baru;
  },
  async ubahSiswaRef(s){
    const all = this._sr();
    const item = all.find(x => String(x.id) === String(s.id));
    if (item){
      item.nama = bersihkan(s.nama);
      item.nis = bersihkan(s.nis);
      item.nisn = bersihkan(s.nisn);
      item.jk = bersihkan(s.jk).toUpperCase();
      item.tingkat = +s.tingkat || deteksiTingkat(s.namaKelas || s.nama_kelas);
      item.nama_kelas = normKelas(s.namaKelas || s.nama_kelas);
      item.namaKelas = item.nama_kelas;
      LS.set('demo_siswa_ref', all);
    }
  },
  async hapusSiswaRef(id){ LS.set('demo_siswa_ref', this._sr().filter(x => String(x.id) !== String(id))); },

  async eksporBackup(){
    return {
      versi: 4,
      waktu: new Date().toISOString(),
      mapel: this._m(),
      tp: this._t(),
      seq: LS.get('demo_seq', 0),
      rombel: this._r(),
      nilai_mapel: this._nm(),
      pembelajaran: this._pb(),
      siswa_ref: this._sr()
    };
  },
  async daftarAkun(){
    return (await this._akun()).map(({ id, username, nama, role }) => ({ id, username, nama, role }))
      .sort((a, b) => (a.role === b.role ? 0 : (a.role === 'operator' ? -1 : 1)) || a.nama.localeCompare(b.nama));
  },
  async buatAkunBaru(username, sandi, nama, role){
    const u = bersihUsername(username);
    if (!u || !sandi || sandi.length < 6) throw new Error('Username wajib diisi (huruf/angka tanpa spasi) dan kata sandi minimal 6 karakter.');
    const all = await this._akun();
    if (all.some(x => x.username === u)) throw new Error('Username "' + u + '" sudah dipakai.');
    const r = role === 'operator' ? 'operator' : 'guru';
    const baru = { id: 'u_' + u + '_' + Date.now().toString(36), username: u, role: r,
      nama: bersihkan(nama) || (r === 'operator' ? 'Operator Sekolah' : 'Guru Mapel SMPN 5 Rumbia'), sandi: await hashSandi(sandi) };
    all.push(baru);
    if (!LS.set('demo_akun', all)) throw new Error('Gagal menyimpan akun di browser.');
    return { id: baru.id };
  },
  async ubahRoleAkun(uid, role){
    const all = await this._akun();
    const a = all.find(x => x.id === uid);
    if (!a) return;
    if (a.role === 'operator' && role !== 'operator' && all.filter(x => x.role === 'operator').length < 2)
      throw new Error('Harus ada minimal satu akun Operator.');
    a.role = role === 'operator' ? 'operator' : 'guru';
    LS.set('demo_akun', all);
  },
  async imporBackup(data){
    if (!data || !Array.isArray(data.mapel)) throw new Error('File cadangan (.json) tidak valid.');
    LS.set('demo_mapel', data.mapel || []);
    LS.set('demo_tp', data.tp || []);
    LS.set('demo_seq', data.seq || (data.tp ? data.tp.length + 10 : 10));
    LS.set('demo_rombel', data.rombel || []);
    LS.set('demo_nilai_mapel', data.nilai_mapel || []);
    LS.set('demo_pembelajaran', data.pembelajaran || []);
    LS.set('demo_siswa_ref', data.siswa_ref || []);
  }
};

/* ---------------- penyimpanan: SUPABASE (Online Multi-Guru) ---------------- */
let sb;
const supaStore = {
  async sesi(){ const { data } = await sb.auth.getSession(); return data.session ? data.session.user : null; },
  async profil(uid){
    const { data, error } = await sb.from('erapor_profil').select('id,nama,role').eq('id', uid).maybeSingle();
    if (error) throw error;
    return data || { id: uid, nama: 'Guru Mapel', role: 'guru' };
  },
  async login(username, sandi){
    const email = username.includes('@') ? username.trim() : toAuthEmail(username);
    if (!email) throw new Error('Username wajib diisi.');
    const { error } = await sb.auth.signInWithPassword({ email, password: sandi });
    if (error) throw new Error(error.message === 'Invalid login credentials' ? 'Username atau kata sandi salah.' : error.message);
  },
  async keluar(){ await sb.auth.signOut(); },
  async daftarMapel(){
    const { data, error } = await sb.from('erapor_mapel').select('id,kode_erapor,nama,singkat,template_path').order('nama');
    if (error) throw error; return data;
  },
  async simpanTemplate(buf, info){
    const path = info.kode + '.xlsx';
    const { error: e1 } = await sb.storage.from('erapor-template-tp').upload(path, new Blob([buf]), {
      upsert: true, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (e1) throw e1;

    const existing = await this.daftarMapel();
    const byNama = existing.find(x => normNama(x.nama) === normNama(info.nama) && String(x.kode_erapor).startsWith('TEMP_'));
    if (byNama){
      const { error } = await sb.from('erapor_mapel')
        .update({ kode_erapor: info.kode, nama: info.nama, template_path: path })
        .eq('id', byNama.id);
      if (error) throw error;
      return byNama.id;
    }

    const { data, error } = await sb.from('erapor_mapel')
      .upsert({ kode_erapor: info.kode, nama: info.nama, template_path: path }, { onConflict: 'kode_erapor' })
      .select('id').single();
    if (error) throw error; return data.id;
  },
  async upsertMapelReferensi(list){
    const existing = await this.daftarMapel();
    for (const item of list){
      const found = existing.find(x => normNama(x.nama) === normNama(item.nama));
      if (!found){
        await sb.from('erapor_mapel').insert({
          kode_erapor: 'TEMP_' + Math.random().toString(36).slice(2, 10).toUpperCase(),
          nama: item.nama,
          singkat: item.singkat || ''
        });
      } else if (item.singkat && found.singkat !== item.singkat){
        await sb.from('erapor_mapel').update({ singkat: item.singkat }).eq('id', found.id);
      }
    }
  },
  async ambilTemplate(mapel){
    if (!mapel.template_path) throw new Error('Template TP e-Rapor untuk mapel ini belum diunggah operator.');
    const { data, error } = await sb.storage.from('erapor-template-tp').download(mapel.template_path);
    if (error) throw error; return data.arrayBuffer();
  },
  _flagCache(){ return LS.get('supa_tp_flags', {}); },
  _setFlagCache(map){ LS.set('supa_tp_flags', map); },
  _attachFlags(rows){
    const cache = this._flagCache();
    return (rows || []).map(r => {
      const c = cache[String(r.id)];
      return {
        ...r,
        ditandai_hapus: r.ditandai_hapus !== undefined ? !!r.ditandai_hapus : !!(c && c.ditandai_hapus),
        alasan_hapus: r.alasan_hapus !== undefined ? (r.alasan_hapus || '') : ((c && c.alasan_hapus) || '')
      };
    });
  },
  async daftarTP(mapelId){
    const { data, error } = await sb.from('erapor_tp').select('*').eq('mapel_id', mapelId).order('id');
    if (error) throw error; return this._attachFlags(data);
  },
  async semuaTP(){
    const { data, error } = await sb.from('erapor_tp').select('*').order('id');
    if (error) throw error; return this._attachFlags(data);
  },
  async tambahTP(mapelId, tingkat, semester){
    const { data, error } = await sb.from('erapor_tp').insert({ mapel_id: mapelId, tingkat, semester, teks: '' })
      .select('*').single();
    if (error) throw error; return { ...data, ditandai_hapus: false, alasan_hapus: '' };
  },
  async ubahTP(t){
    const payload = { tingkat: t.tingkat, semester: t.semester, teks: t.teks };
    const { error } = await sb.from('erapor_tp').update(payload).eq('id', t.id);
    if (error) throw error;
  },
  async tandaiHapusTP(id, ditandai, alasan){
    const cleanAlasan = ditandai ? bersihkan(alasan || 'Ditandai oleh guru') : '';
    const cache = this._flagCache();
    cache[String(id)] = { ditandai_hapus: !!ditandai, alasan_hapus: cleanAlasan };
    this._setFlagCache(cache);
    const { error } = await sb.from('erapor_tp').update({ ditandai_hapus: !!ditandai, alasan_hapus: cleanAlasan }).eq('id', id);
    if (error && !/column/i.test(error.message || '')) throw error;
    return { id, ditandai_hapus: !!ditandai, alasan_hapus: cleanAlasan };
  },
  async hapusTP(id){
    const cache = this._flagCache();
    delete cache[String(id)];
    this._setFlagCache(cache);
    const { error } = await sb.from('erapor_tp').delete().eq('id', id); if (error) throw error;
  },

  async daftarRombel(){
    const { data, error } = await sb.from('erapor_rombel_master')
      .select('id,rombel_id,nama_kelas,tingkat,semester,template_path,siswa_list')
      .order('tingkat').order('nama_kelas');
    if (error) throw error; return data;
  },
  async simpanMasterRombel(buf, info){
    const key = info.rombelId + '_s' + info.semester;
    const path = key + '.xlsx';
    const { error: e1 } = await sb.storage.from('erapor-template-nilai').upload(path, new Blob([buf]), {
      upsert: true, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (e1) throw e1;
    const siswaClean = info.siswaList.map(({ nilai, tp, ...s }) => s);
    const { error } = await sb.from('erapor_rombel_master')
      .upsert({
        id: key,
        rombel_id: info.rombelId,
        nama_kelas: info.namaKelas,
        tingkat: info.tingkat,
        semester: info.semester,
        template_path: path,
        siswa_list: siswaClean
      }, { onConflict: 'id' });
    if (error) throw error;

    const mapels = await this.daftarMapel();
    const mapelCocok = mapels.find(m => String(m.kode_erapor) === String(info.kodeMapelAsal));
    if (mapelCocok && info.tpMetaAsal.length){
      const existing = await this.ambilNilaiMapelRombel(mapelCocok.id, key);
      const nilaiMap = existing.nilai_map || {};
      for (const s of info.siswaList){
        if (!nilaiMap[s.pesertaId] && (s.nilai !== '' || Object.values(s.tp).some(Boolean))){
          nilaiMap[s.pesertaId] = { nilai: s.nilai, tp: s.tp };
        }
      }
      await this.simpanNilaiMapelRombel(mapelCocok.id, key, nilaiMap, info.tpMetaAsal);
    }
    return key;
  },
  async hapusRombel(id){
    const { error } = await sb.from('erapor_rombel_master').delete().eq('id', id);
    if (error) throw error;
  },
  async ambilTemplateRombel(rombelKey){
    const { data, error } = await sb.storage.from('erapor-template-nilai').download(rombelKey + '.xlsx');
    if (error) throw error; return data.arrayBuffer();
  },
  async semuaNilaiMapel(){
    const { data, error } = await sb.from('erapor_nilai_mapel').select('mapel_id,rombel_key,nilai_map,tp_meta');
    if (error) throw error; return data || [];
  },
  async ambilNilaiMapelRombel(mapelId, rombelKey){
    const { data, error } = await sb.from('erapor_nilai_mapel')
      .select('mapel_id,rombel_key,nilai_map,tp_meta')
      .eq('mapel_id', mapelId).eq('rombel_key', rombelKey).maybeSingle();
    if (error) throw error;
    return data || { mapel_id: mapelId, rombel_key: rombelKey, nilai_map: {}, tp_meta: null };
  },
  async simpanNilaiMapelRombel(mapelId, rombelKey, nilaiMapLokal, tpMeta){
    const terbaru = await this.ambilNilaiMapelRombel(mapelId, rombelKey);
    const merged = Object.assign({}, terbaru.nilai_map || {}, nilaiMapLokal || {});
    const payload = {
      mapel_id: mapelId,
      rombel_key: rombelKey,
      nilai_map: merged,
      diubah_pada: new Date().toISOString()
    };
    if (tpMeta !== undefined) payload.tp_meta = tpMeta;
    const { error } = await sb.from('erapor_nilai_mapel').upsert(payload, { onConflict: 'mapel_id,rombel_key' });
    if (error) throw error;
  },

  async daftarPembelajaran(){
    const { data, error } = await sb.from('erapor_pembelajaran_ref').select('id,mapel_nama,tingkat,nama_kelas,guru_nama').order('tingkat').order('nama_kelas');
    if (error) throw error; return data;
  },
  async simpanPembelajaran(rows){
    await sb.from('erapor_pembelajaran_ref').delete().neq('id', 0);
    if (rows.length){
      const { error } = await sb.from('erapor_pembelajaran_ref').insert(rows.map(r => ({
        mapel_nama: r.mapelNama, tingkat: r.tingkat, nama_kelas: r.namaKelas, guru_nama: r.guruNama
      })));
      if (error) throw error;
    }
  },
  async ubahGuruPembelajaran(id, guruNama){
    const { error } = await sb.from('erapor_pembelajaran_ref').update({ guru_nama: bersihkan(guruNama) }).eq('id', id);
    if (error) throw error;
  },
  async tambahPembelajaran(p){
    const { data, error } = await sb.from('erapor_pembelajaran_ref').insert({
      mapel_nama: bersihkan(p.mapelNama),
      tingkat: +p.tingkat || deteksiTingkat(p.namaKelas),
      nama_kelas: normKelas(p.namaKelas),
      guru_nama: bersihkan(p.guruNama)
    }).select('id,mapel_nama,tingkat,nama_kelas,guru_nama').single();
    if (error) throw error; return data;
  },
  async hapusPembelajaran(id){
    const { error } = await sb.from('erapor_pembelajaran_ref').delete().eq('id', id);
    if (error) throw error;
  },
  async daftarSiswaRef(){
    const { data, error } = await sb.from('erapor_siswa_ref').select('id,nama,nis,nisn,jk,tingkat,nama_kelas').order('tingkat').order('nama_kelas').order('nama');
    if (error) throw error; return data;
  },
  /* Data guru untuk SILIMA. Satu waktu sinkron per penarikan menandai guru yang masih ada di Dapodik. */
  async simpanGuruRef(rows){
    const { error } = await sb.from('erapor_guru_ref').upsert(rows, { onConflict: 'ptk_id' });
    if (error) throw error;
  },
  async simpanSiswaRef(rows){
    await sb.from('erapor_siswa_ref').delete().neq('id', 0);
    if (rows.length){
      const { error } = await sb.from('erapor_siswa_ref').insert(rows.map(r => ({
        nama: r.nama, nis: r.nis, nisn: r.nisn, jk: r.jk, tingkat: r.tingkat, nama_kelas: r.namaKelas
      })));
      if (error) throw error;
    }
  },
  async tambahSiswaRef(s){
    const { data, error } = await sb.from('erapor_siswa_ref').insert({
      nama: bersihkan(s.nama),
      nis: bersihkan(s.nis),
      nisn: bersihkan(s.nisn),
      jk: bersihkan(s.jk).toUpperCase(),
      tingkat: +s.tingkat || deteksiTingkat(s.namaKelas || s.nama_kelas),
      nama_kelas: normKelas(s.namaKelas || s.nama_kelas)
    }).select('id,nama,nis,nisn,jk,tingkat,nama_kelas').single();
    if (error) throw error; return data;
  },
  async ubahSiswaRef(s){
    const { error } = await sb.from('erapor_siswa_ref').update({
      nama: bersihkan(s.nama),
      nis: bersihkan(s.nis),
      nisn: bersihkan(s.nisn),
      jk: bersihkan(s.jk).toUpperCase(),
      tingkat: +s.tingkat || deteksiTingkat(s.namaKelas || s.nama_kelas),
      nama_kelas: normKelas(s.namaKelas || s.nama_kelas)
    }).eq('id', s.id);
    if (error) throw error;
  },
  async hapusSiswaRef(id){
    const { error } = await sb.from('erapor_siswa_ref').delete().eq('id', id);
    if (error) throw error;
  },

  async daftarAkun(){
    const { data, error } = await sb.from('erapor_profil').select('id,username,nama,role').order('role').order('nama');
    if (error) throw error;
    return data || [];
  },
  async buatAkunBaru(username, sandi, nama, role){
    const cleanUser = String(username || '').trim().toLowerCase().replace(/[^a-z0-9._-]/g, '');
    if (!cleanUser || !sandi || sandi.length < 6) throw new Error('Username wajib diisi (huruf/angka tanpa spasi) dan kata sandi minimal 6 karakter.');
    const email = toAuthEmail(cleanUser);
    const tempClient = window.supabase.createClient(CONFIG.SUPABASE_URL, CONFIG.SUPABASE_ANON_KEY, {
      auth: { persistSession: false, autoRefreshToken: false, detectSessionInUrl: false }
    });
    const { data, error } = await tempClient.auth.signUp({
      email,
      password: sandi,
      options: { data: { nama: bersihkan(nama) || 'Guru SMPN Satap 5 Rumbia', username: cleanUser } }
    });
    if (error) throw new Error(error.message);
    if (!data || !data.user) throw new Error('Gagal membuat akun. Pastikan pendaftaran di Supabase aktif.');
    await sb.from('erapor_profil').update({
      username: cleanUser,
      role: role === 'operator' ? 'operator' : 'guru',
      nama: bersihkan(nama) || (role === 'operator' ? 'Operator Sekolah' : 'Guru Mapel SMPN 5 Rumbia')
    }).eq('id', data.user.id);
    return data.user;
  },
  async ubahRoleAkun(uid, role){
    const { error } = await sb.from('erapor_profil').update({ role }).eq('id', uid);
    if (error) throw error;
  },
  async eksporBackup(){
    const [mapel, rombel, pembelajaran, siswa_ref] = await Promise.all([
      this.daftarMapel(), this.daftarRombel(), this.daftarPembelajaran(), this.daftarSiswaRef()
    ]);
    const tp = await this.semuaTP();
    const { data: nilai_mapel } = await sb.from('erapor_nilai_mapel').select('mapel_id,rombel_key,nilai_map,tp_meta');
    return { versi: 4, waktu: new Date().toISOString(), mapel, tp: tp || [], rombel, nilai_mapel: nilai_mapel || [], pembelajaran, siswa_ref };
  },
  async imporBackup(data){
    if (!data || !Array.isArray(data.mapel)) throw new Error('File cadangan (.json) tidak valid.');
    const mapelIdMap = new Map();

    toast('1/4 Mengunggah template mata pelajaran ke Supabase...', false, true);
    for (const m of data.mapel){
      let newId;
      if (m.template_b64){
        newId = await this.simpanTemplate(b64ToBuf(m.template_b64), { kode: m.kode_erapor, nama: m.nama });
        if (m.singkat) await sb.from('erapor_mapel').update({ singkat: m.singkat }).eq('id', newId);
      } else {
        await this.upsertMapelReferensi([{ nama: m.nama, singkat: m.singkat }]);
        const allM = await this.daftarMapel();
        const found = allM.find(x => normNama(x.nama) === normNama(m.nama));
        newId = found ? found.id : null;
      }
      if (newId) mapelIdMap.set(m.id, newId);
    }

    toast('2/4 Menyimpan referensi pembelajaran & siswa...', false, true);
    if (Array.isArray(data.pembelajaran) && data.pembelajaran.length){
      await this.simpanPembelajaran(data.pembelajaran.map(p => ({
        mapelNama: p.mapel_nama || p.mapelNama,
        tingkat: p.tingkat,
        namaKelas: p.nama_kelas || p.namaKelas,
        guruNama: p.guru_nama || p.guruNama
      })));
    }
    if (Array.isArray(data.siswa_ref) && data.siswa_ref.length){
      await this.simpanSiswaRef(data.siswa_ref.map(s => ({
        nama: s.nama, nis: s.nis, nisn: s.nisn, jk: s.jk, tingkat: s.tingkat, namaKelas: s.nama_kelas || s.namaKelas
      })));
    }

    toast('3/4 Mengunggah master rombel & kelas...', false, true);
    for (const r of (data.rombel || [])){
      if (r.template_b64){
        const info = await bacaMasterRombel(b64ToBuf(r.template_b64));
        await this.simpanMasterRombel(b64ToBuf(r.template_b64), info);
      }
    }

    toast('4/4 Menyimpan seluruh Tujuan Pembelajaran (TP) & nilai...', false, true);
    const tpToInsert = [];
    for (const t of (data.tp || [])){
      const targetMapelId = mapelIdMap.get(t.mapel_id);
      if (targetMapelId && bersihkan(t.teks)){
        tpToInsert.push({ mapel_id: targetMapelId, tingkat: t.tingkat, semester: t.semester, teks: bersihkan(t.teks), ditandai_hapus: !!t.ditandai_hapus, alasan_hapus: t.alasan_hapus || '' });
      }
    }
    if (tpToInsert.length){
      const { error: eTp } = await sb.from('erapor_tp').insert(tpToInsert);
      if (eTp) throw eTp;
    }

    for (const nm of (data.nilai_mapel || [])){
      const targetMapelId = mapelIdMap.get(nm.mapel_id);
      if (targetMapelId && nm.rombel_key){
        await this.simpanNilaiMapelRombel(targetMapelId, nm.rombel_key, nm.nilai_map || {}, nm.tp_meta);
      }
    }
  }
};
let store = DEMO ? demoStore : supaStore;

/* ---------------- status aplikasi ---------------- */
const S = {
  user: null, profil: null, mapel: [], mapelId: null,
  tp: [], fTingkat: 0, fSem: 0, tpCari: '',
  rombelList: [], rombelKey: null, nilaiAktif: null,
  pembelajaran: [], siswaRef: [],
  tab: 'beranda', status: '', statusErr: false,
  kktp: LS.get('erapor_kktp', 75),
  nilaiCari: '', nilaiFilter: 'ALL',
  rombelCari: '',
  siswaCari: '', siswaKelas: 'ALL', siswaJk: 'ALL', siswaStatus: 'ALL',
  legerRombelKey: null, legerCari: '', legerRank: true,
  semuaLoaded: false
};
const mapelAktif = () => S.mapel.find(m => m.id === S.mapelId);
const rombelAktif = () => S.rombelList.find(r => r.id === S.rombelKey);
const jml = (n) => n + ' TP';

function cariGuruPengampu(mapelNama, namaKelas){
  const item = S.pembelajaran.find(p =>
    normNama(p.mapel_nama || p.mapelNama) === normNama(mapelNama) &&
    normKelas(p.nama_kelas || p.namaKelas) === normKelas(namaKelas)
  );
  return item ? (item.guru_nama || item.guruNama) : '';
}

function rombelRelevanUntukMapel(mapel){
  if (!S.pembelajaran.length) return S.rombelList;
  const kelasSet = new Set(
    S.pembelajaran
      .filter(p => normNama(p.mapel_nama || p.mapelNama) === normNama(mapel.nama))
      .map(p => normKelas(p.nama_kelas || p.namaKelas))
  );
  if (!kelasSet.size) return S.rombelList;
  const filtered = S.rombelList.filter(r => kelasSet.has(normKelas(r.nama_kelas)));
  return filtered.length ? filtered : S.rombelList;
}

function setStatus(teks, err, ok){
  S.status = teks; S.statusErr = !!err;
  const el = $('#status');
  if (el){
    el.textContent = teks;
    el.className = 'status' + (err ? ' err' : (ok ? ' ok' : ''));
  }
}
async function aman(fn, pesan){
  S.status = ''; setStatus('');
  try { return await fn(); }
  catch (e){ console.error(e); toast((pesan ? pesan + ' ' : '') + (e.message || e), true); setStatus('Gagal: ' + (e.message || e), true); }
}

/* Backup & Restore JSON */
async function unduhBackup(){
  await aman(async () => {
    const data = await store.eksporBackup();
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
    const tgl = new Date().toISOString().slice(0, 10);
    const a = h('a', { href: URL.createObjectURL(blob), download: 'backup_erapor_5rumbia_' + tgl + '.json' });
    document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    toast('Cadangan data lengkap (.json) berhasil diunduh.');
  }, 'Gagal mencadangkan:');
}

function unggahBackup(){
  bukaFilePicker({
    accept: '.json,application/json',
    multiple: false,
    onSelect: async (files) => {
      const f = files[0];
      if (!f) return;
      await aman(async () => {
        toast('Membaca file cadangan...', false, true);
        const teks = await f.text();
        const data = JSON.parse(teks);
        await store.imporBackup(data);
        toast('Seluruh data cadangan berhasil dipulihkan ke online!');
        await mulai();
      }, 'Gagal memulihkan cadangan:');
    }
  });
}

async function unggahBanyakTemplateTP(files){
  await aman(async () => {
    let sukses = 0, lastId = S.mapelId;
    for (const file of files){
      const buf = await file.arrayBuffer();
      const info = await infoTemplateTP(buf);
      lastId = await store.simpanTemplate(buf, info);
      sukses++;
    }
    S.mapel = await store.daftarMapel();
    if (lastId) S.mapelId = lastId;
    toast(sukses + ' template TP e-Rapor berhasil tersimpan.');
    await muatKonteks(); render();
  }, 'Template TP ditolak:');
}

async function unggahBanyakMasterKelas(files){
  await aman(async () => {
    let sukses = 0, lastKey = S.rombelKey;
    for (const file of files){
      const buf = await file.arrayBuffer();
      const info = await bacaMasterRombel(buf);
      lastKey = await store.simpanMasterRombel(buf, info);
      sukses++;
    }
    S.rombelList = await store.daftarRombel();
    if (lastKey) S.rombelKey = lastKey;
    await muatNilaiAktif();
    toast(sukses + ' data kelas & siswa berhasil dimuat (berlaku untuk semua mapel).');
    render();
  }, 'File kelas ditolak:');
}

async function unggahReferensiSekolah(file){
  await aman(async () => {
    const buf = await file.arrayBuffer();
    const rows = bacaSheetRows(buf);
    const header0 = String((rows[0] && rows[0][0]) || '').toLowerCase();

    if (header0.includes('pembelajaran')){
      const parsed = parseDaftarPembelajaran(buf);
      await store.simpanPembelajaran(parsed);
      const unikMapel = [...new Set(parsed.map(x => x.mapelNama))].map(nama => ({ nama }));
      await store.upsertMapelReferensi(unikMapel);
      S.pembelajaran = await store.daftarPembelajaran();
      S.mapel = await store.daftarMapel();
      if (!S.mapelId && S.mapel.length) S.mapelId = S.mapel[0].id;
      toast('Daftar Pembelajaran dimuat: ' + parsed.length + ' rombel-mapel dari ' + unikMapel.length + ' mata pelajaran.');
    } else if (header0.includes('siswa')){
      const parsed = parseDaftarSiswaAktif(buf);
      await store.simpanSiswaRef(parsed);
      S.siswaRef = await store.daftarSiswaRef();
      toast('Daftar Siswa Aktif dimuat: ' + parsed.length + ' siswa.');
    } else if (header0.includes('guru') || (rows[1] && String(rows[1][2] || '').toLowerCase().includes('singkat'))){
      const parsed = parseDaftarMapelSingkat(buf);
      await store.upsertMapelReferensi(parsed);
      S.mapel = await store.daftarMapel();
      if (!S.mapelId && S.mapel.length) S.mapelId = S.mapel[0].id;
      toast('Referensi ' + parsed.length + ' mata pelajaran & singkatan berhasil dimuat.');
    } else {
      throw new Error('Format file referensi tidak dikenali. Gunakan Daftar Pembelajaran.xlsx, Daftar Guru Aktif (2).xlsx, atau Daftar Siswa Aktif.xlsx.');
    }
    await muatKonteks(); render();
  }, 'Impor referensi gagal:');
}

/* ---------------- TARIK LANGSUNG DARI DAPODIK (via Jembatan Lokal localhost:8601) ---------------- */
async function ambilDapodik(nm){
  let res;
  try { res = await fetch('/api/' + nm); }
  catch (e){ throw new Error('Jembatan lokal Dapodik tidak aktif. Jalankan file Jalankan_Eraport_Dapodik.bat lalu buka http://localhost:8601.'); }
  const t = await res.text();
  let j; try { j = JSON.parse(t); } catch (e){ j = null; }
  if (!res.ok){
    const msg = (j && j.error) ? j.error : ('HTTP ' + res.status + ': ' + t.slice(0, 160));
    throw new Error(nm + ' -> ' + msg);
  }
  if (!j) throw new Error(nm + ' bukan JSON.');
  const rows = Array.isArray(j) ? j : (j && j.rows) || [];
  if (j && j.results != null && rows.length < j.results) throw new Error(nm + ': baris terbaca kurang dari results, data mungkin terpotong.');
  return rows;
}

async function cekStatusBridge(){
  if (location.protocol === 'file:') return null;
  try {
    const res = await fetch('/api/status', { cache: 'no-store' });
    if (!res.ok) return null;
    const j = await res.json();
    return j && j.bridge ? j : null;
  } catch (e){
    return null;
  }
}

async function bukaModalDapodik(){
  const status = await cekStatusBridge();
  if (!status){
    const modal = bukaModal('Hubungkan ke Dapodik Lokal', [
      h('p', { class: 'msg info' }, 'Untuk menarik data langsung dari aplikasi Dapodik di komputer sekolah, aplikasi ini perlu dibuka melalui Jembatan Lokal (port 8601).'),
      h('ol', { style: 'margin:10px 0 12px 18px;line-height:1.7' },
        h('li', {}, 'Buka folder project LONTARA (tempat file ', h('b', {}, 'index.html'), ' & ', h('b', {}, 'app.js'), ' berada).'),
        h('li', {}, 'Klik dua kali file ', h('b', {}, 'Jalankan_Eraport_Dapodik.bat'), '.'),
        h('li', {}, 'Browser otomatis membuka ', h('b', {}, 'http://localhost:8601'), ' (tetap terhubung ke ', DEMO ? 'Mode Lokal' : 'Supabase Online', ').'),
        h('li', {}, 'Login sebagai Operator lalu klik ', h('b', {}, 'Tarik dari Dapodik'), ' untuk menyinkronkan Siswa, Rombel, Mapel & Guru langsung ke database.')
      ),
      h('p', { class: 'hint' }, 'Catatan: Pastikan aplikasi Dapodik di laptop/server sekolah sudah berjalan dan Anda sudah membuat Token Web Service di menu Pengaturan → Web Service pada Dapodik.')
    ], [
      h('button', { type: 'button', class: 'primary', onclick: () => modal.close() }, 'Mengerti')
    ]);
    return;
  }

  const inpUrl = h('input', { type: 'text', value: status.dapodikUrl || 'http://localhost:5774', placeholder: 'http://localhost:5774' });
  const inpNpsn = h('input', { type: 'text', value: status.npsn || '', placeholder: 'Contoh: 4031xxxx' });
  const inpToken = h('input', { type: 'password', value: '', placeholder: status.hasToken ? '(Token tersimpan — isi jika ingin mengganti)' : 'Tempel Token Web Service Dapodik' });
  const statusBox = h('div', { style: 'margin-top:10px' },
    status.configured
      ? h('span', { class: 'badge ok' }, 'Konfigurasi tersimpan • NPSN: ' + status.npsn)
      : h('span', { class: 'badge warn' }, 'Belum dikonfigurasi: isi NPSN & Token Dapodik terlebih dahulu')
  );

  const simpanConfig = async () => {
    const res = await fetch('/api/config', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ dapodikUrl: inpUrl.value, npsn: inpNpsn.value, token: inpToken.value })
    });
    const j = await res.json();
    if (!res.ok) throw new Error(j.error || 'Gagal menyimpan konfigurasi');
    return j;
  };

  const btnUji = h('button', { type: 'button' }, ikon('plug-zap'), 'Simpan & Uji Koneksi');
  const btnTarik = h('button', { type: 'button', class: 'primary' }, ikon('download'), 'Tarik & Simpan ke ' + (DEMO ? 'Lokal' : 'Supabase Online'));

  const modal = bukaModal('Sinkronisasi Langsung Dapodik Lokal', [
    h('p', { class: 'hint', style: 'margin-top:0;margin-bottom:12px' }, 'Ambil otomatis data Peserta Didik, Biodata Rapor, Rombongan Belajar, Mapel, dan Guru Pengampu dari WebService Dapodik (', h('b', {}, 'Pengaturan → Web Service'), ' di Dapodik).'),
    h('div', { style: 'margin-bottom:10px' }, h('label', { class: 'f' }, 'Alamat Server Dapodik'), inpUrl),
    h('div', { class: 'grid2', style: 'margin-bottom:10px' },
      h('div', {}, h('label', { class: 'f' }, 'NPSN Sekolah'), inpNpsn),
      h('div', {}, h('label', { class: 'f' }, 'Token Web Service Dapodik'), inpToken)
    ),
    statusBox
  ], [
    h('button', { type: 'button', onclick: () => modal.close() }, 'Tutup'),
    btnUji,
    btnTarik
  ]);

  btnUji.onclick = async () => {
    btnUji.disabled = true; btnUji.textContent = 'Menguji…';
    try {
      await simpanConfig();
      const res = await fetch('/api/test', { cache: 'no-store' });
      const j = await res.json();
      if (!res.ok) throw new Error(j.error || 'Gagal terhubung ke Dapodik');
      const rows = Array.isArray(j) ? j : (j && j.rows) || [];
      const sekolah = rows[0] ? (rows[0].nama || rows[0].npsn || 'Dapodik') : 'Dapodik';
      statusBox.replaceChildren(h('span', { class: 'badge ok' }, 'Terhubung ke: ' + sekolah));
      toast('Koneksi Dapodik berhasil: ' + sekolah);
    } catch (e){
      statusBox.replaceChildren(h('span', { class: 'badge err' }, e.message || e));
      toast(e.message || e, true);
    }
    btnUji.disabled = false;
    btnUji.replaceChildren(ikon('plug-zap'), 'Simpan & Uji Koneksi');
    refreshIcons();
  };

  btnTarik.onclick = async () => {
    btnTarik.disabled = true;
    try {
      await simpanConfig();
      modal.close();
      await tarikDariDapodik();
    } catch (e){
      toast(e.message || e, true);
      btnTarik.disabled = false;
    }
  };
}

/* Menyimpan data guru agar dapat diambil SILIMA. Kegagalan di sini tidak menggagalkan penarikan siswa. */
async function simpanGuruDapodik(gtkRows){
  try {
    const rows = gtkRows || await ambilDapodik('getGtk');
    const isi = (v) => { const t = bersihkan(v); return /^(null|-)$/i.test(t) ? '' : t; };
    const waktu = new Date().toISOString(), M = new Map();
    rows.forEach(g => {
      const id = isi(g.ptk_id || g.ptk_terdaftar_id), nama = isi(g.nama || g.nama_ptk);
      if (!id || !nama || M.has(id)) return;
      const jk = isi(g.jenis_kelamin);
      M.set(id, {
        ptk_id: id, nama, nip: isi(g.nip), nuptk: isi(g.nuptk),
        jk: /^l/i.test(jk) ? 'L' : (/^p/i.test(jk) ? 'P' : ''),
        tempat_lahir: isi(g.tempat_lahir), tanggal_lahir: isi(g.tanggal_lahir).slice(0, 10),
        status_kepegawaian: isi(g.status_kepegawaian_id_str || g.status_kepegawaian),
        jenis_ptk: isi(g.jenis_ptk_id_str || g.jenis_ptk),
        pangkat_golongan: isi(g.pangkat_golongan_terakhir || g.pangkat_golongan),
        sinkron_pada: waktu
      });
    });
    if (!M.size) return ' Data guru untuk SILIMA tidak terbaca.';
    await store.simpanGuruRef([...M.values()]);
    return ' ' + M.size + ' data guru siap diambil SILIMA.';
  } catch (e){
    console.warn('Data guru untuk SILIMA:', e);
    return ' Data guru untuk SILIMA belum tersimpan: ' + (e.message || e);
  }
}
async function tarikDariDapodik(){
  if ((S.pembelajaran.length || S.siswaRef.length) &&
      !confirm('Tarik dari Dapodik akan MENGGANTI seluruh daftar siswa aktif (' + S.siswaRef.length + ') dan daftar pembelajaran (' + S.pembelajaran.length + ') di aplikasi ini. Template, TP, dan nilai tidak disentuh. Lanjutkan?')) return;
  await aman(async () => {
    toast('Menarik data dari Dapodik...', false, true);
    const rombel = await ambilDapodik('getRombonganBelajar');
    const siswa = await ambilDapodik('getPesertaDidik');
    let gtkRows = [];
    let guruTerbaca = true;
    try { gtkRows = await ambilDapodik('getGtk'); } catch (e){ guruTerbaca = false; console.warn(e); }

    const pd = new Map(siswa.map(x => [x.peserta_didik_id, x]));
    const guru = new Map();
    rombel.forEach(r => { if (r.ptk_id && r.ptk_id_str) guru.set(r.ptk_id, bersihkan(r.ptk_id_str)); });
    gtkRows.forEach(g => {
      const nm = bersihkan(g.nama || g.nama_ptk || '');
      if (!nm) return;
      if (g.ptk_id) guru.set(g.ptk_id, nm);
      if (g.ptk_terdaftar_id) guru.set(g.ptk_terdaftar_id, nm);
      [].concat(g.ptk_terdaftar || []).forEach(t => {
        if (t && typeof t === 'object'){ if (t.ptk_terdaftar_id) guru.set(t.ptk_terdaftar_id, nm); if (t.ptk_id) guru.set(t.ptk_id, nm); }
      });
    });

    const refSiswa = [], pemb = [], sudah = new Set(), biodata = [], hilangIds = [];
    rombel.forEach(r => {
      const namaKelas = normKelas(r.nama);
      const tingkat = Number(r.tingkat_pendidikan_id) || deteksiTingkat(namaKelas);
      if (String(r.jenis_rombel) === '1'){
        (r.anggota_rombel || []).forEach(a => {
          const s = pd.get(a.peserta_didik_id);
          if (!s){ hilangIds.push(a.peserta_didik_id); return; }
          if (sudah.has(a.peserta_didik_id)) return;
          sudah.add(a.peserta_didik_id);
          biodata.push({ ...s, _kelas: namaKelas, _tingkat: tingkat });
          refSiswa.push({
            nama: bersihkan(s.nama), nis: bersihkan(s.nipd), nisn: bersihkan(s.nisn), jk: bersihkan(s.jenis_kelamin),
            ttl: [bersihkan(s.tempat_lahir), bersihkan(s.tanggal_lahir)].filter(Boolean).join(', '),
            agama: bersihkan(s.agama_id_str), tingkat, namaKelas
          });
        });
      }
      (r.pembelajaran || []).forEach(p => {
        pemb.push({
          mapelNama: bersihkan(p.nama_mata_pelajaran || p.mata_pelajaran_id_str || '-'),
          tingkat, namaKelas,
          guruNama: guru.get(p.ptk_id) || guru.get(p.ptk_terdaftar_id) || ''
        });
      });
    });
    if (!refSiswa.length || !pemb.length) throw new Error('Data Dapodik kosong: siswa ' + refSiswa.length + ', pembelajaran ' + pemb.length + '. Tidak ada yang diganti.');

    refSiswa.sort((a, b) => a.tingkat - b.tingkat || a.namaKelas.localeCompare(b.namaKelas) || a.nama.localeCompare(b.nama));
    refSiswa.forEach((x, i) => { x.no = i + 1; });
    pemb.sort((a, b) => a.tingkat - b.tingkat || a.namaKelas.localeCompare(b.namaKelas) || a.mapelNama.localeCompare(b.mapelNama));

    await store.simpanSiswaRef(refSiswa);
    await store.simpanPembelajaran(pemb);
    await store.upsertMapelReferensi([...new Set(pemb.map(x => x.mapelNama))].map(nama => ({ nama })));
    S.siswaRef = await store.daftarSiswaRef();
    S.pembelajaran = await store.daftarPembelajaran();
    S.mapel = await store.daftarMapel();
    if (!S.mapelId && S.mapel.length) S.mapelId = S.mapel[0].id;
    const kosong = pemb.filter(x => !x.guruNama).length;
    const tanpaKelas = siswa.filter(x => !sudah.has(x.peserta_didik_id)).length;
    const simpanBio = LS.set('demo_biodata', { waktu: new Date().toISOString(), totalPD: siswa.length, masuk: biodata.length, tanpaKelas, hilang: hilangIds.length, rows: biodata });
    const infoGuru = guruTerbaca ? await simpanGuruDapodik(gtkRows) : '';
    if (!simpanBio) console.warn('Biodata lengkap tidak muat di penyimpanan browser.');
    toast('Dari Dapodik: ' + refSiswa.length + ' siswa, ' + pemb.length + ' pembelajaran' +
      (guruTerbaca ? (kosong ? ' (' + kosong + ' tanpa guru).' : ', semua guru terisi.') : '. Data guru tidak terbaca, hanya wali kelas yang terisi.') + infoGuru, kosong > 0 || !guruTerbaca);
    await muatKonteks(); render();
  }, 'Tarik dari Dapodik gagal:');
}

/* ---------------- KARTU KELENGKAPAN DATA SISWA DARI DAPODIK (uji lokal) ---------------- */
const FIELD_BIODATA = [
  ['nama','Nama'],['nipd','NIS'],['nisn','NISN'],['nik','NIK'],['jenis_kelamin','Jenis kelamin'],['tempat_lahir','Tempat lahir'],
  ['tanggal_lahir','Tanggal lahir'],['agama_id_str','Agama'],['alamat_jalan','Alamat'],['rt','RT'],['rw','RW'],
  ['desa_kelurahan','Desa/Kelurahan'],['kecamatan','Kecamatan'],['kode_pos','Kode pos'],['nomor_telepon_seluler','No. HP'],
  ['nama_ayah','Nama ayah'],['pekerjaan_ayah_id_str','Pekerjaan ayah'],['nama_ibu','Nama ibu'],['pekerjaan_ibu_id_str','Pekerjaan ibu'],
  ['nama_wali','Nama wali'],['pekerjaan_wali_id_str','Pekerjaan wali'],['sekolah_asal','Sekolah asal'],['tanggal_masuk_sekolah','Tanggal masuk']
];
const nilaiKosong = (v) => v == null || (typeof v === 'string' && !v.trim()) || (Array.isArray(v) && !v.length);
const teksNilai = (v) => (v != null && typeof v === 'object') ? JSON.stringify(v) : String(v == null ? '' : v);
function tabelSederhana(kepala, baris){
  return h('div', { class: 'tpwrap' }, h('table', {},
    h('thead', {}, h('tr', {}, ...kepala.map(k => h('th', {}, k)))),
    h('tbody', {}, ...baris.map(b => h('tr', {}, ...b.map(c => h('td', {}, c)))))));
}
function unduhBiodataDapodik(B){
  const rows = B.rows.map(r => Object.fromEntries(Object.entries(r).map(([k, v]) => [k, teksNilai(v)])));
  const tgl = new Date().toISOString().slice(0, 10);
  let blob, nama;
  if (window.XLSX){
    const ws = XLSX.utils.json_to_sheet(rows), wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Siswa');
    XLSX.writeFile(wb, 'biodata_siswa_dapodik_' + tgl + '.xlsx');
    return;
  }
  blob = new Blob([JSON.stringify(rows, null, 2)], { type: 'application/json' });
  nama = 'biodata_siswa_dapodik_' + tgl + '.json';
  const a = h('a', { href: URL.createObjectURL(blob), download: nama });
  document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}
function kartuBiodataDapodik(){
  const B = LS.get('demo_biodata', null);
  const kartu = h('div', { class: 'card' }, h('h2', {}, '3b. Kelengkapan Biodata Siswa (Hasil Tarik Dapodik)'));
  if (!B || !Array.isArray(B.rows) || !B.rows.length){
    kartu.append(h('p', { class: 'hint' }, 'Belum ada data biodata Dapodik. Klik Tarik dari Dapodik untuk mengambil biodata lengkap siswa.'));
    return kartu;
  }
  const n = B.rows.length;
  kartu.append(
    h('p', { class: 'hint', style: 'margin-bottom:10px' }, 'Menunjukkan apa saja yang benar-benar dikirim Dapodik untuk tiap siswa, dan berapa yang terisi. Data ini hanya ada di browser ini.'),
    h('div', { class: 'row', style: 'flex-wrap:wrap;gap:8px;margin-bottom:12px' },
      h('span', { class: 'status' }, 'Peserta didik di Dapodik: ' + B.totalPD),
      h('span', { class: 'status' }, 'Masuk ke kelas: ' + B.masuk),
      h('span', { class: 'status' }, 'Tanpa rombel kelas: ' + B.tanpaKelas),
      h('span', { class: 'status' }, 'Anggota rombel tanpa data siswa: ' + B.hilang))
  );
  if (B.tanpaKelas || B.hilang) kartu.append(h('p', { class: 'msg err', style: 'margin-bottom:10px' },
    (B.tanpaKelas ? B.tanpaKelas + ' siswa ada di daftar peserta didik tetapi tidak masuk rombel kelas mana pun, jadi tidak ikut diimpor. ' : '') +
    (B.hilang ? B.hilang + ' anggota rombel tidak punya data di daftar peserta didik (kemungkinan sudah keluar atau pindah) dan diabaikan.' : '')));

  const hitung = (k) => B.rows.reduce((t, r) => t + (nilaiKosong(r[k]) ? 0 : 1), 0);
  const ada = (k) => B.rows.some(r => Object.prototype.hasOwnProperty.call(r, k));
  kartu.append(h('h3', { style: 'margin:14px 0 6px' }, 'Kolom yang biasa dipakai untuk cover dan biodata rapor'),
    tabelSederhana(['Data', 'Nama kolom Dapodik', 'Terisi'], FIELD_BIODATA.map(([k, label]) => {
      if (!ada(k)) return [label, k, 'tidak dikirim Dapodik'];
      const t = hitung(k);
      return [label, k, t + ' dari ' + n + (t === n ? ' (lengkap)' : '')];
    })));

  const semua = [...new Set(B.rows.flatMap(r => Object.keys(r)))].filter(k => !k.startsWith('_')).sort();
  kartu.append(h('details', { style: 'margin-top:14px' },
    h('summary', { style: 'cursor:pointer;font-weight:600' }, 'Semua kolom yang dikirim Dapodik (' + semua.length + ' kolom)'),
    tabelSederhana(['Kolom', 'Terisi'], semua.map(k => [k, hitung(k) + ' dari ' + n]))));

  const sel = h('select', {}, h('option', { value: '' }, 'Pilih siswa untuk melihat semua datanya…'),
    ...B.rows.map((r, i) => h('option', { value: String(i) }, bersihkan(r.nama) + ' (' + (r._kelas || '-') + ')')));
  const detail = h('div', { style: 'margin-top:8px' });
  sel.addEventListener('change', () => {
    detail.replaceChildren();
    if (sel.value === '') return;
    const r = B.rows[+sel.value];
    detail.append(tabelSederhana(['Kolom', 'Isi'], Object.keys(r).filter(k => !k.startsWith('_')).sort().map(k => [k, nilaiKosong(r[k]) ? '(kosong)' : teksNilai(r[k])])));
  });
  kartu.append(h('div', { style: 'margin-top:14px' }, sel, detail),
    h('div', { style: 'margin-top:12px' }, h('button', { onclick: () => unduhBiodataDapodik(B) }, ikon('download'), 'Unduh biodata lengkap')));
  return kartu;
}

async function muatKonteks(){
  S.rombelList = await store.daftarRombel();
  const rel = mapelAktif() ? rombelRelevanUntukMapel(mapelAktif()) : S.rombelList;
  if (!rel.some(r => r.id === S.rombelKey)){
    S.rombelKey = rel.length ? rel[0].id : (S.rombelList.length ? S.rombelList[0].id : null);
  }
  S.tp = S.mapelId ? await store.daftarTP(S.mapelId) : [];
  await muatNilaiAktif();
}

async function muatNilaiAktif(){
  if (!S.mapelId || !S.rombelKey){ S.nilaiAktif = null; return; }
  S.nilaiAktif = await store.ambilNilaiMapelRombel(S.mapelId, S.rombelKey);
}

function pilihFileTunggal(onFile){
  bukaFilePicker({ accept: '.xlsx,.xls', multiple: false, onSelect: (files) => onFile(files[0]) });
}

function pilihBanyakFile(onFiles){
  bukaFilePicker({ accept: '.xlsx', multiple: true, onSelect: (files) => onFiles(files) });
}


/* ---------------- LOGO SEKOLAH & TEMA ---------------- */
const LOGO_CANDIDATES = [
  'logo.png', 'logo.jpg', 'logo.jpeg', 'logo.webp', 'logo.svg',
  'logo-sekolah.png', 'logo_sekolah.png', 'img/logo.png', 'assets/logo.png'
];

function buatElemenLogo(className){
  const wrap = h('div', { class: className });
  let idx = 0;
  const img = document.createElement('img');
  img.alt = 'Logo UPT SMPN Satap 5 Rumbia';
  const fallback = h('span', { class: 'school-logo-fallback' }, '5R');

  const cobaBerikutnya = () => {
    if (idx < LOGO_CANDIDATES.length){
      img.src = LOGO_CANDIDATES[idx++];
    } else {
      img.remove();
      wrap.append(fallback);
    }
  };
  img.onerror = cobaBerikutnya;
  wrap.append(img);
  cobaBerikutnya();
  return wrap;
}

function ikon(nama){
  const el = document.createElement('i');
  el.setAttribute('data-lucide', nama);
  return el;
}

function refreshIcons(){
  if (window.lucide && window.lucide.createIcons){
    window.lucide.createIcons();
  }
}

function terapkanTema(tema){
  if (tema === 'dark') document.documentElement.setAttribute('data-theme', 'dark');
  else document.documentElement.removeAttribute('data-theme');
  LS.set('erapor_theme', tema);
}
terapkanTema(LS.get('erapor_theme', 'light'));

/* ---------------- TAMPILAN MODERN (SIDEBAR KIRI COLLAPSIBLE) ---------------- */
function tampilLogin(pesan){
  const root = $('#root');
  root.replaceChildren();
  const uname = h('input', { type: 'text', id: 'em', autocomplete: 'username', placeholder: 'contoh: guru atau operator', required: true });
  const sandi = h('input', { type: 'password', id: 'pw', autocomplete: 'current-password', placeholder: 'Masukkan kata sandi', required: true });
  const err = h('p', { class: 'msg err', hidden: !pesan }, pesan || '');

  const form = h('form', { class: 'login-card', onsubmit: async (e) => {
    e.preventDefault();
    const btn = form.querySelector('button[type=submit]');
    btn.disabled = true; btn.textContent = 'Memeriksa akun…';
    try { await store.login(uname.value.trim(), sandi.value); await mulai(); }
    catch (x){ err.hidden = false; err.textContent = x.message; btn.disabled = false; btn.textContent = 'Masuk ke Aplikasi'; }
  } },
    h('div', { class: 'login-head' },
      buatElemenLogo('login-logo'),
      h('h2', {}, 'LONTARA 5 Rumbia'),
      h('p', {}, 'Layanan Online Data Siswa dan Rapor'),
      h('p', {}, 'UPT SMPN Satap 5 Rumbia')
    ),
    err,
    h('label', { class: 'f', for: 'em' }, 'Username'), uname,
    h('div', { style: 'height:14px' }),
    h('label', { class: 'f', for: 'pw' }, 'Kata Sandi'), sandi,
    h('div', { style: 'height:20px' }),
    h('button', { class: 'primary', type: 'submit', style: 'width:100%;padding:11px' }, 'Masuk ke Aplikasi'),
    h('p', { class: 'hint', style: 'text-align:center;margin-top:16px' }, DEMO
      ? 'MODE UJI LOKAL. Akun awal: username ' + AKUN_AWAL_LOKAL.username + ', kata sandi ' + AKUN_AWAL_LOKAL.sandi + '. Akun guru dibuat dari menu Data Master setelah masuk sebagai operator.'
      : 'Seluruh guru dapat login bersamaan menggunakan akun Guru Bersama dari perangkat masing-masing.')
  );
  root.append(h('div', { class: 'login-shell' }, form));
  refreshIcons();
}

function renderKeepFocus(id){
  const el = id ? document.getElementById(id) : null;
  const pos = el && typeof el.selectionStart === 'number' ? el.selectionStart : null;
  render();
  if (id){
    const next = document.getElementById(id);
    if (next){
      next.focus();
      if (pos != null && typeof next.setSelectionRange === 'function'){
        try { next.setSelectionRange(pos, pos); } catch (e) {}
      }
    }
  }
}

function render(){
  const root = $('#root');
  root.replaceChildren();

  const operator = S.profil.role === 'operator';
  const isCollapsed = !!LS.get('erapor_sb_collapsed', false);
  const currentTheme = LS.get('erapor_theme', 'light');

  const shell = h('div', { class: 'shell' + (isCollapsed ? ' collapsed' : ''), id: 'appShell' });

  const metaHalaman = {
    beranda: ['Beranda & Ringkasan Akademik', 'Gambaran umum rombel, peserta didik, mata pelajaran, dan progres e-Rapor'],
    progres: ['Progres Inputan TP & Nilai', 'Pantau progres pengisian TP dan nilai siswa per mata pelajaran dan kelas'],
    tinjau: ['Lihat TP & Nilai (Mode Pantau)', 'Tinjau daftar TP dan nilai siswa, hapus TP bertanda, serta ekspor ke e-Rapor'],
    tp: ['1. Input Tujuan Pembelajaran (TP)', 'Kelola rumusan tujuan pembelajaran per kelas dan semester (maks. 100 karakter)'],
    nilai: ['2. Input Nilai Rapor Siswa', 'Pengisian nilai akhir, ketercapaian TP, analisis KKTP, dan preview deskripsi'],
    rombel: ['Data Rombel & Pembelajaran', 'Daftar rombongan belajar, anggota kelas, rasio L/P, dan pembagian tugas guru'],
    siswa: ['Data Induk Siswa', 'Direktori lengkap peserta didik, status sinkronisasi rombel, dan rekap nilai per siswa'],
    bukuinduk: ['Buku Induk Siswa', 'Data permanen siswa dari Dapodik, dilengkapi sekolah, beserta riwayat kelas dan nilai'],
    leger: ['Leger Nilai & Preview Rapor', 'Rekap nilai lintas mata pelajaran per rombel, peringkat, ekspor Excel, dan cetak rapor'],
    atur: ['Data Master, Referensi & Cadangan', 'Pengaturan template e-Rapor, pembagian tugas guru, akun, dan cadangan data']
  };
  const [judulHalaman, subHalaman] = metaHalaman[S.tab] || metaHalaman.beranda;

  const bukaTab = async (tabBaru, perluSemua) => {
    S.tab = tabBaru;
    if (perluSemua && !S.semuaLoaded){
      await aman(muatSemuaTPAdmin);
    }
    render();
  };

  /* --- SIDEBAR KIRI --- */
  const btnCollapse = h('button', {
    class: 'btn-collapse',
    type: 'button',
    title: isCollapsed ? 'Perluas Menu Sidebar' : 'Perkecil Menu Sidebar',
    onclick: () => {
      const next = !shell.classList.contains('collapsed');
      shell.classList.toggle('collapsed', next);
      LS.set('erapor_sb_collapsed', next);
      btnCollapse.title = next ? 'Perluas Menu Sidebar' : 'Perkecil Menu Sidebar';
      btnCollapse.replaceChildren(ikon(next ? 'panel-left-open' : 'panel-left-close'));
      refreshIcons();
    }
  }, ikon(isCollapsed ? 'panel-left-open' : 'panel-left-close'));

  const jmlSiswaBadge = (() => {
    const dir = S.siswaRef && S.siswaRef.length ? S.siswaRef.length : S.rombelList.reduce((a, r) => a + (r.siswa_list || []).length, 0);
    return dir ? String(dir) : '';
  })();

  const navBtn = (id, iconName, label, badgeText, onclick) => h('button', {
    type: 'button',
    class: 'nav-btn' + (S.tab === id ? ' active' : ''),
    title: label,
    onclick
  }, ikon(iconName), h('span', { class: 'nav-text' }, label), badgeText ? h('span', { class: 'nav-badge' }, badgeText) : null);

  const navMenu = operator
    ? h('nav', { class: 'sb-nav' },
        h('div', { class: 'nav-group-label' }, 'Ringkasan & Pantau'),
        navBtn('beranda', 'layout-dashboard', 'Beranda Sekolah', '', () => bukaTab('beranda', true)),
        navBtn('progres', 'bar-chart-3', 'Progres Inputan', '', async () => { S.tab = 'progres'; await aman(muatSemuaTPAdmin); render(); }),
        navBtn('tinjau', 'eye', 'Lihat TP & Nilai', '', async () => { S.tab = 'tinjau'; await aman(muatSemuaTPAdmin); render(); }),
        h('div', { class: 'nav-group-label' }, 'Data Akademik'),
        navBtn('rombel', 'school', 'Data Rombel', S.rombelList.length ? String(S.rombelList.length) : '', () => bukaTab('rombel', true)),
        navBtn('siswa', 'users', 'Data Siswa', jmlSiswaBadge, () => bukaTab('siswa', true)),
        navBtn('bukuinduk', 'book-user', 'Buku Induk', '', () => { BI.buka = null; bukaTab('bukuinduk', false); }),
        navBtn('leger', 'table-2', 'Leger & Rapor', '', () => bukaTab('leger', true)),
        h('div', { class: 'nav-group-label' }, 'Administrasi'),
        navBtn('atur', 'database', 'Master & Cadangan', '', () => bukaTab('atur', false))
      )
    : h('nav', { class: 'sb-nav' },
        h('div', { class: 'nav-group-label' }, 'Ringkasan'),
        navBtn('beranda', 'layout-dashboard', 'Beranda', '', () => bukaTab('beranda', true)),
        h('div', { class: 'nav-group-label' }, 'Menu Penilaian'),
        navBtn('tp', 'list-checks', '1. Tujuan Pembelajaran', '', () => bukaTab('tp', false)),
        navBtn('nilai', 'graduation-cap', '2. Input Nilai Rapor', '', () => bukaTab('nilai', false)),
        h('div', { class: 'nav-group-label' }, 'Direktori & Rekap'),
        navBtn('rombel', 'school', 'Data Rombel & Mapel', S.rombelList.length ? String(S.rombelList.length) : '', () => bukaTab('rombel', true)),
        navBtn('siswa', 'users', 'Data Siswa', jmlSiswaBadge, () => bukaTab('siswa', true)),
        navBtn('leger', 'table-2', 'Leger & Preview Rapor', '', () => bukaTab('leger', true))
      );

  const inisialUser = (S.profil.nama || 'G').trim().slice(0, 2).toUpperCase();
  const sbFoot = h('div', { class: 'sb-foot' },
    h('div', { class: 'sb-user-card' },
      h('div', { class: 'avatar-circle' }, inisialUser),
      h('div', { class: 'sb-user-meta' },
        h('div', { class: 'sb-user-name' }, S.profil.nama),
        h('div', { class: 'sb-user-role' }, operator ? 'Operator / Admin' : 'Guru Mapel')
      )
    ),
    h('button', {
      type: 'button',
      class: 'nav-btn',
      style: 'color:#fda4af',
      title: 'Keluar dari Aplikasi',
      onclick: async () => { await store.keluar(); location.reload(); }
    }, ikon('log-out'), h('span', { class: 'nav-text' }, 'Keluar Akun'))
  );

  const sidebar = h('aside', { class: 'sidebar' },
    h('div', { class: 'sb-head' },
      h('div', { class: 'sb-brand' },
        buatElemenLogo('school-logo-box'),
        h('div', { class: 'sb-title-wrap' },
          h('div', { class: 'sb-title' }, 'LONTARA 5 Rumbia'),
          h('div', { class: 'sb-sub' }, 'UPT SMPN Satap 5 Rumbia')
        )
      ),
      btnCollapse
    ),
    navMenu,
    sbFoot
  );

  const backdrop = h('div', {
    class: 'sidebar-backdrop',
    onclick: () => shell.classList.remove('mobile-open')
  });

  /* --- TOPBAR --- */
  const topbar = h('header', { class: 'topbar' },
    h('div', { class: 'topbar-left' },
      h('button', {
        type: 'button',
        class: 'mobile-menu-btn',
        title: 'Buka Menu',
        onclick: () => shell.classList.toggle('mobile-open')
      }, ikon('menu')),
      h('div', {},
        h('h1', { class: 'page-heading' }, judulHalaman),
        h('div', { class: 'page-sub' }, subHalaman)
      )
    ),
    h('div', { class: 'topbar-right' },
      h('span', { class: 'conn-pill' + (DEMO ? ' demo' : ''), title: DEMO ? 'Menyimpan di LocalStorage browser' : 'Terhubung ke database Supabase' },
        h('span', { class: 'conn-dot' }),
        DEMO ? 'Mode Lokal' : 'Online • Supabase'
      ),
      h('button', {
        type: 'button',
        class: 'sm',
        title: 'Segarkan data terbaru dari server',
        onclick: async () => {
          await aman(async () => {
            S.mapel = await store.daftarMapel();
            S.pembelajaran = await store.daftarPembelajaran().catch(() => []);
            S.siswaRef = await store.daftarSiswaRef().catch(() => []);
            await muatKonteks();
            if (operator || S.semuaLoaded || ['beranda', 'rombel', 'siswa', 'leger'].includes(S.tab)) {
              await muatSemuaTPAdmin();
            }
          });
          render();
          toast('Data terbaru berhasil dimuat.');
        }
      }, ikon('refresh-cw'), 'Segarkan'),
      h('button', {
        type: 'button',
        class: 'sm ghost',
        title: currentTheme === 'dark' ? 'Beralih ke Mode Terang' : 'Beralih ke Mode Gelap',
        onclick: () => {
          terapkanTema(currentTheme === 'dark' ? 'light' : 'dark');
          render();
        }
      }, ikon(currentTheme === 'dark' ? 'sun' : 'moon'))
    )
  );

  /* --- BANNER MODE LOKAL --- */
  const banner = DEMO ? h('div', { class: 'banner' },
    h('div', { class: 'banner-inner' },
      h('span', {}, 'MODE LOKAL: Data tersimpan di browser perangkat ini. Gunakan Cadangkan (.json) sebelum pindah mode online.'),
      h('button', { class: 'sm', onclick: unduhBackup }, ikon('download'), 'Cadangkan (.json)')
    )
  ) : null;

  /* --- WORKSPACE --- */
  const workspace = h('div', { class: 'workspace' });

  if (S.tab === 'beranda'){
    renderBeranda(workspace);
  } else if (S.tab === 'rombel'){
    renderRombel(workspace);
  } else if (S.tab === 'siswa'){
    renderSiswa(workspace);
  } else if (S.tab === 'leger'){
    renderLeger(workspace);
  } else if (operator){
    if (S.tab === 'atur') renderAtur(workspace);
    else if (S.tab === 'bukuinduk') renderBukuInduk(workspace);
    else if (S.tab === 'tinjau') renderAdminLihatTPNilai(workspace);
    else renderAdminProgres(workspace);
  } else if (!S.mapel.length){
    workspace.append(h('div', { class: 'card empty' },
      h('p', {}, 'Belum ada data mata pelajaran. Silakan hubungi operator sekolah.')
    ));
  } else {
    const pilihMapel = h('select', { id: 'mapel', onchange: async (e) => {
      S.mapelId = e.target.value; S.fTingkat = 0; S.fSem = 0;
      await aman(muatKonteks); render();
    } }, S.mapel.map(x => h('option', { value: x.id, selected: x.id === S.mapelId },
      x.nama + (x.singkat ? ' (' + x.singkat + ')' : '') + (String(x.kode_erapor || '').startsWith('TEMP_') ? ' [Belum ada Template TP]' : '')
    )));

    const mAktif = mapelAktif();
    const belumAdaTemplateTP = mAktif && String(mAktif.kode_erapor || '').startsWith('TEMP_');

    workspace.append(h('div', { class: 'card' },
      h('div', { class: 'row' },
        h('div', { class: 'grow' },
          h('label', { class: 'f', for: 'mapel' }, 'Mata Pelajaran Aktif'),
          pilihMapel
        )
      ),
      belumAdaTemplateTP ? h('p', { class: 'msg info', style: 'margin:12px 0 0' },
        'Template TP e-Rapor untuk mapel ini belum diunggah. Guru tetap dapat menginput TP sekarang; operator dapat mengunggah Template TP-nya sebelum ekspor.') : null
    ));

    if (S.tab === 'nilai') renderNilai(workspace);
    else renderTP(workspace);
  }

  const footer = h('footer', {},
    h('span', {}, 'UPT SMP Negeri Satap 5 Rumbia • Kabupaten Jeneponto'),
    h('span', {}, 'LONTARA 5 Rumbia • Terintegrasi Dapodik & e-Rapor Kemendikbud')
  );

  const mainArea = h('main', { class: 'main-area' }, topbar, banner, workspace, footer);
  shell.append(sidebar, backdrop, mainArea);
  root.append(shell);
  refreshIcons();
}

/* ---------------- MODAL UMUM & DESKRIPSI RAPOR ---------------- */
function bukaModal(judul, bodyNodes, footNodes, wide){
  const overlay = h('div', { class: 'modal-overlay' });
  const close = () => {
    document.removeEventListener('keydown', onKey);
    overlay.remove();
  };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  overlay.addEventListener('click', (e) => { if (e.target === overlay) close(); });

  const box = h('div', { class: 'modal-box' + (wide ? ' wide' : '') },
    h('div', { class: 'modal-head' },
      h('h2', {}, judul),
      h('button', { type: 'button', class: 'sm ghost', title: 'Tutup', onclick: close }, ikon('x'))
    ),
    h('div', { class: 'modal-body' }, ...(Array.isArray(bodyNodes) ? bodyNodes : [bodyNodes])),
    footNodes ? h('div', { class: 'modal-foot' }, ...(Array.isArray(footNodes) ? footNodes : [footNodes])) : null
  );
  overlay.append(box);
  document.body.append(overlay);
  refreshIcons();
  return { overlay, close, box };
}

function buatDeskripsiRapor(rec, tpMeta){
  if (!rec || !tpMeta || !tpMeta.length) return { optimal: '', perlu: '', ringkas: 'Belum ada data capaian TP.' };
  const tList = [], rList = [];
  for (const m of tpMeta){
    const st = rec.tp ? rec.tp[m.col] : '';
    const teks = bersihkan(m.teks).replace(/\.+$/, '');
    if (!teks) continue;
    if (st === 'T') tList.push(teks.charAt(0).toLowerCase() + teks.slice(1));
    else if (st === 'R') rList.push(teks.charAt(0).toLowerCase() + teks.slice(1));
  }
  const gabung = (arr) => arr.length === 1 ? arr[0] : (arr.slice(0, -1).join(', ') + ', dan ' + arr[arr.length - 1]);
  const optimal = tList.length ? ('Menunjukkan penguasaan yang baik dalam ' + gabung(tList) + '.') : '';
  const perlu = rList.length ? ('Perlu pendampingan dan penguatan dalam ' + gabung(rList) + '.') : '';
  const ringkas = [optimal, perlu].filter(Boolean).join(' ') || 'Belum ada TP yang dipilih (T/R).';
  return { optimal, perlu, ringkas };
}

/* ---------------- TAB 1: INPUT TP ---------------- */
function renderTP(app){
  const chip = (label, aktif, fn) => h('button', { class: 'chip', 'aria-pressed': aktif, onclick: fn }, label);
  const filt = h('div', { class: 'row' },
    h('div', { class: 'chips', 'aria-label': 'Filter tingkat' }, [0, 7, 8, 9].map(v => chip(v ? 'Kelas ' + v : 'Semua Kelas', S.fTingkat === v, () => { S.fTingkat = v; render(); }))),
    h('div', { class: 'chips', 'aria-label': 'Filter semester' }, [0, 1, 2].map(v => chip(v ? 'Semester ' + v : 'Semua Semester', S.fSem === v, () => { S.fSem = v; render(); })))
  );

  const q = bersihkan(S.tpCari).toLowerCase();
  const tampil = S.tp.filter(t =>
    (!S.fTingkat || t.tingkat === S.fTingkat) &&
    (!S.fSem || t.semester === S.fSem) &&
    (!q || (t.teks || '').toLowerCase().includes(q))
  );

  const inpCari = h('input', {
    id: 'search-tp',
    type: 'text',
    class: 'progres-search',
    placeholder: 'Cari teks TP…',
    value: S.tpCari,
    oninput: (e) => { S.tpCari = e.target.value; renderKeepFocus('search-tp'); }
  });

  const tbody = h('tbody', {}, tampil.map((t, i) => barisTP(t, i + 1)));
  const tabel = tampil.length
    ? h('div', { class: 'tpwrap' }, h('table', {},
        h('thead', {}, h('tr', {}, h('th', {}, 'No'), h('th', {}, 'Kelas'), h('th', {}, 'Smt'), h('th', {}, 'Tujuan Pembelajaran (maks ' + MAKS_KARAKTER + ' karakter)'), h('th', {}, 'Karakter'), h('th', {}, 'Aksi'))),
        tbody))
    : h('p', { class: 'empty' }, S.tp.length ? 'Tidak ada TP pada filter/pencarian ini.' : 'Belum ada TP untuk mata pelajaran ini. Klik "+ Tambah TP" atau "Tempel Banyak TP" untuk memulai.');

  const jmlKosong = S.tp.filter(t => !bersihkan(t.teks)).length;
  const jmlFlag = S.tp.filter(t => t.ditandai_hapus).length;

  app.append(
    h('div', { class: 'card' },
      h('div', { class: 'row', style: 'justify-content:space-between;margin-bottom:12px' },
        filt,
        h('div', { class: 'row' },
          inpCari,
          h('span', { class: 'stat-pill' }, 'Total: ', h('b', {}, jml(S.tp.length)), ' / 100')
        )
      ),
      (jmlKosong || jmlFlag) ? h('div', { class: 'row', style: 'margin-bottom:10px' },
        jmlKosong ? h('span', { class: 'badge warn' }, jmlKosong + ' TP masih kosong') : null,
        jmlFlag ? h('span', { class: 'badge flag' }, jmlFlag + ' TP ditandai hapus ke Admin') : null
      ) : null,
      tabel,
      h('div', { class: 'row', style: 'margin-top:16px;justify-content:space-between' },
        h('div', { class: 'row' },
          h('button', { class: 'primary', onclick: tambahTP }, ikon('plus'), 'Tambah TP'),
          h('button', { onclick: bukaModalPasteTP }, ikon('clipboard-paste'), 'Tempel Banyak TP'),
          h('button', { onclick: bukaModalSalinTP }, ikon('copy'), 'Salin dari Kelas/Smt Lain'),
          h('span', { id: 'status', class: 'status' }, S.status)
        ),
        S.profil.role === 'operator' ? h('button', { onclick: eksporTP }, ikon('file-spreadsheet'), 'Ekspor TP (.xlsx)') : null
      )
    ),
    h('p', { class: 'hint' }, 'Setiap perubahan tersimpan otomatis. TP yang diisi di sini otomatis muncul sebagai kolom penilaian pada menu "2. Input Nilai Rapor".')
  );
}

function barisTP(t, no){
  const tingkat = h('select', { 'aria-label': 'Kelas', onchange: (e) => { t.tingkat = +e.target.value; t._d = true; simpanTP(t); } },
    [7, 8, 9].map(v => h('option', { value: v, selected: t.tingkat === v }, v)));
  const sem = h('select', { 'aria-label': 'Semester', onchange: (e) => { t.semester = +e.target.value; t._d = true; simpanTP(t); } },
    [1, 2].map(v => h('option', { value: v, selected: t.semester === v }, v)));
  const cnt = h('span', { class: 'cnt' + ((t.teks || '').length >= MAKS_KARAKTER - 10 ? ' near' : '') }, (t.teks || '').length + '/' + MAKS_KARAKTER);
  const inp = h('input', { type: 'text', maxlength: MAKS_KARAKTER, value: t.teks || '', 'aria-label': 'Tujuan pembelajaran', placeholder: 'Tulis rumusan tujuan pembelajaran…', 'data-id': t.id });
  let timer;
  inp.addEventListener('input', () => {
    cnt.textContent = inp.value.length + '/' + MAKS_KARAKTER;
    cnt.classList.toggle('near', inp.value.length >= MAKS_KARAKTER - 10);
    t.teks = inp.value; t._d = true; clearTimeout(timer); timer = setTimeout(() => simpanTP(t), 800);
  });
  inp.addEventListener('blur', () => { clearTimeout(timer); simpanTP(t); });

  const flagBtn = h('button', {
    class: 'sm ' + (t.ditandai_hapus ? '' : 'ghost'),
    style: t.ditandai_hapus ? 'border-color:var(--warn);color:var(--warn);background:var(--warn-soft)' : '',
    type: 'button',
    title: t.ditandai_hapus ? 'Batalkan tanda hapus' : 'Tandai untuk dihapus Admin',
    onclick: async () => {
      await aman(async () => {
        const next = !t.ditandai_hapus;
        const alasan = next ? (prompt('Alasan menandai TP ini untuk dihapus (opsional):', t.alasan_hapus || 'Duplikat / tidak dipakai') ?? null) : '';
        if (next && alasan === null) return;
        const res = await store.tandaiHapusTP(t.id, next, alasan);
        if (res){ t.ditandai_hapus = res.ditandai_hapus; t.alasan_hapus = res.alasan_hapus; }
        render();
        toast(next ? 'TP ditandai untuk ditinjau Admin.' : 'Tanda hapus dibatalkan.');
      });
    }
  }, ikon('flag'));

  const aksiBtn = h('button', {
    class: 'sm ghost danger',
    type: 'button',
    title: 'Hapus Tujuan Pembelajaran ini',
    onclick: () => konfirmasiHapusTP(t)
  }, ikon('trash-2'), 'Hapus');

  return h('tr', { class: t.ditandai_hapus ? 'tp-flagged' : '' },
    h('td', { class: 'n' }, no),
    h('td', {}, tingkat),
    h('td', {}, sem),
    h('td', { class: 'tp' }, inp),
    h('td', {}, cnt),
    h('td', {}, h('div', { class: 'row', style: 'flex-wrap:nowrap;gap:4px' }, flagBtn, aksiBtn))
  );
}

function bukaModalPasteTP(){
  const selKelas = h('select', {}, [7, 8, 9].map(v => h('option', { value: v, selected: (S.fTingkat || 7) === v }, 'Kelas ' + v)));
  const selSem = h('select', {}, [1, 2].map(v => h('option', { value: v, selected: (S.fSem || 1) === v }, 'Semester ' + v)));
  const ta = h('textarea', { placeholder: 'Tempel daftar TP di sini (1 baris = 1 Tujuan Pembelajaran).\nContoh:\nMemahami nilai-nilai Pancasila dalam kehidupan sehari-hari\nMenganalisis norma yang berlaku di masyarakat' });
  const info = h('p', { class: 'hint' }, 'Maksimal ' + MAKS_KARAKTER + ' karakter per TP. Baris yang melebihi batas akan dipotong otomatis atau bisa Anda ringkas dulu.');
  const preview = h('div', { style: 'margin-top:8px;font-size:12.5px;color:var(--muted)' });

  const parseBaris = () => ta.value.split(/\r?\n/).map(x => bersihkan(x.replace(/^\d+[.)]\s*/, ''))).filter(Boolean);
  ta.addEventListener('input', () => {
    const rows = parseBaris();
    const over = rows.filter(r => r.length > MAKS_KARAKTER).length;
    preview.textContent = rows.length + ' baris TP terdeteksi' + (over ? (' • ' + over + ' baris melebihi ' + MAKS_KARAKTER + ' karakter (akan dipotong)') : '');
  });

  const btnSimpan = h('button', { class: 'primary', type: 'button' }, ikon('check'), 'Tambahkan Semua TP');
  const modal = bukaModal('Tempel Banyak TP Sekaligus', [
    h('div', { class: 'grid2', style: 'margin-bottom:12px' },
      h('div', {}, h('label', { class: 'f' }, 'Target Kelas'), selKelas),
      h('div', {}, h('label', { class: 'f' }, 'Target Semester'), selSem)
    ),
    h('label', { class: 'f' }, 'Daftar Tujuan Pembelajaran'),
    ta,
    preview,
    info
  ], [
    h('button', { type: 'button', onclick: () => modal.close() }, 'Batal'),
    btnSimpan
  ]);

  btnSimpan.onclick = async () => {
    const rows = parseBaris();
    if (!rows.length){ toast('Tempel minimal 1 baris TP terlebih dahulu.', true); return; }
    if (S.tp.length + rows.length > 100){
      toast('Total TP melebihi batas 100 TP per mapel (sisa slot: ' + (100 - S.tp.length) + ').', true);
      return;
    }
    btnSimpan.disabled = true; btnSimpan.textContent = 'Menyimpan…';
    await aman(async () => {
      const tk = +selKelas.value, sm = +selSem.value;
      for (const teksRaw of rows){
        const teks = teksRaw.slice(0, MAKS_KARAKTER);
        const t = await store.tambahTP(S.mapelId, tk, sm);
        t.teks = teks;
        await store.ubahTP(t);
        S.tp.push(t);
      }
      S.fTingkat = tk; S.fSem = sm;
      modal.close();
      render();
      toast(rows.length + ' TP berhasil ditambahkan.');
    }, 'Gagal menambah TP:');
    btnSimpan.disabled = false;
  };
}

function bukaModalSalinTP(){
  const selAsalKelas = h('select', {}, [7, 8, 9].map(v => h('option', { value: v }, 'Kelas ' + v)));
  const selAsalSem = h('select', {}, [1, 2].map(v => h('option', { value: v }, 'Semester ' + v)));
  const selTargetKelas = h('select', {}, [7, 8, 9].map(v => h('option', { value: v, selected: (S.fTingkat || 8) === v }, 'Kelas ' + v)));
  const selTargetSem = h('select', {}, [1, 2].map(v => h('option', { value: v, selected: (S.fSem || 1) === v }, 'Semester ' + v)));

  const btnSalin = h('button', { class: 'primary', type: 'button' }, ikon('copy'), 'Salin TP');
  const modal = bukaModal('Salin TP Antar Kelas / Semester', [
    h('p', { class: 'hint', style: 'margin-top:0;margin-bottom:12px' }, 'Memudahkan guru menduplikasi rumusan TP dari satu tingkat/semester ke tingkat/semester lain pada mata pelajaran yang sama.'),
    h('div', { class: 'grid2' },
      h('div', {}, h('label', { class: 'f' }, 'Dari Kelas'), selAsalKelas),
      h('div', {}, h('label', { class: 'f' }, 'Dari Semester'), selAsalSem),
      h('div', {}, h('label', { class: 'f' }, 'Ke Kelas'), selTargetKelas),
      h('div', {}, h('label', { class: 'f' }, 'Ke Semester'), selTargetSem)
    )
  ], [
    h('button', { type: 'button', onclick: () => modal.close() }, 'Batal'),
    btnSalin
  ]);

  btnSalin.onclick = async () => {
    const ak = +selAsalKelas.value, asm = +selAsalSem.value;
    const tk = +selTargetKelas.value, tsm = +selTargetSem.value;
    if (ak === tk && asm === tsm){ toast('Kelas & semester tujuan harus berbeda dari asal.', true); return; }
    const sumber = S.tp.filter(t => t.tingkat === ak && t.semester === asm && bersihkan(t.teks));
    if (!sumber.length){ toast('Tidak ada TP berisi pada Kelas ' + ak + ' Semester ' + asm + '.', true); return; }
    if (S.tp.length + sumber.length > 100){ toast('Batas maksimal 100 TP per mapel tidak mencukupi.', true); return; }
    btnSalin.disabled = true; btnSalin.textContent = 'Menyalin…';
    await aman(async () => {
      for (const s of sumber){
        const baru = await store.tambahTP(S.mapelId, tk, tsm);
        baru.teks = bersihkan(s.teks).slice(0, MAKS_KARAKTER);
        await store.ubahTP(baru);
        S.tp.push(baru);
      }
      S.fTingkat = tk; S.fSem = tsm;
      modal.close();
      render();
      toast(sumber.length + ' TP disalin ke Kelas ' + tk + ' Semester ' + tsm + '.');
    });
  };
}

function konfirmasiHapusTP(t){
  const teksPreview = bersihkan(t.teks) || '(TP masih kosong)';
  const overlay = h('div', {
    style: 'position:fixed;inset:0;background:rgba(15,23,42,0.55);z-index:80;display:flex;align-items:center;justify-content:center;padding:16px;backdrop-filter:blur(2px)'
  });

  const btnBatal = h('button', {
    type: 'button',
    onclick: () => overlay.remove()
  }, 'Batal');

  const btnYa = h('button', {
    type: 'button',
    class: 'primary',
    style: 'background:var(--warn);border-color:var(--warn)',
    onclick: async () => {
      btnYa.disabled = true;
      btnBatal.disabled = true;
      btnYa.textContent = 'Menghapus…';
      await aman(async () => {
        await store.hapusTP(t.id);
        S.tp = S.tp.filter(x => x.id !== t.id);
        overlay.remove();
        render();
        toast('Tujuan Pembelajaran berhasil dihapus.');
      }, 'Gagal menghapus TP:');
      if (document.body.contains(overlay)){
        btnYa.disabled = false;
        btnBatal.disabled = false;
        btnYa.textContent = 'Ya, Hapus';
      }
    }
  }, 'Ya, Hapus');

  const modal = h('div', {
    class: 'card',
    style: 'max-width:430px;width:100%;margin:0;box-shadow:var(--shadow-lg)'
  },
    h('h2', { style: 'color:var(--warn);margin-bottom:8px' }, 'Konfirmasi Hapus TP'),
    h('p', { style: 'margin:0 0 10px' }, 'Apakah Anda yakin ingin menghapus Tujuan Pembelajaran berikut secara permanen?'),
    h('div', {
      style: 'padding:10px 12px;border-radius:9px;background:var(--bg-subtle);border:1px solid var(--line);font-size:13px;margin-bottom:16px'
    },
      h('div', { style: 'font-size:11.5px;color:var(--muted);margin-bottom:3px' }, 'Kelas ' + t.tingkat + ' • Semester ' + t.semester),
      h('div', { style: 'font-weight:500' }, teksPreview)
    ),
    h('div', { class: 'row', style: 'justify-content:flex-end' }, btnBatal, btnYa)
  );

  overlay.addEventListener('click', (e) => { if (e.target === overlay) overlay.remove(); });
  overlay.append(modal);
  document.body.append(overlay);
  btnBatal.focus();
}

async function simpanTP(t){
  if (!t._d) return; t._d = false; setStatus('Menyimpan…');
  try { t.teks = bersihkan(t.teks); await store.ubahTP(t); setStatus('Tersimpan permanen', false, true); }
  catch (e){ t._d = true; console.error(e); setStatus('Gagal menyimpan: ' + (e.message || e), true); toast('Gagal menyimpan: ' + (e.message || e), true); }
}
async function tambahTP(){
  await aman(async () => {
    if (S.tp.length >= 100) throw new Error('Template e-Rapor hanya memuat 100 TP per mapel.');
    const t = await store.tambahTP(S.mapelId, S.fTingkat || 7, S.fSem || 1);
    S.tp.push(t); render();
    const el = document.querySelector('input[data-id="' + t.id + '"]'); if (el) el.focus();
  });
}
async function eksporTP(){
  await aman(async () => {
    const m = mapelAktif();
    const rows = S.tp.map(t => ({ tingkat: t.tingkat, semester: t.semester, teks: bersihkan(t.teks) }));
    if (!rows.length) throw new Error('Belum ada TP untuk diekspor.');
    const kosong = rows.findIndex(r => !r.teks);
    if (kosong >= 0) throw new Error('Ada TP yang masih kosong. Isi atau hapus dulu.');
    const panjang = rows.find(r => r.teks.length > MAKS_KARAKTER);
    if (panjang) throw new Error('Ada TP lebih dari ' + MAKS_KARAKTER + ' karakter.');
    rows.sort((a, b) => a.tingkat - b.tingkat || a.semester - b.semester);
    const buf = await store.ambilTemplate(m);
    const blob = await isiTemplateTP(buf, rows);
    const nama = 'TP ' + m.nama.replace(/[^\p{L}\p{N} ._-]/gu, '').trim() + '.xlsx';
    const a = h('a', { href: URL.createObjectURL(blob), download: nama });
    document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    toast(rows.length + ' TP berhasil diekspor.');
  }, 'Ekspor gagal:');
}

/* ---------------- TAB 2: INPUT NILAI RAPOR ---------------- */
let nilaiSaveTimer;
const dirtySiswaKeys = new Set();

function jadwalSimpanNilai(pesertaId){
  if (pesertaId) dirtySiswaKeys.add(pesertaId);
  setStatus('Menyimpan nilai…');
  clearTimeout(nilaiSaveTimer);
  nilaiSaveTimer = setTimeout(async () => {
    try {
      const partial = {};
      for (const k of dirtySiswaKeys){
        if (S.nilaiAktif.nilai_map[k]) partial[k] = S.nilaiAktif.nilai_map[k];
      }
      dirtySiswaKeys.clear();
      await store.simpanNilaiMapelRombel(S.mapelId, S.rombelKey, Object.keys(partial).length ? partial : S.nilaiAktif.nilai_map);
      setStatus('Tersimpan permanen', false, true);
    } catch (e){
      console.error(e);
      setStatus('Gagal menyimpan: ' + (e.message || e), true);
      toast('Gagal menyimpan nilai: ' + (e.message || e), true);
    }
  }, 650);
}

function renderNilai(app){
  const operator = S.profil.role === 'operator';
  if (!S.rombelList.length){
    app.append(h('div', { class: 'card empty' },
      h('p', {}, 'Data Master Kelas & Siswa (KELAS 7, KELAS 8, KELAS 9 A, KELAS 9 B) belum diunggah.'),
      h('p', { class: 'hint', style: 'margin-bottom:14px' }, 'Operator cukup mengunggah 4 file Format Nilai dari e-Rapor satu kali saja — otomatis dipakai bersama oleh seluruh mata pelajaran.'),
      operator ? h('button', { class: 'primary', onclick: () => pilihBanyakFile(unggahBanyakMasterKelas) }, ikon('upload'), 'Unggah 4 File Kelas (7, 8, 9 A, 9 B)') : null));
    return;
  }

  const mapel = mapelAktif();
  const daftarKelasTampil = rombelRelevanUntukMapel(mapel);
  if (!daftarKelasTampil.some(r => r.id === S.rombelKey)){
    S.rombelKey = daftarKelasTampil[0].id;
  }
  const rombel = rombelAktif();
  const tpMeta = resolveTpMeta(mapel, rombel, S.tp, S.nilaiAktif);
  const namaGuru = cariGuruPengampu(mapel.nama, rombel.nama_kelas);

  const chipsKelas = h('div', { class: 'chips' }, daftarKelasTampil.map(r => {
    const g = cariGuruPengampu(mapel.nama, r.nama_kelas);
    return h('button', {
      class: 'chip',
      'aria-pressed': r.id === rombel.id,
      title: g ? ('Guru Mapel: ' + g) : '',
      onclick: async () => { S.rombelKey = r.id; await aman(muatNilaiAktif); render(); }
    }, r.nama_kelas + ' (Smt ' + r.semester + ')');
  }));

  const barKelas = h('div', { class: 'row', style: 'justify-content:space-between;margin-bottom:14px' },
    chipsKelas,
    operator ? h('button', { class: 'sm', onclick: () => pilihBanyakFile(unggahBanyakMasterKelas) }, ikon('folder-plus'), 'Perbarui Kelas (.xlsx)') : null
  );

  if (!tpMeta.length){
    app.append(h('div', { class: 'card' },
      barKelas,
      h('div', { class: 'empty' },
        h('p', {}, 'Belum ada Tujuan Pembelajaran (TP) untuk ' + mapel.nama + ' — Kelas ' + rombel.tingkat + ' Semester ' + rombel.semester + '.'),
        h('p', { class: 'hint', style: 'margin-bottom:14px' }, 'Isi TP untuk Kelas ' + rombel.tingkat + ' Semester ' + rombel.semester + ' di menu "1. Tujuan Pembelajaran" terlebih dahulu agar kolom penilaian muncul.'),
        h('button', { class: 'primary', onclick: () => { S.tab = 'tp'; S.fTingkat = rombel.tingkat; S.fSem = rombel.semester; render(); } }, 'Isi TP Sekarang'))));
    return;
  }

  const nilaiMap = S.nilaiAktif.nilai_map || {};
  for (const s of rombel.siswa_list){
    if (!nilaiMap[s.pesertaId]){
      nilaiMap[s.pesertaId] = (s.nisn && nilaiMap[s.nisn]) ? nilaiMap[s.nisn] : { nilai: '', tp: {} };
    }
  }

  const statsStrip = h('div', { class: 'stats-strip' });
  const updateStats = () => {
    let valid = 0, terisi = 0, tuntas = 0, sum = 0, min = 101, max = -1;
    for (const s of rombel.siswa_list){
      const rec = nilaiMap[s.pesertaId];
      if (cekValidasiSiswa(rec, tpMeta).ok) valid++;
      const val = rec && rec.nilai !== '' && rec.nilai != null ? +rec.nilai : NaN;
      if (!isNaN(val)){
        terisi++;
        sum += val;
        if (val < min) min = val;
        if (val > max) max = val;
        if (val >= S.kktp) tuntas++;
      }
    }
    const avg = terisi ? (sum / terisi).toFixed(1) : '-';
    statsStrip.replaceChildren(
      h('span', { class: 'stat-pill' }, 'Validasi: ', h('b', {}, valid + '/' + rombel.siswa_list.length)),
      h('span', { class: 'stat-pill' }, 'Rata-rata: ', h('b', {}, avg)),
      h('span', { class: 'stat-pill' }, 'Tertinggi: ', h('b', {}, terisi ? max : '-')),
      h('span', { class: 'stat-pill' }, 'Terendah: ', h('b', {}, terisi ? min : '-')),
      h('span', { class: 'stat-pill' }, 'Tuntas ≥ ' + S.kktp + ': ', h('b', {}, tuntas + '/' + (terisi || 0)))
    );
  };
  updateStats();

  const q = bersihkan(S.nilaiCari).toLowerCase();
  const siswaTampil = rombel.siswa_list.filter(s => {
    if (q && !s.nama.toLowerCase().includes(q) && !(s.nisn || '').toLowerCase().includes(q)) return false;
    const v = cekValidasiSiswa(nilaiMap[s.pesertaId], tpMeta);
    if (S.nilaiFilter === 'KOSONG' && !v.kosong) return false;
    if (S.nilaiFilter === 'BELUM_VALID' && (v.ok || v.kosong)) return false;
    if (S.nilaiFilter === 'VALID' && !v.ok) return false;
    return true;
  });

  const inpCari = h('input', {
    id: 'search-nilai',
    type: 'text',
    class: 'progres-search',
    placeholder: 'Cari nama atau NISN…',
    value: S.nilaiCari,
    oninput: (e) => { S.nilaiCari = e.target.value; renderKeepFocus('search-nilai'); }
  });

  const inpKktp = h('input', {
    type: 'number', min: 1, max: 100,
    value: S.kktp,
    style: 'width:68px;padding:5px 8px;text-align:center;font-weight:700',
    title: 'Batas Kriteria Ketercapaian Tujuan Pembelajaran (KKTP)',
    onchange: (e) => {
      const v = Math.max(1, Math.min(100, +e.target.value || 75));
      S.kktp = v; LS.set('erapor_kktp', v); render();
    }
  });

  const filterChips = h('div', { class: 'chips' }, [
    ['ALL', 'Semua (' + rombel.siswa_list.length + ')'],
    ['KOSONG', 'Belum Diisi'],
    ['BELUM_VALID', 'Belum Valid'],
    ['VALID', 'Valid']
  ].map(([val, lbl]) => h('button', {
    type: 'button',
    class: 'chip',
    style: 'padding:5px 11px;font-size:12px',
    'aria-pressed': S.nilaiFilter === val,
    onclick: () => { S.nilaiFilter = val; render(); }
  }, lbl)));

  const kepala = h('tr', {},
    h('th', { class: 'sticky-col-1' }, 'No'),
    h('th', { class: 'sticky-col-name' }, 'Nama Siswa'),
    h('th', {}, 'NISN'),
    h('th', { style: 'text-align:center' }, 'Nilai (1-100)'),
    tpMeta.map(m => h('th', { style: 'text-align:center', title: m.teks }, m.kode)),
    h('th', {}, 'Status Validasi'),
    h('th', { style: 'text-align:center' }, 'Rapor')
  );

  const nilaiInputs = [];
  const isi = siswaTampil.map((s, rowIdx) => {
    const rec = nilaiMap[s.pesertaId];
    const badge = h('span', { class: 'badge' });
    const updateBadge = () => {
      const v = cekValidasiSiswa(rec, tpMeta);
      badge.textContent = v.teks;
      badge.className = 'badge ' + (v.ok ? 'ok' : (v.kosong ? 'wait' : 'err'));
    };
    updateBadge();

    const inpNilai = h('input', {
      type: 'number', min: 1, max: 100, step: 1,
      class: 'nilai-inp' + (rec.nilai !== '' && rec.nilai != null && +rec.nilai < S.kktp ? ' below-kktp' : ''),
      value: rec.nilai !== '' && rec.nilai != null ? rec.nilai : '',
      'aria-label': 'Nilai ' + s.nama,
      oninput: (e) => {
        const raw = e.target.value.trim();
        rec.nilai = raw === '' ? '' : +raw;
        inpNilai.classList.toggle('below-kktp', rec.nilai !== '' && !isNaN(rec.nilai) && +rec.nilai < S.kktp);
        updateBadge();
        updateStats();
        jadwalSimpanNilai(s.pesertaId);
      },
      onkeydown: (e) => {
        if (e.key === 'Enter' || e.key === 'ArrowDown'){
          e.preventDefault();
          if (nilaiInputs[rowIdx + 1]) nilaiInputs[rowIdx + 1].focus();
        } else if (e.key === 'ArrowUp'){
          e.preventDefault();
          if (nilaiInputs[rowIdx - 1]) nilaiInputs[rowIdx - 1].focus();
        }
      },
      onpaste: (e) => {
        const txt = (e.clipboardData || window.clipboardData).getData('text');
        const lines = txt.split(/\r?\n/).map(x => x.trim()).filter(Boolean);
        if (lines.length > 1){
          e.preventDefault();
          let terisi = 0;
          lines.forEach((valStr, offset) => {
            const target = siswaTampil[rowIdx + offset];
            const num = Math.round(+valStr.replace(',', '.'));
            if (target && !isNaN(num) && num >= 1 && num <= 100){
              nilaiMap[target.pesertaId].nilai = num;
              dirtySiswaKeys.add(target.pesertaId);
              terisi++;
            }
          });
          if (terisi){
            jadwalSimpanNilai();
            render();
            toast(terisi + ' nilai berhasil ditempel dari Excel.');
          }
        }
      }
    });
    nilaiInputs.push(inpNilai);

    const selTP = tpMeta.map(m => {
      const cur = (rec.tp && rec.tp[m.col]) || '';
      const btn = h('button', {
        type: 'button',
        class: 'tr-btn',
        'data-val': cur,
        title: m.kode + ': ' + m.teks + ' (Klik: Kosong → T → R)',
        onclick: () => {
          if (!rec.tp) rec.tp = {};
          const next = rec.tp[m.col] === '' ? 'T' : (rec.tp[m.col] === 'T' ? 'R' : '');
          rec.tp[m.col] = next;
          btn.setAttribute('data-val', next);
          btn.textContent = next || '—';
          updateBadge();
          updateStats();
          jadwalSimpanNilai(s.pesertaId);
        }
      }, cur || '—');
      return h('td', { style: 'text-align:center' }, btn);
    });

    const btnDesc = h('button', {
      type: 'button',
      class: 'sm ghost',
      title: 'Lihat preview deskripsi rapor siswa ini',
      onclick: () => bukaModalDeskripsiSiswa(s, mapel, rombel, rec, tpMeta)
    }, ikon('file-text'));

    return h('tr', {},
      h('td', { class: 'n sticky-col-1' }, s.no),
      h('td', { class: 'sticky-col-name', style: 'font-weight:600;min-width:190px' }, s.nama),
      h('td', { class: 'status' }, s.nisn),
      h('td', { style: 'text-align:center' }, inpNilai),
      selTP,
      h('td', {}, badge),
      h('td', { style: 'text-align:center' }, btnDesc)
    );
  });

  app.append(
    h('div', { class: 'card' },
      barKelas,
      h('div', { class: 'row', style: 'justify-content:space-between;margin-bottom:10px' },
        h('div', { class: 'row' },
          h('span', { class: 'stat-pill' }, 'Rombel: ', h('b', {}, rombel.nama_kelas), ' (' + rombel.siswa_list.length + ' siswa)'),
          namaGuru ? h('span', { class: 'badge tag' }, 'Guru Pengampu: ' + namaGuru) : null
        ),
        h('div', { class: 'row' },
          h('span', { class: 'status' }, 'KKTP:'),
          inpKktp
        )
      ),
      statsStrip,
      h('div', { class: 'progres-toolbar' },
        h('div', { class: 'row', style: 'gap:8px' }, inpCari, filterChips),
        h('div', { class: 'row', style: 'gap:6px' },
          h('button', { type: 'button', class: 'sm', onclick: () => bukaModalPasteNilai(siswaTampil, nilaiMap) }, ikon('clipboard-paste'), 'Tempel dari Excel'),
          h('button', { type: 'button', class: 'sm', onclick: () => isiTpOtomatisValid(rombel, tpMeta) }, ikon('wand-2'), 'Isi TP Valid Otomatis')
        )
      ),
      isi.length
        ? h('div', { class: 'tpwrap' }, h('table', {}, h('thead', {}, kepala), h('tbody', {}, isi)))
        : h('p', { class: 'empty' }, 'Tidak ada siswa yang cocok dengan filter saat ini.'),
      h('div', { class: 'tp-legend' },
        tpMeta.map(m => h('div', {}, h('b', {}, m.kode + ': '), m.teks))
      ),
      h('div', { class: 'row', style: 'margin-top:16px;justify-content:space-between' },
        h('div', { class: 'row' },
          h('button', { class: 'sm', onclick: () => setSemuaOptimal(rombel, tpMeta) }, ikon('check-check'), 'Isi Cepat: Semua TP Optimal (T)'),
          h('span', { id: 'status', class: 'status' }, S.status)
        ),
        operator ? h('button', { class: 'primary', onclick: () => eksporNilai(rombel, tpMeta) }, ikon('file-spreadsheet'), 'Ekspor Nilai (.xlsx)') : null
      )
    ),
    h('p', { class: 'hint' }, 'Tips: Gunakan Enter / Panah Atas-Bawah untuk pindah baris cepat, atau paste langsung kolom angka dari Excel ke kotak nilai. Aturan e-Rapor: nilai < 100 wajib min. 1 R, nilai = 100 tanpa R.')
  );
}

function isiTpOtomatisValid(rombel, tpMeta){
  if (!tpMeta.length) return;
  const nilaiMap = S.nilaiAktif.nilai_map || {};
  let diubah = 0;
  for (const s of rombel.siswa_list){
    const rec = nilaiMap[s.pesertaId];
    if (!rec || rec.nilai === '' || rec.nilai == null || isNaN(+rec.nilai)) continue;
    const num = +rec.nilai;
    if (num < 1 || num > 100) continue;
    if (!rec.tp) rec.tp = {};
    if (num === 100){
      for (const m of tpMeta){
        if (rec.tp[m.col] !== 'T'){ rec.tp[m.col] = 'T'; diubah++; }
      }
    } else {
      let punyaR = false;
      for (const m of tpMeta){
        if (rec.tp[m.col] === 'R') punyaR = true;
      }
      tpMeta.forEach((m, i) => {
        if (!rec.tp[m.col]){
          if (!punyaR && i === tpMeta.length - 1){
            rec.tp[m.col] = 'R';
            punyaR = true;
          } else {
            rec.tp[m.col] = 'T';
          }
          diubah++;
        }
      });
      if (!punyaR){
        rec.tp[tpMeta[tpMeta.length - 1].col] = 'R';
        diubah++;
      }
    }
    dirtySiswaKeys.add(s.pesertaId);
  }
  if (!diubah){ toast('Tidak ada kolom TP siswa bernilai yang perlu disesuaikan.'); return; }
  jadwalSimpanNilai();
  render();
  toast('TP siswa bernilai berhasil disesuaikan agar memenuhi validasi e-Rapor.');
}

function bukaModalPasteNilai(siswaList, nilaiMap){
  const ta = h('textarea', { placeholder: 'Salin 1 kolom nilai dari Excel (misal 30 baris angka) lalu tempel di sini.\nNilai akan dipetakan urut ke daftar siswa yang tampil saat ini.' });
  const preview = h('div', { style: 'margin-top:10px;max-height:200px;overflow:auto' });
  const parseVals = () => ta.value.split(/\r?\n/).map(x => x.trim()).filter(x => x !== '');

  ta.addEventListener('input', () => {
    const vals = parseVals();
    if (!vals.length){ preview.replaceChildren(); return; }
    const rows = vals.slice(0, siswaList.length).map((v, i) => {
      const num = Math.round(+v.replace(',', '.'));
      const ok = !isNaN(num) && num >= 1 && num <= 100;
      return [String(siswaList[i].no), siswaList[i].nama, v, ok ? String(num) : 'Tidak valid'];
    });
    preview.replaceChildren(tabelSederhana(['No', 'Nama Siswa', 'Teks', 'Nilai Terbaca'], rows));
  });

  const btnTerapkan = h('button', { type: 'button', class: 'primary' }, ikon('check'), 'Terapkan Nilai');
  const modal = bukaModal('Tempel Kolom Nilai dari Excel', [
    h('p', { class: 'hint', style: 'margin-top:0;margin-bottom:10px' }, 'Daftar siswa target saat ini: ' + siswaList.length + ' siswa. Urutan baris harus sama dengan tabel di atas.'),
    ta,
    preview
  ], [
    h('button', { type: 'button', onclick: () => modal.close() }, 'Batal'),
    btnTerapkan
  ]);

  btnTerapkan.onclick = () => {
    const vals = parseVals();
    let count = 0;
    vals.forEach((v, i) => {
      const s = siswaList[i];
      const num = Math.round(+v.replace(',', '.'));
      if (s && !isNaN(num) && num >= 1 && num <= 100){
        if (!nilaiMap[s.pesertaId]) nilaiMap[s.pesertaId] = { nilai: '', tp: {} };
        nilaiMap[s.pesertaId].nilai = num;
        dirtySiswaKeys.add(s.pesertaId);
        count++;
      }
    });
    if (!count){ toast('Tidak ada angka nilai valid (1–100) yang terbaca.', true); return; }
    jadwalSimpanNilai();
    modal.close();
    render();
    toast(count + ' nilai siswa berhasil ditempel & disimpan.');
  };
}

function bukaModalDeskripsiSiswa(siswa, mapel, rombel, rec, tpMeta){
  const desc = buatDeskripsiRapor(rec, tpMeta);
  const v = cekValidasiSiswa(rec, tpMeta);
  const modal = bukaModal('Preview Capaian Kompetensi — ' + siswa.nama, [
    h('div', { class: 'row', style: 'margin-bottom:12px' },
      h('span', { class: 'stat-pill' }, 'Mapel: ', h('b', {}, mapel.nama)),
      h('span', { class: 'stat-pill' }, 'Kelas: ', h('b', {}, rombel.nama_kelas)),
      h('span', { class: 'stat-pill' }, 'Nilai: ', h('b', {}, rec && rec.nilai !== '' ? rec.nilai : '-')),
      h('span', { class: 'badge ' + (v.ok ? 'ok' : (v.kosong ? 'wait' : 'err')) }, v.teks)
    ),
    h('div', { style: 'padding:14px;border-radius:12px;background:var(--bg-subtle);border:1px solid var(--line);line-height:1.65' },
      desc.optimal ? h('p', { style: 'margin:0 0 8px' }, h('b', { style: 'color:var(--ok)' }, 'Capaian Optimal (T): '), desc.optimal) : null,
      desc.perlu ? h('p', { style: 'margin:0' }, h('b', { style: 'color:var(--amber)' }, 'Perlu Peningkatan (R): '), desc.perlu) : null,
      (!desc.optimal && !desc.perlu) ? h('p', { style: 'margin:0;color:var(--muted)' }, desc.ringkas) : null
    )
  ], [
    h('button', { type: 'button', class: 'primary', onclick: () => modal.close() }, 'Tutup')
  ]);
}

function setSemuaOptimal(rombel, tpMeta){
  const nilaiMap = S.nilaiAktif.nilai_map || {};
  for (const s of rombel.siswa_list){
    const rec = nilaiMap[s.pesertaId];
    if (rec && rec.nilai !== '' && rec.nilai != null){
      if (!rec.tp) rec.tp = {};
      for (const m of tpMeta){
        if (!rec.tp[m.col]) rec.tp[m.col] = 'T';
      }
      dirtySiswaKeys.add(s.pesertaId);
    }
  }
  jadwalSimpanNilai();
  render();
}

async function eksporNilai(rombel, tpMeta){
  await aman(async () => {
    const nilaiMap = S.nilaiAktif.nilai_map || {};
    const tidakValid = rombel.siswa_list.filter(s => {
      const rec = nilaiMap[s.pesertaId];
      return rec && rec.nilai !== '' && !cekValidasiSiswa(rec, tpMeta).ok;
    });
    if (tidakValid.length){
      const contoh = tidakValid[0];
      const msg = cekValidasiSiswa(nilaiMap[contoh.pesertaId], tpMeta).teks;
      if (!confirm('Ada ' + tidakValid.length + ' siswa yang statusnya belum Valid (contoh: ' + contoh.nama + ' — ' + msg + ').\n\nTetap ekspor file Excel?')) return;
    }
    const bufMaster = await store.ambilTemplateRombel(rombel.id);
    const mapel = mapelAktif();
    const blob = await eksporExcelNilaiMapel(bufMaster, mapel, rombel, tpMeta, nilaiMap);
    const namaFile = 'f_nilai_' + rombel.nama_kelas.replace(/[^\p{L}\p{N} _-]/gu, '').trim() + '_' + mapel.nama.replace(/[^\p{L}\p{N} _-]/gu, '').trim() + '.xlsx';
    const a = h('a', { href: URL.createObjectURL(blob), download: namaFile });
    document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    toast('File nilai ' + mapel.nama + ' (' + rombel.nama_kelas + ') berhasil diekspor.');
  }, 'Ekspor nilai gagal:');
}

/* ---------------- TAB 3: DATA MASTER & CADANGAN ---------------- */
async function renderAtur(app){
  const daftarKelasEl = S.rombelList.length
    ? h('div', { class: 'tpwrap', style: 'margin-top:12px' }, h('table', {},
        h('thead', {}, h('tr', {}, h('th', {}, 'Kelas'), h('th', {}, 'Tingkat'), h('th', {}, 'Semester'), h('th', {}, 'Jumlah Siswa'), h('th', {}, ''))),
        h('tbody', {}, S.rombelList.map(r => h('tr', {},
          h('td', { style: 'font-weight:600' }, r.nama_kelas),
          h('td', {}, 'Kelas ' + r.tingkat),
          h('td', {}, 'Semester ' + r.semester),
          h('td', {}, r.siswa_list.length + ' siswa'),
          h('td', {}, h('button', { class: 'sm ghost danger', onclick: async () => {
            if (!confirm('Hapus data master ' + r.nama_kelas + '? Semua nilai yang terikat pada kelas ini akan ikut terhapus.')) return;
            await aman(async () => { await store.hapusRombel(r.id); await muatKonteks(); render(); toast('Data kelas dihapus.'); });
          } }, 'Hapus'))
        )))))
    : h('p', { class: 'empty' }, 'Belum ada kerangka kelas e-Rapor yang diunggah (butuh 4 file: KELAS 7, KELAS 8, KELAS 9 A, KELAS 9 B).');

  const tabelPembEl = S.pembelajaran.length
    ? h('div', { class: 'tpwrap', style: 'margin-top:12px;max-height:300px;overflow-y:auto' }, h('table', {},
        h('thead', {}, h('tr', {}, h('th', {}, 'No'), h('th', {}, 'Mata Pelajaran'), h('th', {}, 'Kelas'), h('th', {}, 'Guru Pengampu'))),
        h('tbody', {}, S.pembelajaran.map((p, idx) => h('tr', {},
          h('td', { class: 'n' }, idx + 1),
          h('td', {}, p.mapel_nama || p.mapelNama),
          h('td', {}, p.nama_kelas || p.namaKelas),
          h('td', {}, p.guru_nama || p.guruNama)
        )))))
    : null;

  app.append(
    h('div', { class: 'card', style: 'border-left:4px solid var(--brand)' },
      h('h2', {}, 'Cadangan & Pemindahan Data (Backup / Restore)'),
      h('p', { class: 'hint', style: 'margin-bottom:12px' }, 'Seluruh template mapel, TP, kerangka kelas, dan nilai tersimpan permanen. Unduh file cadangan (.json) kapan saja untuk mengamankan data atau memindahkan semua data ke Supabase online dalam satu klik.'),
      h('div', { class: 'row' },
        h('button', { class: 'primary', onclick: unduhBackup }, ikon('download'), 'Unduh Cadangan Lengkap (.json)'),
        h('button', { onclick: unggahBackup }, ikon('upload'), 'Pulihkan / Impor Cadangan (.json)')
      )
    ),
    h('div', { class: 'grid2' },
      h('div', { class: 'card' },
        h('h2', {}, '1. Master Mata Pelajaran (Template TP)'),
        h('p', { class: 'hint', style: 'margin-bottom:12px' }, 'Unggah file FORMAT IMPORT TP dari e-Rapor (bisa pilih banyak file sekaligus). Terdaftar: ' + S.mapel.length + ' mapel.'),
        h('button', { onclick: () => pilihBanyakFile(unggahBanyakTemplateTP) }, ikon('file-plus'), 'Unggah Template TP (Multi-File)')),
      h('div', { class: 'card' },
        h('h2', {}, '2. Master Kelas & Siswa (4 File Rombel)'),
        h('p', { class: 'hint', style: 'margin-bottom:12px' }, 'Unggah 4 file Format Nilai (KELAS 7, KELAS 8, KELAS 9 A, KELAS 9 B) dari satu mapel saja untuk dipakai bersama semua mapel.'),
        h('button', { onclick: () => pilihBanyakFile(unggahBanyakMasterKelas) }, ikon('folder-plus'), 'Unggah Kelas 7, 8, 9A, 9B'))
    ),
    h('div', { class: 'card' },
      h('h2', {}, '3. Referensi Pembagian Tugas Guru & Siswa Aktif'),
      h('p', { class: 'hint', style: 'margin-bottom:12px' }, 'Impor file Daftar Pembelajaran.xlsx, Daftar Guru Aktif (2).xlsx, atau Daftar Siswa Aktif.xlsx dari e-Rapor.'),
      h('div', { class: 'row' },
        h('button', { onclick: () => pilihFileTunggal(unggahReferensiSekolah) }, ikon('upload'), 'Impor File Referensi (.xlsx)'),
        h('button', { class: 'primary', onclick: bukaModalDapodik }, ikon('refresh-ccw'), 'Tarik dari Dapodik'),
        h('span', { class: 'status' },
          'Tersimpan: ' + S.pembelajaran.length + ' rombel-mapel • ' + S.siswaRef.length + ' siswa referensi')
      ),
      tabelPembEl
    ),
    (DEMO || LS.get('demo_biodata', null)) ? kartuBiodataDapodik() : null,
    h('div', { class: 'card' },
      h('h2', {}, '4. Manajemen Akun Login Sekolah (Khusus Operator)'),
      h('p', { class: 'hint', style: 'margin-bottom:12px' }, 'Buat akun Guru Bersama (dipakai bersama oleh seluruh guru secara simultan) atau akun Operator tambahan langsung dari sini. Halaman login depan tetap tertutup bagi pihak luar.'),
      (() => {
        const inpNama = h('input', { type: 'text', placeholder: 'Nama tampilan (misal: Guru Mapel SMPN 5 Rumbia)', value: 'Guru Mapel SMPN 5 Rumbia' });
        const inpUser = h('input', { type: 'text', placeholder: 'Username tanpa spasi (misal: guru)' });
        const inpSandi = h('input', { type: 'password', placeholder: 'Kata sandi (minimal 6 karakter)' });
        const selRole = h('select', {},
          h('option', { value: 'guru' }, 'Guru Bersama (Isi TP & Nilai)'),
          h('option', { value: 'operator' }, 'Operator / Admin (Akses Penuh)')
        );
        const listBox = h('div', { style: 'margin-top:14px' }, h('span', { class: 'status' }, 'Memuat daftar akun…'));

        const muatDaftarAkun = async () => {
          try {
            const akunList = await store.daftarAkun();
            listBox.replaceChildren(
              h('div', { class: 'tpwrap' }, h('table', {},
                h('thead', {}, h('tr', {}, h('th', {}, 'Username'), h('th', {}, 'Nama Pengguna'), h('th', {}, 'Peran Akses'), h('th', {}, 'Ubah Peran'))),
                h('tbody', {}, akunList.map(a => h('tr', {},
                  h('td', {}, h('b', {}, a.username || '-')),
                  h('td', {}, a.nama + (a.id === S.user.id ? ' (Anda)' : '')),
                  h('td', {}, h('span', { class: 'badge ' + (a.role === 'operator' ? 'role-op' : 'tag') }, a.role === 'operator' ? 'Operator / Admin' : 'Guru Bersama')),
                  h('td', {}, a.id === S.user.id
                    ? h('span', { class: 'status' }, 'Aktif')
                    : h('button', { class: 'sm', onclick: async () => {
                        const baru = a.role === 'operator' ? 'guru' : 'operator';
                        await aman(async () => { await store.ubahRoleAkun(a.id, baru); toast('Peran akun diubah.'); await muatDaftarAkun(); });
                      } }, a.role === 'operator' ? 'Jadikan Guru' : 'Jadikan Operator'))
                )))
              ))
            );
          } catch (e) {
            listBox.replaceChildren(h('p', { class: 'status err' }, e.message || e));
          }
        };
        muatDaftarAkun();

        const btnBuat = h('button', { class: 'primary', type: 'button', onclick: async () => {
          btnBuat.disabled = true; btnBuat.textContent = 'Membuat akun…';
          await aman(async () => {
            await store.buatAkunBaru(inpUser.value, inpSandi.value, inpNama.value, selRole.value);
            inpUser.value = ''; inpSandi.value = '';
            toast('Akun baru berhasil dibuat dan siap digunakan login!');
            await muatDaftarAkun();
          }, 'Gagal membuat akun:');
          btnBuat.disabled = false; btnBuat.textContent = '+ Buat Akun Baru';
        } }, ikon('user-plus'), 'Buat Akun Baru');

        return h('div', {},
          h('div', { class: 'grid2', style: 'margin-bottom:12px' },
            h('div', {}, h('label', { class: 'f' }, 'Username Login'), inpUser),
            h('div', {}, h('label', { class: 'f' }, 'Kata Sandi (Min. 6 Karakter)'), inpSandi),
            h('div', {}, h('label', { class: 'f' }, 'Nama Tampilan'), inpNama),
            h('div', {}, h('label', { class: 'f' }, 'Peran Akun'), selRole)
          ),
          btnBuat,
          listBox
        );
      })()
    ),
    h('div', { class: 'card' },
      h('h2', {}, 'Daftar Kerangka Kelas e-Rapor Terdaftar (' + S.rombelList.length + ' Rombel)'),
      daftarKelasEl)
  );
}


/* ---------------- FITUR ADMIN: PROGRES INPUTAN & LIHAT TP/NILAI ---------------- */
S.adminTpSemua = [];
S.adminNilaiSemua = [];
S.tinjauMapelId = 'ALL';
S.tinjauFilter = 'ALL'; // ALL | FLAGGED

async function muatSemuaTPAdmin(){
  const [tpAll, nilaiAll] = await Promise.all([
    store.semuaTP().catch(() => []),
    store.semuaNilaiMapel().catch(() => [])
  ]);
  S.adminTpSemua = tpAll;
  const nilaiByKey = new Map((nilaiAll || []).map(n => [String(n.mapel_id) + '::' + String(n.rombel_key), n]));
  const hasil = [];
  for (const m of S.mapel){
    for (const r of S.rombelList){
      const key = String(m.id) + '::' + String(r.id);
      hasil.push({
        mapel: m,
        rombel: r,
        data: nilaiByKey.get(key) || { mapel_id: m.id, rombel_key: r.id, nilai_map: {}, tp_meta: null }
      });
    }
  }
  S.adminNilaiSemua = hasil;
  S.semuaLoaded = true;
}

S.progresView = LS.get('erapor_progres_view', 'matriks');
S.progresStatus = 'ALL'; // ALL | BELUM | NO_TP | SELESAI
S.progresKelas = 'ALL';
S.progresCari = '';
S.progresExpanded = new Set();

function renderAdminProgres(app){
  const mapelData = [];
  let totalValid = 0, totalSiswa = 0, mapelTuntas = 0, noTpPairs = 0;

  for (const m of S.mapel){
    const relRombel = rombelRelevanUntukMapel(m);
    const kelasList = [];
    let mValid = 0, mTotal = 0, mTuntas = 0, mNoTp = 0;
    const guruSet = new Set();

    for (const r of relRombel){
      const tpCocok = (S.adminTpSemua || []).filter(t =>
        t.mapel_id === m.id && t.tingkat === r.tingkat && t.semester === r.semester && bersihkan(t.teks)
      );
      const entry = (S.adminNilaiSemua || []).find(x => x.mapel.id === m.id && x.rombel.id === r.id);
      const rec = entry ? entry.data : { nilai_map: {}, tp_meta: null };
      const tpMeta = resolveTpMeta(m, r, tpCocok, rec);
      const nilaiMap = rec.nilai_map || {};
      const siswaArr = r.siswa_list || [];
      const validCount = siswaArr.filter(s => cekValidasiSiswa(nilaiMap[s.pesertaId] || nilaiMap[s.nisn], tpMeta).ok).length;
      const terisiCount = siswaArr.filter(s => {
        const nm = (nilaiMap[s.pesertaId] || nilaiMap[s.nisn]);
        return nm && nm.nilai !== '' && nm.nilai != null;
      }).length;
      const pct = siswaArr.length ? Math.round((validCount / siswaArr.length) * 100) : 0;
      const guruNama = cariGuruPengampu(m.nama, r.nama_kelas) || '-';
      if (guruNama !== '-') guruSet.add(guruNama);

      totalValid += validCount;
      totalSiswa += siswaArr.length;
      mValid += validCount;
      mTotal += siswaArr.length;
      if (tpCocok.length === 0){ mNoTp++; noTpPairs++; }
      if (pct === 100 && siswaArr.length > 0 && tpCocok.length > 0) mTuntas++;

      kelasList.push({
        rombelId: r.id, rombelNama: r.nama_kelas, sem: r.semester,
        guruNama, jmlTp: tpCocok.length, terisiCount, validCount, totalCount: siswaArr.length, pct
      });
    }

    const mPct = mTotal ? Math.round((mValid / mTotal) * 100) : 0;
    const isTuntas = kelasList.length > 0 && mTuntas === kelasList.length;
    if (isTuntas) mapelTuntas++;

    mapelData.push({
      mapel: m,
      kelasList,
      guruRingkas: guruSet.size ? [...guruSet].join(', ') : '-',
      mValid, mTotal, mPct, mTuntas, mNoTp, isTuntas
    });
  }

  const totalPct = totalSiswa ? Math.round((totalValid / totalSiswa) * 100) : 0;
  const flaggedCount = (S.adminTpSemua || []).filter(t => t.ditandai_hapus).length;

  const kpiStrip = h('div', { class: 'progres-kpi' },
    h('span', { class: 'stat-pill' }, 'Valid Keseluruhan: ', h('b', {}, totalValid + '/' + totalSiswa + ' (' + totalPct + '%)')),
    h('span', { class: 'stat-pill' }, 'Mapel Tuntas: ', h('b', {}, mapelTuntas + '/' + mapelData.length)),
    noTpPairs > 0 ? h('button', {
      type: 'button',
      class: 'chip',
      'aria-pressed': S.progresStatus === 'NO_TP',
      onclick: () => { S.progresStatus = S.progresStatus === 'NO_TP' ? 'ALL' : 'NO_TP'; renderBody(); }
    }, 'Belum Ada TP: ', h('b', {}, noTpPairs)) : null,
    flaggedCount > 0 ? h('button', {
      type: 'button',
      class: 'sm',
      style: 'border-color:var(--warn);color:var(--warn)',
      onclick: async () => { S.tab = 'tinjau'; S.tinjauFilter = 'FLAGGED'; await aman(muatSemuaTPAdmin); render(); }
    }, ikon('flag'), flaggedCount + ' TP Ditandai Hapus') : null
  );

  const inpCari = h('input', {
    type: 'text',
    class: 'progres-search',
    placeholder: 'Cari mapel atau guru…',
    value: S.progresCari,
    oninput: (e) => { S.progresCari = e.target.value; renderBody(); }
  });

  const selKelas = S.rombelList.length ? h('select', {
    style: 'width:auto;padding:6px 10px;font-size:12.5px',
    onchange: (e) => { S.progresKelas = e.target.value; renderBody(); }
  },
    h('option', { value: 'ALL', selected: S.progresKelas === 'ALL' }, 'Semua Kelas'),
    S.rombelList.map(r => h('option', { value: r.id, selected: S.progresKelas === r.id }, r.nama_kelas + ' (Smt ' + r.semester + ')'))
  ) : null;

  const statusWrap = h('div', { class: 'chips' });
  const viewWrap = h('div', { class: 'view-toggle' });
  const bodyBox = h('div', {});

  const bukaTinjauMapel = async (mapelId) => {
    S.tab = 'tinjau';
    S.tinjauMapelId = mapelId;
    S.tinjauFilter = 'ALL';
    await aman(muatSemuaTPAdmin);
    render();
  };

  function renderToolbarControls(){
    statusWrap.replaceChildren(
      ...[
        ['ALL', 'Semua'],
        ['BELUM', 'Belum Tuntas'],
        ['NO_TP', 'Belum Ada TP'],
        ['SELESAI', 'Selesai 100%']
      ].map(([val, lbl]) => h('button', {
        type: 'button',
        class: 'chip',
        style: 'padding:5px 11px;font-size:12px',
        'aria-pressed': S.progresStatus === val,
        onclick: () => { S.progresStatus = val; renderBody(); }
      }, lbl))
    );

    viewWrap.replaceChildren(
      h('button', {
        type: 'button',
        class: S.progresView === 'matriks' ? 'active' : '',
        title: 'Tampilan Matriks (1 baris per mapel)',
        onclick: () => { S.progresView = 'matriks'; LS.set('erapor_progres_view', 'matriks'); renderBody(); }
      }, ikon('grid-3x3'), 'Matriks'),
      h('button', {
        type: 'button',
        class: S.progresView === 'akordeon' ? 'active' : '',
        title: 'Tampilan Daftar Lipat per Mapel',
        onclick: () => { S.progresView = 'akordeon'; LS.set('erapor_progres_view', 'akordeon'); renderBody(); }
      }, ikon('list-tree'), 'Daftar Lipat')
    );
  }

  function renderBody(){
    renderToolbarControls();
    const q = bersihkan(S.progresCari).toLowerCase();

    const filtered = mapelData.map(md => {
      const kelasSubset = S.progresKelas === 'ALL'
        ? md.kelasList
        : md.kelasList.filter(k => k.rombelId === S.progresKelas);
      if (!kelasSubset.length) return null;

      if (q){
        const cocokMapel = md.mapel.nama.toLowerCase().includes(q);
        const cocokGuru = md.guruRingkas.toLowerCase().includes(q) || kelasSubset.some(k => k.guruNama.toLowerCase().includes(q));
        if (!cocokMapel && !cocokGuru) return null;
      }

      const anyNoTp = kelasSubset.some(k => k.jmlTp === 0);
      const allSelesai = kelasSubset.every(k => k.pct === 100 && k.totalCount > 0 && k.jmlTp > 0);
      if (S.progresStatus === 'BELUM' && allSelesai) return null;
      if (S.progresStatus === 'NO_TP' && !anyNoTp) return null;
      if (S.progresStatus === 'SELESAI' && !allSelesai) return null;

      return { ...md, kelasSubset };
    }).filter(Boolean);

    if (!filtered.length){
      bodyBox.replaceChildren(h('p', { class: 'empty' }, mapelData.length ? 'Tidak ada data yang cocok dengan filter saat ini.' : 'Belum ada data mata pelajaran atau kelas yang terdaftar.'));
      refreshIcons();
      return;
    }

    if (S.progresView === 'matriks'){
      const kolomRombel = S.progresKelas === 'ALL'
        ? S.rombelList
        : S.rombelList.filter(r => r.id === S.progresKelas);

      const head = h('tr', {},
        h('th', {}, 'No'),
        h('th', {}, 'Mata Pelajaran'),
        kolomRombel.map(r => h('th', { style: 'text-align:center' }, r.nama_kelas + ' (S' + r.semester + ')')),
        h('th', { style: 'text-align:center' }, 'Total')
      );

      const bodyRows = filtered.map((md, idx) => {
        const byRombel = new Map(md.kelasSubset.map(k => [k.rombelId, k]));
        const totalCls = md.mPct === 100 && md.mTotal > 0 && md.mNoTp === 0 ? 'ok' : (md.mPct > 0 ? 'role-op' : 'wait');

        return h('tr', {},
          h('td', { class: 'n' }, idx + 1),
          h('td', {},
            h('div', { style: 'font-weight:600;cursor:pointer', title: 'Klik untuk tinjau TP & Nilai', onclick: () => bukaTinjauMapel(md.mapel.id) }, md.mapel.nama),
            h('span', { class: 'sub-muted' }, md.guruRingkas)
          ),
          kolomRombel.map(r => {
            const k = byRombel.get(r.id);
            if (!k) return h('td', { style: 'text-align:center;color:var(--muted)' }, '—');
            const tip = 'Guru: ' + k.guruNama + ' | ' + k.jmlTp + ' TP | Terisi: ' + k.terisiCount + '/' + k.totalCount + ' | Valid: ' + k.validCount + '/' + k.totalCount;
            if (k.jmlTp === 0){
              return h('td', { style: 'text-align:center' },
                h('button', { type: 'button', class: 'matriks-cell notp', title: tip + ' (Belum ada TP)', onclick: () => bukaTinjauMapel(md.mapel.id) },
                  h('span', { class: 'mc-pct' }, '0 TP'),
                  h('span', { class: 'mc-sub' }, 'kosong')
                )
              );
            }
            const cls = (k.pct === 100 && k.totalCount > 0) ? 'ok' : (k.pct > 0 ? 'mid' : 'zero');
            return h('td', { style: 'text-align:center' },
              h('button', { type: 'button', class: 'matriks-cell ' + cls, title: tip, onclick: () => bukaTinjauMapel(md.mapel.id) },
                h('span', { class: 'mc-pct' }, k.pct + '%'),
                h('span', { class: 'mc-sub' }, k.validCount + '/' + k.totalCount)
              )
            );
          }),
          h('td', { style: 'text-align:center' }, h('span', { class: 'badge ' + totalCls }, md.mPct + '%'))
        );
      });

      bodyBox.replaceChildren(
        h('div', { class: 'tpwrap' }, h('table', { class: 'tbl-compact' }, h('thead', {}, head), h('tbody', {}, bodyRows))),
        h('p', { class: 'hint' }, 'Arahkan kursor ke sel kelas untuk detail guru & jumlah TP. Klik sel untuk langsung membuka tab Lihat TP & Nilai.')
      );
    } else {
      const head = h('tr', {},
        h('th', { style: 'width:32px' }, ''),
        h('th', {}, 'Mata Pelajaran & Guru'),
        h('th', { style: 'text-align:center' }, 'TP / Kelas'),
        h('th', {}, 'Nilai & Progres Valid'),
        h('th', { style: 'text-align:center' }, 'Aksi')
      );

      const allTr = [];
      filtered.forEach((md) => {
        const isOpen = S.progresExpanded.has(md.mapel.id) || (S.progresCari.trim() !== '' && filtered.length <= 4);
        const fillCls = md.mPct === 100 && md.mTotal > 0 ? 'ok' : (md.mPct > 0 ? 'mid' : 'zero');

        allTr.push(h('tr', {
          class: 'acc-row',
          onclick: () => {
            if (S.progresExpanded.has(md.mapel.id)) S.progresExpanded.delete(md.mapel.id);
            else S.progresExpanded.add(md.mapel.id);
            renderBody();
          }
        },
          h('td', { style: 'text-align:center;color:var(--muted)' }, ikon(isOpen ? 'chevron-down' : 'chevron-right')),
          h('td', {},
            md.mapel.nama,
            h('span', { class: 'sub-muted' }, md.guruRingkas)
          ),
          h('td', { style: 'text-align:center' },
            h('span', { class: 'badge ' + (md.isTuntas ? 'ok' : 'wait') }, md.mTuntas + '/' + md.kelasSubset.length + ' tuntas')
          ),
          h('td', {},
            h('div', { class: 'prog-wrap' },
              h('div', { class: 'prog-bar' }, h('div', { class: 'prog-fill ' + fillCls, style: 'width:' + md.mPct + '%' })),
              h('span', { style: 'font-size:12px;font-weight:700;min-width:74px;font-variant-numeric:tabular-nums' }, md.mPct + '% (' + md.mValid + '/' + md.mTotal + ')')
            )
          ),
          h('td', { style: 'text-align:center' },
            h('button', {
              type: 'button',
              class: 'sm ghost',
              onclick: (e) => { e.stopPropagation(); bukaTinjauMapel(md.mapel.id); }
            }, 'Tinjau')
          )
        ));

        if (isOpen){
          md.kelasSubset.forEach(k => {
            const kFillCls = k.pct === 100 && k.totalCount > 0 ? 'ok' : (k.pct > 0 ? 'mid' : 'zero');
            allTr.push(h('tr', { class: 'acc-sub' },
              h('td', {}),
              h('td', { style: 'padding-left:22px' },
                h('b', {}, k.rombelNama + ' (Smt ' + k.sem + ')'),
                h('span', { class: 'sub-muted' }, 'Guru: ' + k.guruNama)
              ),
              h('td', { style: 'text-align:center' },
                h('span', { class: 'badge ' + (k.jmlTp > 0 ? 'ok' : 'wait') }, k.jmlTp + ' TP')
              ),
              h('td', {},
                h('div', { class: 'prog-wrap' },
                  h('div', { class: 'prog-bar' }, h('div', { class: 'prog-fill ' + kFillCls, style: 'width:' + k.pct + '%' })),
                  h('span', { style: 'font-size:12px;font-variant-numeric:tabular-nums' }, k.pct + '% (Valid ' + k.validCount + '/' + k.totalCount + ', Isi ' + k.terisiCount + ')')
                )
              ),
              h('td', {})
            ));
          });
        }
      });

      bodyBox.replaceChildren(
        h('div', { class: 'tpwrap' }, h('table', { class: 'tbl-compact' }, h('thead', {}, head), h('tbody', {}, allTr))),
        h('p', { class: 'hint' }, 'Klik baris mata pelajaran untuk membuka atau menutup rincian per kelas.')
      );
    }

    refreshIcons();
  }

  renderBody();

  app.append(
    h('div', { class: 'card' },
      kpiStrip,
      h('div', { class: 'progres-toolbar' },
        h('div', { class: 'row', style: 'gap:8px' }, inpCari, selKelas, statusWrap),
        viewWrap
      ),
      bodyBox
    )
  );
}

function renderAdminLihatTPNilai(app){
  const mapelById = new Map(S.mapel.map(m => [m.id, m]));
  const daftarTP = (S.adminTpSemua || []).filter(t => {
    if (S.tinjauMapelId !== 'ALL' && String(t.mapel_id) !== String(S.tinjauMapelId)) return false;
    if (S.tinjauFilter === 'FLAGGED' && !t.ditandai_hapus) return false;
    return true;
  });

  const selMapel = h('select', {
    onchange: (e) => { S.tinjauMapelId = e.target.value; render(); }
  },
    h('option', { value: 'ALL', selected: S.tinjauMapelId === 'ALL' }, 'Semua Mata Pelajaran'),
    S.mapel.map(m => h('option', { value: m.id, selected: String(m.id) === String(S.tinjauMapelId) }, m.nama))
  );

  const chipFilter = h('div', { class: 'chips' },
    h('button', {
      class: 'chip',
      'aria-pressed': S.tinjauFilter === 'ALL',
      onclick: () => { S.tinjauFilter = 'ALL'; render(); }
    }, 'Semua TP (' + (S.adminTpSemua || []).length + ')'),
    h('button', {
      class: 'chip',
      'aria-pressed': S.tinjauFilter === 'FLAGGED',
      onclick: () => { S.tinjauFilter = 'FLAGGED'; render(); }
    }, 'Ditandai Hapus Guru (' + (S.adminTpSemua || []).filter(t => t.ditandai_hapus).length + ')')
  );

  const barisTPAdmin = daftarTP.map((t, idx) => {
    const m = mapelById.get(t.mapel_id);
    const namaMapel = m ? m.nama : ('Mapel #' + t.mapel_id);
    const flagged = !!t.ditandai_hapus;

    const statusEl = flagged
      ? h('div', {},
          h('span', { class: 'badge flag' }, 'Ditandai Hapus'),
          t.alasan_hapus ? h('span', { class: 'flag-note' }, t.alasan_hapus) : null
        )
      : h('span', { class: 'badge wait' }, 'Belum Ditandai Hapus');

    const tombolHapus = flagged
      ? h('button', {
          class: 'sm danger',
          type: 'button',
          onclick: async () => {
            if (!confirm('Hapus permanen TP yang telah ditandai guru ini?\n\nMapel: ' + namaMapel + ' (Kelas ' + t.tingkat + ' Smt ' + t.semester + ')\nTP: "' + (t.teks || '(Kosong)') + '"')) return;
            await aman(async () => {
              await store.hapusTP(t.id);
              S.adminTpSemua = S.adminTpSemua.filter(x => x.id !== t.id);
              S.tp = S.tp.filter(x => x.id !== t.id);
              render();
              toast('TP yang ditandai guru berhasil dihapus.');
            }, 'Gagal menghapus TP:');
          }
        }, ikon('trash-2'), 'Hapus TP')
      : h('span', { class: 'status', title: 'Penghapusan TP hanya diizinkan setelah guru menandai hapus' }, 'Terkunci');

    return h('tr', { class: flagged ? 'tp-flagged' : '' },
      h('td', { class: 'n' }, idx + 1),
      h('td', { style: 'font-weight:600' }, namaMapel),
      h('td', {}, 'Kelas ' + t.tingkat),
      h('td', {}, 'Smt ' + t.semester),
      h('td', { class: 'tp' }, t.teks || h('em', { class: 'status' }, '(Belum diisi)')),
      h('td', {}, statusEl),
      h('td', {}, tombolHapus)
    );
  });

  // Ringkasan nilai siswa per rombel & mapel (mode baca)
  const rekapNilaiRows = [];
  for (const item of (S.adminNilaiSemua || [])){
    if (S.tinjauMapelId !== 'ALL' && String(item.mapel.id) !== String(S.tinjauMapelId)) continue;
    const nilaiMap = (item.data && item.data.nilai_map) || {};
    const siswaArr = item.rombel.siswa_list || [];
    const terisi = siswaArr.filter(s => {
      const rec = nilaiMap[s.pesertaId] || nilaiMap[s.nisn];
      return rec && rec.nilai !== '' && rec.nilai != null && !isNaN(+rec.nilai);
    });
    const rataRata = terisi.length
      ? (terisi.reduce((acc, s) => acc + (+(nilaiMap[s.pesertaId] || nilaiMap[s.nisn]).nilai), 0) / terisi.length).toFixed(1)
      : '-';
    rekapNilaiRows.push({
      mapelNama: item.mapel.nama,
      rombelNama: item.rombel.nama_kelas + ' (Smt ' + item.rombel.semester + ')',
      terisi: terisi.length,
      total: siswaArr.length,
      rataRata
    });
  }

  const btnEksporTPAdmin = h('button', {
    class: 'sm primary',
    type: 'button',
    onclick: async () => {
      if (S.tinjauMapelId === 'ALL'){
        toast('Pilih satu mata pelajaran terlebih dahulu untuk mengekspor file TP (.xlsx).', true);
        return;
      }
      const m = mapelById.get(S.tinjauMapelId) || S.mapel.find(x => String(x.id) === String(S.tinjauMapelId));
      if (!m) return;
      const prevMapelId = S.mapelId;
      const prevTp = S.tp;
      S.mapelId = m.id;
      S.tp = (S.adminTpSemua || []).filter(x => String(x.mapel_id) === String(m.id) && !x.ditandai_hapus);
      await eksporTP();
      S.mapelId = prevMapelId;
      S.tp = prevTp;
    }
  }, ikon('file-spreadsheet'), 'Ekspor TP (.xlsx)');

  const selRombelAdmin = h('select', { id: 'adminEksporRombel' },
    S.rombelList.map(r => h('option', { value: r.id, selected: r.id === S.rombelKey }, r.nama_kelas + ' (Smt ' + r.semester + ')'))
  );

  const btnEksporNilaiAdmin = h('button', {
    class: 'sm primary',
    type: 'button',
    onclick: async () => {
      if (S.tinjauMapelId === 'ALL'){
        toast('Pilih satu mata pelajaran terlebih dahulu untuk mengekspor file nilai (.xlsx).', true);
        return;
      }
      const m = mapelById.get(S.tinjauMapelId) || S.mapel.find(x => String(x.id) === String(S.tinjauMapelId));
      const rKey = selRombelAdmin.value || S.rombelKey;
      const rObj = S.rombelList.find(x => x.id === rKey);
      if (!m || !rObj) return;
      const tpMapel = (S.adminTpSemua || []).filter(x => String(x.mapel_id) === String(m.id) && !x.ditandai_hapus);
      const entry = (S.adminNilaiSemua || []).find(x => String(x.mapel.id) === String(m.id) && x.rombel.id === rObj.id);
      const rec = entry ? entry.data : await store.ambilNilaiMapelRombel(m.id, rObj.id);
      const tpMeta = resolveTpMeta(m, rObj, tpMapel, rec);
      if (!tpMeta.length){
        toast('Belum ada TP untuk ' + m.nama + ' — Kelas ' + rObj.tingkat + ' Semester ' + rObj.semester + '.', true);
        return;
      }
      const prevMapelId = S.mapelId;
      const prevNilaiAktif = S.nilaiAktif;
      S.mapelId = m.id;
      S.nilaiAktif = rec;
      await eksporNilai(rObj, tpMeta);
      S.mapelId = prevMapelId;
      S.nilaiAktif = prevNilaiAktif;
    }
  }, ikon('file-spreadsheet'), 'Ekspor Nilai (.xlsx)');

  app.append(
    h('div', { class: 'card' },
      h('div', { class: 'row', style: 'justify-content:space-between;align-items:flex-start;margin-bottom:6px' },
        h('div', {},
          h('h2', {}, 'Daftar Tujuan Pembelajaran (TP) — Mode Tinjau Admin'),
          h('p', { class: 'hint', style: 'margin:0' }, 'Admin tidak dapat menginput TP maupun nilai. Tombol Hapus TP hanya aktif jika TP sudah ditandai hapus oleh guru.')
        ),
        btnEksporTPAdmin
      ),
      h('div', { class: 'row', style: 'justify-content:space-between;margin-top:12px;margin-bottom:14px' },
        h('div', { style: 'min-width:240px' }, selMapel),
        chipFilter
      ),
      barisTPAdmin.length
        ? h('div', { class: 'tpwrap' }, h('table', {},
            h('thead', {}, h('tr', {},
              h('th', {}, 'No'),
              h('th', {}, 'Mata Pelajaran'),
              h('th', {}, 'Kelas'),
              h('th', {}, 'Smt'),
              h('th', {}, 'Rumusan Tujuan Pembelajaran'),
              h('th', {}, 'Status Tanda Guru'),
              h('th', {}, 'Aksi Hapus')
            )),
            h('tbody', {}, barisTPAdmin)
          ))
        : h('p', { class: 'empty' }, S.tinjauFilter === 'FLAGGED' ? 'Tidak ada TP yang ditandai hapus oleh guru.' : 'Belum ada data TP tersimpan.')
    ),
    h('div', { class: 'card' },
      h('div', { class: 'row', style: 'justify-content:space-between;align-items:flex-start;margin-bottom:12px' },
        h('div', {},
          h('h2', {}, 'Rekap Nilai Siswa — Mode Baca & Ekspor'),
          h('p', { class: 'hint', style: 'margin:0' }, 'Ringkasan jumlah siswa ternilai dan rata-rata nilai per mata pelajaran dan rombel. Pilih mata pelajaran di atas lalu pilih kelas untuk ekspor.')
        ),
        S.rombelList.length ? h('div', { class: 'row' },
          h('div', { style: 'min-width:170px' }, selRombelAdmin),
          btnEksporNilaiAdmin
        ) : null
      ),
      rekapNilaiRows.length
        ? h('div', { class: 'tpwrap' }, h('table', {},
            h('thead', {}, h('tr', {},
              h('th', {}, 'No'),
              h('th', {}, 'Mata Pelajaran'),
              h('th', {}, 'Kelas'),
              h('th', { style: 'text-align:center' }, 'Siswa Ternilai'),
              h('th', { style: 'text-align:center' }, 'Rata-Rata Nilai')
            )),
            h('tbody', {}, rekapNilaiRows.map((r, i) => h('tr', {},
              h('td', { class: 'n' }, i + 1),
              h('td', { style: 'font-weight:600' }, r.mapelNama),
              h('td', {}, r.rombelNama),
              h('td', { style: 'text-align:center' }, r.terisi + '/' + r.total),
              h('td', { style: 'text-align:center;font-weight:600' }, r.rataRata)
            )))
          ))
        : h('p', { class: 'empty' }, 'Belum ada rekap nilai untuk ditampilkan.')
    )
  );
}

/* ---------------- DIREKTORI SISWA & ANALITIK SEKOLAH ---------------- */
function bangunDirektoriSiswa(){
  const rombelIdxByNisn = new Map();
  const rombelIdxByNamaKelas = new Map();
  const rombelIdxByNama = new Map();

  for (const r of S.rombelList){
    for (const s of (r.siswa_list || [])){
      const item = { rombel: r, anggota: s };
      if (bersihkan(s.nisn)) rombelIdxByNisn.set(bersihkan(s.nisn), item);
      rombelIdxByNamaKelas.set(normNama(s.nama) + '|' + normKelas(r.nama_kelas), item);
      if (!rombelIdxByNama.has(normNama(s.nama))) rombelIdxByNama.set(normNama(s.nama), item);
    }
  }

  const hasil = [];
  const terpakaiPeserta = new Set();

  for (const sr of (S.siswaRef || [])){
    const nisn = bersihkan(sr.nisn);
    const namaKelas = normKelas(sr.nama_kelas || sr.namaKelas);
    const match = (nisn && rombelIdxByNisn.get(nisn)) ||
                  rombelIdxByNamaKelas.get(normNama(sr.nama) + '|' + namaKelas) ||
                  rombelIdxByNama.get(normNama(sr.nama));
    if (match) terpakaiPeserta.add(match.anggota.pesertaId);
    hasil.push({
      refId: sr.id,
      sumber: 'ref',
      nama: bersihkan(sr.nama),
      nis: bersihkan(sr.nis),
      nisn,
      jk: bersihkan(sr.jk).toUpperCase(),
      tingkat: +sr.tingkat || deteksiTingkat(namaKelas),
      namaKelas,
      inRombel: !!match,
      rombel: match ? match.rombel : null,
      pesertaId: match ? match.anggota.pesertaId : null,
      anggota: match ? match.anggota : null
    });
  }

  // Sertakan siswa dari Master Rombel jika belum ada di erapor_siswa_ref
  for (const r of S.rombelList){
    for (const s of (r.siswa_list || [])){
      if (terpakaiPeserta.has(s.pesertaId)) continue;
      hasil.push({
        refId: null,
        sumber: 'rombel',
        nama: bersihkan(s.nama),
        nis: '',
        nisn: bersihkan(s.nisn),
        jk: '',
        tingkat: r.tingkat,
        namaKelas: normKelas(r.nama_kelas),
        inRombel: true,
        rombel: r,
        pesertaId: s.pesertaId,
        anggota: s
      });
    }
  }

  // Deteksi NISN ganda
  const nisnCount = new Map();
  for (const item of hasil){
    if (item.nisn) nisnCount.set(item.nisn, (nisnCount.get(item.nisn) || 0) + 1);
  }
  hasil.forEach(item => {
    item.duplikatNisn = item.nisn ? (nisnCount.get(item.nisn) || 0) > 1 : false;
  });

  hasil.sort((a, b) => a.tingkat - b.tingkat || a.namaKelas.localeCompare(b.namaKelas) || a.nama.localeCompare(b.nama));
  return hasil;
}

function hitungStatistikRombel(rombel){
  const relMapel = S.mapel.filter(m => rombelRelevanUntukMapel(m).some(x => x.id === rombel.id));
  const siswaArr = rombel.siswa_list || [];
  let sumValid = 0, sumTarget = 0, mapelSiap = 0;

  for (const m of relMapel){
    const tpCocok = (S.adminTpSemua || []).filter(t => t.mapel_id === m.id && t.tingkat === rombel.tingkat && t.semester === rombel.semester && bersihkan(t.teks));
    const entry = (S.adminNilaiSemua || []).find(x => x.mapel.id === m.id && x.rombel.id === rombel.id);
    const rec = entry ? entry.data : { nilai_map: {}, tp_meta: null };
    const tpMeta = resolveTpMeta(m, rombel, tpCocok, rec);
    const nilaiMap = rec.nilai_map || {};
    const valid = siswaArr.filter(s => cekValidasiSiswa(nilaiMap[s.pesertaId] || nilaiMap[s.nisn], tpMeta).ok).length;
    sumValid += valid;
    sumTarget += siswaArr.length;
    if (siswaArr.length > 0 && valid === siswaArr.length && tpMeta.length > 0) mapelSiap++;
  }

  const pct = sumTarget ? Math.round((sumValid / sumTarget) * 100) : 0;
  return { relMapel, sumValid, sumTarget, mapelSiap, pct };
}

/* ---------------- HALAMAN BERANDA / DASHBOARD ---------------- */
function renderBeranda(app){
  const operator = S.profil.role === 'operator';
  const dirSiswa = bangunDirektoriSiswa();
  const jmlL = dirSiswa.filter(s => s.jk === 'L').length;
  const jmlP = dirSiswa.filter(s => s.jk === 'P').length;
  const totalTpIsi = (S.adminTpSemua || []).filter(t => bersihkan(t.teks)).length;

  let totalValid = 0, totalTarget = 0;
  const perluPerhatian = [];
  for (const m of S.mapel){
    const rel = rombelRelevanUntukMapel(m);
    for (const r of rel){
      const tpCocok = (S.adminTpSemua || []).filter(t => t.mapel_id === m.id && t.tingkat === r.tingkat && t.semester === r.semester && bersihkan(t.teks));
      const entry = (S.adminNilaiSemua || []).find(x => x.mapel.id === m.id && x.rombel.id === r.id);
      const rec = entry ? entry.data : { nilai_map: {}, tp_meta: null };
      const tpMeta = resolveTpMeta(m, r, tpCocok, rec);
      const nilaiMap = rec.nilai_map || {};
      const siswaArr = r.siswa_list || [];
      const v = siswaArr.filter(s => cekValidasiSiswa(nilaiMap[s.pesertaId] || nilaiMap[s.nisn], tpMeta).ok).length;
      totalValid += v;
      totalTarget += siswaArr.length;
      if (tpMeta.length === 0 || v < siswaArr.length){
        perluPerhatian.push({
          mapel: m,
          rombel: r,
          guru: cariGuruPengampu(m.nama, r.nama_kelas) || '-',
          jmlTp: tpMeta.length,
          valid: v,
          total: siswaArr.length,
          pct: siswaArr.length ? Math.round((v / siswaArr.length) * 100) : 0
        });
      }
    }
  }
  const overallPct = totalTarget ? Math.round((totalValid / totalTarget) * 100) : 0;

  const tglHariIni = new Date().toLocaleDateString('id-ID', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
  const hero = h('div', { class: 'hero-banner' },
    h('div', { class: 'hero-left' },
      h('div', { class: 'hero-tag' }, ikon('sparkles'), 'UPT SMPN Satap 5 Rumbia • ' + tglHariIni),
      h('h2', { class: 'hero-title' }, 'Selamat Datang, ' + (S.profil.nama || 'Pengguna')),
      h('p', { class: 'hero-desc' }, operator
        ? 'Pantau kesiapan data rombel, direktori siswa, penugasan guru, progres pengisian TP/nilai, serta cetak leger dan ekspor e-Rapor dalam satu panel.'
        : 'Kelola Tujuan Pembelajaran (TP), input nilai rapor siswa dengan cepat, cek leger kelas, dan tinjau direktori siswa secara real-time.')
    ),
    h('div', { class: 'hero-actions' },
      !operator ? h('button', { class: 'hero-btn solid', onclick: () => { S.tab = 'nilai'; render(); } }, ikon('graduation-cap'), 'Mulai Input Nilai') : null,
      !operator ? h('button', { class: 'hero-btn', onclick: () => { S.tab = 'tp'; render(); } }, ikon('list-checks'), 'Kelola TP') : null,
      operator ? h('button', { class: 'hero-btn solid', onclick: () => { S.tab = 'progres'; render(); } }, ikon('bar-chart-3'), 'Progres Inputan') : null,
      h('button', { class: 'hero-btn', onclick: () => { S.tab = 'rombel'; render(); } }, ikon('school'), 'Data Rombel'),
      h('button', { class: 'hero-btn', onclick: () => { S.tab = 'siswa'; render(); } }, ikon('users'), 'Data Siswa')
    )
  );

  const kpi = h('div', { class: 'kpi-grid' },
    h('div', { class: 'kpi-card clickable', onclick: () => { S.tab = 'rombel'; render(); } },
      h('div', {},
        h('div', { class: 'kpi-label' }, 'Rombongan Belajar'),
        h('div', { class: 'kpi-val' }, String(S.rombelList.length)),
        h('div', { class: 'kpi-sub' }, S.pembelajaran.length ? (S.pembelajaran.length + ' penugasan mapel') : 'Klik untuk lihat kelas')
      ),
      h('div', { class: 'kpi-icon blue' }, ikon('school'))
    ),
    h('div', { class: 'kpi-card clickable', onclick: () => { S.tab = 'siswa'; render(); } },
      h('div', {},
        h('div', { class: 'kpi-label' }, 'Peserta Didik'),
        h('div', { class: 'kpi-val' }, String(dirSiswa.length)),
        h('div', { class: 'kpi-sub' }, (jmlL || jmlP) ? ('L: ' + jmlL + ' • P: ' + jmlP) : 'Klik untuk direktori siswa')
      ),
      h('div', { class: 'kpi-icon teal' }, ikon('users'))
    ),
    h('div', { class: 'kpi-card clickable', onclick: () => { S.tab = operator ? 'tinjau' : 'tp'; render(); } },
      h('div', {},
        h('div', { class: 'kpi-label' }, 'Mapel & Bank TP'),
        h('div', { class: 'kpi-val' }, String(S.mapel.length)),
        h('div', { class: 'kpi-sub' }, totalTpIsi + ' rumusan TP terinput')
      ),
      h('div', { class: 'kpi-icon indigo' }, ikon('book-open'))
    ),
    h('div', { class: 'kpi-card clickable', onclick: () => { S.tab = operator ? 'progres' : 'leger'; render(); } },
      h('div', {},
        h('div', { class: 'kpi-label' }, 'Kesiapan Nilai Valid'),
        h('div', { class: 'kpi-val' }, overallPct + '%'),
        h('div', { class: 'kpi-sub' }, totalValid + ' dari ' + totalTarget + ' entri valid')
      ),
      h('div', { class: 'kpi-icon ' + (overallPct === 100 ? 'ok' : 'amber') }, ikon('check-circle-2'))
    )
  );

  // Kesiapan per Rombel
  const rombelCards = S.rombelList.length
    ? h('div', { class: 'card' },
        h('div', { class: 'card-head' },
          h('div', {},
            h('h2', {}, 'Kesiapan Pengisian Nilai per Rombel'),
            h('p', { class: 'hint', style: 'margin:0' }, 'Persentase kelengkapan nilai valid lintas mata pelajaran pada masing-masing kelas.')
          ),
          h('button', { class: 'sm', onclick: () => { S.tab = 'leger'; render(); } }, ikon('table-2'), 'Buka Leger Nilai')
        ),
        h('div', { class: 'rombel-grid', style: 'margin-bottom:0' },
          S.rombelList.map(r => {
            const st = hitungStatistikRombel(r);
            const fillCls = st.pct === 100 && st.sumTarget > 0 ? 'ok' : (st.pct > 0 ? 'mid' : 'zero');
            return h('div', { class: 'rombel-card' },
              h('div', { class: 'rombel-card-head' },
                h('div', {},
                  h('h3', { class: 'rombel-title' }, r.nama_kelas),
                  h('div', { class: 'rombel-meta' }, 'Kelas ' + r.tingkat + ' • Semester ' + r.semester + ' • ' + (r.siswa_list || []).length + ' siswa')
                ),
                h('span', { class: 'badge ' + (st.pct === 100 ? 'ok' : (st.pct > 0 ? 'warn' : 'wait')) }, st.pct + '%')
              ),
              h('div', { class: 'prog-wrap' },
                h('div', { class: 'prog-bar' }, h('div', { class: 'prog-fill ' + fillCls, style: 'width:' + st.pct + '%' })),
                h('span', { class: 'status' }, st.mapelSiap + '/' + st.relMapel.length + ' mapel tuntas')
              ),
              h('div', { class: 'row', style: 'justify-content:space-between' },
                h('button', { class: 'sm', onclick: () => { S.tab = 'siswa'; S.siswaKelas = normKelas(r.nama_kelas); render(); } }, ikon('users'), 'Siswa'),
                h('button', { class: 'sm primary', onclick: () => { S.tab = 'leger'; S.legerRombelKey = r.id; render(); } }, ikon('table-2'), 'Leger')
              )
            );
          })
        )
      )
    : h('div', { class: 'card empty' },
        h('p', {}, 'Belum ada data rombel yang dimuat. Operator dapat mengunggah 4 file Master Kelas dari menu Master & Cadangan.'),
        operator ? h('button', { class: 'primary', onclick: () => { S.tab = 'atur'; render(); } }, ikon('database'), 'Buka Master & Cadangan') : null
      );

  // Perlu Perhatian
  const perhatianCard = h('div', { class: 'card' },
    h('div', { class: 'card-head' },
      h('div', {},
        h('h2', {}, 'Prioritas Pengisian & Kelengkapan (' + perluPerhatian.length + ')'),
        h('p', { class: 'hint', style: 'margin:0' }, 'Daftar kombinasi mapel dan kelas yang TP-nya masih kosong atau belum 100% valid.')
      ),
      operator ? h('button', { class: 'sm', onclick: () => { S.tab = 'progres'; render(); } }, ikon('bar-chart-3'), 'Lihat Matriks Lengkap') : null
    ),
    perluPerhatian.length
      ? h('div', { class: 'tpwrap', style: 'max-height:360px' }, h('table', { class: 'tbl-compact' },
          h('thead', {}, h('tr', {},
            h('th', {}, 'Mata Pelajaran'),
            h('th', {}, 'Kelas'),
            h('th', {}, 'Guru Pengampu'),
            h('th', { style: 'text-align:center' }, 'TP'),
            h('th', {}, 'Progres Valid'),
            h('th', { style: 'text-align:center' }, 'Tindakan')
          )),
          h('tbody', {}, perluPerhatian.slice(0, 20).map(item => {
            const fillCls = item.pct > 0 ? 'mid' : 'zero';
            return h('tr', {},
              h('td', { style: 'font-weight:600' }, item.mapel.nama),
              h('td', {}, item.rombel.nama_kelas + ' (S' + item.rombel.semester + ')'),
              h('td', { class: 'status' }, item.guru),
              h('td', { style: 'text-align:center' }, h('span', { class: 'badge ' + (item.jmlTp ? 'tag' : 'err') }, item.jmlTp + ' TP')),
              h('td', {}, h('div', { class: 'prog-wrap' },
                h('div', { class: 'prog-bar' }, h('div', { class: 'prog-fill ' + fillCls, style: 'width:' + item.pct + '%' })),
                h('span', { style: 'font-size:12px' }, item.valid + '/' + item.total)
              )),
              h('td', { style: 'text-align:center' },
                operator
                  ? h('button', { class: 'sm ghost', onclick: () => { S.tab = 'tinjau'; S.tinjauMapelId = item.mapel.id; render(); } }, 'Tinjau')
                  : h('button', { class: 'sm primary', onclick: async () => {
                      S.mapelId = item.mapel.id;
                      S.rombelKey = item.rombel.id;
                      S.tab = item.jmlTp ? 'nilai' : 'tp';
                      S.fTingkat = item.rombel.tingkat;
                      S.fSem = item.rombel.semester;
                      await aman(muatKonteks);
                      render();
                    } }, item.jmlTp ? 'Isi Nilai' : 'Isi TP')
              )
            );
          }))
        ))
      : h('p', { class: 'msg ok' }, 'Luar biasa! Seluruh mata pelajaran dan kelas sudah memiliki TP dan nilai valid 100%.')
  );

  app.append(hero, kpi, rombelCards, perhatianCard);
}

/* ---------------- HALAMAN DATA ROMBEL & PEMBELAJARAN ---------------- */
function renderRombel(app){
  const operator = S.profil.role === 'operator';
  const dirSiswa = bangunDirektoriSiswa();

  if (!S.rombelList.length && !S.pembelajaran.length){
    app.append(h('div', { class: 'card empty' },
      h('p', {}, 'Belum ada data rombel maupun pembagian pembelajaran yang tersimpan.'),
      operator ? h('button', { class: 'primary', onclick: () => { S.tab = 'atur'; render(); } }, ikon('upload'), 'Unggah Master Kelas di Master & Cadangan') : null
    ));
    return;
  }

  const rombelCardsEl = S.rombelList.length
    ? h('div', { class: 'rombel-grid' }, S.rombelList.map(r => {
        const siswaRombel = r.siswa_list || [];
        const cocokRef = dirSiswa.filter(d => normKelas(d.namaKelas) === normKelas(r.nama_kelas));
        const jmlL = cocokRef.filter(d => d.jk === 'L').length;
        const jmlP = cocokRef.filter(d => d.jk === 'P').length;
        const totalJk = jmlL + jmlP;
        const pctL = totalJk ? Math.round((jmlL / totalJk) * 100) : 50;
        const st = hitungStatistikRombel(r);
        const pembKelas = S.pembelajaran.filter(p => normKelas(p.nama_kelas || p.namaKelas) === normKelas(r.nama_kelas));

        return h('div', { class: 'rombel-card' },
          h('div', { class: 'rombel-card-head' },
            h('div', {},
              h('h3', { class: 'rombel-title' }, r.nama_kelas),
              h('div', { class: 'rombel-meta' }, 'Tingkat ' + r.tingkat + ' • Semester ' + r.semester)
            ),
            h('span', { class: 'badge tag' }, siswaRombel.length + ' Siswa')
          ),
          totalJk > 0
            ? h('div', {},
                h('div', { class: 'row', style: 'justify-content:space-between;font-size:12px;margin-bottom:4px' },
                  h('span', { style: 'color:#3b82f6;font-weight:600' }, 'Laki-laki: ' + jmlL),
                  h('span', { style: 'color:#ec4899;font-weight:600' }, 'Perempuan: ' + jmlP)
                ),
                h('div', { class: 'gender-bar' },
                  h('div', { class: 'gender-l', style: 'width:' + pctL + '%' }),
                  h('div', { class: 'gender-p', style: 'width:' + (100 - pctL) + '%' })
                )
              )
            : h('div', { class: 'status' }, 'Data rasio L/P tersedia setelah mengimpor Siswa Referensi.'),
          h('div', { class: 'prog-wrap' },
            h('div', { class: 'prog-bar' }, h('div', { class: 'prog-fill ' + (st.pct === 100 ? 'ok' : (st.pct > 0 ? 'mid' : 'zero')), style: 'width:' + st.pct + '%' })),
            h('span', { style: 'font-size:12px;font-weight:600' }, st.pct + '% nilai valid')
          ),
          h('div', { style: 'font-size:12px;color:var(--muted)' },
            pembKelas.length
              ? (pembKelas.length + ' mapel terjadwal (' + pembKelas.filter(p => !bersihkan(p.guru_nama || p.guruNama)).length + ' belum ada guru)')
              : (st.relMapel.length + ' mata pelajaran terdaftar')
          ),
          h('div', { class: 'row', style: 'margin-top:auto;padding-top:6px' },
            h('button', { class: 'sm', style: 'flex:1', onclick: () => bukaModalAnggotaRombel(r, cocokRef) }, ikon('users'), 'Anggota (' + siswaRombel.length + ')'),
            h('button', { class: 'sm primary', style: 'flex:1', onclick: () => { S.tab = 'leger'; S.legerRombelKey = r.id; render(); } }, ikon('table-2'), 'Leger Kelas')
          )
        );
      }))
    : h('p', { class: 'empty' }, 'Belum ada file Master Rombel diunggah.');

  // Daftar Pembelajaran (Mapel & Guru Pengampu per Kelas)
  const qPemb = bersihkan(S.rombelCari).toLowerCase();
  const pembTampil = S.pembelajaran.filter(p => {
    if (!qPemb) return true;
    return (p.mapel_nama || p.mapelNama || '').toLowerCase().includes(qPemb) ||
           (p.nama_kelas || p.namaKelas || '').toLowerCase().includes(qPemb) ||
           (p.guru_nama || p.guruNama || '').toLowerCase().includes(qPemb);
  });

  app.append(
    h('div', { class: 'card' },
      h('div', { class: 'card-head' },
        h('div', {},
          h('h2', {}, 'Daftar Rombongan Belajar (' + S.rombelList.length + ' Kelas)'),
          h('p', { class: 'hint', style: 'margin:0' }, 'Klik "Anggota" untuk melihat daftar siswa di rombel tersebut atau "Leger Kelas" untuk melihat rekap seluruh nilai.')
        ),
        operator ? h('button', { class: 'sm', onclick: () => pilihBanyakFile(unggahBanyakMasterKelas) }, ikon('folder-plus'), 'Unggah / Perbarui Rombel') : null
      ),
      rombelCardsEl
    ),
    h('div', { class: 'card' },
      h('div', { class: 'card-head' },
        h('div', {},
          h('h2', {}, 'Pembagian Tugas Mengajar & Mapel per Rombel (' + S.pembelajaran.length + ')'),
          h('p', { class: 'hint', style: 'margin:0' }, 'Referensi guru pengampu setiap mata pelajaran pada masing-masing kelas.')
        ),
        h('div', { class: 'row' },
          h('input', {
            id: 'search-rombel',
            type: 'text',
            class: 'progres-search',
            placeholder: 'Cari mapel, kelas, atau guru…',
            value: S.rombelCari,
            oninput: (e) => { S.rombelCari = e.target.value; renderKeepFocus('search-rombel'); }
          }),
          operator ? h('button', { class: 'sm primary', onclick: () => bukaModalTambahPembelajaran() }, ikon('plus'), 'Tambah Penugasan') : null
        )
      ),
      pembTampil.length
        ? h('div', { class: 'tpwrap', style: 'max-height:420px' }, h('table', { class: 'tbl-compact' },
            h('thead', {}, h('tr', {},
              h('th', {}, 'No'),
              h('th', {}, 'Mata Pelajaran'),
              h('th', {}, 'Kelas'),
              h('th', {}, 'Guru Pengampu'),
              operator ? h('th', { style: 'text-align:center' }, 'Aksi') : null
            )),
            h('tbody', {}, pembTampil.map((p, idx) => {
              const guruNama = bersihkan(p.guru_nama || p.guruNama);
              return h('tr', {},
                h('td', { class: 'n' }, idx + 1),
                h('td', { style: 'font-weight:600' }, p.mapel_nama || p.mapelNama),
                h('td', {}, h('span', { class: 'badge tag' }, p.nama_kelas || p.namaKelas)),
                h('td', {}, guruNama || h('span', { class: 'badge warn' }, 'Belum ditentukan')),
                operator ? h('td', { style: 'text-align:center' }, h('div', { class: 'row', style: 'justify-content:center;gap:4px' },
                  h('button', { class: 'sm ghost', title: 'Ubah nama guru pengampu', onclick: async () => {
                    const baru = prompt('Nama Guru Pengampu untuk ' + (p.mapel_nama || p.mapelNama) + ' (' + (p.nama_kelas || p.namaKelas) + '):', guruNama);
                    if (baru === null) return;
                    await aman(async () => {
                      await store.ubahGuruPembelajaran(p.id, baru);
                      S.pembelajaran = await store.daftarPembelajaran();
                      render();
                      toast('Nama guru pengampu diperbarui.');
                    });
                  } }, ikon('pencil')),
                  h('button', { class: 'sm ghost danger', title: 'Hapus penugasan', onclick: async () => {
                    if (!confirm('Hapus penugasan ' + (p.mapel_nama || p.mapelNama) + ' di ' + (p.nama_kelas || p.namaKelas) + '?')) return;
                    await aman(async () => {
                      await store.hapusPembelajaran(p.id);
                      S.pembelajaran = await store.daftarPembelajaran();
                      render();
                      toast('Penugasan dihapus.');
                    });
                  } }, ikon('trash-2'))
                )) : null
              );
            }))
          ))
        : h('p', { class: 'empty' }, S.pembelajaran.length ? 'Tidak ada penugasan yang cocok dengan pencarian.' : 'Belum ada data Daftar Pembelajaran. Operator dapat mengimpornya di Master & Cadangan atau klik "+ Tambah Penugasan".')
    )
  );
}

function bukaModalAnggotaRombel(rombel, dirCocok){
  const byNisn = new Map(dirCocok.filter(d => d.nisn).map(d => [d.nisn, d]));
  const byNama = new Map(dirCocok.map(d => [normNama(d.nama), d]));
  const rows = (rombel.siswa_list || []).map(s => {
    const info = (s.nisn && byNisn.get(bersihkan(s.nisn))) || byNama.get(normNama(s.nama));
    return {
      no: s.no,
      nis: info ? info.nis : '-',
      nisn: s.nisn || '-',
      nama: s.nama,
      jk: info ? info.jk : '-',
      pesertaId: s.pesertaId,
      rombel,
      tingkat: rombel.tingkat,
      namaKelas: rombel.nama_kelas
    };
  });

  const modal = bukaModal('Anggota Rombel — ' + rombel.nama_kelas + ' (Smt ' + rombel.semester + ')', [
    h('div', { class: 'row', style: 'margin-bottom:12px' },
      h('span', { class: 'stat-pill' }, 'Total: ', h('b', {}, rows.length + ' siswa')),
      h('span', { class: 'stat-pill' }, 'Klik nama siswa untuk melihat rekap nilai semua mapel')
    ),
    h('div', { class: 'tpwrap', style: 'max-height:55vh' }, h('table', { class: 'tbl-compact' },
      h('thead', {}, h('tr', {}, h('th', {}, 'No'), h('th', {}, 'NIS'), h('th', {}, 'NISN'), h('th', {}, 'Nama Siswa'), h('th', {}, 'L/P'), h('th', {}, 'Aksi'))),
      h('tbody', {}, rows.map(r => h('tr', {},
        h('td', { class: 'n' }, r.no),
        h('td', { class: 'status' }, r.nis || '-'),
        h('td', { class: 'status' }, r.nisn),
        h('td', { style: 'font-weight:600;cursor:pointer;color:var(--brand)', onclick: () => { modal.close(); bukaDetailSiswa(r); } }, r.nama),
        h('td', {}, r.jk ? h('span', { class: 'badge ' + (r.jk === 'L' ? 'tag' : 'warn') }, r.jk) : '-'),
        h('td', {}, h('button', { class: 'sm', onclick: () => { modal.close(); bukaDetailSiswa(r); } }, ikon('eye'), 'Nilai & Rapor'))
      )))
    ))
  ], [
    h('button', { type: 'button', onclick: () => { modal.close(); S.tab = 'leger'; S.legerRombelKey = rombel.id; render(); } }, ikon('table-2'), 'Buka Leger Kelas'),
    h('button', { type: 'button', class: 'primary', onclick: () => modal.close() }, 'Tutup')
  ], true);
}

function bukaModalTambahPembelajaran(){
  const inpMapel = S.mapel.length
    ? h('select', {}, S.mapel.map(m => h('option', { value: m.nama }, m.nama)))
    : h('input', { type: 'text', placeholder: 'Nama mata pelajaran' });
  const selKelas = S.rombelList.length
    ? h('select', {}, [...new Set(S.rombelList.map(r => normKelas(r.nama_kelas)))].map(k => h('option', { value: k }, k)))
    : h('input', { type: 'text', placeholder: 'Contoh: KELAS 7' });
  const inpGuru = h('input', { type: 'text', placeholder: 'Nama lengkap guru pengampu' });

  const btnSimpan = h('button', { type: 'button', class: 'primary' }, ikon('check'), 'Simpan Penugasan');
  const modal = bukaModal('Tambah Penugasan Guru Mapel', [
    h('div', { style: 'margin-bottom:12px' }, h('label', { class: 'f' }, 'Mata Pelajaran'), inpMapel),
    h('div', { style: 'margin-bottom:12px' }, h('label', { class: 'f' }, 'Kelas / Rombel'), selKelas),
    h('div', {}, h('label', { class: 'f' }, 'Guru Pengampu'), inpGuru)
  ], [
    h('button', { type: 'button', onclick: () => modal.close() }, 'Batal'),
    btnSimpan
  ]);

  btnSimpan.onclick = async () => {
    const mapelNama = bersihkan(inpMapel.value);
    const namaKelas = normKelas(selKelas.value);
    if (!mapelNama || !namaKelas){ toast('Mata pelajaran dan kelas wajib diisi.', true); return; }
    btnSimpan.disabled = true;
    await aman(async () => {
      await store.tambahPembelajaran({ mapelNama, tingkat: deteksiTingkat(namaKelas), namaKelas, guruNama: inpGuru.value });
      S.pembelajaran = await store.daftarPembelajaran();
      modal.close();
      render();
      toast('Penugasan mengajar ditambahkan.');
    });
    btnSimpan.disabled = false;
  };
}

/* ---------------- HALAMAN DATA INDUK SISWA ---------------- */
function renderSiswa(app){
  const operator = S.profil.role === 'operator';
  const semuaSiswa = bangunDirektoriSiswa();
  const kelasListUnik = [...new Set(semuaSiswa.map(s => s.namaKelas).filter(Boolean))].sort();

  const jmlL = semuaSiswa.filter(s => s.jk === 'L').length;
  const jmlP = semuaSiswa.filter(s => s.jk === 'P').length;
  const jmlBelumRombel = semuaSiswa.filter(s => !s.inRombel).length;
  const jmlHanyaRombel = semuaSiswa.filter(s => s.sumber === 'rombel').length;
  const jmlDupNisn = semuaSiswa.filter(s => s.duplikatNisn).length;

  const q = bersihkan(S.siswaCari).toLowerCase();
  const tampil = semuaSiswa.filter(s => {
    if (S.siswaKelas !== 'ALL' && s.namaKelas !== S.siswaKelas) return false;
    if (S.siswaJk !== 'ALL' && s.jk !== S.siswaJk) return false;
    if (S.siswaStatus === 'IN_ROMBEL' && !s.inRombel) return false;
    if (S.siswaStatus === 'NOT_IN_ROMBEL' && s.inRombel) return false;
    if (q && !s.nama.toLowerCase().includes(q) && !(s.nisn || '').toLowerCase().includes(q) && !(s.nis || '').toLowerCase().includes(q)) return false;
    return true;
  });

  const kpi = h('div', { class: 'kpi-grid' },
    h('div', { class: 'kpi-card' },
      h('div', {}, h('div', { class: 'kpi-label' }, 'Total Siswa'), h('div', { class: 'kpi-val' }, String(semuaSiswa.length)), h('div', { class: 'kpi-sub' }, 'Tersebar di ' + kelasListUnik.length + ' kelas')),
      h('div', { class: 'kpi-icon blue' }, ikon('users'))
    ),
    h('div', { class: 'kpi-card' },
      h('div', {}, h('div', { class: 'kpi-label' }, 'Laki-Laki / Perempuan'), h('div', { class: 'kpi-val' }, jmlL + ' / ' + jmlP), h('div', { class: 'kpi-sub' }, (semuaSiswa.length - jmlL - jmlP) ? ((semuaSiswa.length - jmlL - jmlP) + ' belum ada L/P') : 'Data jenis kelamin lengkap')),
      h('div', { class: 'kpi-icon teal' }, ikon('user-check'))
    ),
    h('div', { class: 'kpi-card' },
      h('div', {}, h('div', { class: 'kpi-label' }, 'Sinkron Rombel'), h('div', { class: 'kpi-val' }, String(semuaSiswa.filter(s => s.inRombel).length)), h('div', { class: 'kpi-sub' }, jmlBelumRombel ? (jmlBelumRombel + ' belum masuk Master Rombel') : 'Semua terhubung ke e-Rapor')),
      h('div', { class: 'kpi-icon ' + (jmlBelumRombel ? 'amber' : 'ok') }, ikon('link'))
    ),
    h('div', { class: 'kpi-card' },
      h('div', {}, h('div', { class: 'kpi-label' }, 'Validasi NISN'), h('div', { class: 'kpi-val' }, jmlDupNisn ? (jmlDupNisn + ' Ganda') : 'Aman'), h('div', { class: 'kpi-sub' }, semuaSiswa.filter(s => !s.nisn).length + ' siswa tanpa NISN')),
      h('div', { class: 'kpi-icon ' + (jmlDupNisn ? 'amber' : 'ok') }, ikon('shield-check'))
    )
  );

  const sinkronKeSiswaRef = async () => {
    const dariRombel = semuaSiswa.filter(s => s.sumber === 'rombel');
    if (!dariRombel.length){ toast('Semua siswa rombel sudah tercatat di tabel referensi siswa.'); return; }
    await aman(async () => {
      if (!S.siswaRef.length){
        await store.simpanSiswaRef(dariRombel.map(item => ({
          nama: item.nama, nis: item.nis, nisn: item.nisn, jk: item.jk, tingkat: item.tingkat, namaKelas: item.namaKelas
        })));
      } else {
        await Promise.all(dariRombel.map(item => store.tambahSiswaRef({
          nama: item.nama, nis: item.nis, nisn: item.nisn, jk: item.jk, tingkat: item.tingkat, namaKelas: item.namaKelas
        })));
      }
      S.siswaRef = await store.daftarSiswaRef();
      render();
      toast(dariRombel.length + ' siswa dari Master Rombel disinkronkan ke database Siswa Referensi.');
    }, 'Sinkronisasi gagal:');
  };

  app.append(
    kpi,
    h('div', { class: 'card' },
      h('div', { class: 'card-head' },
        h('div', {},
          h('h2', {}, 'Direktori Peserta Didik (' + tampil.length + ' dari ' + semuaSiswa.length + ' siswa)'),
          h('p', { class: 'hint', style: 'margin:0' }, 'Klik nama siswa atau tombol Nilai untuk melihat profil lengkap & rekap nilai semua mata pelajaran.')
        ),
        h('div', { class: 'row' },
          operator ? h('button', { class: 'sm primary', onclick: () => bukaModalSiswaForm(null, kelasListUnik) }, ikon('user-plus'), 'Tambah Siswa') : null,
          operator ? h('button', { class: 'sm', onclick: bukaModalDapodik }, ikon('plug-zap'), 'Tarik dari Dapodik') : null,
          (operator && jmlHanyaRombel > 0) ? h('button', { class: 'sm', onclick: sinkronKeSiswaRef }, ikon('refresh-ccw'), 'Sinkronkan ' + jmlHanyaRombel + ' Siswa ke DB') : null,
          operator ? h('button', { class: 'sm', onclick: () => pilihFileTunggal(unggahReferensiSekolah) }, ikon('upload'), 'Impor Siswa (.xlsx)') : null,
          h('button', { class: 'sm', onclick: () => eksporSiswaExcel(tampil) }, ikon('download'), 'Ekspor Excel')
        )
      ),
      h('div', { class: 'progres-toolbar' },
        h('div', { class: 'row', style: 'gap:8px' },
          h('input', {
            id: 'search-siswa',
            type: 'text',
            class: 'progres-search',
            placeholder: 'Cari nama, NIS, atau NISN…',
            value: S.siswaCari,
            oninput: (e) => { S.siswaCari = e.target.value; renderKeepFocus('search-siswa'); }
          }),
          h('select', { style: 'width:auto;padding:6.5px 10px;font-size:12.5px', onchange: (e) => { S.siswaKelas = e.target.value; render(); } },
            h('option', { value: 'ALL', selected: S.siswaKelas === 'ALL' }, 'Semua Kelas'),
            kelasListUnik.map(k => h('option', { value: k, selected: S.siswaKelas === k }, k))
          ),
          h('select', { style: 'width:auto;padding:6.5px 10px;font-size:12.5px', onchange: (e) => { S.siswaJk = e.target.value; render(); } },
            h('option', { value: 'ALL', selected: S.siswaJk === 'ALL' }, 'L & P'),
            h('option', { value: 'L', selected: S.siswaJk === 'L' }, 'Laki-laki (L)'),
            h('option', { value: 'P', selected: S.siswaJk === 'P' }, 'Perempuan (P)')
          )
        ),
        h('div', { class: 'chips' }, [
          ['ALL', 'Semua'],
          ['IN_ROMBEL', 'Di Master Rombel'],
          ['NOT_IN_ROMBEL', 'Belum di Rombel']
        ].map(([v, lbl]) => h('button', {
          type: 'button', class: 'chip', style: 'padding:5px 11px;font-size:12px',
          'aria-pressed': S.siswaStatus === v,
          onclick: () => { S.siswaStatus = v; render(); }
        }, lbl)))
      ),
      tampil.length
        ? h('div', { class: 'tpwrap' }, h('table', { class: 'tbl-compact' },
            h('thead', {}, h('tr', {},
              h('th', {}, 'No'),
              h('th', {}, 'Nama Siswa'),
              h('th', {}, 'NIS'),
              h('th', {}, 'NISN'),
              h('th', { style: 'text-align:center' }, 'L/P'),
              h('th', {}, 'Kelas'),
              h('th', {}, 'Status e-Rapor'),
              h('th', { style: 'text-align:center' }, 'Aksi')
            )),
            h('tbody', {}, tampil.map((s, idx) => h('tr', {},
              h('td', { class: 'n' }, idx + 1),
              h('td', { style: 'font-weight:600;cursor:pointer;color:var(--brand)', onclick: () => bukaDetailSiswa(s) }, s.nama),
              h('td', { class: 'status' }, s.nis || '-'),
              h('td', { class: 'status' },
                s.nisn || '-',
                s.duplikatNisn ? h('span', { class: 'badge err', style: 'margin-left:6px' }, 'Ganda') : null
              ),
              h('td', { style: 'text-align:center' }, s.jk ? h('span', { class: 'badge ' + (s.jk === 'L' ? 'tag' : 'warn') }, s.jk) : h('span', { class: 'status' }, '-')),
              h('td', {}, h('span', { class: 'badge wait' }, s.namaKelas || ('Kelas ' + s.tingkat))),
              h('td', {}, s.inRombel
                ? h('span', { class: 'badge ok' }, 'Siap Nilai')
                : h('span', { class: 'badge warn' }, 'Belum di Master Rombel')),
              h('td', { style: 'text-align:center' }, h('div', { class: 'row', style: 'justify-content:center;gap:4px;flex-wrap:nowrap' },
                h('button', { class: 'sm', title: 'Lihat profil & nilai semua mapel', onclick: () => bukaDetailSiswa(s) }, ikon('eye'), 'Nilai'),
                (operator && s.refId) ? h('button', { class: 'sm ghost', title: 'Edit biodata siswa', onclick: () => bukaModalSiswaForm(s, kelasListUnik) }, ikon('pencil')) : null,
                (operator && s.refId) ? h('button', { class: 'sm ghost danger', title: 'Hapus dari referensi siswa', onclick: async () => {
                  if (!confirm('Hapus siswa "' + s.nama + '" dari Data Siswa Referensi?')) return;
                  await aman(async () => {
                    await store.hapusSiswaRef(s.refId);
                    S.siswaRef = await store.daftarSiswaRef();
                    render();
                    toast('Siswa dihapus dari referensi.');
                  });
                } }, ikon('trash-2')) : null
              ))
            )))
          ))
        : h('p', { class: 'empty' }, 'Belum ada data siswa yang cocok dengan filter saat ini.')
    )
  );
}

function bukaModalSiswaForm(siswa, kelasList){
  const isEdit = !!siswa;
  const inpNama = h('input', { type: 'text', value: siswa ? siswa.nama : '', placeholder: 'Nama lengkap sesuai Dapodik' });
  const inpNis = h('input', { type: 'text', value: siswa ? siswa.nis : '', placeholder: 'NIS sekolah' });
  const inpNisn = h('input', { type: 'text', value: siswa ? siswa.nisn : '', placeholder: '10 digit NISN' });
  const selJk = h('select', {},
    h('option', { value: 'L', selected: siswa && siswa.jk === 'L' }, 'Laki-laki (L)'),
    h('option', { value: 'P', selected: siswa && siswa.jk === 'P' }, 'Perempuan (P)'),
    h('option', { value: '', selected: !siswa || !siswa.jk }, '(Kosong)')
  );
  const opsiKelas = kelasList.length ? kelasList : ['KELAS 7', 'KELAS 8', 'KELAS 9 A', 'KELAS 9 B'];
  const selKelas = h('select', {}, opsiKelas.map(k => h('option', { value: k, selected: siswa && siswa.namaKelas === k }, k)));

  const btnSimpan = h('button', { type: 'button', class: 'primary' }, ikon('check'), isEdit ? 'Simpan Perubahan' : 'Tambah Siswa');
  const modal = bukaModal(isEdit ? 'Edit Data Siswa' : 'Tambah Siswa Baru', [
    h('div', { style: 'margin-bottom:12px' }, h('label', { class: 'f' }, 'Nama Lengkap'), inpNama),
    h('div', { class: 'grid2', style: 'margin-bottom:12px' },
      h('div', {}, h('label', { class: 'f' }, 'NIS'), inpNis),
      h('div', {}, h('label', { class: 'f' }, 'NISN'), inpNisn),
      h('div', {}, h('label', { class: 'f' }, 'Jenis Kelamin'), selJk),
      h('div', {}, h('label', { class: 'f' }, 'Kelas / Rombel'), selKelas)
    )
  ], [
    h('button', { type: 'button', onclick: () => modal.close() }, 'Batal'),
    btnSimpan
  ]);

  btnSimpan.onclick = async () => {
    if (!bersihkan(inpNama.value)){ toast('Nama siswa wajib diisi.', true); return; }
    btnSimpan.disabled = true;
    await aman(async () => {
      const payload = {
        id: siswa ? siswa.refId : undefined,
        nama: inpNama.value,
        nis: inpNis.value,
        nisn: inpNisn.value,
        jk: selJk.value,
        tingkat: deteksiTingkat(selKelas.value),
        namaKelas: selKelas.value
      };
      if (isEdit) await store.ubahSiswaRef(payload);
      else await store.tambahSiswaRef(payload);
      S.siswaRef = await store.daftarSiswaRef();
      modal.close();
      render();
      toast(isEdit ? 'Data siswa diperbarui.' : 'Siswa baru ditambahkan.');
    }, 'Gagal menyimpan siswa:');
    btnSimpan.disabled = false;
  };
}

function eksporSiswaExcel(list){
  if (!list.length){ toast('Tidak ada data siswa untuk diekspor.', true); return; }
  if (!window.XLSX){ toast('Pustaka Excel belum termuat.', true); return; }
  const rows = list.map((s, i) => ({
    No: i + 1,
    Nama: s.nama,
    NIS: s.nis || '',
    NISN: s.nisn || '',
    JK: s.jk || '',
    Tingkat: s.tingkat,
    Kelas: s.namaKelas,
    Status_Master_Rombel: s.inRombel ? 'Terdaftar' : 'Belum'
  }));
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Data Siswa');
  XLSX.writeFile(wb, 'data_siswa_smpn5rumbia_' + new Date().toISOString().slice(0, 10) + '.xlsx');
  toast(rows.length + ' data siswa berhasil diekspor ke Excel.');
}

function ambilRekapNilaiSiswa(siswa, rombel){
  if (!rombel) return [];
  const relMapel = S.mapel.filter(m => rombelRelevanUntukMapel(m).some(x => x.id === rombel.id));
  return relMapel.map(m => {
    const tpCocok = (S.adminTpSemua || []).filter(t => t.mapel_id === m.id && t.tingkat === rombel.tingkat && t.semester === rombel.semester && bersihkan(t.teks));
    const entry = (S.adminNilaiSemua || []).find(x => x.mapel.id === m.id && x.rombel.id === rombel.id);
    const data = entry ? entry.data : { nilai_map: {}, tp_meta: null };
    const tpMeta = resolveTpMeta(m, rombel, tpCocok, data);
    const nm = data.nilai_map || {};
    const rec = (siswa.pesertaId && nm[siswa.pesertaId]) || (siswa.nisn && nm[siswa.nisn]) || { nilai: '', tp: {} };
    const valid = cekValidasiSiswa(rec, tpMeta);
    const desc = buatDeskripsiRapor(rec, tpMeta);
    const guru = cariGuruPengampu(m.nama, rombel.nama_kelas) || '-';
    return { mapel: m, guru, rec, tpMeta, valid, desc };
  });
}

function bukaDetailSiswa(siswa){
  const rombel = siswa.rombel || S.rombelList.find(r => normKelas(r.nama_kelas) === normKelas(siswa.namaKelas));
  const rekap = ambilRekapNilaiSiswa(siswa, rombel);
  const nilaiTerisi = rekap.filter(x => x.rec && x.rec.nilai !== '' && x.rec.nilai != null && !isNaN(+x.rec.nilai));
  const avg = nilaiTerisi.length ? (nilaiTerisi.reduce((a, b) => a + (+b.rec.nilai), 0) / nilaiTerisi.length).toFixed(1) : '-';

  const B = LS.get('demo_biodata', null);
  const bio = (B && Array.isArray(B.rows))
    ? B.rows.find(r => (siswa.nisn && bersihkan(r.nisn) === bersihkan(siswa.nisn)) || normNama(r.nama) === normNama(siswa.nama))
    : null;

  const bioSection = bio ? h('details', { style: 'margin-bottom:12px;border:1px solid var(--line);border-radius:10px;padding:10px 12px;background:var(--bg-subtle)' },
    h('summary', { style: 'cursor:pointer;font-weight:700;font-size:13px;color:var(--brand)' }, 'Biodata Lengkap Siswa (Dari Dapodik)'),
    h('div', { style: 'display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:6px 14px;margin-top:10px;font-size:12.5px' },
      [
        ['Tempat, Tgl Lahir', [bio.tempat_lahir, bio.tanggal_lahir].filter(Boolean).join(', ')],
        ['NIK', bio.nik],
        ['Agama', bio.agama_id_str],
        ['No. HP', bio.nomor_telepon_seluler],
        ['Alamat', [bio.alamat_jalan, bio.rt ? ('RT ' + bio.rt) : '', bio.rw ? ('RW ' + bio.rw) : '', bio.desa_kelurahan, bio.kecamatan].filter(Boolean).join(', ')],
        ['Nama Ayah', [bio.nama_ayah, bio.pekerjaan_ayah_id_str ? '(' + bio.pekerjaan_ayah_id_str + ')' : ''].filter(Boolean).join(' ')],
        ['Nama Ibu', [bio.nama_ibu, bio.pekerjaan_ibu_id_str ? '(' + bio.pekerjaan_ibu_id_str + ')' : ''].filter(Boolean).join(' ')],
        ['Nama Wali', [bio.nama_wali, bio.pekerjaan_wali_id_str ? '(' + bio.pekerjaan_wali_id_str + ')' : ''].filter(Boolean).join(' ')],
        ['Sekolah Asal', bio.sekolah_asal],
        ['Tanggal Masuk', bio.tanggal_masuk_sekolah]
      ].map(([lbl, val]) => h('div', {}, h('span', { style: 'color:var(--muted)' }, lbl + ': '), h('b', {}, val || '-')))
    )
  ) : null;

  const body = [
    h('div', { class: 'stats-strip' },
      h('span', { class: 'stat-pill' }, 'Kelas: ', h('b', {}, siswa.namaKelas || '-')),
      h('span', { class: 'stat-pill' }, 'NIS / NISN: ', h('b', {}, (siswa.nis || '-') + ' / ' + (siswa.nisn || '-'))),
      h('span', { class: 'stat-pill' }, 'L/P: ', h('b', {}, siswa.jk || '-')),
      h('span', { class: 'stat-pill' }, 'Mapel Ternilai: ', h('b', {}, nilaiTerisi.length + '/' + rekap.length)),
      h('span', { class: 'stat-pill' }, 'Rata-rata: ', h('b', {}, avg))
    ),
    bioSection,
    rekap.length
      ? h('div', { class: 'tpwrap', style: 'max-height:52vh' }, h('table', { class: 'tbl-compact' },
          h('thead', {}, h('tr', {},
            h('th', {}, 'No'),
            h('th', {}, 'Mata Pelajaran'),
            h('th', { style: 'text-align:center' }, 'Nilai'),
            h('th', {}, 'Status'),
            h('th', {}, 'Deskripsi Capaian Kompetensi')
          )),
          h('tbody', {}, rekap.map((item, idx) => h('tr', {},
            h('td', { class: 'n' }, idx + 1),
            h('td', {}, h('div', { style: 'font-weight:600' }, item.mapel.nama), h('span', { class: 'sub-muted' }, 'Guru: ' + item.guru)),
            h('td', { style: 'text-align:center;font-weight:800;font-size:14px' }, item.rec && item.rec.nilai !== '' ? item.rec.nilai : '-'),
            h('td', {}, h('span', { class: 'badge ' + (item.valid.ok ? 'ok' : (item.valid.kosong ? 'wait' : 'err')) }, item.valid.teks)),
            h('td', { style: 'font-size:12px;line-height:1.45;min-width:240px' }, item.desc.ringkas)
          )))
        ))
      : h('p', { class: 'empty' }, 'Siswa ini belum terhubung ke data Master Rombel e-Rapor.')
  ];

  const modal = bukaModal('Detail Akademik — ' + siswa.nama, body, [
    (rombel && rekap.length) ? h('button', { type: 'button', onclick: () => { modal.close(); bukaPreviewRapor(siswa, rombel); } }, ikon('printer'), 'Preview & Cetak Rapor') : null,
    h('button', { type: 'button', class: 'primary', onclick: () => modal.close() }, 'Tutup')
  ], true);
}

/* ---------------- HALAMAN LEGER NILAI & PREVIEW RAPOR ---------------- */
function renderLeger(app){
  if (!S.rombelList.length){
    app.append(h('div', { class: 'card empty' }, h('p', {}, 'Belum ada data rombel yang dimuat.')));
    return;
  }
  if (!S.rombelList.some(r => r.id === S.legerRombelKey)){
    S.legerRombelKey = S.rombelList[0].id;
  }
  const rombel = S.rombelList.find(r => r.id === S.legerRombelKey) || S.rombelList[0];
  const relMapel = S.mapel.filter(m => rombelRelevanUntukMapel(m).some(x => x.id === rombel.id));

  // Precompute per-mapel nilai & tpMeta
  const mapelInfo = relMapel.map(m => {
    const tpCocok = (S.adminTpSemua || []).filter(t => t.mapel_id === m.id && t.tingkat === rombel.tingkat && t.semester === rombel.semester && bersihkan(t.teks));
    const entry = (S.adminNilaiSemua || []).find(x => x.mapel.id === m.id && x.rombel.id === rombel.id);
    const data = entry ? entry.data : { nilai_map: {}, tp_meta: null };
    const tpMeta = resolveTpMeta(m, rombel, tpCocok, data);
    return { mapel: m, label: m.singkat || (m.nama.length > 14 ? m.nama.slice(0, 13) + '…' : m.nama), nilaiMap: data.nilai_map || {}, tpMeta };
  });

  const rowsRaw = (rombel.siswa_list || []).map(s => {
    let total = 0, terisi = 0, valid = 0;
    const nilaiPerMapel = mapelInfo.map(mi => {
      const rec = mi.nilaiMap[s.pesertaId] || (s.nisn ? mi.nilaiMap[s.nisn] : null);
      const val = rec && rec.nilai !== '' && rec.nilai != null && !isNaN(+rec.nilai) ? +rec.nilai : null;
      const isOk = cekValidasiSiswa(rec, mi.tpMeta).ok;
      if (val != null){ total += val; terisi++; }
      if (isOk) valid++;
      return { val, isOk };
    });
    const avg = terisi ? (total / terisi) : 0;
    return { siswa: s, nilaiPerMapel, total, terisi, valid, avg, avgText: terisi ? avg.toFixed(1) : '-' };
  });

  // Hitung peringkat berdasarkan rata-rata (jika ada nilai)
  const sortedForRank = [...rowsRaw].filter(r => r.terisi > 0).sort((a, b) => b.avg - a.avg || b.total - a.total);
  const rankMap = new Map();
  sortedForRank.forEach((r, i) => rankMap.set(r.siswa.pesertaId, i + 1));

  const q = bersihkan(S.legerCari).toLowerCase();
  const rowsTampil = rowsRaw.filter(r => !q || r.siswa.nama.toLowerCase().includes(q) || (r.siswa.nisn || '').toLowerCase().includes(q));

  // Rata-rata per mapel
  const avgPerMapel = mapelInfo.map((mi, idx) => {
    const vals = rowsRaw.map(r => r.nilaiPerMapel[idx].val).filter(v => v != null);
    return vals.length ? (vals.reduce((a, b) => a + b, 0) / vals.length).toFixed(1) : '-';
  });

  const chips = h('div', { class: 'chips' }, S.rombelList.map(r => h('button', {
    class: 'chip',
    'aria-pressed': r.id === rombel.id,
    onclick: () => { S.legerRombelKey = r.id; render(); }
  }, r.nama_kelas + ' (Smt ' + r.semester + ')')));

  app.append(h('div', { class: 'card' },
    h('div', { class: 'card-head no-print' },
      chips,
      h('div', { class: 'row' },
        h('button', { class: 'sm', onclick: () => eksporLegerExcel(rombel, mapelInfo, rowsRaw, rankMap) }, ikon('file-spreadsheet'), 'Ekspor Leger (.xlsx)'),
        h('button', { class: 'sm primary', onclick: () => window.print() }, ikon('printer'), 'Cetak Leger')
      )
    ),
    h('div', { style: 'margin-bottom:10px' },
      h('h2', { style: 'margin:0' }, 'Leger Nilai — ' + rombel.nama_kelas + ' (Semester ' + rombel.semester + ')'),
      h('div', { class: 'page-sub' }, 'UPT SMP Negeri Satap 5 Rumbia • Jumlah Siswa: ' + rowsRaw.length + ' • Mata Pelajaran: ' + mapelInfo.length)
    ),
    h('div', { class: 'progres-toolbar no-print' },
      h('div', { class: 'row', style: 'gap:8px' },
        h('input', {
          id: 'search-leger',
          type: 'text', class: 'progres-search', placeholder: 'Cari siswa di leger…',
          value: S.legerCari, oninput: (e) => { S.legerCari = e.target.value; renderKeepFocus('search-leger'); }
        }),
        h('span', { class: 'status' }, 'Sorot nilai < KKTP:'),
        h('input', {
          type: 'number', min: 1, max: 100, value: S.kktp,
          style: 'width:64px;padding:5px 8px;text-align:center;font-weight:700',
          onchange: (e) => { S.kktp = Math.max(1, Math.min(100, +e.target.value || 75)); LS.set('erapor_kktp', S.kktp); render(); }
        })
      ),
      h('button', {
        type: 'button', class: 'chip', 'aria-pressed': S.legerRank,
        onclick: () => { S.legerRank = !S.legerRank; render(); }
      }, ikon('award'), 'Tampilkan Peringkat')
    ),
    rowsTampil.length
      ? h('div', { class: 'tpwrap' }, h('table', { class: 'tbl-compact' },
          h('thead', {}, h('tr', {},
            h('th', { class: 'sticky-col-1' }, 'No'),
            h('th', { class: 'sticky-col-name' }, 'Nama Siswa'),
            mapelInfo.map(mi => h('th', { style: 'text-align:center', title: mi.mapel.nama }, mi.label)),
            h('th', { style: 'text-align:center' }, 'Jml'),
            h('th', { style: 'text-align:center' }, 'Rata²'),
            S.legerRank ? h('th', { style: 'text-align:center' }, 'Rank') : null,
            h('th', { class: 'no-print', style: 'text-align:center' }, 'Rapor')
          )),
          h('tbody', {}, rowsTampil.map(r => {
            const rank = rankMap.get(r.siswa.pesertaId);
            return h('tr', {},
              h('td', { class: 'n sticky-col-1' }, r.siswa.no),
              h('td', { class: 'sticky-col-name', style: 'font-weight:600;min-width:180px' }, r.siswa.nama),
              r.nilaiPerMapel.map(cell => {
                const below = cell.val != null && cell.val < S.kktp;
                return h('td', {
                  style: 'text-align:center;font-variant-numeric:tabular-nums;' + (below ? 'color:var(--amber);font-weight:700;background:var(--amber-soft)' : (cell.val != null ? 'font-weight:600' : 'color:var(--muted)'))
                }, cell.val != null ? String(cell.val) : '—');
              }),
              h('td', { style: 'text-align:center;font-weight:700' }, r.terisi ? String(r.total) : '-'),
              h('td', { style: 'text-align:center;font-weight:800;color:var(--brand)' }, r.avgText),
              S.legerRank ? h('td', { style: 'text-align:center' }, rank ? h('span', { class: 'badge ' + (rank <= 3 ? 'ok' : 'wait') }, '#' + rank) : '-') : null,
              h('td', { class: 'no-print', style: 'text-align:center' },
                h('button', {
                  class: 'sm ghost',
                  title: 'Preview & cetak lembar rapor siswa ini',
                  onclick: () => bukaPreviewRapor({ ...r.siswa, namaKelas: rombel.nama_kelas, rombel }, rombel)
                }, ikon('file-text'))
              )
            );
          })),
          h('tfoot', {}, h('tr', { style: 'font-weight:700;background:var(--bg-subtle)' },
            h('td', { class: 'sticky-col-1' }, ''),
            h('td', { class: 'sticky-col-name' }, 'Rata-Rata Kelas'),
            avgPerMapel.map(a => h('td', { style: 'text-align:center' }, a)),
            h('td', {}, ''),
            h('td', { style: 'text-align:center' }, (() => {
              const avgs = rowsRaw.filter(r => r.terisi > 0).map(r => r.avg);
              return avgs.length ? (avgs.reduce((a, b) => a + b, 0) / avgs.length).toFixed(1) : '-';
            })()),
            S.legerRank ? h('td', {}, '') : null,
            h('td', { class: 'no-print' }, '')
          ))
        ))
      : h('p', { class: 'empty' }, 'Tidak ada siswa yang cocok dengan pencarian.')
  ));
}

function eksporLegerExcel(rombel, mapelInfo, rowsRaw, rankMap){
  if (!window.XLSX){ toast('Pustaka Excel belum termuat.', true); return; }
  const dataRows = rowsRaw.map(r => {
    const obj = { No: r.siswa.no, NISN: r.siswa.nisn || '', Nama_Siswa: r.siswa.nama };
    mapelInfo.forEach((mi, idx) => {
      const v = r.nilaiPerMapel[idx].val;
      obj[mi.mapel.nama] = v != null ? v : '';
    });
    obj.Jumlah = r.terisi ? r.total : '';
    obj.Rata_Rata = r.terisi ? +r.avg.toFixed(2) : '';
    obj.Peringkat = rankMap.get(r.siswa.pesertaId) || '';
    return obj;
  });
  const ws = XLSX.utils.json_to_sheet(dataRows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Leger ' + rombel.nama_kelas.slice(0, 20));
  XLSX.writeFile(wb, 'leger_' + rombel.nama_kelas.replace(/\s+/g, '_') + '_S' + rombel.semester + '.xlsx');
  toast('Leger nilai ' + rombel.nama_kelas + ' berhasil diekspor ke Excel.');
}

function bukaPreviewRapor(siswa, rombel){
  const rekap = ambilRekapNilaiSiswa(siswa, rombel);
  const refCocok = (S.siswaRef || []).find(sr => (siswa.nisn && bersihkan(sr.nisn) === bersihkan(siswa.nisn)) || normNama(sr.nama) === normNama(siswa.nama));
  const nis = siswa.nis || (refCocok ? refCocok.nis : '-');

  const sheet = h('div', { class: 'rapor-sheet' },
    h('div', { class: 'rapor-kop' },
      h('h3', {}, 'Laporan Hasil Belajar Peserta Didik (Preview)'),
      h('p', {}, 'UPT SMP Negeri Satap 5 Rumbia • Kabupaten Jeneponto')
    ),
    h('div', { style: 'display:grid;grid-template-columns:1fr 1fr;gap:6px 18px;margin-bottom:14px;font-size:12.5px' },
      h('div', {}, h('b', {}, 'Nama Peserta Didik: '), siswa.nama),
      h('div', {}, h('b', {}, 'Kelas / Rombel: '), rombel.nama_kelas),
      h('div', {}, h('b', {}, 'NIS / NISN: '), (nis || '-') + ' / ' + (siswa.nisn || '-')),
      h('div', {}, h('b', {}, 'Semester: '), rombel.semester === 1 ? '1 (Ganjil)' : '2 (Genap)')
    ),
    h('table', {},
      h('thead', {}, h('tr', {},
        h('th', { style: 'width:38px;text-align:center' }, 'No'),
        h('th', { style: 'width:220px' }, 'Mata Pelajaran'),
        h('th', { style: 'width:70px;text-align:center' }, 'Nilai'),
        h('th', {}, 'Capaian Kompetensi')
      )),
      h('tbody', {}, rekap.map((item, idx) => h('tr', {},
        h('td', { style: 'text-align:center' }, idx + 1),
        h('td', { style: 'font-weight:600' }, item.mapel.nama),
        h('td', { style: 'text-align:center;font-weight:700' }, item.rec && item.rec.nilai !== '' ? item.rec.nilai : '-'),
        h('td', { style: 'line-height:1.5' }, item.desc.ringkas)
      )))
    ),
    h('p', { style: 'margin-top:12px;font-size:11.5px;color:#475569' }, 'Catatan: Dokumen ini adalah pratinjau capaian nilai & deskripsi TP dari LONTARA 5 Rumbia, UPT SMPN Satap 5 Rumbia.')
  );

  const modal = bukaModal('Preview Rapor — ' + siswa.nama, [sheet], [
    h('button', { type: 'button', onclick: () => window.print() }, ikon('printer'), 'Cetak / Simpan PDF'),
    h('button', { type: 'button', class: 'primary', onclick: () => modal.close() }, 'Tutup')
  ], true);
}

/* ---------------- MULAI ---------------- */
function muatSkrip(src){
  return new Promise((ok, gagal) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => gagal(new Error('Gagal memuat ' + src)); document.head.append(s); });
}
async function mulai(){
  const user = await store.sesi();
  if (!user) return tampilLogin();
  S.user = user; S.profil = await store.profil(user.id);
  S.mapel = await store.daftarMapel();
  S.pembelajaran = await store.daftarPembelajaran().catch(() => []);
  S.siswaRef = await store.daftarSiswaRef().catch(() => []);
  S.mapelId = S.mapel.length ? S.mapel[0].id : null;
  await muatKonteks();
  if (S.profil.role === 'operator'){
    if (!['beranda', 'progres', 'tinjau', 'rombel', 'siswa', 'bukuinduk', 'leger', 'atur'].includes(S.tab)) S.tab = 'beranda';
  } else {
    if (!['beranda', 'tp', 'nilai', 'rombel', 'siswa', 'leger'].includes(S.tab)) S.tab = 'beranda';
  }
  await muatSemuaTPAdmin();
  render();
}
(async () => {
  try {
    if (!DEMO){
      await muatSkrip('https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.45.4/dist/umd/supabase.min.js');
      sb = window.supabase.createClient(CONFIG.SUPABASE_URL, CONFIG.SUPABASE_ANON_KEY);
    }
    await mulai();
  } catch (e){ console.error(e); $('#root').replaceChildren(h('p', { class: 'msg err' }, 'Aplikasi gagal dimulai: ' + (e.message || e))); }
})();
