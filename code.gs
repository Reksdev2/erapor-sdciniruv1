// ===== APLIKASI NILAI SD - Code.gs (Optimized Multi-Sheet Architecture) =====
const SH = {
  Users: ['username', 'password', 'role', 'kelas', 'nama'],
  Sekolah: ['kunci', 'nilai'],
  Guru: ['username', 'nama', 'nip', 'jabatan', 'kontak'],
  Siswa: ['nisn', 'nipd', 'nama', 'jk', 'tempat_lahir', 'tgl_lahir', 'agama', 'kelas', 'nama_ayah', 'nama_ibu', 'alamat'],
  TP: ['kelas', 'mapel', 'kode', 'deskripsi'],
  Nilai_Harian: ['kelas', 'mapel', 'nisn', 'kode', 'nilai'],
  Nilai_STS: ['kelas', 'mapel', 'nisn', 'nilai'],
  Nilai_SAS: ['kelas', 'mapel', 'nisn', 'nilai'],
  Status_TP: ['kelas', 'mapel', 'nisn', 'kode', 'status'],
  Absensi: ['kelas', 'nisn', 'sakit', 'izin', 'alpa'],
  Catatan: ['kelas', 'nisn', 'catatan'],
  Kokurikuler: ['kelas', 'data_json']
};

const DEFAULT_CONF = {
  nama_sekolah: 'SD Negeri Harapan Bangsa',
  npsn: '',
  alamat: '',
  kepala_sekolah: '',
  nip_kepsek: '',
  tahun_ajaran: '2026/2027',
  semester: 'Ganjil',
  kkm: '70',
  kkm_bawah: '70',
  kkm_atas: '75',
  kkm_mapel: '{}',
  bobot_harian: '40',
  bobot_sts: '30',
  bobot_sas: '30',
  mapel: 'Pendidikan Pancasila,Bahasa Indonesia,Matematika,IPAS,Seni Rupa,Bahasa Inggris,PJOK,PAI,Muatan Lokal Bahasa Daerah',
  logo: '',
  kop_surat: ''
};

let _ss;
function ss() {
  if (_ss) return _ss;
  _ss = SpreadsheetApp.getActive();
  if (!_ss) {
    const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
    if (!id) throw new Error('Database belum dibuat. Jalankan fungsi setup di editor Apps Script.');
    _ss = SpreadsheetApp.openById(id);
  }
  return _ss;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Aplikasi Nilai SD')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ---------- util & desain sheet ----------
const hash = p => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(p || '')));

function ensureSheet(n) {
  let s = ss().getSheetByName(n);
  if (!s) {
    s = ss().insertSheet(n);
    const headers = SH[n] || [];
    if (headers.length) {
      s.getRange(1, 1, 1, headers.length).setValues([headers]);
      formatSheet(s, headers, 0, true);
    }
  }
  return s;
}

function formatSheet(s, headers, rowCount, resizeCols) {
  const colCount = headers.length;
  if (!colCount) return;
  s.setFrozenRows(1);

  const headerRange = s.getRange(1, 1, 1, colCount);
  headerRange
    .setBackground('#1e3a8a')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  if (rowCount > 0) {
    const bodyRange = s.getRange(2, 1, rowCount, colCount);
    bodyRange
      .setFontFamily('Arial')
      .setFontSize(10)
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  }

  if (resizeCols) {
    for (let c = 1; c <= colCount; c++) {
      s.autoResizeColumn(c);
      const w = s.getColumnWidth(c);
      if (w < 100) s.setColumnWidth(c, 100);
      else if (w > 320) s.setColumnWidth(c, 320);
      else s.setColumnWidth(c, w + 16);
    }
  }
}

function read(n) {
  const sheet = ss().getSheetByName(n);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const v = sheet.getDataRange().getValues();
  const h = v.shift();
  return v.map(r => {
    const o = {};
    h.forEach((k, i) => {
      o[k] = r[i] instanceof Date
        ? Utilities.formatDate(r[i], 'GMT+7', 'yyyy-MM-dd')
        : String(r[i] === undefined || r[i] === null ? '' : r[i]);
    });
    return o;
  });
}

function write(n, rows) {
  const s = ensureSheet(n);
  const headers = SH[n];
  s.clearContents();
  s.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (rows.length) {
    s.getRange(2, 1, rows.length, headers.length)
      .setNumberFormat('@')
      .setValues(rows.map(o => headers.map(k => (o[k] === undefined || o[k] === null ? '' : String(o[k])))));
  }
  formatSheet(s, headers, rows.length, false);
}

function lock(f) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try {
    return f();
  } finally {
    l.releaseLock();
  }
}

function conf() {
  const o = Object.assign({}, DEFAULT_CONF);
  read('Sekolah').forEach(r => {
    if (r.kunci) o[r.kunci] = r.nilai;
  });
  return o;
}

function resolveKkmForClassMapel(c, kelasStr, mapelName) {
  const m = String(kelasStr || '').match(/\d/);
  const tingkat = m ? Number(m[0]) : 0;
  const jenjang = (tingkat >= 1 && tingkat <= 3) ? 'bawah' : 'atas';
  const defBawah = Number(c.kkm_bawah || c.kkm || 70) || 70;
  const defAtas = Number(c.kkm_atas || c.kkm || 75) || 75;
  const defVal = jenjang === 'bawah' ? defBawah : defAtas;

  if (!mapelName || !c.kkm_mapel) return defVal;
  try {
    const km = typeof c.kkm_mapel === 'object' ? c.kkm_mapel : JSON.parse(String(c.kkm_mapel));
    const key = Object.keys(km || {}).find(k => k.trim().toLowerCase() === String(mapelName).trim().toLowerCase());
    if (!key) return defVal;
    const entry = km[key];
    if (entry && typeof entry === 'object') {
      const v = entry[jenjang];
      if (v !== '' && v != null && !isNaN(Number(v))) return Number(v);
    } else if (entry !== '' && entry != null && !isNaN(Number(entry))) {
      return Number(entry);
    }
  } catch (e) {}
  return defVal;
}

// ---------- auth & hak akses ----------
function login(u, p) {
  const uname = String(u || '').trim();
  const x = read('Users').find(r => r.username === uname && r.password === hash(p));
  if (!x) throw new Error('Username / password salah');
  const t = Utilities.getUuid();
  CacheService.getScriptCache().put(
    t,
    JSON.stringify({ username: x.username, role: x.role, kelas: x.kelas, nama: x.nama }),
    21600
  );
  return t;
}

function U(t) {
  if (!t) throw new Error('Sesi tidak ditemukan, silakan login');
  const c = CacheService.getScriptCache().get(t);
  if (!c) throw new Error('Sesi habis, silakan login ulang');
  return JSON.parse(c);
}

function adm(t) {
  const u = U(t);
  if (u.role !== 'admin') throw new Error('Khusus administrator');
  return u;
}

function wali(t) {
  const u = U(t);
  if (u.role !== 'admin' && u.role !== 'guru_kelas') throw new Error('Khusus wali kelas / admin');
  return u;
}

function kelasOk(u, k) {
  if (!k) return;
  if (u.role === 'guru_kelas' && u.kelas && String(u.kelas).toUpperCase() !== String(k).toUpperCase()) {
    throw new Error('Bukan kelas Anda');
  }
}

function mapelList(u) {
  const mStr = conf().mapel || '';
  const all = mStr ? mStr.split(',').map(s => s.trim()).filter(Boolean) : [];
  const baseAll = all.length ? all : DEFAULT_CONF.mapel.split(',');
  if (u.role === 'admin') return baseAll;
  if (u.role === 'pjok') return ['PJOK'];
  if (u.role === 'pai') return ['PAI'];
  // Guru kelas tetap diberi akses mapel kelas + PJOK & PAI sesuai ketentuan UI
  return [...new Set([...baseAll, 'PJOK', 'PAI'])];
}

function mapelOk(u, m) {
  if (!m) return;
  const allowed = mapelList(u).map(x => x.toLowerCase());
  if (!allowed.includes(String(m).trim().toLowerCase())) {
    throw new Error('Mapel tidak diizinkan untuk akun ini');
  }
}

function getKelasList(u) {
  const fromSiswa = [...new Set(read('Siswa').map(s => s.kelas).filter(Boolean))];
  const fromTP = [...new Set(read('TP').map(r => r.kelas).filter(Boolean))];
  const combined = [...new Set([...fromSiswa, ...fromTP])].sort();
  if (u.role === 'guru_kelas' && u.kelas) {
    const uk = String(u.kelas).trim().toUpperCase();
    return combined.includes(uk) ? [uk, ...combined.filter(x => x !== uk)] : [uk];
  }
  return combined.length ? combined : ['1A'];
}

function boot(t) {
  const u = U(t);
  return { user: u, conf: conf(), kelas: getKelasList(u), mapel: mapelList(u) };
}

function getSyncMeta(t) {
  U(t);
  return { conf: conf(), ts: Date.now() };
}

// ---------- siswa (import & manual) ----------
function getSiswa(t, k) {
  const u = U(t);
  kelasOk(u, k);
  return read('Siswa').filter(s => s.kelas === k);
}

function importSiswa(t, rows) {
  const u = wali(t);
  lock(() => {
    const all = read('Siswa');
    rows.forEach(r => {
      if (!r.nisn) return;
      if (u.role === 'guru_kelas' && u.kelas && String(r.kelas).toUpperCase() !== String(u.kelas).toUpperCase()) {
        return;
      }
      const i = all.findIndex(a => a.nisn === String(r.nisn));
      if (i < 0) all.push(r);
      else Object.assign(all[i], r);
    });
    write('Siswa', all);
  });
  return rows.length;
}

// ---------- tujuan pembelajaran ----------
function getTP(t, k, m) {
  const u = U(t);
  kelasOk(u, k);
  mapelOk(u, m);
  return read('TP').filter(r => r.kelas === k && r.mapel === m);
}

function saveTP(t, k, m, rows) {
  const u = U(t);
  kelasOk(u, k);
  mapelOk(u, m);
  if (new Set(rows.map(r => r.kode)).size < rows.length) {
    throw new Error('Kode TP tidak boleh kembar');
  }
  lock(() =>
    write(
      'TP',
      read('TP')
        .filter(r => !(r.kelas === k && r.mapel === m))
        .concat(rows.filter(r => r.kode).map(r => ({ kelas: k, mapel: m, kode: r.kode, deskripsi: r.deskripsi })))
    )
  );
}

// ---------- nilai terpisah per sheet (Nilai_Harian, Nilai_STS, Nilai_SAS, Status_TP) ----------
function getNilai(t, k, m) {
  const u = U(t);
  kelasOk(u, k);
  mapelOk(u, m);

  const harian = read('Nilai_Harian')
    .filter(r => r.kelas === k && r.mapel === m)
    .map(r => ({ nisn: r.nisn, jenis: 'H', kode: r.kode, nilai: r.nilai }));

  const sts = read('Nilai_STS')
    .filter(r => r.kelas === k && r.mapel === m)
    .map(r => ({ nisn: r.nisn, jenis: 'STS', kode: '', nilai: r.nilai }));

  const sas = read('Nilai_SAS')
    .filter(r => r.kelas === k && r.mapel === m)
    .map(r => ({ nisn: r.nisn, jenis: 'SAS', kode: '', nilai: r.nilai }));

  const status = read('Status_TP')
    .filter(r => r.kelas === k && r.mapel === m)
    .map(r => ({ nisn: r.nisn, jenis: 'STATUS', kode: r.kode, nilai: r.status }));

  return {
    siswa: read('Siswa').filter(s => s.kelas === k),
    tp: read('TP').filter(r => r.kelas === k && r.mapel === m),
    nilai: [...harian, ...sts, ...sas, ...status]
  };
}

function upsertSheetRows(sheetName, kelas, mapel, items, keyFn, buildRowFn) {
  if (!items.length) return;
  const all = read(sheetName);
  const idx = {};
  all.forEach((r, i) => {
    if (r.kelas === kelas && r.mapel === mapel) {
      idx[keyFn(r)] = i;
    }
  });
  items.forEach(it => {
    const rowObj = buildRowFn(it);
    const key = keyFn(rowObj);
    const pos = idx[key];
    if (pos === undefined) {
      idx[key] = all.length;
      all.push(rowObj);
    } else {
      all[pos] = rowObj;
    }
  });
  write(sheetName, all);
}

function saveNilai(t, k, m, items) {
  const u = U(t);
  kelasOk(u, k);
  mapelOk(u, m);
  if (!Array.isArray(items) || !items.length) return;

  const hItems = items.filter(it => it.jenis === 'H');
  const stsItems = items.filter(it => it.jenis === 'STS');
  const sasItems = items.filter(it => it.jenis === 'SAS');
  const stItems = items.filter(it => it.jenis === 'STATUS');

  lock(() => {
    if (hItems.length) {
      upsertSheetRows(
        'Nilai_Harian', k, m, hItems,
        r => r.nisn + '|' + r.kode,
        it => ({ kelas: k, mapel: m, nisn: String(it.nisn), kode: String(it.kode || ''), nilai: String(it.nilai ?? '') })
      );
    }
    if (stsItems.length) {
      upsertSheetRows(
        'Nilai_STS', k, m, stsItems,
        r => r.nisn,
        it => ({ kelas: k, mapel: m, nisn: String(it.nisn), nilai: String(it.nilai ?? '') })
      );
    }
    if (sasItems.length) {
      upsertSheetRows(
        'Nilai_SAS', k, m, sasItems,
        r => r.nisn,
        it => ({ kelas: k, mapel: m, nisn: String(it.nisn), nilai: String(it.nilai ?? '') })
      );
    }
    if (stItems.length) {
      upsertSheetRows(
        'Status_TP', k, m, stItems,
        r => r.nisn + '|' + r.kode,
        it => ({ kelas: k, mapel: m, nisn: String(it.nisn), kode: String(it.kode || ''), status: String(it.nilai ?? '') })
      );
    }
  });
}

function hitung(siswa, tp, hRows, stsRows, sasRows, stRows, c, kelasStr, mapelName) {
  const bh = +(c.bobot_harian || 40);
  const bs = +(c.bobot_sts || 30);
  const ba = +(c.bobot_sas || 30);
  const kkm = resolveKkmForClassMapel(c, kelasStr, mapelName);

  const idxH = {};
  hRows.forEach(r => { idxH[r.nisn + '|' + r.kode] = r.nilai; });
  const idxSts = {};
  stsRows.forEach(r => { idxSts[r.nisn] = r.nilai; });
  const idxSas = {};
  sasRows.forEach(r => { idxSas[r.nisn] = r.nilai; });
  const idxSt = {};
  stRows.forEach(r => { idxSt[r.nisn + '|' + r.kode] = r.status; });

  return siswa.map(s => {
    const rawTps = tp.map(p => {
      const v = idxH[s.nisn + '|' + p.kode];
      return {
        kode: p.kode,
        deskripsi: p.deskripsi || '',
        n: (v === undefined || v === '') ? null : +v,
        savedSt: idxSt[s.nisn + '|' + p.kode]
      };
    });

    const filledScores = rawTps.filter(x => x.n != null && !isNaN(x.n)).map(x => x.n);
    const hasFilled = filledScores.length > 0;
    const minN = hasFilled ? Math.min.apply(null, filledScores) : null;
    const maxN = hasFilled ? Math.max.apply(null, filledScores) : null;
    const hasSpread = hasFilled && filledScores.length > 1 && minN < maxN;

    const tps = rawTps.map(x => {
      let autoSt = '';
      if (x.n != null && !isNaN(x.n)) {
        if (x.n < kkm) autoSt = 'R';
        else if (hasSpread && x.n === minN) autoSt = 'R';
        else autoSt = 'T';
      }
      const st = x.savedSt !== undefined && x.savedSt !== '' ? x.savedSt : autoSt;
      return {
        kode: x.kode,
        deskripsi: x.deskripsi,
        n: x.n,
        autoSt,
        st,
        isLowest: hasFilled && x.n != null && x.n === minN
      };
    });

    const h = hasFilled ? filledScores.reduce((a, b) => a + b, 0) / filledScores.length : null;
    const rawSts = idxSts[s.nisn];
    const rawSas = idxSas[s.nisn];
    const sts = (rawSts === undefined || rawSts === '') ? null : +rawSts;
    const sas = (rawSas === undefined || rawSas === '') ? null : +rawSas;

    const totalBobot = (bh + bs + ba) || 100;
    const na = (h == null && sts == null && sas == null)
      ? null
      : Math.round(((h || 0) * bh + (sts || 0) * bs + (sas || 0) * ba) / totalBobot);

    return {
      nisn: s.nisn,
      nama: s.nama,
      tps,
      minN,
      h: h == null ? null : Math.round(h),
      sts,
      sas,
      na
    };
  });
}

function akhir(t, k, m) {
  const u = U(t);
  kelasOk(u, k);
  mapelOk(u, m);
  const c = conf();
  const tp = read('TP').filter(r => r.kelas === k && r.mapel === m);
  return {
    tp,
    kkm: resolveKkmForClassMapel(c, k, m),
    rows: hitung(
      read('Siswa').filter(s => s.kelas === k),
      tp,
      read('Nilai_Harian').filter(r => r.kelas === k && r.mapel === m),
      read('Nilai_STS').filter(r => r.kelas === k && r.mapel === m),
      read('Nilai_SAS').filter(r => r.kelas === k && r.mapel === m),
      read('Status_TP').filter(r => r.kelas === k && r.mapel === m),
      c, k, m
    )
  };
}

// ---------- absensi, catatan wali kelas & kokurikuler ----------
function getKV(t, sh, k) {
  const u = wali(t);
  kelasOk(u, k);
  if (sh === 'Kokurikuler') {
    const row = read('Kokurikuler').find(r => r.kelas === k);
    return row ? [{ nisn: '__KOKURIKULER_META__', catatan: row.data_json || '{}' }] : [];
  }
  return read(sh).filter(r => r.kelas === k);
}

function saveKV(t, sh, k, rows) {
  const u = wali(t);
  kelasOk(u, k);
  if (!['Absensi', 'Catatan', 'Kokurikuler'].includes(sh)) throw new Error('Sheet tidak valid');

  if (sh === 'Kokurikuler') {
    const meta = (rows || []).find(r => r.nisn === '__KOKURIKULER_META__');
    const jsonStr = meta ? String(meta.catatan || '{}') : '{}';
    lock(() => {
      const all = read('Kokurikuler').filter(r => r.kelas !== k);
      all.push({ kelas: k, data_json: jsonStr });
      write('Kokurikuler', all);
    });
    return;
  }

  lock(() =>
    write(
      sh,
      read(sh)
        .filter(r => r.kelas !== k)
        .concat(rows.map(r => Object.assign({}, r, { kelas: k })))
    )
  );
}

// ---------- ranking & leger nilai ----------
function rekap(t, k) {
  const u = wali(t);
  kelasOk(u, k);
  const c = conf();
  const ms = (c.mapel || '').split(',').map(s => s.trim()).filter(Boolean);
  const S = read('Siswa').filter(s => s.kelas === k);
  const T = read('TP').filter(r => r.kelas === k);
  const NH = read('Nilai_Harian').filter(r => r.kelas === k);
  const NSTS = read('Nilai_STS').filter(r => r.kelas === k);
  const NSAS = read('Nilai_SAS').filter(r => r.kelas === k);
  const NST = read('Status_TP').filter(r => r.kelas === k);

  const A = {};
  S.forEach(s => (A[s.nisn] = { nisn: s.nisn, nipd: s.nipd || '', nama: s.nama, jk: s.jk || '', m: {}, detail: {}, jml: 0, n: 0 }));

  ms.forEach(m =>
    hitung(
      S,
      T.filter(x => x.mapel === m),
      NH.filter(x => x.mapel === m),
      NSTS.filter(x => x.mapel === m),
      NSAS.filter(x => x.mapel === m),
      NST.filter(x => x.mapel === m),
      c, k, m
    ).forEach(r => {
      A[r.nisn].detail[m] = { h: r.h, sts: r.sts, sas: r.sas, na: r.na };
      if (r.na != null) {
        A[r.nisn].m[m] = r.na;
        A[r.nisn].jml += r.na;
        A[r.nisn].n++;
      }
    })
  );

  const L = Object.values(A)
    .map(a => {
      a.rata = a.n ? Math.round((a.jml / a.n) * 100) / 100 : 0;
      return a;
    })
    .sort((a, b) => b.jml - a.jml);

  L.forEach((a, i) => (a.rank = i > 0 && a.jml === L[i - 1].jml ? L[i - 1].rank : i + 1));
  return { mapel: ms, rows: L };
}

function getLeger(t, k) {
  const u = U(t);
  kelasOk(u, k);
  const c = conf();
  const allMapel = (c.mapel || DEFAULT_CONF.mapel).split(',').map(s => s.trim()).filter(Boolean);
  const allowedMapel = mapelList(u);
  const ms = u.role === 'admin' ? allMapel : allMapel.filter(m => allowedMapel.includes(m));
  const finalMs = ms.length ? ms : allowedMapel;

  const S = read('Siswa').filter(s => s.kelas === k);
  const T = read('TP').filter(r => r.kelas === k);
  const NH = read('Nilai_Harian').filter(r => r.kelas === k);
  const NSTS = read('Nilai_STS').filter(r => r.kelas === k);
  const NSAS = read('Nilai_SAS').filter(r => r.kelas === k);
  const NST = read('Status_TP').filter(r => r.kelas === k);
  const absRows = read('Absensi').filter(r => r.kelas === k);
  const catRows = read('Catatan').filter(r => r.kelas === k);

  const absMap = {};
  absRows.forEach(r => {
    absMap[r.nisn] = { sakit: +(r.sakit || 0), izin: +(r.izin || 0), alpa: +(r.alpa || 0) };
  });
  const catMap = {};
  catRows.forEach(r => { catMap[r.nisn] = r.catatan || ''; });

  const A = {};
  S.forEach(s => {
    A[s.nisn] = {
      nisn: s.nisn,
      nipd: s.nipd || '',
      nama: s.nama,
      jk: s.jk || '',
      mapelScores: {},
      jml: 0,
      n: 0,
      absen: absMap[s.nisn] || { sakit: 0, izin: 0, alpa: 0 },
      catatan: catMap[s.nisn] || ''
    };
  });

  finalMs.forEach(m => {
    hitung(
      S,
      T.filter(x => x.mapel === m),
      NH.filter(x => x.mapel === m),
      NSTS.filter(x => x.mapel === m),
      NSAS.filter(x => x.mapel === m),
      NST.filter(x => x.mapel === m),
      c, k, m
    ).forEach(r => {
      A[r.nisn].mapelScores[m] = { h: r.h, sts: r.sts, sas: r.sas, na: r.na };
      if (r.na != null) {
        A[r.nisn].jml += r.na;
        A[r.nisn].n++;
      }
    });
  });

  const rows = Object.values(A)
    .map(a => {
      a.rata = a.n ? Math.round((a.jml / a.n) * 100) / 100 : 0;
      return a;
    })
    .sort((a, b) => b.jml - a.jml || a.nama.localeCompare(b.nama));

  rows.forEach((a, i) => {
    a.rank = i > 0 && a.jml === rows[i - 1].jml ? rows[i - 1].rank : i + 1;
  });

  return { kelas: k, mapel: finalMs, rows, conf: c };
}

// ---------- data sekolah, guru, pengguna ----------
function saveConf(t, o) {
  const u = U(t);
  if (String(o.logo || '').length > 38000) throw new Error('Logo terlalu besar');
  if (String(o.kop_surat || '').length > 48000) {
    throw new Error('Data gambar KOP surat melebihi batas sel Google Sheets (maks. 50.000 karakter).');
  }

  lock(() => {
    const existing = conf();
    let targetObj = o;
    // Non-admin hanya boleh mengubah pengaturan KKM yang tersinkron
    if (u.role !== 'admin') {
      targetObj = Object.assign({}, existing, {
        kkm: o.kkm !== undefined ? o.kkm : existing.kkm,
        kkm_bawah: o.kkm_bawah !== undefined ? o.kkm_bawah : existing.kkm_bawah,
        kkm_atas: o.kkm_atas !== undefined ? o.kkm_atas : existing.kkm_atas,
        kkm_mapel: o.kkm_mapel !== undefined ? o.kkm_mapel : existing.kkm_mapel
      });
    }
    write(
      'Sekolah',
      Object.keys(targetObj).map(k => ({ kunci: k, nilai: targetObj[k] }))
    );
  });
}

function getGuru(t) {
  const u = U(t);
  return u.role === 'admin' ? read('Guru') : read('Guru').filter(g => g.username === u.username);
}

function saveGuru(t, g) {
  const u = U(t);
  if (u.role !== 'admin') g.username = u.username;
  lock(() => {
    const a = read('Guru');
    const i = a.findIndex(x => x.username === g.username);
    if (i < 0) a.push(g);
    else a[i] = g;
    write('Guru', a);
  });
}

function getUsers(t) {
  adm(t);
  return read('Users').map(u => ({ username: u.username, role: u.role, kelas: u.kelas, nama: u.nama }));
}

function saveUser(t, x) {
  adm(t);
  if (!x.username) throw new Error('Username wajib diisi');
  lock(() => {
    const a = read('Users');
    const i = a.findIndex(r => r.username === x.username);
    const o = {
      username: x.username,
      role: x.role || 'guru_kelas',
      kelas: (x.kelas || '').replace(/kelas\s*/i, '').trim().toUpperCase(),
      nama: x.nama || x.username,
      password: x.password ? hash(x.password) : (i >= 0 ? a[i].password : hash('123456'))
    };
    if (i < 0) a.push(o);
    else a[i] = o;
    write('Users', a);
  });
}

function deleteUser(t, username) {
  const u = adm(t);
  const target = String(username || '').trim();
  if (!target) throw new Error('Username tidak valid');
  if (target === u.username) throw new Error('Anda tidak dapat menghapus akun admin yang sedang aktif');
  lock(() => {
    const a = read('Users');
    const filtered = a.filter(r => r.username !== target);
    if (filtered.length === a.length) throw new Error('Akun pengguna tidak ditemukan');
    write('Users', filtered);
  });
  return 'Akun pengguna "' + target + '" berhasil dihapus.';
}

// ---------- hapus / reset data inputan ----------
function resetData(t, target) {
  adm(t);
  const mapTarget = {
    SEMUA: ['Siswa', 'TP', 'Nilai_Harian', 'Nilai_STS', 'Nilai_SAS', 'Status_TP', 'Absensi', 'Catatan', 'Kokurikuler'],
    Siswa: ['Siswa'],
    TP: ['TP'],
    Nilai: ['Nilai_Harian', 'Nilai_STS', 'Nilai_SAS', 'Status_TP'],
    Absensi: ['Absensi'],
    Catatan: ['Catatan'],
    Kokurikuler: ['Kokurikuler']
  };
  const sheets = mapTarget[target];
  if (!sheets) throw new Error('Target penghapusan tidak valid');
  lock(() => {
    sheets.forEach(sh => write(sh, []));
  });
  return target === 'SEMUA'
    ? 'Semua data inputan berhasil dihapus dari seluruh sheet.'
    : 'Semua data pada ' + target + ' berhasil dihapus.';
}

// ---------- beranda & tampilan awal ----------
function publik() {
  try {
    const c = conf();
    return { nama: c.nama_sekolah || '', nama_sekolah: c.nama_sekolah || '', npsn: c.npsn || '', logo: c.logo || '' };
  } catch (e) {
    return { nama: '', logo: '' };
  }
}

function publicBrand() {
  return publik();
}

function dashboard(t) {
  const u = U(t);
  const c = conf();
  const S = read('Siswa');
  const T = read('TP');
  const NH = read('Nilai_Harian').filter(r => r.nilai !== '');
  const NSTS = read('Nilai_STS').filter(r => r.nilai !== '');
  const NSAS = read('Nilai_SAS').filter(r => r.nilai !== '');
  const kl = getKelasList(u);

  const allMapelStr = (c.mapel || DEFAULT_CONF.mapel).split(',').map(s => s.trim()).filter(Boolean);
  const wajibMapel = ['PJOK', 'PAI'];
  const combinedMapel = [...new Set([...mapelList(u), ...wajibMapel.filter(w => allMapelStr.includes(w) || u.role === 'admin')])];

  const kelasStats = kl.map(k => {
    const siswaKelas = S.filter(s => s.kelas === k);
    const nisnSet = new Set(siswaKelas.map(s => s.nisn));
    const jmlSiswa = siswaKelas.length;

    const mapelItems = combinedMapel.map(m => {
      const tpList = T.filter(r => r.kelas === k && r.mapel === m);
      const tpCodes = new Set(tpList.map(p => p.kode));

      const hValid = NH.filter(r => r.kelas === k && r.mapel === m && nisnSet.has(r.nisn) && (!tpCodes.size || tpCodes.has(r.kode)));
      const stsValid = NSTS.filter(r => r.kelas === k && r.mapel === m && nisnSet.has(r.nisn));
      const sasValid = NSAS.filter(r => r.kelas === k && r.mapel === m && nisnSet.has(r.nisn));

      const siswaTerisi = new Set([
        ...hValid.map(r => r.nisn),
        ...stsValid.map(r => r.nisn),
        ...sasValid.map(r => r.nisn)
      ]).size;

      const uniqueCells = new Set([
        ...hValid.map(r => r.nisn + '|H|' + r.kode),
        ...stsValid.map(r => r.nisn + '|STS'),
        ...sasValid.map(r => r.nisn + '|SAS')
      ]);

      const componentsPerStudent = tpList.length > 0 ? (tpList.length + 2) : 3;
      const totalTargetCells = jmlSiswa * componentsPerStudent;
      const persen = totalTargetCells > 0
        ? Math.min(100, Math.round((uniqueCells.size / totalTargetCells) * 100))
        : 0;

      return {
        mapel: m,
        isWajib: m === 'PJOK' || m === 'PAI',
        tp: tpList.length,
        terisi: siswaTerisi,
        persen
      };
    });

    const kelasPersen = mapelItems.length
      ? Math.round(mapelItems.reduce((acc, item) => acc + item.persen, 0) / mapelItems.length)
      : 0;

    return {
      kelas: k,
      siswa: jmlSiswa,
      persen: kelasPersen,
      mapel: mapelItems
    };
  });

  const totalPersen = kelasStats.length
    ? Math.round(kelasStats.reduce((acc, k) => acc + k.persen, 0) / kelasStats.length)
    : 0;

  return {
    siswa: S.filter(s => kl.includes(s.kelas)).length,
    totalPersen,
    kelas: kelasStats
  };
}