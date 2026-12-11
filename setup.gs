// ===== Setup.gs - Dijalankan dari Editor Apps Script =====
// Urutan: 1) setup  2) cekSistem  3) tesServer

function setup() {
  if (!SpreadsheetApp.getActive() && !PropertiesService.getScriptProperties().getProperty('SS_ID')) {
    const n = SpreadsheetApp.create('Database Nilai SD');
    PropertiesService.getScriptProperties().setProperty('SS_ID', n.getId());
  }

  Object.keys(SH).forEach(n => {
    const s = ensureSheet(n);
    formatSheet(s, SH[n], Math.max(0, s.getLastRow() - 1), true);
  });

  if (!read('Sekolah').length) {
    Object.keys(DEFAULT_CONF).forEach(k => {
      ss().getSheetByName('Sekolah').appendRow([k, DEFAULT_CONF[k]]);
    });
  }

  if (!read('Users').length) {
    ss().getSheetByName('Users').appendRow(['admin', hash('admin123'), 'admin', '', 'Administrator']);
  }

  // Migrasi otomatis jika sebelumnya pernah memakai sheet 'Nilai' tunggal
  migrasiSheetNilaiLama();

  const k = ss().getSheets()[0];
  if (!SH[k.getName()] && k.getLastRow() === 0 && ss().getSheets().length > 1) {
    ss().deleteSheet(k);
  }

  Logger.log('Database multi-sheet siap: ' + ss().getUrl());
}

function migrasiSheetNilaiLama() {
  const oldSheet = ss().getSheetByName('Nilai');
  if (!oldSheet || oldSheet.getLastRow() < 2) return;

  const oldRows = read('Nilai');
  if (!oldRows.length) return;

  const hRows = read('Nilai_Harian');
  const stsRows = read('Nilai_STS');
  const sasRows = read('Nilai_SAS');
  const stRows = read('Status_TP');

  oldRows.forEach(r => {
    if (r.jenis === 'H') {
      hRows.push({ kelas: r.kelas, mapel: r.mapel, nisn: r.nisn, kode: r.kode, nilai: r.nilai });
    } else if (r.jenis === 'STS') {
      stsRows.push({ kelas: r.kelas, mapel: r.mapel, nisn: r.nisn, nilai: r.nilai });
    } else if (r.jenis === 'SAS') {
      sasRows.push({ kelas: r.kelas, mapel: r.mapel, nisn: r.nisn, nilai: r.nilai });
    } else if (r.jenis === 'STATUS') {
      stRows.push({ kelas: r.kelas, mapel: r.mapel, nisn: r.nisn, kode: r.kode, status: r.nilai });
    }
  });

  write('Nilai_Harian', hRows);
  write('Nilai_STS', stsRows);
  write('Nilai_SAS', sasRows);
  write('Status_TP', stRows);
  oldSheet.setName('Nilai_BACKUP_LAMA');
  Logger.log('Migrasi data dari sheet Nilai lama selesai. Sheet lama diubah nama menjadi Nilai_BACKUP_LAMA.');
}

function cekSistem() {
  const L = [];
  try {
    L.push('Spreadsheet: ' + ss().getUrl());
  } catch (e) {
    return Logger.log('GAGAL: ' + e.message);
  }
  Object.keys(SH).forEach(n => L.push((ss().getSheetByName(n) ? 'OK     ' : 'HILANG ') + 'sheet ' + n));
  try {
    const a = read('Users').find(u => u.username === 'admin');
    L.push(a ? 'Akun admin: ada' : 'Akun admin: TIDAK ADA (jalankan resetAdmin)');
    if (a) {
      L.push('Tes login admin/admin123: ' + (a.password === hash('admin123') ? 'BERHASIL' : 'GAGAL (jalankan resetAdmin)'));
    }
  } catch (e) {
    L.push('Gagal membaca sheet Users: ' + e.message);
  }
  Logger.log(L.join('\n'));
}

function resetAdmin() {
  lock(() => {
    const a = read('Users');
    const i = a.findIndex(u => u.username === 'admin');
    const o = { username: 'admin', password: hash('admin123'), role: 'admin', kelas: '', nama: 'Administrator' };
    if (i < 0) a.push(o);
    else a[i] = o;
    write('Users', a);
  });
  Logger.log('Admin direset: admin / admin123');
}

function tesServer() {
  const t = login('admin', 'admin123');
  const b = boot(t);
  const d = dashboard(t);
  Logger.log('Login OK. Peran: ' + b.user.role + ' | kelas terdaftar: ' + b.kelas.length + ' | siswa: ' + d.siswa);
}