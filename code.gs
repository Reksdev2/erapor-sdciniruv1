// ===== API ROUTER UNTUK GITHUB PAGES =====
function apiJson_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

const API_ACTIONS = {
  publik: (p) => publik(),
  publicBrand: (p) => publicBrand(),
  login: (p) => ({ token: login(p.username, p.password) }),
  boot: (p) => boot(p.token),
  getSyncMeta: (p) => getSyncMeta(p.token),
  dashboard: (p) => dashboard(p.token),
  getSiswa: (p) => getSiswa(p.token, p.kelas),
  importSiswa: (p) => ({ count: importSiswa(p.token, p.rows || []) }),
  getTP: (p) => getTP(p.token, p.kelas, p.mapel),
  saveTP: (p) => { saveTP(p.token, p.kelas, p.mapel, p.rows || []); return { ok: true }; },
  getNilai: (p) => getNilai(p.token, p.kelas, p.mapel),
  saveNilai: (p) => { saveNilai(p.token, p.kelas, p.mapel, p.items || []); return { ok: true }; },
  akhir: (p) => akhir(p.token, p.kelas, p.mapel),
  getKV: (p) => getKV(p.token, p.sheet, p.kelas),
  saveKV: (p) => { saveKV(p.token, p.sheet, p.kelas, p.rows || []); return { ok: true }; },
  rekap: (p) => rekap(p.token, p.kelas),
  getLeger: (p) => getLeger(p.token, p.kelas),
  saveConf: (p) => { saveConf(p.token, p.conf || {}); return { ok: true }; },
  getGuru: (p) => getGuru(p.token),
  saveGuru: (p) => { saveGuru(p.token, p.guru || {}); return { ok: true }; },
  getUsers: (p) => getUsers(p.token),
  saveUser: (p) => { saveUser(p.token, p.user || {}); return { ok: true }; },
  deleteUser: (p) => ({ message: deleteUser(p.token, p.username) }),
  resetData: (p) => ({ message: resetData(p.token, p.target) })
};

function handleApiRequest_(rawBody, queryParams) {
  try {
    let body = {};
    if (rawBody) {
      body = typeof rawBody === 'string' ? JSON.parse(rawBody) : rawBody;
    } else if (queryParams && queryParams.action) {
      body = Object.assign({}, queryParams);
    }

    const action = String(body.action || '').trim();
    const handler = API_ACTIONS[action];
    if (!handler) {
      return apiJson_({ ok: false, error: 'Action tidak dikenali: ' + action });
    }

    const data = handler(body);
    return apiJson_({ ok: true, data: data });
  } catch (err) {
    return apiJson_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function doPost(e) {
  const raw = e && e.postData ? e.postData.contents : '';
  return handleApiRequest_(raw, e ? e.parameter : null);
}
