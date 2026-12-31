/** SuGu Edu - Code.gs lengkap. Jalankan setup() sekali, lalu Deploy sebagai Web App. */
const CONFIG = {
    Pengaturan: ['ID', 'NamaSekolah', 'TahunAjaran', 'Semester', 'KKM', 'TargetSkorTKA', 'Jenjang'],
    Pengguna: ['ID', 'Username', 'NamaLengkap', 'Role', 'RefID', 'Status', 'Salt', 'Hash'],
    Guru: ['ID', 'NIPNUPTK', 'NamaGuru', 'Email', 'Status'],
    Kelas: ['ID', 'NamaKelas', 'Tingkat', 'WaliKelasID', 'PINKelas'],
    Mapel: ['ID', 'KodeMapel', 'NamaMapel'],
    Siswa: ['ID', 'NISN', 'NamaSiswa', 'KelasID', 'JenisKelamin', 'Status'],
    Materi: ['ID', 'Judul', 'MapelID', 'KelasID', 'Bab', 'Jenis', 'LinkMateri', 'Deskripsi', 'Status', 'GuruID'],
    Baca: ['ID', 'MateriID', 'SiswaID'],
    Soal: ['ID', 'MapelID', 'Tingkat', 'Bab', 'Pertanyaan', 'PilihanA', 'PilihanB', 'PilihanC', 'PilihanD', 'KunciJawaban', 'Bobot', 'GuruID'],
    Ujian: ['ID', 'JudulUjian', 'MapelID', 'KelasID', 'DaftarSoalID', 'DurasiMenit', 'Token', 'AcakSoal', 'TanggalMulai', 'TanggalSelesai', 'Status', 'GuruID'],
    Hasil: ['ID', 'UjianID', 'SiswaID', 'Mulai', 'Skor', 'WaktuSelesai', 'Pelanggaran'],
    Absensi: ['ID', 'Tanggal', 'SiswaID', 'Status', 'JamMasuk', 'Keterangan']
};
const STAF = ['SuperAdmin', 'Guru'], ADMIN = ['SuperAdmin'];

// doGet(e) dipindahkan ke BLOK LOGIN_GOOGLE_DAN_DEMO di bagian bawah file ini.

/* ===== Data ===== */
let SS_MEMO_ = null;
function initDatabaseSheets_(ss) {
    Object.keys(CONFIG).forEach(n => {
        const sh = ss.getSheetByName(n) || ss.insertSheet(n);
        sh.getRange(1, 1, 1, CONFIG[n].length).setNumberFormat('@').setValues([CONFIG[n]]);
    });
    const def = ss.getSheetByName('Sheet1');
    if (def && ss.getSheets().length > 1 && def.getLastRow() <= 1 && !def.getRange(1, 1).getValue()) {
        try { ss.deleteSheet(def); } catch (e) {}
    }
    if (!baca_('Pengaturan').length) {
        simpan_('Pengaturan', { NamaSekolah: 'Nama Sekolah', TahunAjaran: '2026/2027', Semester: 'Ganjil', KKM: 75, TargetSkorTKA: 80, Jenjang: 'Semua Jenjang' });
    }
    if (!baca_('Pengguna').length) {
        const pw = 'Sg' + Utilities.getUuid().slice(0, 8) + '1';
        simpan_('Pengguna', Object.assign({ Username: 'admin', NamaLengkap: 'Administrator', Role: 'SuperAdmin', Status: 'Aktif' }, sandi_(pw)));
        Logger.log('Login: admin / ' + pw);
    }
}
function ss_() {
    if (SS_MEMO_) return SS_MEMO_;
    const props = PropertiesService.getScriptProperties();
    let ss = null;
    try { ss = SpreadsheetApp.getActive(); } catch (e) {}
    if (ss) {
        if (!props.getProperty('SPREADSHEET_ID')) {
            try { props.setProperty('SPREADSHEET_ID', ss.getId()); } catch (e) {}
        }
        SS_MEMO_ = ss;
        return ss;
    }
    const sid = String(props.getProperty('SPREADSHEET_ID') || '').trim();
    if (sid) {
        try {
            ss = SpreadsheetApp.openById(sid);
            if (ss) { SS_MEMO_ = ss; return ss; }
        } catch (e) {}
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
        const sid2 = String(props.getProperty('SPREADSHEET_ID') || '').trim();
        if (sid2) {
            try {
                ss = SpreadsheetApp.openById(sid2);
                if (ss) { SS_MEMO_ = ss; return ss; }
            } catch (e) {}
        }
        const namaDb = 'SuGu Edu - Database';
        const files = DriveApp.getFilesByName(namaDb);
        while (files.hasNext()) {
            const f = files.next();
            if (!f.isTrashed() && f.getMimeType() === MimeType.GOOGLE_SHEETS) {
                ss = SpreadsheetApp.openById(f.getId());
                break;
            }
        }
        let baru = false;
        if (!ss) {
            ss = SpreadsheetApp.create(namaDb);
            baru = true;
            try {
                const it = DriveApp.getFoldersByName('SuGu Edu');
                const rootFolder = it.hasNext() ? it.next() : DriveApp.createFolder('SuGu Edu');
                DriveApp.getFileById(ss.getId()).moveTo(rootFolder);
            } catch (eMove) {}
        }
        props.setProperty('SPREADSHEET_ID', ss.getId());
        SS_MEMO_ = ss;
        if (baru || !ss.getSheetByName('Pengaturan')) {
            initDatabaseSheets_(ss);
        }
        try { folderBackup_(true); } catch (eDrv) {}
        return ss;
    } finally {
        lock.releaseLock();
    }
}
function sheet_(n) { return ss_().getSheetByName(n); }
let MEMO = {}; // cache selama satu eksekusi
function versi_(n, baru) {
    const c = CacheService.getScriptCache();
    let v = baru ? null : c.get('v_' + n);
    if (!v) { v = Utilities.getUuid(); c.put('v_' + n, v, 21600); }
    return v;
}
let ANTRE = null; // antrean tulis massal
function flush_() {
    if (!ANTRE) return;
    Object.keys(ANTRE).forEach(n => {
        const q = ANTRE[n], sh = q.sh, idx = Object.keys(q.baris).map(Number).sort((a, b) => a - b), akhir = idx[idx.length - 1] + 1;
        if (akhir > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), akhir - sh.getMaxRows());
        for (let a = 0, b = 1; a < idx.length; a = b++) {
            while (b < idx.length && idx[b] === idx[b - 1] + 1) b++;
            const v = idx.slice(a, b).map(i => q.baris[i]);
            sh.getRange(idx[a] + 1, 1, v.length, v[0].length).setNumberFormat('@').setValues(v);
        }
        versi_(n, true);
    });
    ANTRE = {};
}
function baca_(n) {
    if (!MEMO[n]) {
        if (ANTRE && ANTRE[n]) flush_();
        const c = CacheService.getScriptCache(), k = 'd_' + n + '_' + versi_(n), ada = c.get(k);
        if (ada) MEMO[n] = JSON.parse(ada);
        else {
            const sh = sheet_(n), v = sh ? sh.getDataRange().getDisplayValues() : [[]], h = v.shift();
            MEMO[n] = v.filter(r => r[0]).map(r => h.reduce((o, k, i) => (o[k] = r[i], o), {}));
            try { c.put(k, JSON.stringify(MEMO[n]), 600); } catch (e) { } // sheet besar: lewati cache
        }
    }
    return MEMO[n].map(o => Object.assign({}, o));
}
let TAB = {}; // struktur sheet, cukup dibaca sekali per penyimpanan massal
// buat sheet / judul kolom yang belum ada agar isian tidak hilang
function siapSheet_(n) {
    const sh = sheet_(n) || ss_().insertSheet(n);
    const v = sh.getDataRange().getDisplayValues(), h = v[0].slice();
    let ubah = false;
    CONFIG[n].forEach((k, j) => {
        if (h.indexOf(k) >= 0) return;
        if (!h[j]) h[j] = k; else h.push(k);
        ubah = true;
    });
    if (ubah) {
        for (let j = 0; j < h.length; j++) h[j] = h[j] || '';
        if (h.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), h.length - sh.getMaxColumns());
        sh.getRange(1, 1, 1, h.length).setNumberFormat('@').setValues([h]);
    }
    return { sh: sh, h: h, ids: v.map(r => r[0]) };
}
function simpan_(n, d) {
    const t = TAB[n] || (TAB[n] = siapSheet_(n)), sh = t.sh, h = t.h, ids = t.ids;
    let i = d.ID ? ids.indexOf(d.ID) : -1;
    if (d.ID && i < 0) throw new Error('Data tidak ditemukan.');
    const lama = i > 0 ? baca_(n).find(x => x.ID === d.ID) : {};
    const o = Object.assign({}, lama, d);
    if (i < 0) { o.ID = n.slice(0, 3).toUpperCase() + '-' + Utilities.getUuid().slice(0, 8); i = ids.length; ids.push(o.ID); }
    const baris = h.map(k => { const s = String(o[k] == null ? '' : o[k]); return /^[=+\-@]/.test(s) ? "'" + s : s; });
    if (ANTRE) (ANTRE[n] || (ANTRE[n] = { sh: sh, baris: {} })).baris[i] = baris;
    else {
        if (i + 1 > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
        sh.getRange(i + 1, 1, 1, h.length).setNumberFormat('@').setValues([baris]);
    }
    if (MEMO[n]) {
        const r = h.reduce((x, k) => (x[k] = String(o[k] == null ? '' : o[k]), x), {}), j = MEMO[n].findIndex(x => x.ID === o.ID);
        if (j < 0) MEMO[n].push(r); else MEMO[n][j] = r;
    }
    versi_(n, true);
    return o;
}
function hapus_(n, id) {
    flush_();
    const i = sheet_(n).getDataRange().getDisplayValues().findIndex(r => r[0] === id);
    if (i > 0) sheet_(n).deleteRow(i + 1);
    delete MEMO[n]; delete TAB[n]; versi_(n, true);
    return true;
}
function kini_(f) { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), f || 'yyyy-MM-dd HH:mm'); }
function wajib_(x, pesan) { if (!x) throw new Error(pesan); return x; }

/* ===== Keamanan ===== */
function hash_(pw, salt) {
    let h = salt + pw;
    for (let i = 0; i < 200; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
    return h;
}
function sandi_(pw) {
    wajib_(String(pw).length >= 8 && /[a-z]/i.test(pw) && /\d/.test(pw), 'Password minimal 8 karakter, huruf dan angka.');
    const salt = Utilities.getUuid();
    return { Salt: salt, Hash: hash_(pw, salt) };
}
function aman_(fn) {
    try { return { ok: true, data: fn() }; }
    catch (e) { return { ok: false, pesan: e.message, sesiHabis: e.message === 'Sesi habis.' }; }
}
// SuperAdmin boleh pratinjau sebagai guru/siswa (hanya baca)
function sebagai_(u, p) { return u.role === 'SuperAdmin' && p ? { role: p.role, refId: p.refId } : u; }
function kelasBoleh_(u) {
    const ajar = u.role === 'Guru' ? baca_('Mapping').filter(m => m.GuruID === u.refId).map(m => m.KelasID) : [];
    return baca_('Kelas').filter(k => u.role !== 'Guru' || k.WaliKelasID === u.refId || ajar.indexOf(k.ID) >= 0);
}
function cekMapel_(u, kid, mid) {
    cekKelas_(u, kid);
    wajib_(u.role !== 'Guru' || baca_('Kelas').some(k => k.ID === kid && k.WaliKelasID === u.refId) ||
        baca_('Mapping').some(m => m.KelasID === kid && m.MapelID === mid && m.GuruID === u.refId), 'Anda tidak mengajar mapel ini.');
}
function cekKelas_(u, id) { wajib_(kelasBoleh_(u).some(k => k.ID === id), 'Bukan kelas Anda.'); }

function keluar(t) { CacheService.getScriptCache().remove('s_' + t); return { ok: true }; }
function gantiPasswordSaya(t, lama, baru) {
    return sesi_(t, null, u => {
        const a = wajib_(baca_('Pengguna').find(x => x.ID === u.id), 'Akun PIN kelas: hubungi admin.');
        wajib_(hash_(lama, a.Salt) === a.Hash, 'Password lama salah.');
        simpan_('Pengguna', Object.assign({ ID: a.ID }, sandi_(baru))); return true;
    }, true);
}

/* ===== Awal & Dashboard ===== */
function muatAwal(t) {
    return sesi_(t, null, u => {
        let kelas = u.role === 'Siswa' ? baca_('Kelas') : kelasBoleh_(u);
        kelas = kelas.map(k => u.role === 'SuperAdmin' || (u.role === 'Guru' && k.WaliKelasID === u.refId) ? k : Object.assign({}, k, { PINKelas: '' }));
        return {
            user: u, hariIni: kini_('yyyy-MM-dd'), pengaturan: baca_('Pengaturan')[0], kelas: kelas, mapel: baca_('Mapel'),
            guru: baca_('Guru').map(g => u.role === 'SuperAdmin' ? g : { ID: g.ID, NamaGuru: g.NamaGuru }),
            templat: { Siswa: ['NISN', 'NamaSiswa', 'NamaKelas', 'JenisKelamin'], BankSoal: CONFIG.Soal.slice(1, 11) }, dashboard: dash_(u)
        };
    });
}
function dashboard(t, p) { return sesi_(t, null, u => dash_(sebagai_(u, p))); }
function pratinjauDaftar(t) {
    return sesi_(t, ADMIN, () => ({
        guru: baca_('Guru').map(g => ({ ID: g.ID, Nama: g.NamaGuru })),
        siswa: baca_('Siswa').map(s => ({ ID: s.ID, Nama: s.NamaSiswa, Kelas: (baca_('Kelas').find(k => k.ID === s.KelasID) || {}).NamaKelas || '' }))
    }));
}

/* ===== Data Master & Akun ===== */
function master_(j) { wajib_(['Kelas', 'Siswa', 'Guru', 'Mapel'].indexOf(j) >= 0, 'Jenis tidak valid.'); return j; }
function daftarMaster(t, j) { return sesi_(t, ADMIN, () => baca_(master_(j))); }
function simpanMaster(t, j, d) { return sesi_(t, ADMIN, () => simpan_(master_(j), d), true); }
function hapusMaster(t, j, id) { return sesi_(t, ADMIN, () => hapus_(master_(j), id), true); }
function simpanPengaturan(t, d) { return sesi_(t, ADMIN, () => simpan_('Pengaturan', Object.assign({}, d, { ID: baca_('Pengaturan')[0].ID })), true); }
function daftarPengguna(t) {
    return sesi_(t, ADMIN, () => {
        const kelas = baca_('Kelas'), peta = baca_('Mapping'), p = baca_('Pengaturan')[0];
        const projek = baca_('Projek').filter(j => j.TahunAjaran === p.TahunAjaran && j.Semester === p.Semester);
        return baca_('Pengguna').map(x => {
            delete x.Salt; delete x.Hash;
            const tugas = [];
            if (x.Role === 'Guru' && x.RefID) {
                if (peta.some(m => m.GuruID === x.RefID)) tugas.push('Guru Mapel');
                kelas.filter(k => k.WaliKelasID === x.RefID).forEach(k => tugas.push('Wali ' + k.NamaKelas));
                if (projek.some(j => j.KoordinatorID === x.RefID)) tugas.push('Koordinator Projek');
            }
            return Object.assign(x, { Tugas: tugas.join(', ') });
        });
    });
}
function simpanPengguna(t, d) {
    return sesi_(t, ADMIN, () => {
        wajib_(!baca_('Pengguna').some(x => x.Username === d.Username && x.ID !== d.ID), 'Username sudah dipakai.');
        const o = { ID: d.ID, Username: d.Username, NamaLengkap: d.NamaLengkap, Role: d.Role, RefID: d.RefID, Status: d.Status };
        if (!d.ID) Object.assign(o, sandi_(d.Password));
        simpan_('Pengguna', o); return true;
    }, true);
}
function resetPasswordPengguna(t, id, pw) { return sesi_(t, ADMIN, () => { simpan_('Pengguna', Object.assign({ ID: id }, sandi_(pw))); return true; }, true); }
function hapusPengguna(t, id) { return sesi_(t, ADMIN, u => { wajib_(id !== u.id, 'Tidak bisa menghapus akun sendiri.'); return hapus_('Pengguna', id); }, true); }

/* ===== Materi ===== */
function kelasSiswa_(id) { return (baca_('Siswa').find(s => s.ID === id) || {}).KelasID; }
function daftarMateri(t, p) {
    return sesi_(t, null, user => {
        const u = sebagai_(user, p), siswa = baca_('Siswa'), dibaca = baca_('Baca'), kid = kelasSiswa_(u.refId);
        return baca_('Materi').filter(m => u.role !== 'Siswa' || (m.KelasID === kid && m.Status === 'Terbit')).map(m => Object.assign(m, {
            TotalSiswa: siswa.filter(s => s.KelasID === m.KelasID).length,
            Dibaca: dibaca.filter(b => b.MateriID === m.ID).length,
            SudahBaca: dibaca.some(b => b.MateriID === m.ID && b.SiswaID === u.refId)
        }));
    });
}
function simpanMateri(t, d) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, d.KelasID); wajib_(/^https:\/\//i.test(d.LinkMateri), 'Tautan harus https://');
        if (d.ID) cekKelas_(u, (baca_('Materi').find(m => m.ID === d.ID) || {}).KelasID);
        return simpan_('Materi', Object.assign(d, { GuruID: u.refId }));
    }, true);
}
function hapusMateri(t, id) { return sesi_(t, STAF, u => { cekKelas_(u, (baca_('Materi').find(m => m.ID === id) || {}).KelasID); return hapus_('Materi', id); }, true); }
function bacaMateri(t, id) {
    return sesi_(t, null, u => {
        const m = wajib_(baca_('Materi').find(x => x.ID === id), 'Materi tidak ada.');
        if (u.role === 'Siswa') {
            wajib_(m.Status === 'Terbit' && m.KelasID === kelasSiswa_(u.refId), 'Akses ditolak.');
            if (!baca_('Baca').some(b => b.MateriID === id && b.SiswaID === u.refId)) simpan_('Baca', { MateriID: id, SiswaID: u.refId });
        }
        return { LinkMateri: m.LinkMateri };
    }, true);
}

/* ===== Bank Soal & Ujian CBT ===== */
function daftarBankSoal(t) { return sesi_(t, STAF, () => baca_('Soal')); }
function simpanSoal(t, d) { return sesi_(t, STAF, u => simpan_('Soal', Object.assign(d, rapiSoal_(d), { GuruID: u.refId })), true); }
function hapusSoal(t, id) {
    return sesi_(t, STAF, () => {
        wajib_(!baca_('Ujian').some(x => x.DaftarSoalID.split(',').indexOf(id) >= 0), 'Soal dipakai ujian.');
        return hapus_('Soal', id);
    }, true);
}
function daftarUjian(t, p) {
    return sesi_(t, null, user => {
        const u = sebagai_(user, p), hasil = baca_('Hasil'), siswa = baca_('Siswa'), kid = kelasSiswa_(u.refId), ids = kelasBoleh_(u).map(k => k.ID);
        return baca_('Ujian').filter(x => u.role === 'Siswa' ? x.KelasID === kid : ids.indexOf(x.KelasID) >= 0).map(x => {
            const h = hasil.filter(r => r.UjianID === x.ID && r.WaktuSelesai), saya = h.find(r => r.SiswaID === u.refId);
            return Object.assign(x, {
                JumlahSoal: x.DaftarSoalID.split(',').length, Selesai: h.length, Peserta: siswa.filter(s => s.KelasID === x.KelasID).length,
                StatusSaya: saya ? 'Selesai' : 'Belum', SkorSaya: saya ? saya.Skor : ''
            }, u.role === 'Siswa' ? { Token: '', DaftarSoalID: '' } : {});
        });
    });
}
function ujian_(u, id) { const x = wajib_(baca_('Ujian').find(r => r.ID === id), 'Ujian tidak ada.'); cekKelas_(u, x.KelasID); return x; }
function simpanUjian(t, d) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, d.KelasID); if (d.ID) ujian_(u, d.ID);
        wajib_(d.DaftarSoalID, 'Pilih minimal satu soal.');
        return simpan_('Ujian', Object.assign(d, { Token: String(d.Token).toUpperCase(), TanggalMulai: d.TanggalMulai.replace('T', ' '), TanggalSelesai: d.TanggalSelesai.replace('T', ' '), Status: 'Aktif', GuruID: u.refId }));
    }, true);
}
function hapusUjian(t, id) { return sesi_(t, STAF, u => { ujian_(u, id); wajib_(!baca_('Hasil').some(h => h.UjianID === id), 'Sudah ada hasil.'); return hapus_('Ujian', id); }, true); }
function soalUjian_(x) { const ids = x.DaftarSoalID.split(','); return baca_('Soal').filter(s => ids.indexOf(s.ID) >= 0); }
function mulaiUjian(t, id, token) {
    return sesi_(t, ['Siswa'], u => {
        const x = wajib_(baca_('Ujian').find(r => r.ID === id && r.KelasID === kelasSiswa_(u.refId)), 'Ujian tidak ada.');
        const akses = prop_().getProperty('ak_' + id + '_' + u.refId);
        wajib_(akses !== 'Tutup', 'Ujian Anda ditutup oleh guru.');
        wajib_(akses === 'Buka' || (kini_() >= x.TanggalMulai && kini_() <= x.TanggalSelesai), 'Di luar jadwal ujian.');
        wajib_(String(token).toUpperCase() === x.Token, 'Token salah.');
        let h = baca_('Hasil').find(r => r.UjianID === id && r.SiswaID === u.refId);
        wajib_(!h || !h.WaktuSelesai, 'Ujian sudah dikerjakan.');
        if (!h) h = simpan_('Hasil', { UjianID: id, SiswaID: u.refId, Mulai: Date.now() });
        const sisa = Math.floor(x.DurasiMenit * 60 - (Date.now() - Number(h.Mulai)) / 1000);
        if (sisa <= 0) {
            const d = prop_().getProperty(kd_(id, u.refId));
            wajib_(d, 'Waktu habis. Hubungi guru.');
            nilai_(x, h, u, JSON.parse(d));
            throw new Error('Waktu habis. Jawaban tersimpan sudah dikirim otomatis.');
        }
        return {
            judul: x.JudulUjian, acak: x.AcakSoal === 'Ya', sisaDetik: sisa,
            soal: soalUjian_(x).map(s => ({ ID: s.ID, Pertanyaan: s.Pertanyaan, PilihanA: s.PilihanA, PilihanB: s.PilihanB, PilihanC: s.PilihanC, PilihanD: s.PilihanD, Tipe: s.Tipe, Kategori: s.Kategori, Gambar: s.Gambar }))
        };
    }, true);
}
function kirimUjian(t, id, jawab) {
    return sesi_(t, ['Siswa'], u => {
        const x = wajib_(baca_('Ujian').find(r => r.ID === id), 'Ujian tidak ada.');
        const h = wajib_(baca_('Hasil').find(r => r.UjianID === id && r.SiswaID === u.refId && !r.WaktuSelesai), 'Sudah dikirim atau belum dimulai.');
        wajib_(Date.now() - Number(h.Mulai) <= (x.DurasiMenit * 60 + 86400) * 1000, 'Waktu sudah habis.');
        wajib_(prop_().getProperty('ak_' + id + '_' + u.refId) !== 'Tutup', 'Ujian Anda ditutup oleh guru.');
        return nilai_(x, h, u, jawab);
    }, true);
}
function nilai_(x, h, u, jawab) {
    const soal = soalUjian_(x); let benar = 0, poin = 0, total = 0;
    soal.forEach(s => { const b = Number(s.Bobot) || 1; total += b; if (jawab[s.ID] === s.KunciJawaban) { benar++; poin += b; } });
    const skor = total ? Math.round(poin / total * 1000) / 10 : 0;
    simpan_('Hasil', { ID: h.ID, Skor: skor, WaktuSelesai: kini_() });
    prop_().deleteProperty(kd_(x.ID, u.refId));
    return { skor: skor, benar: benar, jumlah: soal.length };
}
function rekapUjian(t, id) {
    return sesi_(t, STAF, u => {
        const x = ujian_(u, id), hasil = baca_('Hasil').filter(h => h.UjianID === id);
        const baris = baca_('Siswa').filter(s => s.KelasID === x.KelasID).map(s => {
            const h = hasil.find(r => r.SiswaID === s.ID && r.WaktuSelesai) || {};
            return { Akses: prop_().getProperty('ak_' + id + '_' + s.ID) || '', SiswaID: s.ID, NISN: s.NISN, NamaSiswa: s.NamaSiswa, Status: h.ID ? 'Selesai' : 'Belum', Skor: h.ID ? Number(h.Skor) : '', WaktuSelesai: h.WaktuSelesai || '' };
        });
        const s = baris.filter(b => b.Status === 'Selesai');
        return { ujian: x, baris: baris, ringkas: { peserta: baris.length, selesai: s.length, belum: baris.length - s.length, rata: s.length ? Math.round(s.reduce((a, b) => a + b.Skor, 0) / s.length * 10) / 10 : 0 } };
    });
}

/* ===== Absensi ===== */
function absensiKelas(t, kid, tgl) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid); const a = baca_('Absensi').filter(x => x.Tanggal === tgl);
        return baca_('Siswa').filter(s => s.KelasID === kid && s.Status !== 'Nonaktif').map(s => {
            const x = a.find(r => r.SiswaID === s.ID) || {};
            return { SiswaID: s.ID, NISN: s.NISN, NamaSiswa: s.NamaSiswa, Status: x.Status || '', JamMasuk: x.JamMasuk || '', Keterangan: x.Keterangan || '' };
        });
    });
}
function simpanAbsensi(t, kid, tgl, rows) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid); const a = baca_('Absensi');
        const sah = rows.filter(r => kelasSiswa_(r.SiswaID) === kid);
        sah.forEach(r => {
            const x = a.find(y => y.Tanggal === tgl && y.SiswaID === r.SiswaID) || {};
            simpan_('Absensi', { ID: x.ID, Tanggal: tgl, SiswaID: r.SiswaID, Status: r.Status, JamMasuk: r.JamMasuk, Keterangan: r.Keterangan });
        });
        return { tersimpan: sah.length };
    }, true);
}
function hitung_(rows) {
    const o = { Hari: rows.length, Hadir: 0, Izin: 0, Sakit: 0, Alpa: 0 };
    rows.forEach(r => o[r.Status]++); o.Persen = o.Hari ? Math.round(o.Hadir / o.Hari * 1000) / 10 : 0; return o;
}
function absen_(sid) { const r = baca_('Absensi').filter(x => x.SiswaID === sid); return Object.assign(hitung_(r), { riwayat: r.reverse() }); }
function absensiSaya(t, p) { return sesi_(t, null, u => absen_(sebagai_(u, p).refId)); }
function rekapAbsensi(t, kid, bulan) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid); const a = baca_('Absensi').filter(x => x.Tanggal.indexOf(bulan) === 0);
        const per = baca_('Siswa').filter(s => s.KelasID === kid).map(s => Object.assign({ NISN: s.NISN, NamaSiswa: s.NamaSiswa }, hitung_(a.filter(x => x.SiswaID === s.ID))));
        const hari = per.reduce((n, x) => n + x.Hari, 0);
        return { perSiswa: per, harian: [], persenKelas: hari ? Math.round(per.reduce((n, x) => n + x.Hadir, 0) / hari * 1000) / 10 : 0 };
    });
}

/* ===== Impor & Ekspor ===== */
function pusatImporEkspor(t) {
    return sesi_(t, STAF, u => {
        const m = [{ Modul: 'CBT', Jumlah: baca_('Soal').length, Status: '', impor: 'BankSoal', ekspor: 'CBT' }];
        if (u.role === 'SuperAdmin') m.push({ Modul: 'Siswa', Jumlah: baca_('Siswa').length, Status: '', impor: 'Siswa', ekspor: 'Siswa' });
        return { modul: m, backup: false, riwayat: [] };
    });
}
function eksporData(t, jenis, opsi) {
    return sesi_(t, STAF, u => {
        wajib_(jenis === 'CBT' || (jenis === 'Siswa' && u.role === 'SuperAdmin'), 'Ekspor belum tersedia.');
        const n = jenis === 'CBT' ? 'Soal' : 'Siswa';
        return { nama: 'Ekspor_' + jenis, format: opsi.format, tabel: [{ nama: jenis, header: CONFIG[n], baris: baca_(n).map(r => CONFIG[n].map(k => r[k])) }] };
    });
}

// ===== BLOK: BAGIAN_2 (tempel di paling bawah Code.gs) =====
Object.assign(CONFIG, {
    Misi: ['ID', 'NamaMisi', 'MapelID', 'Tingkat', 'Level', 'BintangPerBenar', 'Status', 'DaftarSoalID', 'GuruID'],
    SkorMisi: ['ID', 'MisiID', 'SiswaID', 'Bintang'],
    PaketTKA: ['ID', 'NamaPaket', 'Bidang', 'DurasiMenit', 'Token', 'Status', 'JadwalMulai', 'Keterangan'],
    SoalTKA: ['ID', 'PaketID', 'NomorSoal', 'Bidang', 'Kompetensi', 'Pertanyaan', 'PilihanA', 'PilihanB', 'PilihanC', 'PilihanD', 'KunciJawaban'],
    HasilTKA: ['ID', 'PaketID', 'SiswaID', 'SkorLiterasi', 'SkorNumerasi', 'SkorTKA', 'Jawaban'],
    CatatanTKA: ['ID', 'Bidang', 'Ringkasan'],
    Nilai: ['ID', 'TahunAjaran', 'Semester', 'SiswaID', 'MapelID', 'NilaiHarian', 'DeskripsiCapaian', 'Rincian']
});
const TKA = ['SuperAdmin', 'KoordinatorTKA'];

function cekPemilik_() {
    const a = Session.getActiveUser().getEmail();
    wajib_(a && a === Session.getEffectiveUser().getEmail(), 'Hanya pemilik yang boleh menjalankan ini.');
}
function cari_(n, id) { return wajib_(baca_(n).find(x => x.ID === id), 'Data tidak ditemukan.'); }
function teks_(v, maks, nama) {
    const s = String(v == null ? '' : v).trim();
    wajib_(s && s.length <= maks, nama + ' wajib diisi, maksimal ' + maks + ' karakter.');
    return s;
}
function angka_(v, min, maks, nama) {
    const x = Number(v);
    wajib_(v !== '' && x >= min && x <= maks, nama + ' harus ' + min + ' sampai ' + maks + '.');
    return x;
}
function pilih_(v, daftar, nama) { wajib_(daftar.indexOf(v) >= 0, nama + ' tidak valid.'); return v; }
function rata_(a) {
    const x = a.filter(v => v !== '' && v != null).map(Number);
    return x.length ? Math.round(x.reduce((s, v) => s + v, 0) / x.length * 10) / 10 : '';
}

/* ===== Misi Game ===== */
function misiSiswa_(u, id) {
    const m = cari_('Misi', id);
    const k = cari_('Kelas', kelasSiswa_(u.refId));
    wajib_(m.Status === 'Aktif' && m.Tingkat === k.Tingkat, 'Misi tidak tersedia.');
    return m;
}
function daftarMisi(t, p) {
    return sesi_(t, null, user => {
        const u = sebagai_(user, p), skor = baca_('SkorMisi');
        let misi = baca_('Misi');
        if (u.role === 'Siswa') {
            const tingkat = cari_('Kelas', kelasSiswa_(u.refId)).Tingkat;
            misi = misi.filter(m => m.Status === 'Aktif' && m.Tingkat === tingkat);
        } else wajib_(STAF.indexOf(u.role) >= 0, 'Akses ditolak.');
        return misi.map(m => Object.assign(m, {
            JumlahSoal: m.DaftarSoalID.split(',').length,
            BintangTerbaik: Number((skor.find(s => s.MisiID === m.ID && s.SiswaID === u.refId) || {}).Bintang || 0)
        }, u.role === 'Siswa' ? { DaftarSoalID: '' } : {}));
    });
}
function simpanMisi(t, d) {
    return sesi_(t, STAF, u => {
        if (d.ID) cari_('Misi', d.ID);
        cari_('Mapel', d.MapelID);
        const soal = baca_('Soal').map(s => s.ID), ids = String(d.DaftarSoalID || '').split(',').filter(Boolean);
        wajib_(ids.length && ids.length <= 50 && ids.every(i => soal.indexOf(i) >= 0), 'Pilih 1 sampai 50 soal.');
        return simpan_('Misi', {
            ID: d.ID, NamaMisi: teks_(d.NamaMisi, 100, 'Nama misi'), MapelID: d.MapelID,
            Tingkat: angka_(d.Tingkat, 1, 12, 'Tingkat'), Level: angka_(d.Level, 1, 20, 'Level'),
            BintangPerBenar: angka_(d.BintangPerBenar, 1, 100, 'Bintang'), Status: pilih_(d.Status, ['Aktif', 'Nonaktif'], 'Status'),
            DaftarSoalID: ids.join(','), GuruID: u.refId
        });
    }, true);
}
function hapusMisi(t, id) {
    return sesi_(t, STAF, () => {
        wajib_(!baca_('SkorMisi').some(s => s.MisiID === id), 'Misi sudah punya skor. Ubah jadi Nonaktif.');
        return hapus_('Misi', id);
    }, true);
}
function mulaiMisi(t, id) {
    return sesi_(t, ['Siswa'], u => {
        const m = misiSiswa_(u, id);
        return {
            nama: m.NamaMisi, level: m.Level, soal: soalUjian_(m).map(s =>
                ({ ID: s.ID, Pertanyaan: s.Pertanyaan, PilihanA: s.PilihanA, PilihanB: s.PilihanB, PilihanC: s.PilihanC, PilihanD: s.PilihanD, Tipe: s.Tipe, Kategori: s.Kategori, Gambar: s.Gambar }))
        };
    });
}
function kirimMisi(t, id, jawab) {
    return sesi_(t, ['Siswa'], u => {
        const m = misiSiswa_(u, id), soal = soalUjian_(m);
        const ulasan = soal.map(s => ({ benar: (jawab || {})[s.ID] === s.KunciJawaban, kunci: s.KunciJawaban }));
        const benar = ulasan.filter(x => x.benar).length, bintang = benar * Number(m.BintangPerBenar);
        const lama = baca_('SkorMisi').find(s => s.MisiID === id && s.SiswaID === u.refId);
        if (!lama || bintang > Number(lama.Bintang)) simpan_('SkorMisi', { ID: lama && lama.ID, MisiID: id, SiswaID: u.refId, Bintang: bintang });
        return { skor: soal.length ? Math.round(benar / soal.length * 100) : 0, bintang: bintang, benar: benar, total: soal.length, ulasan: ulasan };
    }, true);
}
function peringkatGame(t, kid, p) {
    return sesi_(t, null, user => {
        const u = sebagai_(user, p);
        if (u.role === 'Siswa') kid = kelasSiswa_(u.refId);
        else { wajib_(STAF.indexOf(u.role) >= 0, 'Akses ditolak.'); cekKelas_(u, kid); }
        const skor = baca_('SkorMisi');
        return baca_('Siswa').filter(s => s.KelasID === kid)
            .map(s => ({ NamaSiswa: s.NamaSiswa, Saya: s.ID === u.refId, Bintang: skor.filter(x => x.SiswaID === s.ID).reduce((a, x) => a + Number(x.Bintang), 0) }))
            .filter(x => x.Bintang > 0).sort((a, b) => b.Bintang - a.Bintang)
            .map((x, i) => Object.assign(x, { Peringkat: i + 1 }));
    });
}

/* ===== TKA ===== */
function paketTerkunci_(id) { wajib_(!baca_('HasilTKA').some(h => h.PaketID === id), 'Paket sudah punya hasil siswa.'); }
function daftarPaketTKA(t) {
    return sesi_(t, TKA, () => {
        const soal = baca_('SoalTKA');
        return baca_('PaketTKA').map(p => Object.assign(p, { JumlahSoal: soal.filter(s => s.PaketID === p.ID).length }));
    });
}
function simpanPaketTKA(t, d) {
    return sesi_(t, TKA, () => {
        if (d.ID) cari_('PaketTKA', d.ID);
        return simpan_('PaketTKA', {
            ID: d.ID, NamaPaket: teks_(d.NamaPaket, 100, 'Nama paket'),
            Bidang: pilih_(d.Bidang, ['Literasi', 'Numerasi', 'Gabungan'], 'Bidang'), DurasiMenit: angka_(d.DurasiMenit, 10, 240, 'Durasi'),
            Token: teks_(d.Token, 20, 'Token').toUpperCase(), Status: pilih_(d.Status, ['Aktif', 'Terjadwal', 'Selesai', 'Nonaktif'], 'Status'),
            JadwalMulai: String(d.JadwalMulai || '').replace('T', ' ').slice(0, 16), Keterangan: String(d.Keterangan || '').slice(0, 300)
        });
    }, true);
}
function hapusPaketTKA(t, id) {
    return sesi_(t, TKA, () => {
        paketTerkunci_(id);
        baca_('SoalTKA').filter(s => s.PaketID === id).forEach(s => hapus_('SoalTKA', s.ID));
        return hapus_('PaketTKA', id);
    }, true);
}
function mulaiSesiTKA(t, id) {
    return sesi_(t, TKA, () => {
        cari_('PaketTKA', id); simpan_('PaketTKA', { ID: id, Status: 'Aktif' }); return true;
    }, true);
}
function daftarSoalTKA(t, pid) {
    return sesi_(t, TKA, () =>
        baca_('SoalTKA').filter(s => s.PaketID === pid).sort((a, b) => a.NomorSoal - b.NomorSoal));
}
function simpanSoalTKA(t, d) {
    return sesi_(t, TKA, () => {
        cari_('PaketTKA', d.PaketID);
        if (d.ID) paketTerkunci_(cari_('SoalTKA', d.ID).PaketID);
        paketTerkunci_(d.PaketID);
        const o = {
            ID: d.ID, PaketID: d.PaketID, NomorSoal: angka_(d.NomorSoal, 1, 200, 'Nomor soal'),
            Bidang: pilih_(d.Bidang, ['Literasi', 'Numerasi'], 'Bidang'), Kompetensi: String(d.Kompetensi || '').slice(0, 100),
        };
        Object.assign(o, rapiSoal_(d));
        return simpan_('SoalTKA', o);
    }, true);
}
function hapusSoalTKA(t, id) { return sesi_(t, TKA, () => { paketTerkunci_(cari_('SoalTKA', id).PaketID); return hapus_('SoalTKA', id); }, true); }
function hasilTKA(t) {
    return sesi_(t, TKA, () => {
        const siswa = baca_('Siswa'), kelas = baca_('Kelas'), paket = baca_('PaketTKA');
        const baris = baca_('HasilTKA').map(h => {
            const s = siswa.find(x => x.ID === h.SiswaID) || {};
            return {
                NISN: s.NISN || '', NamaSiswa: s.NamaSiswa || '-', NamaKelas: (kelas.find(k => k.ID === s.KelasID) || {}).NamaKelas || '-',
                NamaPaket: (paket.find(p => p.ID === h.PaketID) || {}).NamaPaket || '-', SkorLiterasi: h.SkorLiterasi, SkorNumerasi: h.SkorNumerasi, SkorTKA: Number(h.SkorTKA)
            };
        }).sort((a, b) => b.SkorTKA - a.SkorTKA).map((b, i) => Object.assign(b, { Peringkat: i + 1 }));
        return { target: baca_('Pengaturan')[0].TargetSkorTKA, baris: baris };
    });
}
function analisisTKA(t) {
    return sesi_(t, TKA, () => {
        const paket = baca_('PaketTKA');
        const hasil = baca_('HasilTKA').map(h => { let j = {}; try { j = JSON.parse(h.Jawaban || '{}'); } catch (e) { } return { pid: h.PaketID, j: j }; });
        const butir = baca_('SoalTKA').map(s => {
            const h = hasil.filter(x => x.pid === s.PaketID), benar = h.filter(x => x.j[s.ID] === s.KunciJawaban).length;
            return {
                NamaPaket: (paket.find(p => p.ID === s.PaketID) || {}).NamaPaket || '-', NomorSoal: s.NomorSoal, Bidang: s.Bidang,
                Kompetensi: s.Kompetensi, Pertanyaan: s.Pertanyaan, Benar: benar, Peserta: h.length, PersenBenar: h.length ? Math.round(benar / h.length * 100) : 0
            };
        });
        const kelompok = k => {
            const o = {};
            butir.filter(b => b.Peserta).forEach(b => { const n = b[k] || '-'; o[n] = o[n] || [0, 0]; o[n][0] += b.Benar; o[n][1] += b.Peserta; });
            return Object.keys(o).map(n => ({ Nama: n, Persen: Math.round(o[n][0] / o[n][1] * 100) }));
        };
        const catatan = {};
        baca_('CatatanTKA').forEach(c => catatan[c.Bidang] = { Ringkasan: c.Ringkasan });
        return { bidang: kelompok('Bidang'), kompetensi: kelompok('Kompetensi'), butir: butir, catatan: catatan };
    });
}
function simpanCatatanTKA(t, bidang, isi) {
    return sesi_(t, TKA, () => {
        pilih_(bidang, ['Literasi', 'Numerasi'], 'Bidang');
        const lama = baca_('CatatanTKA').find(c => c.Bidang === bidang);
        simpan_('CatatanTKA', { ID: lama && lama.ID, Bidang: bidang, Ringkasan: String(isi || '').slice(0, 2000) });
        return true;
    }, true);
}

/* ===== Rapor ===== */
function periode_() {
    const p = baca_('Pengaturan')[0];
    return {
        p: p, nilai: baca_('Nilai').filter(n => n.TahunAjaran === p.TahunAjaran && n.Semester === p.Semester),
        ujian: baca_('Ujian'), hasil: baca_('Hasil').filter(h => h.WaktuSelesai)
    };
}
function nilaiSiswa_(d, sid, mid) {
    const n = d.nilai.find(x => x.SiswaID === sid && x.MapelID === mid) || {};
    const ids = d.ujian.filter(x => x.MapelID === mid).map(x => x.ID);
    const harian = n.NilaiHarian ? Number(n.NilaiHarian) : '';
    const cbt = rata_(d.hasil.filter(h => h.SiswaID === sid && ids.indexOf(h.UjianID) >= 0).map(h => h.Skor));
    const akhir = rata_([harian, cbt]);
    return {
        NilaiHarian: harian, NilaiCBT: cbt, NilaiAkhir: akhir, DeskripsiCapaian: n.DeskripsiCapaian || '',
        Rincian: n.Rincian || '',
        StatusKKM: akhir === '' ? '' : (akhir >= Number(d.p.KKM) ? 'Tuntas' : 'Belum Tuntas')
    };
}
function rincian_(x) {
    const cek = v => v === '' || v == null ? '' : angka_(v, 0, 100, 'Nilai TP/SAS');
    return JSON.stringify({ tp: [0, 1, 2, 3].map(i => cek((x.tp || [])[i])), sas: cek(x.sas) });
}
function siswaKelas_(kid) { return baca_('Siswa').filter(s => s.KelasID === kid && s.Status !== 'Nonaktif'); }
function nilaiRaporKelas(t, kid, mid) {
    return sesi_(t, STAF, u => {
        cekMapel_(u, kid, mid); const d = periode_();
        return {
            kkm: Number(d.p.KKM), baris: siswaKelas_(kid).map(s =>
                Object.assign({ SiswaID: s.ID, NISN: s.NISN, NamaSiswa: s.NamaSiswa }, nilaiSiswa_(d, s.ID, mid)))
        };
    });
}
function simpanNilaiRapor(t, kid, mid, rows) {
    return sesi_(t, STAF, u => {
        cekMapel_(u, kid, mid); cari_('Mapel', mid);
        wajib_(Array.isArray(rows) && rows.length <= 60, 'Maksimal 60 siswa sekali simpan.');
        const d = periode_(), sah = siswaKelas_(kid).map(s => s.ID);
        // validasi semua baris dulu agar tidak tersimpan setengah
        const bersih = rows.filter(r => sah.indexOf(r.SiswaID) >= 0).map(r => ({
            SiswaID: r.SiswaID,
            NilaiHarian: r.NilaiHarian === '' || r.NilaiHarian == null ? '' : angka_(r.NilaiHarian, 0, 100, 'Nilai'),
            DeskripsiCapaian: String(r.DeskripsiCapaian || '').slice(0, 600),
            Rincian: r.Rincian ? rincian_(r.Rincian) : null
        }));
        bersih.forEach(r => {
            const x = d.nilai.find(n => n.SiswaID === r.SiswaID && n.MapelID === mid) || {};
            // Nilai diubah manual tanpa rincian: rincian lama tidak berlaku lagi
            if (r.Rincian === null) r.Rincian = String(r.NilaiHarian) === String(x.NilaiHarian || '') ? (x.Rincian || '') : '';
            simpan_('Nilai', Object.assign(r, { ID: x.ID, MapelID: mid, TahunAjaran: d.p.TahunAjaran, Semester: d.p.Semester }));
        });
        return { tersimpan: bersih.length };
    }, true);
}
function raporSiswa(t, sid, p) {
    return sesi_(t, STAF, user => {
        const u = sebagai_(user, p);
        if (u.role === 'Siswa') sid = u.refId;
        const s = cari_('Siswa', sid), d = periode_();
        if (u.role !== 'Siswa') cekKelas_(u, s.KelasID);
        const k = baca_('Kelas').find(x => x.ID === s.KelasID) || {};
        const baris = baca_('Mapel').map(m => Object.assign({ NamaMapel: m.NamaMapel }, nilaiSiswa_(d, sid, m.ID)));
        return {
            sekolah: d.p.NamaSekolah, tahunAjaran: d.p.TahunAjaran, semester: d.p.Semester, kkm: Number(d.p.KKM),
            siswa: { NamaSiswa: s.NamaSiswa, NISN: s.NISN, NamaKelas: k.NamaKelas || '-' },
            waliKelas: (baca_('Guru').find(g => g.ID === k.WaliKelasID) || {}).NamaGuru || '',
            baris: baris, rataRata: rata_(baris.map(b => b.NilaiAkhir)), kehadiran: absen_(sid)
        };
    });
}
function rekapRaporKelas(t, kid) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid); const d = periode_(), mapel = baca_('Mapel');
        return {
            mapel: mapel, baris: siswaKelas_(kid).map(s => {
                const nilai = {};
                mapel.forEach(m => { const v = nilaiSiswa_(d, s.ID, m.ID).NilaiAkhir; if (v !== '') nilai[m.ID] = v; });
                return { SiswaID: s.ID, NISN: s.NISN, NamaSiswa: s.NamaSiswa, nilai: nilai, rata: rata_(Object.keys(nilai).map(k => nilai[k])) };
            })
        };
    });
}

/* ===== Perbaikan: fungsi di bawah ini menggantikan versi lama di atas ===== */
function setup() {
    cekPemilik_();
    initDatabaseSheets_(ss_());
    folderBackup_(true);
}
function sesi_(token, peran, fn, tulis) {
    return aman_(() => {
        const s = CacheService.getScriptCache().get('s_' + token);
        wajib_(s, 'Sesi habis.');
        const u = JSON.parse(s);
        const cariAkun = () => baca_('Pengguna').find(x => (u.id && x.ID === u.id) || (u.username && String(x.Username || '').trim().toLowerCase() === String(u.username).trim().toLowerCase())) || baca_('Siswa').find(x => x.ID === u.id);
        let a = cariAkun();
        if (!a) {
            delete MEMO['Pengguna'];
            versi_('Pengguna', true);
            a = cariAkun();
        }
        wajib_(a && a.Status !== 'Nonaktif' && (!a.Role || a.Role === u.role), 'Sesi habis.');
        wajib_(!peran || peran.indexOf(u.role) >= 0, 'Akses ditolak.');
        if (!tulis) return fn(u);
        const kunci = LockService.getScriptLock(); kunci.waitLock(20000);
        MEMO = {}; TAB = {}; ANTRE = {};
        try { return fn(u); } finally { try { flush_(); } finally { ANTRE = null; kunci.releaseLock(); } }
    });
}
function login(username, pw, role) {
    return aman_(() => {
        const c = CacheService.getScriptCache(), kg = 'g_' + username, gagal = Number(c.get(kg) || 0);
        wajib_(gagal < 5, 'Terlalu banyak percobaan. Tunggu 10 menit.');
        const kl = 'lg_' + Math.floor(Date.now() / 60000), jml = Number(c.get(kl) || 0);
        wajib_(jml < 60, 'Server sibuk. Coba lagi sebentar.');
        c.put(kl, String(jml + 1), 65);
        let u = baca_('Pengguna').find(x => x.Username === username && x.Role === role && x.Status === 'Aktif');
        let cocok = u && hash_(pw, u.Salt) === u.Hash;
        if (!u && role === 'Siswa') {
            const s = baca_('Siswa').find(x => x.NISN === username && x.Status !== 'Nonaktif');
            const k = s && baca_('Kelas').find(x => x.ID === s.KelasID);
            if (k && k.PINKelas && k.PINKelas === pw) { u = { ID: s.ID, Username: s.NISN, NamaLengkap: s.NamaSiswa, RefID: s.ID }; cocok = true; }
        }
        if (!cocok) { c.put(kg, String(gagal + 1), 600); throw new Error('Username atau password salah.'); }
        const user = { id: u.ID, username: u.Username, nama: u.NamaLengkap, role: role, refId: u.RefID };
        const token = Utilities.getUuid();
        c.put('s_' + token, JSON.stringify(user), 21600);
        return { token: token, user: user };
    });
}

function dash_(u) {
    const kartu = a => a.map(x => ({ judul: x[0], nilai: x[1], sub: x[2] || '' }));
    const grafik = a => ({ label: a.map(x => x[0]), nilai: a.map(x => x[1]) });
    const tgl = mundur => Utilities.formatDate(new Date(Date.now() - mundur * 864e5), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const persen = a => a.length ? Math.round(a.filter(x => x.Status === 'Hadir').length / a.length * 1000) / 10 : 0;
    if (u.role === 'KoordinatorTKA') {
        const hasil = baca_('HasilTKA'), paket = baca_('PaketTKA');
        const g = grafik(paket.map(p => [p.NamaPaket, rata_(hasil.filter(h => h.PaketID === p.ID).map(h => h.SkorTKA))]).filter(x => x[1] !== ''));
        g.target = Number(baca_('Pengaturan')[0].TargetSkorTKA);
        return { tipe: 'tka', grafikTKA: g, kartu: kartu([['Paket TKA', paket.length], ['Soal TKA', baca_('SoalTKA').length], ['Hasil Masuk', hasil.length]]) };
    }
    const d = periode_();
    if (u.role === 'Siswa') {
        const mapel = baca_('Mapel'), misi = baca_('Misi');
        const selesai = d.hasil.filter(h => h.SiswaID === u.refId);
        const nilai = selesai.slice(-8).map(h => {
            const x = d.ujian.find(y => y.ID === h.UjianID) || {};
            return [(mapel.find(m => m.ID === x.MapelID) || {}).KodeMapel || '-', Number(h.Skor)];
        });
        let total = 0;
        const bintang = baca_('SkorMisi').filter(s => s.SiswaID === u.refId).map(s => {
            total += Number(s.Bintang);
            return [(misi.find(m => m.ID === s.MisiID) || {}).NamaMisi || '-', total];
        });
        return {
            tipe: 'siswa', grafikNilai: grafik(nilai), grafikBintang: grafik(bintang),
            kartu: kartu([['Kehadiran', absen_(u.refId).Persen + '%'], ['Ujian Selesai', selesai.length], ['Total Bintang', total]])
        };
    }
    const kelas = kelasBoleh_(u), ids = kelas.map(k => k.ID), mapel = baca_('Mapel');
    const siswa = baca_('Siswa').filter(s => ids.indexOf(s.KelasID) >= 0 && s.Status !== 'Nonaktif');
    const kelasDari = {}; siswa.forEach(s => kelasDari[s.ID] = s.KelasID);
    const absen = baca_('Absensi').filter(a => kelasDari[a.SiswaID]);

    const hadir = [];
    for (let i = 6; i >= 0; i--) {
        const t = tgl(i), a = absen.filter(x => x.Tanggal === t);
        if (a.length) hadir.push([t.slice(8) + '/' + t.slice(5, 7), persen(a)]);
    }
    const perMapel = [], belum = [], belumSiswa = {};
    mapel.forEach(m => {
        const semua = siswa.map(s => {
            const n = nilaiSiswa_(d, s.ID, m.ID);
            if (n.StatusKKM === 'Belum Tuntas') { belum.push({ NamaSiswa: s.NamaSiswa, Mapel: m.NamaMapel, NilaiAkhir: n.NilaiAkhir }); belumSiswa[s.ID] = 1; }
            return n.NilaiAkhir;
        });
        const r = rata_(semua);
        if (r !== '') perMapel.push([m.KodeMapel, r]);
    });
    const batas = tgl(30);
    const rendah = kelas.map(k => {
        const a = absen.filter(x => kelasDari[x.SiswaID] === k.ID && x.Tanggal >= batas);
        return { NamaKelas: k.NamaKelas, Persen: persen(a), ada: a.length };
    }).filter(x => x.ada).sort((a, b) => a.Persen - b.Persen).slice(0, 4);
    const sekarang = kini_();
    const berakhir = d.ujian.filter(x => ids.indexOf(x.KelasID) >= 0 && x.TanggalSelesai >= sekarang)
        .sort((a, b) => a.TanggalSelesai.localeCompare(b.TanggalSelesai)).slice(0, 4)
        .map(x => ({ JudulUjian: x.JudulUjian, TanggalSelesai: x.TanggalSelesai }));

    return {
        tipe: 'staff', grafikKehadiran: grafik(hadir), grafikNilai: grafik(perMapel),
        analitik: {
            belumTuntas: belum.sort((a, b) => a.NilaiAkhir - b.NilaiAkhir).slice(0, 5),
            jumlahBelumTuntas: Object.keys(belumSiswa).length, kehadiranTerendah: rendah, ujianBerakhir: berakhir
        },
        kartu: kartu([['Siswa', siswa.length], ['Kelas', ids.length],
        ['Materi', baca_('Materi').filter(x => ids.indexOf(x.KelasID) >= 0).length],
        ['Ujian', d.ujian.filter(x => ids.indexOf(x.KelasID) >= 0).length]])
    };
}

function imporData(t, jenis, rows) {
    const peran = { BankSoal: STAF, Siswa: ADMIN, SoalTKA: TKA }[jenis];
    return sesi_(t, peran || ADMIN, u => {
        wajib_(peran, 'Jenis impor belum tersedia.');
        wajib_(Array.isArray(rows) && rows.length <= 500, 'Maksimal 500 baris.');
        const mapel = baca_('Mapel'), kelas = baca_('Kelas'), nisn = baca_('Siswa').map(s => s.NISN);
        const paket = baca_('PaketTKA'), terkunci = baca_('HasilTKA').map(h => h.PaketID);
        const nomor = baca_('SoalTKA').map(s => s.PaketID + '|' + Number(s.NomorSoal));
        const galat = []; let n = 0;
        rows.forEach((r, i) => {
            try {
                if (jenis === 'Siswa') {
                    const k = wajib_(kelas.find(x => x.NamaKelas === r.NamaKelas), 'Kelas tidak ada');
                    wajib_(r.NISN && r.NamaSiswa && nisn.indexOf(r.NISN) < 0, 'NISN kosong/ganda atau nama kosong');
                    simpan_('Siswa', { NISN: r.NISN, NamaSiswa: r.NamaSiswa, KelasID: k.ID, JenisKelamin: r.JenisKelamin, Status: 'Aktif' });
                    nisn.push(r.NISN);
                } else if (jenis === 'BankSoal') {
                    const m = wajib_(mapel.find(x => x.KodeMapel.toUpperCase() === String(r.KodeMapel).toUpperCase()), 'Kode mapel tidak ada');
                    simpan_('Soal', Object.assign({}, r, rapiSoal_(r), { ID: '', MapelID: m.ID, GuruID: u.refId }));
                } else {
                    const p = wajib_(paket.find(x => x.NamaPaket === String(r.NamaPaket).trim()), 'Nama paket tidak ditemukan');
                    wajib_(terkunci.indexOf(p.ID) < 0, 'Paket sudah punya hasil siswa');
                    const o = {
                        PaketID: p.ID, NomorSoal: angka_(r.NomorSoal, 1, 200, 'Nomor soal'),
                        Bidang: pilih_(r.Bidang, ['Literasi', 'Numerasi'], 'Bidang'), Kompetensi: String(r.Kompetensi || '').slice(0, 100),
                    };
                    Object.assign(o, rapiSoal_(r));
                    const kunci = p.ID + '|' + o.NomorSoal;
                    wajib_(nomor.indexOf(kunci) < 0, 'Nomor soal ' + o.NomorSoal + ' sudah ada');
                    simpan_('SoalTKA', o);
                    nomor.push(kunci);
                }
                n++;
            } catch (e) { galat.push('Baris ' + (i + 2) + ': ' + e.message); }
        });
        return { berhasil: n, gagal: galat.length, galat: galat, kredensial: [] };
    }, true);
}
// ===== AKHIR BLOK: BAGIAN_2 =====

/* ===== Pengawasan CBT & Backup Drive ===== */
function catatPelanggaran(t, ujianId) {
    return sesi_(t, ['Siswa'], u => {
        const h = baca_('Hasil').find(r => r.UjianID === ujianId && r.SiswaID === u.refId && !r.WaktuSelesai);
        if (h) simpan_('Hasil', { ID: h.ID, Pelanggaran: Number(h.Pelanggaran || 0) + 1 });
        return true;
    }, true);
}
function bacaBuku_(buku, n) {
    const sh = buku.getSheetByName(n); if (!sh) return null;
    const v = sh.getDataRange().getDisplayValues(), h = v.shift();
    return v.filter(r => r[0]).map(r => h.reduce((o, k, i) => (o[k] = r[i], o), {}));
}
function tulisBuku_(buku, n, data) {
    const sh = buku.getSheetByName(n), h = CONFIG[n];
    const nilai = [h].concat(data.map(o => h.map(k => { const s = String(o[k] == null ? '' : o[k]); return /^[=+\-@]/.test(s) ? "'" + s : s; })));
    if (nilai.length > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), nilai.length - sh.getMaxRows());
    sh.clearContents();
    sh.getRange(1, 1, nilai.length, h.length).setNumberFormat('@').setValues(nilai);
    delete TAB[n]; versi_(n, true);
}
// apakah baris x termasuk semester aktif p
function diSemester_(n, x, projek, p) {
    const cocok = y => y.TahunAjaran === p.TahunAjaran && y.Semester === p.Semester;
    return n === 'NilaiP5' ? projek.some(j => j.ID === x.ProjekID && cocok(j)) : cocok(x);
}
function folderBackup_(buatJikaBelumAda) {
    const props = PropertiesService.getScriptProperties();
    const fid = String(props.getProperty('DRIVE_FOLDER_ID') || '').trim();
    if (fid) {
        try {
            const f = DriveApp.getFolderById(fid);
            if (f && !f.isTrashed()) return f;
        } catch (e) {}
    }
    const nama = 'Backup SuGu Edu';
    const cari = DriveApp.getFoldersByName(nama);
    let folder = cari.hasNext() ? cari.next() : (buatJikaBelumAda ? DriveApp.createFolder(nama) : null);
    if (folder) {
        try { props.setProperty('DRIVE_FOLDER_ID', folder.getId()); } catch (e) {}
    }
    return folder;
}
function backupDrive(t, cakupan) {
    return sesi_(t, ADMIN, () => {
        const ss = ss_();
        const jenis = pilih_(cakupan || 'semua', ['semua', 'semester'], 'Cakupan');
        const p = baca_('Pengaturan')[0] || { TahunAjaran: 'NA', Semester: 'Ganjil' };
        const ta = String(p.TahunAjaran || 'NA').replace(/[\/\s]+/g, '-');
        const sem = String(p.Semester || 'Ganjil').replace(/\s+/g, '-');
        const folder = folderBackup_(true);
        const namaFile = ['SuGuEdu', jenis === 'semester' ? 'SemesterSaja' : 'Lengkap', ta, sem, kini_('yyyy-MM-dd_HHmm')].join('_');
        const file = DriveApp.getFileById(ss.getId()).makeCopy(namaFile, folder);
        if (jenis === 'semester') {
            // buang data nilai semester lain dari salinan
            const buku = SpreadsheetApp.openById(file.getId()), projek = bacaBuku_(buku, 'Projek') || [];
            PER_SEMESTER.forEach(n => { const d = bacaBuku_(buku, n); if (d) tulisBuku_(buku, n, d.filter(x => diSemester_(n, x, projek, p))); });
        }
        return { nama: file.getName(), url: file.getUrl(), folderUrl: folder.getUrl() };
    }, true);
}

// Jalankan langsung dari Editor Apps Script (Run) untuk menguji izin & pembuatan file backup di Google Drive.
function tesBackupDrive() {
    cekPemilik_();
    const ss = ss_();
    const folder = folderBackup_(true);
    const file = DriveApp.getFileById(ss.getId()).makeCopy('SuGuEdu_TesBackup_' + kini_('yyyy-MM-dd_HHmm'), folder);
    Logger.log('SUKSES! Folder: ' + folder.getUrl());
    Logger.log('SUKSES! File baru: ' + file.getName() + ' -> ' + file.getUrl());
}

/* ===== Wali Kelas ===== */
CONFIG.WaliKelas = ['ID', 'TahunAjaran', 'Semester', 'SiswaID', 'Sakit', 'Izin', 'Alpa', 'Catatan', 'Status'];
const STATUS_AKHIR = ['', 'Naik Kelas', 'Tinggal di Kelas', 'Lulus', 'Tidak Lulus'];
function bahanWali_(u, kid) {
    cekKelas_(u, kid);
    wajib_(u.role !== 'Guru' || cari_('Kelas', kid).WaliKelasID === u.refId, 'Khusus wali kelas.');
    const d = periode_(), awal = Number(d.p.TahunAjaran.slice(0, 4)), ganjil = d.p.Semester === 'Ganjil';
    const dari = ganjil ? awal + '-07-01' : (awal + 1) + '-01-01', sampai = ganjil ? awal + '-12-31' : (awal + 1) + '-06-30';
    const isian = baca_('WaliKelas').filter(w => w.TahunAjaran === d.p.TahunAjaran && w.Semester === d.p.Semester);
    const absen = baca_('Absensi').filter(a => a.Tanggal >= dari && a.Tanggal <= sampai);
    const baris = siswaKelas_(kid).map(s => {
        const w = isian.find(x => x.SiswaID === s.ID), h = hitung_(absen.filter(a => a.SiswaID === s.ID));
        return {
            ID: w ? w.ID : '', SiswaID: s.ID, NISN: s.NISN, NamaSiswa: s.NamaSiswa, JenisKelamin: s.JenisKelamin,
            Sakit: w ? w.Sakit : h.Sakit, Izin: w ? w.Izin : h.Izin, Alpa: w ? w.Alpa : h.Alpa, Catatan: w ? w.Catatan : '', Status: w ? w.Status : ''
        };
    });
    return { d: d, baris: baris };
}
function waliKelasData(t, kid) { return sesi_(t, STAF, u => bahanWali_(u, kid).baris); }
function simpanWaliKelas(t, kid, rows) {
    return sesi_(t, STAF, u => {
        wajib_(Array.isArray(rows) && rows.length <= 60, 'Maksimal 60 siswa.');
        const x = bahanWali_(u, kid), p = x.d.p;
        const bersih = rows.map(r => {
            const lama = x.baris.find(b => b.SiswaID === r.SiswaID);
            if (!lama) return null;
            return {
                ID: lama.ID, TahunAjaran: p.TahunAjaran, Semester: p.Semester, SiswaID: r.SiswaID,
                Sakit: angka_(r.Sakit, 0, 200, 'Sakit'), Izin: angka_(r.Izin, 0, 200, 'Izin'), Alpa: angka_(r.Alpa, 0, 200, 'Tanpa keterangan'),
                Catatan: String(r.Catatan || '').slice(0, 600), Status: pilih_(r.Status || '', STATUS_AKHIR, 'Status')
            };
        }).filter(Boolean);
        bersih.forEach(r => simpan_('WaliKelas', r));
        return { tersimpan: bersih.length };
    }, true);
}
function cetakRaporData(t, kid, sid) {
    return sesi_(t, STAF, u => {
        const x = bahanWali_(u, kid), d = x.d;
        const peta = baca_('Mapping').filter(m => m.KelasID === kid).map(m => m.MapelID);
        const mapel = baca_('Mapel').filter(m => !peta.length || peta.indexOf(m.ID) >= 0);
        const kelas = baca_('Kelas').find(k => k.ID === kid);
        const projek = baca_('Projek').filter(p => p.KelasID === kid && p.TahunAjaran === d.p.TahunAjaran && p.Semester === d.p.Semester);
        const np5 = baca_('NilaiP5'), eks = baca_('Ekskul');
        const neks = baca_('NilaiEkskul').filter(n => n.TahunAjaran === d.p.TahunAjaran && n.Semester === d.p.Semester);
        x.baris.forEach(b => {
            Object.assign(b, baca_('Siswa').find(s => s.ID === b.SiswaID), { ID: b.ID, Status: b.Status });
            b.ekskul = neks.filter(n => n.SiswaID === b.SiswaID).map(n => ({ Nama: (eks.find(e => e.ID === n.EkskulID) || {}).NamaEkskul || '-', Predikat: n.Predikat, Keterangan: n.Keterangan }));
            b.p5 = projek.map(p => {
                const n = np5.find(y => y.ProjekID === p.ID && y.SiswaID === b.SiswaID) || {}, c = String(n.Capaian || '').split(',');
                return { Tema: p.Tema, Kegiatan: p.NamaKegiatan, Catatan: n.Catatan || '', target: p.Target.split('\n').map((t, i) => ({ Target: t, Capaian: c[i] || '-' })) };
            });
        });
        return {
            ref: d.p, sekolah: d.p.NamaSekolah, tahunAjaran: d.p.TahunAjaran, semester: d.p.Semester, kelas: kelas.NamaKelas,
            wali: (baca_('Guru').find(g => g.ID === kelas.WaliKelasID) || {}).NamaGuru || '',
            siswa: x.baris.filter(b => !sid || b.SiswaID === sid).map(b => Object.assign(b, {
                nilai: mapel.map(m => Object.assign({ Mapel: m.NamaMapel }, nilaiSiswa_(d, b.SiswaID, m.ID)))
            }))
        };
    });
}

/* ===== Data Referensi ===== */
const KOLOM_REF = ['KepalaSekolah', 'NIPKepala', 'Alamat', 'TempatRapor', 'TanggalRapor', 'LogoURL'];
KOLOM_REF.forEach(k => CONFIG.Pengaturan.push(k));
CONFIG.Mapping = ['ID', 'KelasID', 'MapelID', 'GuruID'];
CONFIG.Ekskul = ['ID', 'NamaEkskul'];
function referensiData(t) {
    return sesi_(t, ADMIN, () => ({
        pengaturan: baca_('Pengaturan')[0], mapping: baca_('Mapping'), ekskul: baca_('Ekskul'),
        kelas: baca_('Kelas').map(k => ({ ID: k.ID, Nama: k.NamaKelas })), mapel: baca_('Mapel').map(m => ({ ID: m.ID, Nama: m.NamaMapel })),
        guru: baca_('Guru').map(x => ({ ID: x.ID, Nama: x.NamaGuru }))
    }));
}
function simpanReferensi(t, d) {
    return sesi_(t, ADMIN, () => {
        const o = { ID: baca_('Pengaturan')[0].ID };
        KOLOM_REF.filter(k => k !== 'LogoURL').forEach(k => o[k] = String(d[k] || '').trim().slice(0, 300));
        simpan_('Pengaturan', o); return true;
    }, true);
}
function tambahMapping(t, d) {
    return sesi_(t, ADMIN, () => {
        cari_('Kelas', d.KelasID); cari_('Mapel', d.MapelID); cari_('Guru', d.GuruID);
        const lama = baca_('Mapping').find(m => m.KelasID === d.KelasID && m.MapelID === d.MapelID);
        simpan_('Mapping', { ID: lama && lama.ID, KelasID: d.KelasID, MapelID: d.MapelID, GuruID: d.GuruID }); return true;
    }, true);
}
function tambahEkskul(t, nama) {
    return sesi_(t, ADMIN, () => {
        const n = teks_(nama, 60, 'Nama ekstrakurikuler');
        wajib_(!baca_('Ekskul').some(e => e.NamaEkskul.toLowerCase() === n.toLowerCase()), 'Sudah ada.');
        simpan_('Ekskul', { NamaEkskul: n }); return true;
    }, true);
}
function hapusReferensi(t, jenis, id) { return sesi_(t, ADMIN, () => hapus_(pilih_(jenis, ['Mapping', 'Ekskul'], 'Jenis'), id), true); }

/* ===== P5, Ekstrakurikuler & TP ===== */
CONFIG.Projek = ['ID', 'TahunAjaran', 'Semester', 'Tema', 'NamaKegiatan', 'Target', 'KelasID', 'KoordinatorID', 'Kelompok'];
CONFIG.NilaiP5 = ['ID', 'ProjekID', 'SiswaID', 'Capaian', 'Catatan'];
CONFIG.NilaiEkskul = ['ID', 'TahunAjaran', 'Semester', 'SiswaID', 'EkskulID', 'Predikat', 'Keterangan'];
CONFIG.TP = ['ID', 'MapelID', 'KelasID', 'Tujuan'];
function penilaianData(t, kid) {
    return sesi_(t, STAF, u => {
        const p = baca_('Pengaturan')[0], semua = baca_('Kelas'), boleh = kelasBoleh_(u).map(k => k.ID);
        const periode = x => x.TahunAjaran === p.TahunAjaran && x.Semester === p.Semester;
        const projek = baca_('Projek').filter(periode);
        const kelas = semua.filter(k => boleh.indexOf(k.ID) >= 0 || projek.some(x => x.KelasID === k.ID && x.KoordinatorID === u.refId));
        if (!kelas.length) return { kelas: [] };
        const k = kelas.find(x => x.ID === kid) || kelas[0];
        const wali = u.role === 'SuperAdmin' || k.WaliKelasID === u.refId;
        const ajar = baca_('Mapping').filter(m => m.KelasID === k.ID && m.GuruID === u.refId).map(m => m.MapelID);
        const siswa = siswaKelas_(k.ID), ids = siswa.map(s => s.ID);
        const milik = projek.filter(x => x.KelasID === k.ID && (wali || x.KoordinatorID === u.refId));
        return {
            kid: k.ID, wali: wali, admin: u.role === 'SuperAdmin',
            kelas: kelas.map(x => ({ ID: x.ID, Nama: x.NamaKelas })),
            mapel: baca_('Mapel').filter(m => wali || ajar.indexOf(m.ID) >= 0).map(m => ({ ID: m.ID, Nama: m.NamaMapel })),
            guru: baca_('Guru').map(x => ({ ID: x.ID, Nama: x.NamaGuru })),
            siswa: siswa.map(s => ({ ID: s.ID, NISN: s.NISN, Nama: s.NamaSiswa })),
            tp: baca_('TP').filter(x => x.KelasID === k.ID),
            ekskul: wali ? baca_('Ekskul') : [],
            nilaiEkskul: wali ? baca_('NilaiEkskul').filter(x => periode(x) && ids.indexOf(x.SiswaID) >= 0) : [],
            projek: milik.map(x => Object.assign(x, { bisaNilai: u.role === 'SuperAdmin' || x.KoordinatorID === u.refId })),
            nilaiP5: baca_('NilaiP5').filter(n => milik.some(x => x.ID === n.ProjekID))
        };
    });
}
function tambahTP(t, d) {
    return sesi_(t, STAF, u => {
        cekMapel_(u, d.KelasID, d.MapelID);
        simpan_('TP', { MapelID: d.MapelID, KelasID: d.KelasID, Tujuan: teks_(d.Tujuan, 500, 'Tujuan pembelajaran') }); return true;
    }, true);
}
function hapusTP(t, id) { return sesi_(t, STAF, u => { const x = cari_('TP', id); cekMapel_(u, x.KelasID, x.MapelID); return hapus_('TP', id); }, true); }
function simpanProjek(t, d) {
    return sesi_(t, ADMIN, () => {
        cari_('Kelas', d.KelasID); cari_('Guru', d.KoordinatorID);
        const p = baca_('Pengaturan')[0];
        const target = teks_(d.Target, 1500, 'Target capaian').split('\n').map(s => s.trim()).filter(Boolean).join('\n');
        simpan_('Projek', {
            TahunAjaran: p.TahunAjaran, Semester: p.Semester, Tema: teks_(d.Tema, 100, 'Tema'), NamaKegiatan: teks_(d.NamaKegiatan, 100, 'Kegiatan'),
            Target: target, KelasID: d.KelasID, KoordinatorID: d.KoordinatorID
        }); return true;
    }, true);
}
function hapusProjek(t, id) {
    return sesi_(t, ADMIN, () => {
        wajib_(!baca_('NilaiP5').some(n => n.ProjekID === id), 'Projek sudah punya nilai.');
        return hapus_('Projek', id);
    }, true);
}
function simpanNilaiP5(t, pid, rows) {
    return sesi_(t, STAF, u => {
        const p = cari_('Projek', pid);
        wajib_(u.role === 'SuperAdmin' || p.KoordinatorID === u.refId, 'Khusus koordinator projek.');
        const sah = siswaKelas_(p.KelasID).map(s => s.ID), lama = baca_('NilaiP5').filter(n => n.ProjekID === pid);
        rows.filter(r => sah.indexOf(r.SiswaID) >= 0).forEach(r => {
            const x = lama.find(n => n.SiswaID === r.SiswaID) || {};
            const c = r.Capaian.map(v => pilih_(v, ['', 'BB', 'MB', 'BSH', 'SB'], 'Capaian')).join(',');
            simpan_('NilaiP5', { ID: x.ID, ProjekID: pid, SiswaID: r.SiswaID, Capaian: c, Catatan: String(r.Catatan || '').slice(0, 400) });
        });
        return true;
    }, true);
}
function simpanKelompokP5(t, pid, rows) {
    return sesi_(t, STAF, u => {
        const p = cari_('Projek', pid);
        wajib_(u.role === 'SuperAdmin' || p.KoordinatorID === u.refId, 'Khusus koordinator projek.');
        wajib_(Array.isArray(rows) && rows.length <= 60, 'Maksimal 60 siswa.');
        const sah = siswaKelas_(p.KelasID).map(s => s.ID), peta = {};
        rows.forEach(r => { const n = String(r.Kelompok || '').trim().slice(0, 30); if (n && sah.indexOf(r.SiswaID) >= 0) peta[r.SiswaID] = n; });
        simpan_('Projek', { ID: pid, Kelompok: JSON.stringify(peta) });
        return true;
    }, true);
}
function simpanNilaiEkskul(t, kid, eid, rows) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid); cari_('Ekskul', eid);
        wajib_(u.role === 'SuperAdmin' || cari_('Kelas', kid).WaliKelasID === u.refId, 'Khusus wali kelas.');
        const p = baca_('Pengaturan')[0], sah = siswaKelas_(kid).map(s => s.ID);
        const lama = baca_('NilaiEkskul').filter(n => n.EkskulID === eid && n.TahunAjaran === p.TahunAjaran && n.Semester === p.Semester);
        rows.filter(r => sah.indexOf(r.SiswaID) >= 0).forEach(r => {
            const x = lama.find(n => n.SiswaID === r.SiswaID);
            const pred = pilih_(r.Predikat, ['', 'Sangat Baik', 'Baik', 'Cukup', 'Kurang'], 'Predikat');
            if (!pred) { if (x) hapus_('NilaiEkskul', x.ID); return; }
            simpan_('NilaiEkskul', { ID: x && x.ID, TahunAjaran: p.TahunAjaran, Semester: p.Semester, SiswaID: r.SiswaID, EkskulID: eid, Predikat: pred, Keterangan: String(r.Keterangan || '').slice(0, 300) });
        });
        return true;
    }, true);
}

/* ===== Status Penilaian & Pemulihan ===== */
function statusNilai(t) {
    return sesi_(t, STAF, u => {
        const d = periode_(), guru = baca_('Guru'), peta = baca_('Mapping'), mapel = baca_('Mapel');
        const semua = baca_('Nilai'), baris = [], ids = {};
        kelasBoleh_(u).forEach(k => {
            const siswa = siswaKelas_(k.ID); siswa.forEach(s => ids[s.ID] = 1);
            peta.filter(m => m.KelasID === k.ID && (u.role !== 'Guru' || m.GuruID === u.refId || k.WaliKelasID === u.refId)).forEach(m => {
                const n = siswa.map(s => nilaiSiswa_(d, s.ID, m.MapelID));
                baris.push({
                    Kelas: k.NamaKelas, Mapel: (mapel.find(x => x.ID === m.MapelID) || {}).NamaMapel || '-',
                    Guru: (guru.find(x => x.ID === m.GuruID) || {}).NamaGuru || '-', Terisi: n.filter(x => x.NilaiHarian !== '').length,
                    Total: siswa.length, Rata: rata_(n.map(x => x.NilaiAkhir))
                });
            });
        });
        const per = {};
        semua.filter(n => ids[n.SiswaID] && n.NilaiHarian !== '').forEach(n => {
            const p = n.TahunAjaran + ' ' + n.Semester; (per[p] = per[p] || []).push(n.NilaiHarian);
        });
        const urut = p => p.replace('Genap', '2').replace('Ganjil', '1');
        return { baris: baris, tren: Object.keys(per).sort((a, b) => urut(a).localeCompare(urut(b))).map(p => ({ Periode: p, Rata: rata_(per[p]) })) };
    });
}
const PER_SEMESTER = ['Nilai', 'WaliKelas', 'NilaiEkskul', 'Projek', 'NilaiP5'];
function fileBackup_() {
    const folder = folderBackup_(false), hasil = [];
    if (!folder) return hasil;
    const it = folder.getFiles();
    while (it.hasNext()) { const f = it.next(); hasil.push({ id: f.getId(), nama: f.getName() }); }
    return hasil.sort((a, b) => b.nama.slice(-15).localeCompare(a.nama.slice(-15)));
}
function daftarBackup(t) { return sesi_(t, ADMIN, () => fileBackup_()); }
function pulihkanBackup(t, id, cakupan, konfirmasi) {
    return sesi_(t, ADMIN, () => {
        wajib_(konfirmasi === 'PULIHKAN', 'Ketik PULIHKAN untuk melanjutkan.');
        pilih_(cakupan, ['semua', 'semester'], 'Cakupan');
        wajib_(fileBackup_().some(f => f.id === id), 'File backup tidak ditemukan.');
        wajib_(cakupan !== 'semua' || !fileBackup_().some(f => f.id === id && f.nama.indexOf('_SemesterSaja_') >= 0), 'File ini backup satu semester. Pilih "Semester aktif saja".');
        const asal = SpreadsheetApp.openById(id), ss = ss_(), p = baca_('Pengaturan')[0];
        // cadangan pengaman sebelum menimpa data
        const folder = folderBackup_(true);
        DriveApp.getFileById(ss.getId()).makeCopy('SuGuEdu_SebelumPulih_' + kini_('yyyy-MM-dd_HHmm'), folder);
        // baca semua dulu, baru tulis
        const lama = bacaBuku_(asal, 'Projek') || [], kini = bacaBuku_(ss, 'Projek') || [];
        const rencana = (cakupan === 'semua' ? Object.keys(CONFIG) : PER_SEMESTER).map(n => {
            let data = bacaBuku_(asal, n); if (!data) return null;
            if (cakupan === 'semester')
                data = bacaBuku_(ss, n).filter(x => !diSemester_(n, x, kini, p)).concat(data.filter(x => diSemester_(n, x, lama, p)));
            return { n: n, data: data };
        }).filter(Boolean);
        rencana.forEach(r => { tulisBuku_(ss, r.n, r.data); delete MEMO[r.n]; });
        return { sheet: rencana.length };
    }, true);
}

// ===== BLOK: DATA_SISWA_LANDING =====
const KOLOM_SISWA = ['NIS', 'TempatLahir', 'TanggalLahir', 'NamaAyah', 'PekerjaanAyah', 'NamaIbu', 'PekerjaanIbu'];
KOLOM_SISWA.forEach(k => CONFIG.Siswa.push(k));
CONFIG.Landing = ['ID', 'Isi'];

function dataSiswa(t) {
    return sesi_(t, STAF, u => {
        const kelas = kelasBoleh_(u);
        return baca_('Siswa').filter(s => u.role === 'SuperAdmin' || kelas.some(k => k.ID === s.KelasID))
            .map(s => Object.assign(s, { NamaKelas: (kelas.find(k => k.ID === s.KelasID) || {}).NamaKelas || '' }));
    });
}
function rapikanKelas_(x) { return String(x || '').toUpperCase().replace(/KELAS|\s/g, ''); }
function imporDataSiswa(t, rows) {
    return sesi_(t, ADMIN, () => {
        wajib_(Array.isArray(rows) && rows.length <= 500, 'Maksimal 500 baris.');
        const kelas = baca_('Kelas'), galat = []; let n = 0;
        rows.forEach((r, i) => {
            try {
                const nisn = teks_(r.NISN, 20, 'NISN');
                const lama = baca_('Siswa').find(s => s.NISN === nisn);
                wajib_(!r.ID || (lama && lama.ID === r.ID) || !lama, 'NISN sudah dipakai');
                const k = wajib_(kelas.find(x => rapikanKelas_(x.NamaKelas) === rapikanKelas_(r.NamaKelas)), 'Kelas "' + (r.NamaKelas || '') + '" tidak ada di Data Master');
                const o = {
                    ID: r.ID || (lama && lama.ID), NISN: nisn, NamaSiswa: teks_(r.NamaSiswa, 100, 'Nama'), KelasID: k.ID,
                    JenisKelamin: r.JenisKelamin || (lama && lama.JenisKelamin) || 'L', Status: (r.Status === 'Aktif' || r.Status === 'Nonaktif') ? r.Status : (lama && lama.Status) || 'Aktif'
                };
                KOLOM_SISWA.forEach(c => { if (r[c] !== undefined) o[c] = String(r[c]).trim().slice(0, 100); });
                simpan_('Siswa', o); n++;
            } catch (e) { galat.push('Baris ' + (i + 2) + ': ' + e.message); }
        });
        return { berhasil: n, galat: galat };
    }, true);
}

function legerData(t, kid) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid);
        const d = periode_(), wali = u.role !== 'Guru' || cari_('Kelas', kid).WaliKelasID === u.refId;
        const peta = baca_('Mapping').filter(m => m.KelasID === kid);
        const mapel = baca_('Mapel').filter(m => wali ? (!peta.length || peta.some(p => p.MapelID === m.ID)) : peta.some(p => p.MapelID === m.ID && p.GuruID === u.refId));
        return {
            kkm: Number(d.p.KKM), mapel: mapel, baris: siswaKelas_(kid).map(s => ({
                SiswaID: s.ID, NISN: s.NISN, Nama: s.NamaSiswa,
                JK: s.JenisKelamin, n: mapel.map(m => nilaiSiswa_(d, s.ID, m.ID))
            }))
        };
    });
}

function simpanLogo(t, url) {
    return sesi_(t, ADMIN, () => {
        wajib_(url === '' || (/^data:image\/(png|jpeg);base64,[A-Za-z0-9+\/=]+$/.test(url) && url.length < 48000), 'Logo tidak valid atau terlalu besar.');
        simpan_('Pengaturan', { ID: baca_('Pengaturan')[0].ID, LogoURL: url }); return url;
    }, true);
}

// publik: hanya isi halaman depan
function landingData() { return aman_(() => sheet_('Landing') ? (baca_('Landing')[0] || {}).Isi || '' : ''); }
function simpanLanding(t, isi) {
    return sesi_(t, ADMIN, () => {
        wajib_(String(isi).length < 45000, 'Teks terlalu panjang.'); JSON.parse(isi);
        simpan_('Landing', { ID: (baca_('Landing')[0] || {}).ID, Isi: isi }); return true;
    }, true);
}
// Jalankan dari editor Apps Script: melengkapi sheet/kolom dan melaporkan masalah di Log eksekusi
function perbaikiSheet() {
    cekPemilik_();
    Object.keys(CONFIG).forEach(n => {
        try { const t = siapSheet_(n); Logger.log('OK ' + n + ': ' + Math.max(0, t.ids.length - 1) + ' baris'); }
        catch (e) { Logger.log('ERROR sheet ' + n + ': ' + e.message); }
    });
    MEMO = {};
    const kelas = baca_('Kelas'), lepas = baca_('Siswa').filter(s => !kelas.some(k => k.ID === s.KelasID));
    if (!baca_('Pengaturan').length) Logger.log('MASALAH: sheet Pengaturan kosong, jalankan setup().');
    if (!kelas.length) Logger.log('MASALAH: belum ada kelas. Isi di Data Master.');
    if (lepas.length) Logger.log('MASALAH: ' + lepas.length + ' siswa belum punya kelas yang valid: ' + lepas.slice(0, 10).map(s => s.NamaSiswa).join(', '));
    Logger.log('Selesai.');
}
// ===== AKHIR BLOK: DATA_SISWA_LANDING =====

// ===== BLOK: MAPEL_GURU =====
function tambahMapelGuru(t, kid, kode, nama) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid);
        const k = teks_(kode, 10, 'Kode mapel').toUpperCase(), n = teks_(nama, 60, 'Nama mapel');
        const m = baca_('Mapel').find(x => x.KodeMapel.toUpperCase() === k || x.NamaMapel.toLowerCase() === n.toLowerCase())
            || simpan_('Mapel', { KodeMapel: k, NamaMapel: n });
        const peta = baca_('Mapping').find(x => x.KelasID === kid && x.MapelID === m.ID);
        wajib_(!peta || u.role !== 'Guru' || peta.GuruID === u.refId, 'Mapel ini sudah diajar guru lain di kelas tersebut.');
        if (!peta) simpan_('Mapping', { KelasID: kid, MapelID: m.ID, GuruID: u.role === 'Guru' ? u.refId : '' });
        return true;
    }, true);
}
// ===== AKHIR BLOK: MAPEL_GURU =====

// ===== BLOK: JENIS_SOAL =====
['Soal', 'SoalTKA'].forEach(n => CONFIG[n].push('Tipe', 'Kategori', 'Gambar'));
// Kunci: PG "B", MCMA "A,C", KATEGORI "1,2,1" (1 = Benar/Sesuai)
function rapiSoal_(d) {
    const o = {
        Tipe: pilih_(String(d.Tipe || 'PG').trim().toUpperCase(), ['PG', 'MCMA', 'KATEGORI'], 'Tipe soal'), Kategori: '',
        Gambar: String(d.Gambar || '').trim(), Pertanyaan: teks_(d.Pertanyaan, 3000, 'Pertanyaan')
    };
    wajib_(!o.Gambar || (/^(https:\/\/|data:image\/(png|jpeg);base64,)/.test(o.Gambar) && o.Gambar.length <= 32000), 'Gambar harus tautan https atau unggahan berukuran kecil.');
    ['A', 'B', 'C', 'D'].forEach(k => o['Pilihan' + k] = String(d['Pilihan' + k] == null ? '' : d['Pilihan' + k]).trim().slice(0, 500));
    const isi = ['A', 'B', 'C', 'D'].filter(k => o['Pilihan' + k]);
    wajib_(isi.length >= 2 && isi.join('') === 'ABCD'.slice(0, isi.length), 'Isi minimal 2 pilihan/pernyataan secara berurutan.');
    const teks = String(d.KunciJawaban || '').toUpperCase();
    let kunci;
    if (o.Tipe === 'KATEGORI') {
        o.Kategori = pilih_(d.Kategori || 'Benar|Salah', ['Benar|Salah', 'Sesuai|Tidak Sesuai'], 'Kategori');
        const n = o.Kategori.toUpperCase().split('|');
        kunci = teks.split(/[,;]/).map(x => x.trim()).map(x => ['1', n[0], n[0][0]].indexOf(x) >= 0 ? '1' : (['2', n[1], n[1][0], 'TS'].indexOf(x) >= 0 ? '2' : ''));
        wajib_(kunci.length === isi.length && kunci.every(Boolean), 'Tentukan kategori tiap pernyataan.');
    } else {
        kunci = isi.filter(k => teks.split(/[^A-Z]*/).indexOf(k) >= 0);
        wajib_(o.Tipe === 'PG' ? kunci.length === 1 : kunci.length >= 1, 'Kunci jawaban tidak sesuai.');
    }
    o.KunciJawaban = kunci.join(',');
    return o;
}
// ===== AKHIR BLOK: JENIS_SOAL =====

// ===== BLOK: FITUR_BARU =====
CONFIG.JadwalAbsen = ['ID', 'SiswaID', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const HARI = CONFIG.JadwalAbsen.slice(2);
function prop_() { return PropertiesService.getScriptProperties(); }
function kd_(uid, sid) { return 'df_' + uid + '_' + sid; }
// simpan otomatis: tanpa kunci skrip agar ringan untuk banyak siswa
function simpanDraf(t, id, jawab) {
    return sesi_(t, ['Siswa'], u => {
        if (prop_().getProperty('ak_' + id + '_' + u.refId) === 'Tutup') return { tutup: true };
        if (baca_('Hasil').some(h => h.UjianID === id && h.SiswaID === u.refId && !h.WaktuSelesai)) {
            const s = JSON.stringify(jawab || {}); wajib_(s.length < 8500, 'Jawaban terlalu besar.');
            prop_().setProperty(kd_(id, u.refId), s);
        }
        return {};
    });
}
function ambilDraf(t, id) { return sesi_(t, ['Siswa'], u => JSON.parse(prop_().getProperty(kd_(id, u.refId)) || '{}')); }
function aturAkses(t, id, sid, akses) {
    return sesi_(t, STAF, u => {
        const x = ujian_(u, id); pilih_(akses, ['Buka', 'Tutup'], 'Akses');
        wajib_(kelasSiswa_(sid) === x.KelasID, 'Siswa bukan peserta ujian ini.');
        prop_().setProperty('ak_' + id + '_' + sid, akses);
        const h = baca_('Hasil').find(r => r.UjianID === id && r.SiswaID === sid);
        if (akses === 'Buka' && h) simpan_('Hasil', { ID: h.ID, Mulai: Date.now(), Skor: '', WaktuSelesai: '' });
        return true;
    }, true);
}
function jadwalAbsen(t, kid, p) {
    return sesi_(t, null, user => {
        const u = sebagai_(user, p), semua = baca_('JadwalAbsen');
        if (u.role !== 'Siswa') { wajib_(STAF.indexOf(u.role) >= 0, 'Akses ditolak.'); cekKelas_(u, kid); }
        return baca_('Siswa').filter(s => u.role === 'Siswa' ? s.ID === u.refId : s.KelasID === kid && s.Status !== 'Nonaktif').map(s => {
            const j = semua.find(x => x.SiswaID === s.ID) || {};
            return { SiswaID: s.ID, NamaSiswa: s.NamaSiswa, jam: HARI.map(h => j[h] || '') };
        });
    });
}
function simpanJadwalAbsen(t, kid, rows) {
    return sesi_(t, STAF, u => {
        cekKelas_(u, kid);
        const lama = baca_('JadwalAbsen'), sah = siswaKelas_(kid).map(s => s.ID);
        rows.filter(r => sah.indexOf(r.SiswaID) >= 0).forEach(r => {
            const o = { ID: (lama.find(x => x.SiswaID === r.SiswaID) || {}).ID, SiswaID: r.SiswaID };
            HARI.forEach((h, i) => o[h] = /^\d{2}:\d{2}$/.test(r.jam[i]) ? r.jam[i] : '');
            simpan_('JadwalAbsen', o);
        });
        return true;
    }, true);
}
function nilaiHarianSaya(t, p) {
    return sesi_(t, null, user => {
        const u = sebagai_(user, p), d = periode_();
        return baca_('Mapel').map(m => ({ Mapel: m.NamaMapel, Nilai: nilaiSiswa_(d, u.refId, m.ID).NilaiHarian }));
    });
}
// ===== AKHIR BLOK: FITUR_BARU =====

// ===== BLOK: TKA_SISWA =====
function paketTKASaya(t) {
    return sesi_(t, ['Siswa'], u => {
        const soal = baca_('SoalTKA'), hasil = baca_('HasilTKA').filter(h => h.SiswaID === u.refId);
        return baca_('PaketTKA').map(p => {
            const h = hasil.find(x => x.PaketID === p.ID);
            return { ID: p.ID, Nama: p.NamaPaket, Durasi: p.DurasiMenit, Status: p.Status, Jumlah: soal.filter(s => s.PaketID === p.ID).length, Skor: h ? h.SkorTKA : null, Akses: prop_().getProperty('ak_' + p.ID + '_' + u.refId) || '' };
        }).filter(p => p.Skor !== null || ((p.Status === 'Aktif' || p.Akses === 'Buka') && p.Jumlah));
    });
}
function paketBuka_(u, pid) {
    const p = cari_('PaketTKA', pid);
    const ak = prop_().getProperty('ak_' + pid + '_' + u.refId);
    wajib_(ak !== 'Tutup', 'Ujian TKA Anda ditutup.');
    wajib_(ak === 'Buka' || p.Status === 'Aktif' || prop_().getProperty('tm_' + pid + '_' + u.refId), 'Paket tidak aktif.');
    wajib_(!baca_('HasilTKA').some(h => h.PaketID === pid && h.SiswaID === u.refId), 'Paket sudah dikerjakan.');
    return p;
}
function soalPaket_(pid) { return baca_('SoalTKA').filter(s => s.PaketID === pid).sort((a, b) => a.NomorSoal - b.NomorSoal); }
function mulaiTKA(t, pid, token) {
    return sesi_(t, ['Siswa'], u => {
        const p = paketBuka_(u, pid);
        wajib_(String(token).trim().toUpperCase() === p.Token, 'Token salah.');
        const k = 'tm_' + pid + '_' + u.refId, mulai = Number(prop_().getProperty(k)) || Date.now();
        prop_().setProperty(k, String(mulai));
        const sisa = Math.floor(p.DurasiMenit * 60 - (Date.now() - mulai) / 1000);
        const draf = JSON.parse(prop_().getProperty(kd_(pid, u.refId)) || '{}');
        if (sisa <= 0) {
            wajib_(Object.keys(draf).length, 'Waktu habis. Hubungi koordinator TKA.');
            nilaiTKA_(u, pid, draf);
            throw new Error('Waktu habis. Jawaban tersimpan sudah dikirim otomatis.');
        }
        return { judul: p.NamaPaket, sisa: sisa, draf: draf, soal: soalPaket_(pid).map(s => ({ ID: s.ID, Pertanyaan: s.Pertanyaan, PilihanA: s.PilihanA, PilihanB: s.PilihanB, PilihanC: s.PilihanC, PilihanD: s.PilihanD, Tipe: s.Tipe, Kategori: s.Kategori, Gambar: s.Gambar })) };
    }, true);
}
function simpanDrafTKA(t, pid, jawab) {
    return sesi_(t, ['Siswa'], u => {
        paketBuka_(u, pid);
        const s = JSON.stringify(jawab || {}); wajib_(s.length < 8500, 'Jawaban terlalu besar.');
        prop_().setProperty(kd_(pid, u.refId), s);
        return true;
    });
}
function nilaiTKA_(u, pid, jawab) {
    const soal = soalPaket_(pid);
    const skor = a => a.length ? Math.round(a.filter(s => jawab[s.ID] === s.KunciJawaban).length / a.length * 1000) / 10 : '';
    const o = {
        PaketID: pid, SiswaID: u.refId, SkorLiterasi: skor(soal.filter(s => s.Bidang === 'Literasi')),
        SkorNumerasi: skor(soal.filter(s => s.Bidang === 'Numerasi')), SkorTKA: skor(soal), Jawaban: JSON.stringify(jawab)
    };
    simpan_('HasilTKA', o);
    prop_().deleteProperty(kd_(pid, u.refId));
    prop_().deleteProperty('tm_' + pid + '_' + u.refId);
    return { skor: o.SkorTKA };
}
function kirimTKA(t, pid, jawab) {
    return sesi_(t, ['Siswa'], u => {
        const p = paketBuka_(u, pid), mulai = Number(prop_().getProperty('tm_' + pid + '_' + u.refId));
        wajib_(mulai && Date.now() - mulai <= (p.DurasiMenit * 60 + 86400) * 1000, 'Waktu habis atau ujian belum dimulai.');
        return nilaiTKA_(u, pid, jawab || {});
    }, true);
}
// ===== AKHIR BLOK: TKA_SISWA =====

// ===== BLOK: TKA_KONTROL_DAN_FOTO =====
function catatPelanggaranTKA(t, pid) {
    return sesi_(t, ['Siswa'], u => {
        const k = 'pl_' + pid + '_' + u.refId;
        prop_().setProperty(k, String(Number(prop_().getProperty(k) || 0) + 1)); return true;
    });
}
function statusTKA(t, pid) {
    return sesi_(t, TKA, () => {
        const semua = prop_().getProperties(), hasil = baca_('HasilTKA').filter(h => h.PaketID === pid), kelas = baca_('Kelas');
        return baca_('Siswa').filter(s => s.Status !== 'Nonaktif').map(s => {
            const h = hasil.find(x => x.SiswaID === s.ID);
            return {
                ID: s.ID, Nama: s.NamaSiswa, Kelas: (kelas.find(k => k.ID === s.KelasID) || {}).NamaKelas || '-', Skor: h ? h.SkorTKA : null,
                Akses: semua['ak_' + pid + '_' + s.ID] || '', Pelanggaran: semua['pl_' + pid + '_' + s.ID] || 0
            };
        }).sort((a, b) => (a.Kelas + a.Nama).localeCompare(b.Kelas + b.Nama));
    });
}
function aturAksesTKA(t, pid, sid, akses) {
    return sesi_(t, TKA, () => {
        cari_('PaketTKA', pid); cari_('Siswa', sid); pilih_(akses, ['Buka', 'Tutup'], 'Akses');
        prop_().setProperty('ak_' + pid + '_' + sid, akses);
        if (akses === 'Buka') {
            prop_().deleteProperty('tm_' + pid + '_' + sid);
            const h = baca_('HasilTKA').find(x => x.PaketID === pid && x.SiswaID === sid);
            if (h) hapus_('HasilTKA', h.ID);
        }
        return true;
    }, true);
}
CONFIG.LandingFoto = ['ID', 'Kunci', 'Data'];
function landingFoto() {
    return aman_(() => {
        const o = {};
        baca_('LandingFoto').map(x => { const p = x.Kunci.split('#'); return { k: p[0], n: Number(p[1] || 0), d: x.Data }; })
            .sort((a, b) => a.n - b.n).forEach(x => o[x.k] = (o[x.k] || '') + x.d);
        return o;
    });
}
function simpanFotoLanding(t, kunci, data) {
    return sesi_(t, ADMIN, () => {
        kunci = teks_(kunci, 200, 'Kunci');
        wajib_(!data || (/^data:image\/(jpeg|webp);base64,[A-Za-z0-9+\/=]+$/.test(data) && data.length <= 260000), 'Foto tidak valid atau terlalu besar.');
        baca_('LandingFoto').filter(x => x.Kunci.split('#')[0] === kunci).map(x => x.ID).forEach(id => hapus_('LandingFoto', id));
        for (let n = 0; n * 45000 < data.length; n++) simpan_('LandingFoto', { Kunci: kunci + '#' + n, Data: data.substr(n * 45000, 45000) });
        return true;
    }, true);
}
// ===== AKHIR BLOK: TKA_KONTROL_DAN_FOTO =====

// ===== BLOK: RESET_ADMIN =====
// Jalankan dari editor Apps Script, lalu baca password di Log eksekusi.
function resetPasswordAdmin() {
    cekPemilik_();
    const pw = 'Sg' + Utilities.getUuid().slice(0, 8) + '1';
    const a = baca_('Pengguna').find(x => x.Username === 'admin');
    simpan_('Pengguna', Object.assign({ ID: a && a.ID, Username: 'admin', NamaLengkap: (a && a.NamaLengkap) || 'Administrator', Role: 'SuperAdmin', Status: 'Aktif' }, sandi_(pw)));
    CacheService.getScriptCache().remove('g_admin');
    Logger.log('Login: admin / ' + pw);
}
// ===== AKHIR BLOK: RESET_ADMIN =====


// ===== BLOK: LOGIN_GOOGLE_DAN_DEMO =====
const GOOGLE_CLIENT_ID = '505683531924-9qhq8cerokcde14dg83i8hugur033u2h.apps.googleusercontent.com';
const GOOGLE_REDIRECT_URI = 'https://script.google.com/macros/s/AKfycbzKeczPJyvMBQcwHQMRcFcOdBN5ivn21gZXrKcaJX8TljnHHFPFkw6o1DM3JEPtsAyk/exec';

function clientIdGoogle_() {
    return String(PropertiesService.getScriptProperties().getProperty('GOOGLE_CLIENT_ID') || GOOGLE_CLIENT_ID || '').trim();
}
function clientSecretGoogle_() {
    return String(PropertiesService.getScriptProperties().getProperty('GOOGLE_CLIENT_SECRET') || '').trim();
}
function redirectUriGoogle_() {
    return String(PropertiesService.getScriptProperties().getProperty('GOOGLE_REDIRECT_URI') || GOOGLE_REDIRECT_URI || ScriptApp.getService().getUrl() || '').trim();
}

// Override doGet(e) untuk menangani callback OAuth 2.0 (?code=...&state=...)
function doGet(e) {
    let hasilOauth = null;
    if (e && e.parameter && e.parameter.code) {
        hasilOauth = tukarKodeGoogle_(e.parameter.code, e.parameter.state || '');
        try {
            PropertiesService.getScriptProperties().setProperty('LAST_OAUTH_STATUS', JSON.stringify({
                waktu: kini_(),
                ok: Boolean(hasilOauth && hasilOauth.ok),
                role: (hasilOauth && hasilOauth.user && hasilOauth.user.role) || '',
                pesan: (hasilOauth && hasilOauth.pesan) || 'OK'
            }));
        } catch (errLog) { }
    } else if (e && e.parameter && e.parameter.error) {
        hasilOauth = { ok: false, pesan: 'Login Google dibatalkan: ' + e.parameter.error };
    }
    let tpl = null;
    try {
        tpl = HtmlService.createHtmlOutputFromFile('Index');
    } catch (errHtml) {
        tpl = null;
    }
    if (!tpl) {
        let dbInfo = { ok: false, nama: '', url: '', folderUrl: '', err: '' };
        try {
            const ss = ss_();
            const folder = folderBackup_(true);
            dbInfo = { ok: true, nama: ss.getName(), url: ss.getUrl(), folderUrl: folder.getUrl(), err: '' };
        } catch (errDb) {
            dbInfo.err = errDb.message || String(errDb);
        }
        if (e && e.parameter && e.parameter.format === 'json') {
            return jsonOut_({
                ok: true,
                service: 'SuGu Edu Apps Script Backend',
                vercelApiKeySet: Boolean(vercelApiKey_()),
                databaseReady: dbInfo.ok,
                spreadsheetUrl: dbInfo.url,
                driveFolderUrl: dbInfo.folderUrl,
                error: dbInfo.err || null
            });
        }
        const appUrl = String(PropertiesService.getScriptProperties().getProperty('APP_URL') || '').trim();
        const statusMsg = hasilOauth
            ? (hasilOauth.ok ? 'Login Google berhasil.' : (hasilOauth.pesan || 'Login Google gagal.'))
            : 'Backend SuGu Edu (Google Sheets & Google Drive) aktif dan siap menerima permintaan API.';
        const dbBlock = dbInfo.ok
            ? '<div style="background:#0f172a;border:1px solid #334155;border-radius:12px;padding:12px 14px;margin-bottom:14px;font-size:13px">'
              + '<div style="margin-bottom:6px"><strong>Database Sheets:</strong> <a href="' + dbInfo.url.replace(/"/g, '&quot;') + '" target="_blank" style="color:#60a5fa">' + dbInfo.nama.replace(/</g, '&lt;') + '</a></div>'
              + '<div><strong>Folder Google Drive:</strong> <a href="' + dbInfo.folderUrl.replace(/"/g, '&quot;') + '" target="_blank" style="color:#60a5fa">Backup SuGu Edu</a></div>'
              + '</div>'
            : '<div style="background:#450a0a;border:1px solid #7f1d1d;border-radius:12px;padding:12px 14px;margin-bottom:14px;font-size:13px;color:#fecaca">'
              + '<strong>Database / Drive belum siap:</strong> ' + dbInfo.err.replace(/</g, '&lt;')
              + '<br>Jalankan fungsi <code>setAppsEnvironment</code> sekali di Editor Apps Script lalu Deploy New version.</div>';
        const bodyHtml = '<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>SuGu Edu Backend</title>'
            + '<style>body{font-family:system-ui,-apple-system,sans-serif;background:#0f172a;color:#e2e8f0;margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;padding:24px}'
            + '.card{max-width:540px;width:100%;background:#1e293b;border:1px solid #334155;border-radius:16px;padding:24px;box-shadow:0 20px 45px rgba(0,0,0,.35)}'
            + 'h1{margin:0 0 8px;font-size:20px}p{margin:0 0 14px;color:#cbd5e1;line-height:1.55;font-size:14px}'
            + '.badge{display:inline-block;padding:4px 10px;border-radius:999px;font-size:12px;font-weight:700;background:#065f46;color:#a7f3d0;margin-bottom:12px}'
            + '.btn{display:inline-block;padding:10px 16px;border-radius:10px;background:#3b82f6;color:#fff;text-decoration:none;font-weight:600;font-size:14px}</style></head><body>'
            + '<div class="card"><span class="badge">API Mode (Headless)</span><h1>SuGu Edu Backend Aktif</h1>'
            + '<p>' + statusMsg.replace(/</g, '&lt;') + '</p>'
            + dbBlock
            + '<p style="font-size:12px;color:#94a3b8">File <code>Index.html</code> tidak dipasang di Apps Script karena tampilan web dijalankan dari Vercel / Laravel.</p>'
            + (appUrl ? '<a class="btn" href="' + appUrl.replace(/"/g, '&quot;') + '">Buka Aplikasi SuGu Edu</a>' : '')
            + '</div></body></html>';
        return HtmlService.createHtmlOutput(bodyHtml).setTitle('SuGu Edu Backend')
            .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    if (hasilOauth) {
        const safeJson = JSON.stringify(hasilOauth).replace(/</g, '\\u003c');
        const b64 = Utilities.base64EncodeWebSafe(JSON.stringify(hasilOauth), Utilities.Charset.UTF_8);
        let html = tpl.getContent();
        const injeksi = '<meta name="sugu-oauth" content="' + b64 + '">'
            + '<script>window.__OAUTH_RESULT__ = ' + safeJson + ';window.__SUGU_BLOCK_LANDING__ = ' + (hasilOauth.ok ? 'true' : 'false') + ';</script>';
        // Sisipkan di dalam <head> agar selalu tersedia SEBELUM semua script di <body> berjalan
        const headPos = html.toLowerCase().indexOf('</head>');
        if (headPos >= 0) {
            html = html.slice(0, headPos) + injeksi + '\n' + html.slice(headPos);
        } else {
            html = injeksi + '\n' + html;
        }
        return HtmlService.createHtmlOutput(html).setTitle('SuGu Edu')
            .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    return tpl.setTitle('SuGu Edu')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Jalankan dari Editor Apps Script (tombol Run) untuk mengecek status login Google
function cekStatusLoginGoogle() {
    cekPemilik_();
    Logger.log('CLIENT_ID: ' + (clientIdGoogle_() ? 'SUDAH DIISI' : 'KOSONG'));
    Logger.log('CLIENT_SECRET: ' + (clientSecretGoogle_() ? 'SUDAH DIISI' : 'KOSONG'));
    Logger.log('REDIRECT_URI: ' + redirectUriGoogle_());
    Logger.log('SERVICE_URL: ' + (ScriptApp.getService().getUrl() || '-'));
    Logger.log('LAST_OAUTH_STATUS: ' + (PropertiesService.getScriptProperties().getProperty('LAST_OAUTH_STATUS') || 'BELUM ADA PERCOBAAN'));
    try {
        const p = bacaPenggunaLangsung_().map(x => ({ ID: x.ID, Username: x.Username, Role: x.Role, Status: x.Status }));
        Logger.log('PENGGUNA (' + p.length + '): ' + JSON.stringify(p));
    } catch (e) {
        Logger.log('ERROR baca Pengguna: ' + e.message);
    }
}

// Dipanggil frontend untuk mendapatkan status konfigurasi OAuth
function pengaturanLogin() {
    return aman_(() => {
        const cid = clientIdGoogle_();
        const sec = clientSecretGoogle_();
        const redir = redirectUriGoogle_();
        return {
            googleAktif: Boolean(cid && cid.indexOf('ISI_CLIENT_ID') < 0 && sec && redir),
            clientId: cid,
            redirectUri: redir,
            secretAda: Boolean(sec)
        };
    });
}

// Membuat URL resmi OAuth 2.0 Google Redirect (bebas error origin_mismatch iframe)
function buatUrlLoginGoogle(role) {
    return aman_(() => {
        const cid = clientIdGoogle_();
        const sec = clientSecretGoogle_();
        const redir = redirectUriGoogle_();
        if (!cid || cid.indexOf('ISI_CLIENT_ID') >= 0 || !sec) {
            return {
                aktif: false,
                redirectUri: redir,
                pesan: !sec
                    ? 'GOOGLE_CLIENT_SECRET belum ditambahkan di Project Settings → Script Properties.'
                    : 'GOOGLE_CLIENT_ID belum diatur di Code.gs.'
            };
        }
        const nonce = Utilities.getUuid();
        CacheService.getScriptCache().put('oa_' + nonce, String(role || 'SuperAdmin'), 600);
        const params = {
            client_id: cid,
            redirect_uri: redir,
            response_type: 'code',
            scope: 'openid email profile',
            access_type: 'online',
            prompt: 'select_account',
            state: nonce
        };
        const qs = Object.keys(params).map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k])).join('&');
        return { aktif: true, url: 'https://accounts.google.com/o/oauth2/v2/auth?' + qs };
    });
}

// Baca sheet Pengguna langsung tanpa cache (agar perubahan email di Sheets langsung aktif)
function bacaPenggunaLangsung_() {
    const sh = sheet_('Pengguna');
    if (!sh) return [];
    const v = sh.getDataRange().getDisplayValues();
    if (!v.length) return [];
    const h = v.shift();
    return v
        .map((r, i) => {
            const o = h.reduce((obj, k, j) => (obj[k] = r[j], obj), {});
            o.__row = i + 2;
            return o;
        })
        .filter(x => x.Username || x.ID);
}

function buatSesiDariEmail_(email, role, displayName) {
    const semuaPengguna = bacaPenggunaLangsung_();
    // 1. Cocokkan email dengan kolom Username di sheet Pengguna
    let u = semuaPengguna.find(x =>
        String(x.Username || '').trim().toLowerCase() === email &&
        String(x.Status || '').trim() === 'Aktif' &&
        (!role || String(x.Role || '').trim() === role)
    );
    // 2. Fallback khusus Guru: cocokkan email di sheet Guru -> hubungkan ke akun Pengguna lewat RefID
    if (!u && (!role || role === 'Guru')) {
        const g = baca_('Guru').find(x =>
            String(x.Email || '').trim().toLowerCase() === email &&
            x.Status !== 'Nonaktif'
        );
        if (g) {
            u = semuaPengguna.find(x => x.RefID === g.ID && String(x.Role || '').trim() === 'Guru' && String(x.Status || '').trim() === 'Aktif');
        }
    }
    wajib_(u, 'Email ' + email + ' belum terdaftar atau tidak aktif untuk peran ' + (role || 'ini') + '. Tambahkan di sheet Pengguna terlebih dahulu.');

    const user = {
        id: u.ID || ('PEN-' + Utilities.getUuid().slice(0, 8)),
        username: u.Username,
        nama: u.NamaLengkap || displayName || email,
        role: String(u.Role || '').trim(),
        refId: u.RefID || '',
        email: email
    };
    // Jika baris di sheet Pengguna belum punya kolom ID, isi otomatis agar sesi_() tidak menolak
    if (!u.ID && u.__row) {
        try {
            const sh = sheet_('Pengguna');
            const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
            const idCol = h.indexOf('ID');
            if (idCol >= 0) {
                sh.getRange(u.__row, idCol + 1).setNumberFormat('@').setValue(user.id);
                delete MEMO['Pengguna'];
                versi_('Pengguna', true);
            }
        } catch (e) { }
    }
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put('s_' + token, JSON.stringify(user), 21600);
    delete MEMO['Pengguna'];
    versi_('Pengguna', true);
    return { token: token, user: user };
}

function tukarKodeGoogle_(code, state) {
    try {
        const cid = clientIdGoogle_();
        const sec = clientSecretGoogle_();
        const redir = redirectUriGoogle_();
        wajib_(cid && sec && redir, 'Konfigurasi OAuth Google belum lengkap (periksa GOOGLE_CLIENT_SECRET di Script Properties).');

        const cache = CacheService.getScriptCache();
        const role = state ? (cache.get('oa_' + state) || '') : '';
        if (state) cache.remove('oa_' + state);

        const tokenRes = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
            method: 'post',
            muteHttpExceptions: true,
            payload: {
                code: String(code),
                client_id: cid,
                client_secret: sec,
                redirect_uri: redir,
                grant_type: 'authorization_code'
            }
        });
        const tokenJson = JSON.parse(tokenRes.getContentText() || '{}');
        wajib_(tokenRes.getResponseCode() === 200 && tokenJson.id_token, tokenJson.error_description || tokenJson.error || 'Gagal menukar kode OAuth Google.');

        const infoRes = UrlFetchApp.fetch(
            'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tokenJson.id_token),
            { muteHttpExceptions: true }
        );
        wajib_(infoRes.getResponseCode() === 200, 'Token Google tidak valid.');
        const info = JSON.parse(infoRes.getContentText() || '{}');
        wajib_(info.aud === cid, 'Client ID Google tidak cocok.');
        wajib_(String(info.email_verified) === 'true', 'Email Google belum terverifikasi.');

        const email = String(info.email || '').trim().toLowerCase();
        wajib_(email, 'Email tidak ditemukan pada akun Google.');

        const sesi = buatSesiDariEmail_(email, role, info.name || '');
        return { ok: true, token: sesi.token, user: sesi.user };
    } catch (err) {
        return { ok: false, pesan: err.message || 'Gagal login dengan Google.' };
    }
}

// Login lama via ID Token tetap dipertahankan bila dipanggil langsung
function loginGoogle(idToken, role) {
    return aman_(() => {
        wajib_(idToken, 'Token Google kosong.');
        const cid = clientIdGoogle_();
        wajib_(cid && cid.indexOf('ISI_CLIENT_ID') < 0, 'GOOGLE_CLIENT_ID belum diatur di Code.gs.');
        const res = UrlFetchApp.fetch(
            'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
            { muteHttpExceptions: true }
        );
        wajib_(res.getResponseCode() === 200, 'Token Google tidak valid atau kedaluwarsa.');
        const info = JSON.parse(res.getContentText());
        wajib_(info.aud === cid, 'Client ID Google tidak cocok dengan aplikasi ini.');
        wajib_(String(info.email_verified) === 'true', 'Email Google belum terverifikasi.');
        const email = String(info.email || '').trim().toLowerCase();
        wajib_(email, 'Email tidak ditemukan pada akun Google.');
        return buatSesiDariEmail_(email, role, info.name || '');
    });
}

// Opsional: helper bagi pemilik untuk menyimpan Client ID lewat Editor Apps Script
function setGoogleClientId(clientId) {
    cekPemilik_();
    const nilai = String(clientId || GOOGLE_CLIENT_ID || '').trim();
    wajib_(
        nilai && nilai.indexOf('ISI_CLIENT_ID') < 0 && nilai.indexOf('.apps.googleusercontent.com') > 0,
        'Isi dulu const GOOGLE_CLIENT_ID di baris 1190 dengan Client ID asli dari Google Cloud Console (berakhiran .apps.googleusercontent.com).'
    );
    PropertiesService.getScriptProperties().setProperty('GOOGLE_CLIENT_ID', nilai);
    Logger.log('GOOGLE_CLIENT_ID berhasil disimpan: ' + nilai);
}
// ===== AKHIR BLOK: LOGIN_GOOGLE_DAN_DEMO =====

// ===== BLOK: BRIDGE_VERCEL =====
// Jembatan REST API (doPost) agar Vercel (Login Google OAuth + Proxy API)
// tetap memakai Google Sheets & Google Drive melalui Apps Script ini.
//
// Wajib atur Script Property: VERCEL_API_KEY (gunakan string acak panjang),
// atau jalankan fungsi setVercelApiKey() sekali dari Editor Apps Script.

const VERCEL_ALLOWED_FN_ = [
  'absensiKelas','absensiSaya','ambilDraf','analisisTKA','aturAkses','aturAksesTKA',
  'bacaMateri','backupDrive','buatUrlLoginGoogle','cetakRaporData','daftarBackup',
  'daftarBankSoal','daftarMaster','daftarMateri','daftarMisi','daftarPaketTKA',
  'daftarPengguna','daftarSoalTKA','daftarUjian','dashboard','dataSiswa','eksporData',
  'gantiPasswordSaya','hapusMaster','hapusMateri','hapusMisi','hapusPaketTKA',
  'hapusPengguna','hapusSoal','hapusSoalTKA','hapusUjian','hasilTKA','imporData',
  'imporDataSiswa','jadwalAbsen','keluar','kirimMisi','kirimTKA','kirimUjian',
  'landingData','landingFoto','legerData','login','loginGoogle','muatAwal',
  'mulaiMisi','mulaiSesiTKA','mulaiTKA','mulaiUjian','nilaiHarianSaya',
  'nilaiRaporKelas','paketTKASaya','pengaturanLogin','penilaianData','peringkatGame',
  'pratinjauDaftar','pulihkanBackup','pusatImporEkspor','raporSiswa','referensiData',
  'rekapAbsensi','rekapRaporKelas','rekapUjian','resetPasswordPengguna','simpanAbsensi',
  'simpanCatatanTKA','simpanDraf','simpanDrafTKA','simpanFotoLanding','simpanJadwalAbsen',
  'simpanLanding','simpanLogo','simpanMaster','simpanMateri','simpanMisi',
  'simpanNilaiRapor','simpanPaketTKA','simpanPengaturan','simpanPengguna','simpanSoal',
  'simpanSoalTKA','simpanUjian','simpanWaliKelas','statusNilai','statusTKA',
  'tambahMapelGuru','waliKelasData',
  'dataRingkasan','dataCariSheet','dataInfoDrive',
  'reminderDaftar','reminderSimpan','reminderHapus','reminderKirimSekarang'
];

function vercelApiKey_() {
  return String(PropertiesService.getScriptProperties().getProperty('VERCEL_API_KEY') || '').trim();
}

function cekVercelKey_(key) {
  const expected = vercelApiKey_();
  const given = String(key || '').trim();
  if (!expected || !given || expected.length !== given.length) return false;
  let diff = 0;
  for (let i = 0; i < expected.length; i++) {
    diff |= expected.charCodeAt(i) ^ given.charCodeAt(i);
  }
  return diff === 0;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Jalankan sekali dari Editor Apps Script (Run) untuk menyiapkan seluruh environment:
// SPREADSHEET_ID, DRIVE_FOLDER_ID ("Backup SuGu Edu"), VERCEL_API_KEY, dan GOOGLE_CLIENT_ID.
function setAppsEnvironment(opsi) {
    cekPemilik_();
    const cfg = (opsi && typeof opsi === 'object') ? opsi : {};
    const props = PropertiesService.getScriptProperties();

    // 1. Spreadsheet (otomatis cari/buat di Google Drive jika belum ada)
    if (cfg.SPREADSHEET_ID) {
        props.setProperty('SPREADSHEET_ID', String(cfg.SPREADSHEET_ID).trim());
        SS_MEMO_ = null;
    }
    const ss = ss_();
    const sid = ss.getId();
    Logger.log('SPREADSHEET_ID: ' + sid + ' (' + ss.getName() + ' -> ' + ss.getUrl() + ')');

    // 2. Google Drive Folder Backup
    const folder = folderBackup_(true);
    Logger.log('DRIVE_FOLDER_ID: ' + folder.getId() + ' (' + folder.getName() + ' -> ' + folder.getUrl() + ')');

    // 3. API Key untuk Vercel
    let apiKey = String(cfg.VERCEL_API_KEY || props.getProperty('VERCEL_API_KEY') || '').trim();
    if (!apiKey) {
        apiKey = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    }
    props.setProperty('VERCEL_API_KEY', apiKey);
    Logger.log('VERCEL_API_KEY: ' + apiKey);

    // 4. Google OAuth & App URL opsional
    const cid = String(cfg.GOOGLE_CLIENT_ID || props.getProperty('GOOGLE_CLIENT_ID') || GOOGLE_CLIENT_ID || '').trim();
    if (cid && cid.indexOf('ISI_CLIENT_ID') < 0) props.setProperty('GOOGLE_CLIENT_ID', cid);
    if (cfg.GOOGLE_CLIENT_SECRET) props.setProperty('GOOGLE_CLIENT_SECRET', String(cfg.GOOGLE_CLIENT_SECRET).trim());
    if (cfg.GOOGLE_REDIRECT_URI) props.setProperty('GOOGLE_REDIRECT_URI', String(cfg.GOOGLE_REDIRECT_URI).trim());
    if (cfg.APP_URL) props.setProperty('APP_URL', String(cfg.APP_URL).trim());

    Logger.log('GOOGLE_CLIENT_ID: ' + (clientIdGoogle_() || '-'));
    Logger.log('SERVICE_URL: ' + (ScriptApp.getService().getUrl() || '-'));
    Logger.log('SELESAI: Environment Apps Script siap.');
    return {
        ok: true,
        spreadsheetId: sid,
        driveFolderId: folder.getId(),
        driveFolderUrl: folder.getUrl(),
        vercelApiKey: apiKey
    };
}

// Jalankan sekali dari Editor Apps Script (Run) untuk membuat VERCEL_API_KEY otomatis.
// Salin nilai yang muncul di Log eksekusi ke Environment Variables Vercel (VERCEL_API_KEY).
function setVercelApiKey(customKey) {
    cekPemilik_();
    const nilai = String(customKey || (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '')).trim();
    wajib_(nilai.length >= 24, 'VERCEL_API_KEY minimal 24 karakter.');
    PropertiesService.getScriptProperties().setProperty('VERCEL_API_KEY', nilai);
    Logger.log('VERCEL_API_KEY berhasil disimpan: ' + nilai);
    return nilai;
}

function loginDariVercel_(email, role, displayName) {
  try {
    const cleanEmail = String(email || '').trim().toLowerCase();
    wajib_(cleanEmail, 'Email Google kosong.');
    const sesi = buatSesiDariEmail_(cleanEmail, String(role || '').trim(), String(displayName || '').trim());
    return { ok: true, token: sesi.token, user: sesi.user };
  } catch (err) {
    return { ok: false, pesan: err.message || 'Gagal membuat sesi dari Vercel.' };
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    if (!cekVercelKey_(body.apiKey)) {
      return jsonOut_({ ok: false, pesan: 'Akses API ditolak: VERCEL_API_KEY tidak valid atau belum diatur.' });
    }

    const fn = String(body.fn || '').trim();
    const args = Array.isArray(body.args) ? body.args : [];

    // Khusus callback Login Google dari Vercel
    if (fn === 'loginDariVercel') {
      return jsonOut_(loginDariVercel_(args[0], args[1], args[2]));
    }

    // Khusus fungsi aplikasi yang masuk daftar putih
    if (VERCEL_ALLOWED_FN_.indexOf(fn) < 0) {
      return jsonOut_({ ok: false, pesan: 'Fungsi "' + fn + '" tidak diizinkan lewat API Vercel.' });
    }

    const target = (typeof globalThis !== 'undefined' && globalThis[fn]) || this[fn];
    if (typeof target !== 'function') {
      return jsonOut_({ ok: false, pesan: 'Fungsi "' + fn + '" tidak ditemukan di Code.gs.' });
    }

    const hasil = target.apply(null, args);
    return jsonOut_(hasil);
  } catch (err) {
    try {
      PropertiesService.getScriptProperties().setProperty('LAST_DOPOST_ERROR', kini_() + ' | ' + (err.message || String(err)));
    } catch (ignore) {}
    return jsonOut_({ ok: false, pesan: err.message || 'Terjadi kesalahan pada bridge Apps Script.' });
  }
}
// ===== AKHIR BLOK: BRIDGE_VERCEL =====
