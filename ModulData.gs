/**
 * SuGu Edu - ModulData.gs (starter modul manajemen data Google Sheets & Google Drive)
 * Tempel file ini sebagai file terpisah "ModulData.gs" di proyek Google Apps Script yang sama dengan Code.gs.
 * Memakai helper yang sudah ada di Code.gs: CONFIG, baca_, siapSheet_, sesi_, ADMIN, STAF, wajib_, pilih_.
 *
 * Catatan: karena file ModulData.gs belum ada di folder awal Anda, modul ini adalah
 * kerangka siap pakai yang tidak bentrok dengan Code.gs.
 */

// Ringkasan jumlah baris seluruh sheet database SuGu Edu
function dataRingkasan(t) {
  return sesi_(t, STAF, () => {
    const ss = ss_();
    const sheetInfo = Object.keys(CONFIG).map(nama => {
      const sh = ss.getSheetByName(nama);
      const baris = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
      return {
        Sheet: nama,
        Ada: Boolean(sh),
        JumlahBaris: baris,
        JumlahKolom: CONFIG[nama].length
      };
    });
    return {
      spreadsheetNama: ss.getName(),
      spreadsheetUrl: ss.getUrl(),
      totalSheet: sheetInfo.length,
      sheet: sheetInfo
    };
  });
}

// Pencarian cepat lintas kolom di satu sheet (khusus staf/admin sesuai izin)
function dataCariSheet(t, namaSheet, kataKunci, batas) {
  return sesi_(t, STAF, u => {
    const diizinkan = u.role === 'SuperAdmin'
      ? Object.keys(CONFIG)
      : ['Siswa', 'Kelas', 'Mapel', 'Materi', 'Soal', 'Ujian', 'Absensi', 'Misi'];
    wajib_(diizinkan.indexOf(namaSheet) >= 0, 'Akses ke sheet "' + namaSheet + '" ditolak.');

    const q = String(kataKunci || '').trim().toLowerCase();
    const max = Math.min(Math.max(Number(batas) || 50, 1), 200);
    const semua = baca_(namaSheet);
    const hasil = !q
      ? semua
      : semua.filter(row =>
          Object.keys(row).some(k => String(row[k] == null ? '' : row[k]).toLowerCase().indexOf(q) >= 0)
        );

    return {
      sheet: namaSheet,
      totalCocok: hasil.length,
      baris: hasil.slice(0, max)
    };
  });
}

// Info folder backup di Google Drive (khusus SuperAdmin)
function dataInfoDrive(t) {
  return sesi_(t, ADMIN, () => {
    const folder = folderBackup_(true);
    const files = folder.getFiles();
    const daftar = [];
    while (files.hasNext()) {
      const f = files.next();
      daftar.push({
        id: f.getId(),
        nama: f.getName(),
        url: f.getUrl(),
        ukuranByte: f.getSize(),
        diperbarui: Utilities.formatDate(f.getLastUpdated(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
      });
    }
    daftar.sort((a, b) => b.diperbarui.localeCompare(a.diperbarui));

    return {
      folderAda: true,
      namaFolder: folder.getName(),
      folderUrl: folder.getUrl(),
      jumlahBackup: daftar.length,
      fileTerbaru: daftar.slice(0, 10)
    };
  });
}
