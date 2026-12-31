/**
 * SuGu Edu - ModulReminder.gs (starter modul pengingat jadwal & tugas otomatis)
 * Tempel file ini sebagai file terpisah "ModulReminder.gs" di proyek Google Apps Script yang sama dengan Code.gs.
 * Memakai helper yang sudah ada di Code.gs: CONFIG, baca_, simpan_, hapus_, sesi_, STAF, kini_, wajib_, pilih_, teks_.
 *
 * Catatan: karena file ModulReminder.gs belum ada di folder awal Anda, modul ini adalah
 * kerangka siap pakai (simpan ke sheet "Reminder" + kirim email via MailApp).
 */

CONFIG.Reminder = [
  'ID', 'Judul', 'Pesan', 'Tanggal', 'Jam', 'PenerimaEmail',
  'Saluran', 'Status', 'TerakhirKirim', 'PembuatID'
];

// Ambil daftar reminder (khusus staf/admin)
function reminderDaftar(t) {
  return sesi_(t, STAF, () => {
    siapSheet_('Reminder');
    return baca_('Reminder').sort((a, b) =>
      String(a.Tanggal + ' ' + a.Jam).localeCompare(String(b.Tanggal + ' ' + b.Jam))
    );
  });
}

// Tambah atau ubah reminder
function reminderSimpan(t, d) {
  return sesi_(t, STAF, u => {
    siapSheet_('Reminder');
    const tanggal = String((d && d.Tanggal) || '').trim();
    const jam = String((d && d.Jam) || '07:00').trim();
    wajib_(/^\d{4}-\d{2}-\d{2}$/.test(tanggal), 'Format Tanggal harus YYYY-MM-DD.');
    wajib_(/^\d{2}:\d{2}$/.test(jam), 'Format Jam harus HH:mm.');

    const o = {
      ID: (d && d.ID) || '',
      Judul: teks_(d && d.Judul, 120, 'Judul reminder'),
      Pesan: teks_(d && d.Pesan, 1000, 'Pesan reminder'),
      Tanggal: tanggal,
      Jam: jam,
      PenerimaEmail: String((d && d.PenerimaEmail) || '').trim().slice(0, 500),
      Saluran: pilih_((d && d.Saluran) || 'Email', ['Email', 'WhatsApp'], 'Saluran'),
      Status: pilih_((d && d.Status) || 'Aktif', ['Aktif', 'Terkirim', 'Nonaktif'], 'Status'),
      TerakhirKirim: (d && d.TerakhirKirim) || '',
      PembuatID: u.refId || u.id || ''
    };

    return simpan_('Reminder', o);
  }, true);
}

// Hapus reminder
function reminderHapus(t, id) {
  return sesi_(t, STAF, () => {
    siapSheet_('Reminder');
    return hapus_('Reminder', id);
  }, true);
}

// Helper internal: kirim satu reminder (Email via MailApp)
function kirimSatuReminder_(r) {
  const emailList = String(r.PenerimaEmail || '')
    .split(',')
    .map(x => x.trim())
    .filter(x => x.indexOf('@') > 0);

  if (r.Saluran === 'Email' && emailList.length) {
    MailApp.sendEmail({
      to: emailList.join(','),
      subject: '[SuGu Edu Reminder] ' + r.Judul,
      body: r.Pesan + '\n\nJadwal: ' + r.Tanggal + ' ' + r.Jam
    });
    return true;
  }

  // Hook opsional jika nanti ingin disambungkan ke gateway WhatsApp
  // seperti moonwa.id lewat UrlFetchApp.fetch(...)
  Logger.log('Reminder dilewati (saluran ' + r.Saluran + ' belum dikonfigurasi): ' + r.Judul);
  return false;
}

// Kirim manual satu reminder sekarang (dipanggil dari Vercel/frontend)
function reminderKirimSekarang(t, id) {
  return sesi_(t, STAF, () => {
    siapSheet_('Reminder');
    const r = wajib_(baca_('Reminder').find(x => x.ID === id), 'Reminder tidak ditemukan.');
    const terkirim = kirimSatuReminder_(r);
    if (terkirim) {
      simpan_('Reminder', { ID: r.ID, Status: 'Terkirim', TerakhirKirim: kini_() });
    }
    return { terkirim: terkirim, judul: r.Judul };
  }, true);
}

// Fungsi untuk Time-Driven Trigger di Apps Script (jalankan otomatis tiap 15-60 menit)
function jalankanReminderHarian() {
  siapSheet_('Reminder');
  const sekarang = kini_('yyyy-MM-dd HH:mm');
  const daftar = baca_('Reminder').filter(r =>
    r.Status === 'Aktif' && (r.Tanggal + ' ' + r.Jam) <= sekarang
  );

  daftar.forEach(r => {
    try {
      if (kirimSatuReminder_(r)) {
        simpan_('Reminder', { ID: r.ID, Status: 'Terkirim', TerakhirKirim: kini_() });
      }
    } catch (e) {
      Logger.log('Gagal kirim reminder ' + r.ID + ': ' + e.message);
    }
  });
}

// Jalankan sekali dari Editor Apps Script untuk memasang trigger otomatis tiap 30 menit
function aktifkanTriggerReminder() {
  cekPemilik_();
  ScriptApp.getProjectTriggers()
    .filter(tr => tr.getHandlerFunction() === 'jalankanReminderHarian')
    .forEach(tr => ScriptApp.deleteTrigger(tr));
  ScriptApp.newTrigger('jalankanReminderHarian').timeBased().everyMinutes(30).create();
  Logger.log('Trigger jalankanReminderHarian aktif (setiap 30 menit).');
}
