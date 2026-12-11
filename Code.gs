/**
 * SIP-Porprov Sidoarjo 2027 — Google Apps Script Backend (Code.gs v2)
 * Database: Google Sheets (4 Tab siap migrasi ke Supabase/PostgreSQL)
 * Penyimpanan TTD & Foto Bukti: Google Drive Folder "TTD_Monev_Porprov_2027"
 */

const FOLDER_NAME = "TTD_Monev_Porprov_2027";

const SCHEMA = {
  master_cabor: [
    "cabor_id", "group_no", "nama_cabor", "area_venue", "petugas_monev",
    "no_wa_monev", "ketua_pengkab", "pelatih_kepala", "jml_pelatih",
    "atlet_putra", "atlet_putri", "lokasi_latihan", "jadwal_rutin"
  ],
  laporan_monev: [
    "report_id", "cabor_id", "tanggal_monev", "petugas_monev", "hadir_atlet",
    "total_atlet", "admin_items_json", "obs_scores_json", "skor_admin_pct",
    "skor_obs_pct", "skor_gabungan_pct", "periodisasi", "tryout_event",
    "tryout_hasil", "target_emas", "target_perak", "target_perunggu",
    "progres_manual_pct", "kendala", "kebutuhan", "rekomendasi", "urgensi",
    "ttd_pelatih_url", "ttd_monev_url", "foto_bukti_url", "created_at"
  ],
  tiket_kendala: [
    "ticket_id", "report_id", "cabor_id", "nama_cabor", "petugas_monev",
    "kategori", "urgensi", "status", "bidang", "judul", "deskripsi",
    "arahan_koni", "catatan_tindak_lanjut", "tanggal_lapor", "updated_at"
  ],
  users_akses: [
    "user_id", "nama_lengkap", "role", "pin_akses", "scope_penugasan", "aktif"
  ]
};

const MONEV_GROUPS_SEED = [
  { no: 1, venue: "Gelanggang Remaja", officer: "Ambari Taufuq", phone: "0812-3001-0101", cabors: ["IBCA-MMA", "Kurash", "Sambo"] },
  { no: 2, venue: "THR", officer: "Drs. Abd. Qodim", phone: "0812-3001-0102", cabors: ["Barongsai", "Bridge", "Orado", "Dance Sport"] },
  { no: 3, venue: "UINSA Gelora Pancasila", officer: "Beni Hadi Kuswoyo", phone: "0812-3001-0103", cabors: ["Kempo", "Muaythai", "Pencak Silat", "Pickle Ball"] },
  { no: 4, venue: "Dharmawangsa", officer: "M. Rusli", phone: "0812-3001-0104", cabors: ["Soft Ball", "Hockey", "Sketboard", "Tarung Derajat"] },
  { no: 5, venue: "Surabaya Barat GBT", officer: "Amran Ali Saibo", phone: "0812-3001-0105", cabors: ["Sepak Bola", "Bermotor", "Kick Boxing", "Sepatu Roda"] },
  { no: 6, venue: "Citraland", officer: "Sukaji Winarno", phone: "0812-3001-0106", cabors: ["Golf", "Senam", "Freestyle", "Hocky Indoor"] },
  { no: 7, venue: "Surabaya Utara Brawijaya", officer: "Rahmat Noto Utomo", phone: "0812-3001-0107", cabors: ["Menembak", "Loncat Indah", "Dayung"] },
  { no: 8, venue: "UNESA", officer: "Rudi Kurnia", phone: "0812-3001-0108", cabors: ["Renang Kolam", "Selam Kolam", "Angkat Besi", "Binaraga", "Atletik"] },
  { no: 9, venue: "UNESA", officer: "Nancy", phone: "0812-3001-0109", cabors: ["Berkuda Equstrian", "Bola Tangan", "Karate", "Basket"] },
  { no: 10, venue: "UNESA", officer: "Dr. Wijono, M.Pd.", phone: "0812-3001-0110", cabors: ["Kabaddi", "Tinju", "Bola Volly Indoor", "Gulat", "Catur"] },
  { no: 11, venue: "UNESA", officer: "Erik Yudho", phone: "0812-3001-0111", cabors: ["Criket", "Modern Pentathlon", "Petanque", "Triathlon"] },
  { no: 12, venue: "UNESA", officer: "Sariadi", phone: "0812-3001-0112", cabors: ["Futsal", "Padel", "Tenis Lapangan", "Wood Ball"] },
  { no: 13, venue: "Kertajaya", officer: "Ucok F. Situmorang", phone: "0812-3001-0113", cabors: ["Hapkido", "Judo", "Polo Air", "Renang Indah"] },
  { no: 14, venue: "Kertajaya", officer: "Mustain", phone: "0812-3001-0114", cabors: ["Panjat Tebing", "Tenis Meja", "Panahan"] },
  { no: 15, venue: "Kertajaya", officer: "Rudi Setiawan", phone: "0812-3001-0115", cabors: ["Bulu Tangkis", "Ju Jitsu", "Arung Jeram", "Sepak Takraw"] },
  { no: 16, venue: "Ubaya UPN", officer: "Tri Cahyono", phone: "0812-3001-0116", cabors: ["Berkuda Memanah", "Angkat Berat", "Taq Ball", "Bilyard", "Floor Ball"] },
  { no: 17, venue: "Arif Rahman Hakim", officer: "Ferry Setiawan", phone: "0812-3001-0117", cabors: ["E-Sport", "Base Ball", "Gate Ball", "Taekwondo"] },
  { no: 18, venue: "Kenjeran", officer: "Denny Anderson", phone: "0812-3001-0118", cabors: ["Aerosport", "Volly Pantai", "Wushu", "Mini Soccer"] },
  { no: 19, venue: "", officer: "Vita Dwi C", phone: "0812-3001-0119", cabors: ["OWS", "Sky Air", "OWF"] },
  { no: 20, venue: "", officer: "Sugeng Purnomo", phone: "0812-3001-0120", cabors: ["Rugby", "Balap Sepeda"] }
];

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(SCHEMA).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      const headers = SCHEMA[sheetName];
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold")
        .setBackground("#0f172a")
        .setFontColor("#ffffff");
      sheet.setFrozenRows(1);
    }
  });

  const masterSheet = ss.getSheetByName("master_cabor");
  if (masterSheet.getLastRow() <= 1) {
    const rows = [];
    let cId = 1;
    MONEV_GROUPS_SEED.forEach(grp => {
      grp.cabors.forEach(name => {
        rows.push([
          "CBR-" + String(cId).padStart(2, "0"),
          grp.no,
          name,
          grp.venue || "Belum Diisi",
          grp.officer,
          grp.phone,
          "Pengkab " + name + " Sidoarjo",
          "Pelatih " + name,
          (cId % 3) + 2,
          6 + (cId % 8),
          5 + (cId % 6),
          "GOR Delta / Venue " + (grp.venue || "Sidoarjo"),
          "Senin, Rabu, Jumat (15.30 - 18.00 WIB)"
        ]);
        cId++;
      });
    });
    masterSheet.getRange(2, 1, rows.length, SCHEMA.master_cabor.length).setValues(rows);
  }

  const usersSheet = ss.getSheetByName("users_akses");
  if (usersSheet.getLastRow() <= 1) {
    const defaultUsers = [
      ["USR-01", "Ketua KONI Sidoarjo", "ketua_koni", "1001", "ALL", true],
      ["USR-02", "Ketua Bapel Porprov", "ketua_bapel", "2001", "ALL", true],
      ["USR-03", "Bidang Teknis Bapel", "bidang_bapel", "3001", "ALL", true],
      ["USR-04", "Super Admin KONI", "admin", "9999", "ALL", true],
      ["USR-05", "Perwakilan Cabor (Default)", "cabor", "5001", "ALL", true]
    ];
    MONEV_GROUPS_SEED.forEach(g => {
      defaultUsers.push([
        "MNV-" + String(g.no).padStart(2, "0"),
        g.officer,
        "tim_monev",
        String(4000 + g.no),
        g.officer,
        true
      ]);
    });
    usersSheet.getRange(2, 1, defaultUsers.length, SCHEMA.users_akses.length).setValues(defaultUsers);
  }

  getOrCreateSignatureFolder();
  Logger.log("Setup database SIP-Porprov Sidoarjo 2027 (v2) selesai.");
}

function getOrCreateSignatureFolder() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty("TTD_FOLDER_ID");
  if (savedId) {
    try {
      return DriveApp.getFolderById(savedId);
    } catch (e) {}
  }
  const existing = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = existing.hasNext() ? existing.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty("TTD_FOLDER_ID", folder.getId());
  return folder;
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "getAll";
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    let payload = {};
    if (action === "getAll") {
      payload = {
        status: "ok",
        master_cabor: sheetToObjects(ss.getSheetByName("master_cabor")),
        laporan_monev: sheetToObjects(ss.getSheetByName("laporan_monev")),
        tiket_kendala: sheetToObjects(ss.getSheetByName("tiket_kendala"))
      };
    } else if (action === "getMaster") {
      payload = { status: "ok", data: sheetToObjects(ss.getSheetByName("master_cabor")) };
    } else if (action === "getReports") {
      payload = { status: "ok", data: sheetToObjects(ss.getSheetByName("laporan_monev")) };
    } else if (action === "getTickets") {
      payload = { status: "ok", data: sheetToObjects(ss.getSheetByName("tiket_kendala")) };
    } else {
      payload = { status: "error", message: "Action tidak dikenal: " + action };
    }
    return jsonResponse(payload);
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const nowIso = new Date().toISOString();

    if (action === "login") {
      const d = body.data || {};
      const users = sheetToObjects(ss.getSheetByName("users_akses"));
      const match = users.find(u => {
        const active = (u.aktif === true || String(u.aktif).toLowerCase() === "true");
        const roleMatch = String(u.role) === String(d.role);
        const pinMatch = String(u.pin_akses).trim() === String(d.pin).trim();
        const scopeMatch = String(u.scope_penugasan) === "ALL" || String(u.scope_penugasan) === String(d.scope || "");
        return active && roleMatch && pinMatch && scopeMatch;
      });
      if (!match) {
        return jsonResponse({ status: "error", message: "PIN atau penugasan tidak sesuai." });
      }
      return jsonResponse({
        status: "ok",
        user: {
          user_id: match.user_id,
          nama_lengkap: match.nama_lengkap,
          role: match.role,
          scope_penugasan: match.scope_penugasan
        }
      });
    }

    if (action === "submitMonev") {
      const d = body.data;
      const reportSheet = ss.getSheetByName("laporan_monev");
      const ticketSheet = ss.getSheetByName("tiket_kendala");

      const reportId = d.report_id || ("MNV-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyyMMdd-HHmmss"));
      const adminItems = Array.isArray(d.admin_items) ? d.admin_items : [2, 2, 2, 2, 2];
      const obsScores = Array.isArray(d.obs_scores) ? d.obs_scores : [4, 4, 4, 4, 4, 4, 4];

      const adminPct = Math.round((adminItems.reduce((a, b) => a + Number(b), 0) / 10) * 100);
      const obsPct = Math.round((obsScores.reduce((a, b) => a + Number(b), 0) / 28) * 100);
      const gabunganPct = Math.round(0.30 * adminPct + 0.70 * obsPct);

      const ttdPelatihUrl = d.sig1_base64
        ? saveFileToDrive(d.sig1_base64, `${reportId}_${d.cabor_id}_pelatih.png`, "image/png")
        : "";
      const ttdMonevUrl = d.sig2_base64
        ? saveFileToDrive(d.sig2_base64, `${reportId}_${d.cabor_id}_monev.png`, "image/png")
        : "";
      const fotoBuktiUrl = d.photo_base64
        ? saveFileToDrive(d.photo_base64, `${reportId}_${d.cabor_id}_bukti.jpg`, "image/jpeg")
        : "";

      reportSheet.appendRow([
        reportId,
        d.cabor_id,
        d.tanggal_monev || nowIso.slice(0, 10),
        d.petugas_monev,
        Number(d.hadir_atlet || 0),
        Number(d.total_atlet || 0),
        JSON.stringify(adminItems),
        JSON.stringify(obsScores),
        adminPct,
        obsPct,
        gabunganPct,
        d.periodisasi || "",
        d.tryout_event || "-",
        d.tryout_hasil || "-",
        Number(d.target_emas || 0),
        Number(d.target_perak || 0),
        Number(d.target_perunggu || 0),
        Number(d.progres_manual_pct || 0),
        d.kendala || "Tidak ada kendala.",
        d.kebutuhan || "-",
        d.rekomendasi || "-",
        d.urgensi || "Hijau",
        ttdPelatihUrl,
        ttdMonevUrl,
        fotoBuktiUrl,
        nowIso
      ]);

      let createdTicketId = null;
      if (d.kendala && d.kendala.trim() !== "" && d.kendala !== "Tidak ada kendala.") {
        createdTicketId = "TKT-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "MMddHHmmss");
        ticketSheet.appendRow([
          createdTicketId,
          reportId,
          d.cabor_id,
          d.nama_cabor || d.cabor_id,
          d.petugas_monev,
          "Temuan Monev (Bag. V)",
          d.urgensi || "Kuning",
          "Menunggu",
          d.urgensi === "Merah" ? "Medis / Sarpras" : "Binpres / Sarpras",
          d.kendala.slice(0, 80),
          d.kendala + (d.kebutuhan ? " | Kebutuhan: " + d.kebutuhan : ""),
          "",
          "",
          d.tanggal_monev || nowIso.slice(0, 10),
          nowIso
        ]);
      }

      return jsonResponse({
        status: "ok",
        report_id: reportId,
        skor_gabungan_pct: gabunganPct,
        ttd_pelatih_url: ttdPelatihUrl,
        ttd_monev_url: ttdMonevUrl,
        foto_bukti_url: fotoBuktiUrl,
        ticket_id: createdTicketId
      });
    }

    if (action === "createTicket") {
      const d = body.data;
      const ticketSheet = ss.getSheetByName("tiket_kendala");
      const ticketId = "TKT-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "MMddHHmmss");
      ticketSheet.appendRow([
        ticketId,
        "",
        d.cabor_id,
        d.nama_cabor,
        d.petugas_monev || "-",
        d.kategori || "Laporan Harian",
        d.urgensi || "Kuning",
        "Menunggu",
        "Tim Piket Bapel",
        d.judul,
        d.deskripsi,
        "",
        "",
        nowIso.slice(0, 10),
        nowIso
      ]);
      return jsonResponse({ status: "ok", ticket_id: ticketId });
    }

    if (action === "updateTicket") {
      const d = body.data;
      const ticketSheet = ss.getSheetByName("tiket_kendala");
      const rows = ticketSheet.getDataRange().getValues();
      const headers = rows[0];
      const idIdx = headers.indexOf("ticket_id");
      const statusIdx = headers.indexOf("status");
      const arahanIdx = headers.indexOf("arahan_koni");
      const solusiIdx = headers.indexOf("catatan_tindak_lanjut");
      const updIdx = headers.indexOf("updated_at");

      for (let i = 1; i < rows.length; i++) {
        if (rows[i][idIdx] === d.ticket_id) {
          if (d.status !== undefined) ticketSheet.getRange(i + 1, statusIdx + 1).setValue(d.status);
          if (d.arahan_koni !== undefined) ticketSheet.getRange(i + 1, arahanIdx + 1).setValue(d.arahan_koni);
          if (d.catatan_tindak_lanjut !== undefined) ticketSheet.getRange(i + 1, solusiIdx + 1).setValue(d.catatan_tindak_lanjut);
          ticketSheet.getRange(i + 1, updIdx + 1).setValue(nowIso);
          return jsonResponse({ status: "ok", updated: d.ticket_id });
        }
      }
      return jsonResponse({ status: "error", message: "Ticket ID tidak ditemukan" });
    }

    if (action === "updateVenue") {
      const d = body.data;
      const masterSheet = ss.getSheetByName("master_cabor");
      const rows = masterSheet.getDataRange().getValues();
      const headers = rows[0];
      const idIdx = headers.indexOf("cabor_id");
      const venueIdx = headers.indexOf("area_venue");

      for (let i = 1; i < rows.length; i++) {
        if (rows[i][idIdx] === d.cabor_id) {
          masterSheet.getRange(i + 1, venueIdx + 1).setValue(d.area_venue);
          return jsonResponse({ status: "ok", updated: d.cabor_id, area_venue: d.area_venue });
        }
      }
      return jsonResponse({ status: "error", message: "Cabor ID tidak ditemukan" });
    }

    return jsonResponse({ status: "error", message: "Action POST tidak dikenal: " + action });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function saveFileToDrive(base64DataUrl, filename, mimeType) {
  const folder = getOrCreateSignatureFolder();
  const base64Clean = base64DataUrl.indexOf(",") > -1
    ? base64DataUrl.split(",")[1]
    : base64DataUrl;
  const decoded = Utilities.base64Decode(base64Clean);
  const blob = Utilities.newBlob(decoded, mimeType || "image/png", filename);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function sheetToObjects(sheet) {
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const result = [];
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = data[i][j];
    }
    result.push(obj);
  }
  return result;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
