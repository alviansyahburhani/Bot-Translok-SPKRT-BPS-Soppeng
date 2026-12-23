function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Bot Generate Translok SPKRT')
    .addItem('Buka Panel Generator', 'bukaSidebar')
    .addToUi();
}

function bukaSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Generator Docs + Foto');
  SpreadsheetApp.getUi().showSidebar(html);
}

function getInitialData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastCol = sheet.getLastColumn();
  const headers = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0] : [];
  const props = PropertiesService.getDocumentProperties();
  const saved = props.getProperty('GENERATOR_CONFIG_V2');

  return {
    sheetName: sheet.getName(),
    headers: headers.filter(h => h !== ''),
    config: saved ? JSON.parse(saved) : {}
  };
}

function bacaTagDariTemplate(templateUrl) {
  const templateId = ambilIdDrive(templateUrl);
  if (!templateId) throw new Error('Link/ID Template Google Docs tidak valid.');

  const doc = DocumentApp.openById(templateId);
  const teks = doc.getBody().getText();
  const matches = teks.match(/<<[^>]+>>/g) || [];
  return [...new Set(matches)];
}

// Batas aman per putaran. Google menghentikan skrip di menit ke-6.
const BATAS_WAKTU_MS = 4 * 60 * 1000;

function prosesGenerate(config, lanjutan) {
  // Cegah dua proses berjalan bersamaan (bisa membuat file ganda)
  const kunci = LockService.getDocumentLock();
  if (!kunci.tryLock(5000)) {
    throw new Error('Proses lain masih berjalan. Tunggu beberapa menit lalu coba lagi.');
  }
  try {
    return prosesSatuPutaran(config, lanjutan);
  } finally {
    kunci.releaseLock();
  }
}

function prosesSatuPutaran(config, lanjutan) {
  const waktuMulai = Date.now();
  PropertiesService.getDocumentProperties().setProperty('GENERATOR_CONFIG_V2', JSON.stringify(config));

  const templateId = ambilIdDrive(config.templateUrl);
  const folderId = ambilIdDrive(config.folderUrl);

  if (!templateId) throw new Error('Link/ID Template Google Docs tidak valid.');
  if (!folderId) throw new Error('Link/ID Folder Tujuan tidak valid.');
  if (!config.mappings || config.mappings.length === 0) {
    throw new Error('Belum ada kolom yang dipetakan (mapping masih kosong).');
  }

  // Putaran lanjutan tetap memakai sheet yang sama, walaupun Anda pindah tab
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = lanjutan ? ss.getSheetByName(lanjutan.sheetName) : ss.getActiveSheet();
  if (!sheet) throw new Error('Sheet data tidak ditemukan.');

  // Cari atau buat kolom hasil di paling kanan
  const judul = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  const cariKolom = nama => {
    let kolom = judul.indexOf(nama) + 1;
    if (kolom === 0) {
      judul.push(nama);
      kolom = judul.length;
      sheet.getRange(1, kolom).setValue(nama);
    }
    return kolom;
  };
  const colStatus = cariKolom('Status Generator');
  const colDocUrl = cariKolom('Link Docs Hasil');
  const colPdfUrl = cariKolom('Link Download PDF');

  // getDisplayValues agar format tanggal & angka persis seperti di Sheet
  const data = sheet.getDataRange().getDisplayValues();
  const headers = data[0];
  const folder = DriveApp.getFolderById(folderId);

  const lebarMaks = parseInt(config.lebarFoto, 10) || 200;
  const tinggiMaks = parseInt(config.tinggiFoto, 10) || 135;

  let berhasil = 0;
  let perluDicek = 0;
  let gagal = 0;
  let dilewati = 0;
  let barisLanjut = null;

  for (let i = lanjutan ? lanjutan.indeks : 1; i < data.length; i++) {
    const baris = i + 1;
    const statusSekarang = data[i][colStatus - 1] || '';

    if (statusSekarang === 'Selesai' || !data[i][0]) {
      dilewati++;
      continue;
    }

    // Waktu hampir habis: berhenti rapi, Sidebar akan melanjutkan dari sini
    if (Date.now() - waktuMulai > BATAS_WAKTU_MS) {
      barisLanjut = i;
      break;
    }

    const selStatus = sheet.getRange(baris, colStatus);
    const selDoc = sheet.getRange(baris, colDocUrl);
    const selPdf = sheet.getRange(baris, colPdfUrl);

    // Dokumen lama dari percobaan yang terputus/bermasalah, dibuang setelah penggantinya jadi
    const rumusDocLama = selDoc.getFormula();
    const rumusPdfLama = selPdf.getFormula();
    const bolehGanti = /^(Diproses|Periksa|Error)/.test(statusSekarang);
    const cocokLama = bolehGanti ? rumusDocLama.match(/\/document\/d\/([-\w]{25,})/) : null;

    let fileCopy = null;
    try {
      // Buat nama file berdasarkan pola custom
      let namaFile = config.polaNamaFile || 'Laporan - Baris ' + baris;
      headers.forEach((header, idx) => {
        if (header) {
          namaFile = namaFile.split('<<' + header + '>>').join(data[i][idx] || '');
        }
      });
      namaFile = namaFile.replace(/[\r\n]+/g, ' ').trim();

      fileCopy = DriveApp.getFileById(templateId).makeCopy(namaFile, folder);
      const docId = fileCopy.getId();
      const docUrl = 'https://docs.google.com/document/d/' + docId + '/edit';
      const pdfUrl = 'https://docs.google.com/document/d/' + docId + '/export?format=pdf';
      const namaAman = namaFile.replace(/"/g, '""');

      // Catat dulu, supaya kalau terputus di tengah jalan filenya bisa dilacak
      selStatus.setValue('Diproses');
      selDoc.setFormula(`=HYPERLINK("${docUrl}", "${namaAman}")`);
      selPdf.clearContent();
      SpreadsheetApp.flush();

      const doc = DocumentApp.openById(docId);
      const body = doc.getBody();
      const fotoBermasalah = [];

      config.mappings.forEach(map => {
        if (!map.tag || !map.kolom) return;
        const idxKolom = headers.indexOf(map.kolom);
        if (idxKolom === -1) return;

        const nilai = data[i][idxKolom];

        if (map.tipe === 'foto') {
          const masalah = gantiPlaceholderDenganFoto(body, map.tag, nilai, lebarMaks, tinggiMaks);
          if (masalah) fotoBermasalah.push(map.kolom + ' (' + masalah + ')');
        } else {
          const teksNilai = (nilai !== null && nilai !== undefined) ? nilai.toString().replace(/\$/g, '$$$$') : '';
          body.replaceText(escapeRegex(map.tag), teksNilai);
        }
      });

      doc.saveAndClose();
      selPdf.setFormula(`=HYPERLINK("${pdfUrl}", "PDF - ${namaAman}")`);

      if (fotoBermasalah.length > 0) {
        selStatus.setValue('Periksa: ' + fotoBermasalah.join('; '));
        perluDicek++;
      } else {
        selStatus.setValue('Selesai');
        berhasil++;
      }

      if (cocokLama) buangFile(cocokLama[1]);
    } catch (e) {
      // Buang salinan setengah jadi dan kembalikan link sebelumnya
      if (fileCopy) buangFile(fileCopy.getId());
      selDoc.setFormula(rumusDocLama);
      selPdf.setFormula(rumusPdfLama);
      selStatus.setValue('Error: ' + e.message);
      gagal++;
    }
    SpreadsheetApp.flush();
  }

  return {
    lanjutan: barisLanjut === null ? null : { sheetName: sheet.getName(), indeks: barisLanjut },
    berhasil: berhasil,
    perluDicek: perluDicek,
    gagal: gagal,
    dilewati: dilewati
  };
}

function buangFile(fileId) {
  try {
    DriveApp.getFileById(fileId).setTrashed(true); // masuk Sampah, masih bisa dipulihkan
  } catch (e) {
    console.warn('Gagal membuang file ' + fileId + ': ' + e.message);
  }
}

// Mengembalikan teks masalah, atau null jika tidak ada masalah
function gantiPlaceholderDenganFoto(body, placeholder, urlDrive, lebarMaks, tinggiMaks) {
  const found = body.findText(escapeRegex(placeholder));
  if (!found) return null;

  const element = found.getElement();
  const teks = element.asText();
  const fileId = ambilIdDrive(urlDrive);

  if (!fileId) {
    const kosong = !String(urlDrive || '').trim();
    teks.replaceText(escapeRegex(placeholder), kosong ? '[Link foto kosong]' : '[Link foto tidak valid]');
    return kosong ? null : 'link tidak valid';
  }

  try {
    const blob = DriveApp.getFileById(fileId).getBlob();
    const induk = element.getParent();
    // Tag foto boleh berada di paragraf biasa maupun di daftar bernomor/berpoin
    const parent = induk.getType() === DocumentApp.ElementType.LIST_ITEM
      ? induk.asListItem() : induk.asParagraph();
    const posisi = parent.getChildIndex(element) + (found.getStartOffset() > 0 ? 1 : 0);

    const img = parent.insertInlineImage(posisi, blob);
    const rasio = Math.min(lebarMaks / img.getWidth(), tinggiMaks / img.getHeight());
    img.setWidth(Math.round(img.getWidth() * rasio));
    img.setHeight(Math.round(img.getHeight() * rasio));

    teks.replaceText(escapeRegex(placeholder), '');
    return null;
  } catch (e) {
    teks.replaceText(escapeRegex(placeholder), '[Gagal muat foto]');
    return e.message;
  }
}

function ambilIdDrive(url) {
  if (!url) return null;
  const match = url.toString().match(/[-\w]{25,}/);
  return match ? match[0] : null;
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
