/**
 * Membaca data In, TITO milik store lawan untuk fitur Compare Transfer IN / OUT
 * Lengkap dengan link Surat Jalan (termasuk merged cells), support .xlsx, & cache 5 menit
 */
function getCompareInTitoData(targetSsId) {
  if (!targetSsId) {
    return { success: false, error: 'ID spreadsheet store lawan kosong.' };
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'CMP_TITO_V3_' + targetSsId;
  try {
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  } catch (e) {}

  let opened = null;
  try {
    opened = (typeof openStoreSpreadsheetSafe_ === 'function')
      ? openStoreSpreadsheetSafe_(targetSsId)
      : { ss: SpreadsheetApp.openById(targetSsId), tempId: null };

    if (!opened || !opened.ss) {
      return { success: false, error: 'File store lawan tidak dapat dibuka.' };
    }

    const sheet = opened.ss.getSheets().find(function(s) {
      return s.getName().trim().toUpperCase() === 'IN, TITO';
    });
    if (!sheet) {
      return { success: false, error: 'Sheet "In, TITO" tidak ditemukan pada file store lawan.' };
    }

    const lastRow = sheet.getLastRow();
    const lastCol = Math.min(Math.max(sheet.getLastColumn(), 8), 10);
    if (lastRow < 2) {
      return { success: true, rows: [] };
    }

    const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();

    // Deteksi posisi header pada 10 baris teratas
    let headerRowIdx = 0;
    const colMap = { date: -1, kat: -1, store: -1, item: -1, uom: -1, qty: -1, url: -1, ind: -1 };

    for (let r = 0; r < Math.min(10, values.length); r++) {
      const rowStr = values[r].map(function(c) { return String(c).trim().toUpperCase(); });
      if (rowStr.indexOf('ITEM') > -1 && (rowStr.indexOf('KATEGORI') > -1 || rowStr.indexOf('UOM') > -1)) {
        headerRowIdx = r;
        rowStr.forEach(function(h, idx) {
          if (colMap.date === -1 && (h.indexOf('TANGGAL') > -1 || h === 'DATE')) colMap.date = idx;
          else if (colMap.kat === -1 && h.indexOf('KATEGORI') > -1) colMap.kat = idx;
          else if (colMap.store === -1 && (h.indexOf('STORE') > -1 || h.indexOf('OUTLET') > -1)) colMap.store = idx;
          else if (colMap.item === -1 && (h === 'ITEM' || h.indexOf('NAMA ITEM') > -1)) colMap.item = idx;
          else if (colMap.uom === -1 && (h === 'UOM' || h.indexOf('SATUAN') > -1)) colMap.uom = idx;
          else if (colMap.qty === -1 && (h === 'QTY' || h.indexOf('JUMLAH') > -1)) colMap.qty = idx;
          else if (colMap.url === -1 && (h.indexOf('SURAT JALAN') > -1 || h.indexOf('UPLOAD') > -1 || h.indexOf('EVIDENCE') > -1)) colMap.url = idx;
          else if (colMap.ind === -1 && (h.indexOf('INDICATOR') > -1 || h.indexOf('COLOR') > -1 || h.indexOf('STATUS') > -1)) colMap.ind = idx;
        });
        break;
      }
    }

    if (colMap.date === -1) colMap.date = 0;
    if (colMap.kat === -1) colMap.kat = 1;
    if (colMap.store === -1) colMap.store = 2;
    if (colMap.item === -1) colMap.item = 3;
    if (colMap.uom === -1) colMap.uom = 4;
    if (colMap.qty === -1) colMap.qty = 5;
    if (colMap.url === -1) colMap.url = 6;
    if (colMap.ind === -1) colMap.ind = 7;

    // Peta sel merge pada kolom UPLOAD SURAT JALAN
    const mergedUrlMap = {};
    const mergedRanges = sheet.getRange(1, colMap.url + 1, lastRow, 1).getMergedRanges();
    mergedRanges.forEach(function(rng) {
      const topRow = rng.getRow();
      const numRows = rng.getNumRows();
      const topVal = String(values[topRow - 1][colMap.url] || '').trim();
      if (topVal) {
        for (let rr = topRow; rr < topRow + numRows; rr++) {
          mergedUrlMap[rr] = topVal;
        }
      }
    });

    const rows = [];
    for (let r = headerRowIdx + 1; r < values.length; r++) {
      const rowNum = r + 1;
      const rowArr = values[r];
      const item = String(rowArr[colMap.item] || '').trim();
      const kat = String(rowArr[colMap.kat] || '').trim();
      const status = String(rowArr[colMap.ind] || '').trim().toUpperCase();

      if (!item || status === 'ADJUST BY CC') continue;

      const katUpper = kat.toUpperCase();
      if (katUpper.indexOf('TRANSFER') === -1 && katUpper !== 'TI' && katUpper !== 'TO') {
        continue;
      }

      const rawDate = rowArr[colMap.date];
      let dateStr = '';
      if (rawDate instanceof Date && !isNaN(rawDate)) {
        dateStr = String(rawDate.getDate());
      } else {
        const s = String(rawDate || '').trim();
        const mDate = s.match(/^(\d{1,2})[\/\-]/);
        dateStr = mDate ? String(parseInt(mDate[1], 10)) : s.replace(/^0+/, '');
      }

      const qtyRaw = rowArr[colMap.qty];
      const qty = (typeof qtyRaw === 'number') ? Number(qtyRaw.toFixed(3)) : String(qtyRaw || '').trim();
      const rawUrl = String(rowArr[colMap.url] || '').trim();

      rows.push({
        row: rowNum,
        date: dateStr,
        kategori: kat,
        store: String(rowArr[colMap.store] || '').trim(),
        item: item,
        uom: String(rowArr[colMap.uom] || '').trim(),
        qty: qty,
        imgUrl: rawUrl || mergedUrlMap[rowNum] || '',
        status: status
      });
    }

    const payload = { success: true, rows: rows };
    try {
      cache.put(cacheKey, JSON.stringify(payload), 300);
    } catch (e) {}

    return payload;
  } catch (err) {
    return { success: false, error: 'Gagal membaca data lawan: ' + err.message };
  } finally {
    if (opened && opened.tempId) {
      try { DriveApp.getFileById(opened.tempId).setTrashed(true); } catch (e) {}
    }
  }
}