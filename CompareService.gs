/**
 * Membaca data In, TITO milik store lawan untuk fitur Compare Transfer IN / OUT
 * Lengkap dengan link Surat Jalan (termasuk merged cells), catatan sel, & cache server 5 menit
 */
function getCompareInTitoData(targetSsId) {
  if (!targetSsId) {
    return { success: false, error: 'ID spreadsheet store lawan kosong.' };
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'CMP_TITO_V3_' + targetSsId;

  try {
    const cached = cache.get(cacheKey);
    if (cached) {
      return JSON.parse(cached);
    }
  } catch (e) {}

  let opened = null;
  try {
    opened = openStoreSpreadsheetSafe_(targetSsId);
    if (!opened || !opened.ss) {
      return { success: false, error: 'File store lawan tidak dapat dibuka.' };
    }

    const sh = opened.ss.getSheets().find(function(s) {
      return s.getName().trim().toUpperCase() === 'IN, TITO';
    });
    if (!sh) {
      return { success: false, error: 'Sheet "In, TITO" tidak ditemukan pada file store lawan.' };
    }

    const lastRow = sh.getLastRow();
    if (lastRow < 2) {
      return { success: true, indCol: 8, rows: [] };
    }

    // Baca kolom A sampai H (DATE, KATEGORI, STORE, ITEM, UOM, QTY, UPLOAD SURAT JALAN, COLOR INDICATOR)
    const vals = sh.getRange(1, 1, lastRow, 8).getDisplayValues();
    const notes = sh.getRange(1, 8, lastRow, 1).getNotes();
    const mergedRanges = sh.getRange(1, 7, lastRow, 1).getMergedRanges();

    // Peta baris yang terkena merge pada kolom UPLOAD SURAT JALAN (Kolom G / index 6)
    const mergedUrlMap = {};
    mergedRanges.forEach(function(rng) {
      const topRow = rng.getRow();
      const numRows = rng.getNumRows();
      const topVal = String(vals[topRow - 1][6] || '').trim();
      if (topVal) {
        for (let r = topRow; r < topRow + numRows; r++) {
          mergedUrlMap[r] = topVal;
        }
      }
    });

    const rows = [];
    for (let i = 1; i < vals.length; i++) {
      const rowNum = i + 1;
      const r = vals[i];
      const rawDate = String(r[0] || '').trim();
      const kategori = String(r[1] || '').trim();
      const store = String(r[2] || '').trim();
      const item = String(r[3] || '').trim();
      const uom = String(r[4] || '').trim();
      const qty = String(r[5] || '').trim();
      const rawUrl = String(r[6] || '').trim();
      const status = String(r[7] || '').trim().toUpperCase();
      const note = String(notes[i][0] || '').replace(/^Cost Control:\s*/i, '').trim();

      if (!item || status === 'ADJUST BY CC') continue;
      if (!/TRANSFER|TI|TO/i.test(kategori)) continue;

      // Normalisasi tanggal agar "06" atau "06/12/2026" terbaca sebagai "6"
      let dateStr = rawDate.replace(/^0+/, '');
      if (dateStr.indexOf('/') > -1) {
        dateStr = dateStr.split('/')[0].replace(/^0+/, '');
      }

      const finalImgUrl = rawUrl || mergedUrlMap[rowNum] || '';

      rows.push({
        row: rowNum,
        date: dateStr,
        kategori: kategori,
        store: store,
        item: item,
        uom: uom,
        qty: qty,
        imgUrl: finalImgUrl,
        status: status,
        comment: note
      });
    }

    const payload = { success: true, indCol: 8, rows: rows };
    try {
      cache.put(cacheKey, JSON.stringify(payload), 300); // Cache 5 menit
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

/**
 * Update status & catatan sel sekaligus untuk Store Aktif dan Store Lawan (Pengirim & Penerima)
 */
function updateTransferPairIndicators(payload) {
  try {
    const status = String(payload.status || '').trim().toUpperCase();
    const comment = String(payload.comment || '').trim();
    const results = [];
    const cache = CacheService.getScriptCache();

    // 1. Update Store Aktif
    if (payload.current && Array.isArray(payload.current.rows) && payload.current.rows.length > 0) {
      const curUpdates = payload.current.rows.map(function(r) {
        return { row: r, status: status, comment: comment };
      });
      const resCur = updateItemIndicators(
        payload.current.ssId,
        payload.current.sheetName || 'In, TITO',
        payload.current.indCol || 8,
        curUpdates
      );
      if (!resCur.success) return resCur;
      results.push('Store aktif (' + curUpdates.length + ' item)');
      try { cache.remove('CMP_TITO_V3_' + payload.current.ssId); } catch (e) {}
    }

    // 2. Update Store Lawan (jika barisnya ditemukan)
    if (payload.opponent && payload.opponent.ssId && Array.isArray(payload.opponent.rows) && payload.opponent.rows.length > 0) {
      const oppUpdates = payload.opponent.rows.map(function(r) {
        return { row: r, status: status, comment: comment };
      });
      const resOpp = updateItemIndicators(
        payload.opponent.ssId,
        'In, TITO',
        payload.opponent.indCol || 8,
        oppUpdates
      );
      if (!resOpp.success) return resOpp;
      results.push('Store lawan (' + oppUpdates.length + ' item)');
      try { cache.remove('CMP_TITO_V3_' + payload.opponent.ssId); } catch (e) {}
    }

    return {
      success: true,
      updatedSummary: results.join(' & ')
    };
  } catch (err) {
    return { success: false, error: 'Gagal memperbarui status 2 store: ' + err.message };
  }
}