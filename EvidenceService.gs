function getStoreCheckData(spreadsheetId) {
  let opened = null;
  try {
    opened = openStoreSpreadsheetSafe_(spreadsheetId);
    const inTitoRes = parseSheetGroups_(opened.ss, 'IN, TITO', 'INTITO');
    const wasteRes = parseSheetGroups_(opened.ss, 'WASTE - MANAGEMENT', 'WASTE');

    if (!inTitoRes.found && !wasteRes.found) {
      return { success: false, error: "Sheet 'In, TITO' maupun 'Waste - Management' tidak ditemukan di file ini." };
    }

    return {
      success: true,
      isTempConverted: !!opened.tempId,
      intito: inTitoRes,
      waste: wasteRes
    };
  } catch (e) {
    return { success: false, error: 'Gagal membaca file store: ' + e.message };
  } finally {
    if (opened && opened.tempId) {
      try { DriveApp.getFileById(opened.tempId).setTrashed(true); } catch (err) {}
    }
  }
}

function parseSheetGroups_(ss, targetSheetUpper, mode) {
  const sheet = ss.getSheets().find(function(s) {
    return s.getName().trim().toUpperCase() === targetSheetUpper;
  });
  if (!sheet) {
    return { found: false, sheetName: targetSheetUpper, indCol: 8, groups: [], dates: [] };
  }

  const realSheetName = sheet.getName();
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(Math.max(sheet.getLastColumn(), 9), 12);
  if (lastRow < 2) {
    return { found: true, sheetName: realSheetName, indCol: mode === 'WASTE' ? 7 : 8, groups: [], dates: [] };
  }

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  // Kunci posisi header pada kemunculan pertama dari kiri agar tidak tertimpa tabel referensi COGS di kolom kanan
  let headerRowIdx = 0;
  let colMap = { date: -1, kat: -1, store: -1, item: -1, uom: -1, qty: -1, link: -1, ind: -1, remark: -1, info: -1 };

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
        else if (colMap.link === -1 && (h.indexOf('SURAT JALAN') > -1 || h.indexOf('EVIDENCE') > -1 || h.indexOf('UPLOAD') > -1)) colMap.link = idx;
        else if (colMap.ind === -1 && (h.indexOf('INDICATOR') > -1 || h.indexOf('COLOR') > -1 || h.indexOf('STATUS') > -1)) colMap.ind = idx;
        else if (colMap.remark === -1 && h.indexOf('REMARK') > -1) colMap.remark = idx;
        else if (colMap.info === -1 && (h.indexOf('ADDITIONAL') > -1 || h.indexOf('INFORMATION') > -1 || h.indexOf('KETERANGAN') > -1)) colMap.info = idx;
      });
      break;
    }
  }

  if (mode === 'WASTE') {
    if (colMap.date === -1) colMap.date = 0;
    if (colMap.kat === -1) colMap.kat = 1;
    if (colMap.item === -1) colMap.item = 2;
    if (colMap.uom === -1) colMap.uom = 3;
    if (colMap.qty === -1) colMap.qty = 4;
    if (colMap.link === -1) colMap.link = 5;
    if (colMap.ind === -1) colMap.ind = 6;
    if (colMap.remark === -1) colMap.remark = 7;
    if (colMap.info === -1) colMap.info = 8;
  } else {
    if (colMap.date === -1) colMap.date = 0;
    if (colMap.kat === -1) colMap.kat = 1;
    if (colMap.store === -1) colMap.store = 2;
    if (colMap.item === -1) colMap.item = 3;
    if (colMap.uom === -1) colMap.uom = 4;
    if (colMap.qty === -1) colMap.qty = 5;
    if (colMap.link === -1) colMap.link = 6;
    if (colMap.ind === -1) colMap.ind = 7;
  }

  const startRow = headerRowIdx + 2;
  const numDataRows = lastRow - startRow + 1;
  if (numDataRows <= 0) {
    return { found: true, sheetName: realSheetName, indCol: colMap.ind + 1, groups: [], dates: [] };
  }

  const linkRange = sheet.getRange(startRow, colMap.link + 1, numDataRows, 1);
  const mergedRanges = linkRange.getMergedRanges();
  const rowGroupKey = {};
  const groupLinkMap = {};

  mergedRanges.forEach(function(mr) {
    const topRow = mr.getRow();
    const endRow = topRow + mr.getNumRows() - 1;
    const topVal = String(sheet.getRange(topRow, colMap.link + 1).getValue() || '').trim();
    const key = mode + '_M_' + topRow;
    groupLinkMap[key] = topVal;
    for (let r = topRow; r <= endRow; r++) {
      rowGroupKey[r] = key;
    }
  });

  const groupsMap = {};
  const groupOrder = [];
  const dateSet = {};

  for (let r = startRow; r <= lastRow; r++) {
    const rowArr = values[r - 1];
    const item = String(rowArr[colMap.item] || '').trim();
    const kat = String(rowArr[colMap.kat] || '').trim();
    if (!item && !kat) continue;

    // Abaikan baris yang sudah berstatus ADJUST BY CC
    const indicator = String(rowArr[colMap.ind] || '').trim().toUpperCase();
    const rowJoinedUpper = rowArr.map(function(c) { return String(c || '').trim().toUpperCase(); }).join(' ');
    if (indicator.indexOf('ADJUST BY CC') > -1 || rowJoinedUpper.indexOf('ADJUST BY CC') > -1) {
      continue;
    }

    const rawDate = rowArr[colMap.date];
    const dateLabel = (rawDate instanceof Date)
      ? String(rawDate.getDate())
      : String(rawDate || '').trim().replace(/^0+/, '');
    if (dateLabel) dateSet[dateLabel] = true;

    const store = colMap.store >= 0 ? String(rowArr[colMap.store] || '').trim() : '';
    const remark = colMap.remark >= 0 ? String(rowArr[colMap.remark] || '').trim() : '';
    const info = colMap.info >= 0 ? String(rowArr[colMap.info] || '').trim() : '';
    const uom = String(rowArr[colMap.uom] || '').trim();
    const qtyRaw = rowArr[colMap.qty];
    const qty = (typeof qtyRaw === 'number') ? Number(qtyRaw.toFixed(3)) : String(qtyRaw || '').trim();

    const gKey = rowGroupKey[r] || (mode + '_S_' + r);
    const imgUrl = rowGroupKey[r] ? groupLinkMap[gKey] : String(rowArr[colMap.link] || '').trim();

    if (!groupsMap[gKey]) {
      groupsMap[gKey] = {
        groupId: gKey,
        date: dateLabel,
        kategori: kat,
        store: store,
        remark: remark,
        info: info,
        imgUrl: imgUrl,
        items: []
      };
      groupOrder.push(gKey);
    }

    groupsMap[gKey].items.push({
      row: r,
      item: item,
      uom: uom,
      qty: qty,
      remark: remark,
      info: info,
      status: indicator
    });
  }

  const groups = groupOrder.map(function(k) {
    const g = groupsMap[k];
    g.isAllClear = g.items.length > 0 && g.items.every(function(it) { return it.status === 'CLEAR'; });
    return g;
  });

  const dates = Object.keys(dateSet).sort(function(a, b) { return Number(a) - Number(b); });

  return {
    found: true,
    sheetName: realSheetName,
    indCol: colMap.ind + 1,
    groups: groups,
    dates: dates
  };
}

function resolveImgurPreview(imgurUrl) {
  try {
    if (!imgurUrl) return { success: false, error: 'Link kosong.' };
    const cleanUrl = imgurUrl.trim();

    if (/^https?:\/\/i\.imgur\.com\//i.test(cleanUrl)) {
      return { success: true, images: [cleanUrl] };
    }

    const res = UrlFetchApp.fetch(cleanUrl, {
      muteHttpExceptions: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36' }
    });
    const html = res.getContentText();
    const images = [];
    const seen = {};

    const regex = /"hash"\s*:\s*"([a-zA-Z0-9]{5,10})"\s*,\s*"title"[^}]*?"ext"\s*:\s*"(\.(?:jpg|jpeg|png|webp))"/gi;
    let m;
    while ((m = regex.exec(html)) !== null) {
      const url = 'https://i.imgur.com/' + m[1] + m[2];
      if (!seen[url]) {
        seen[url] = true;
        images.push(url);
      }
    }

    if (images.length === 0) {
      const ogMatch = html.match(/<meta[^>]+property=["']og:image["'][^>]+content=["']([^"']+)["']/i);
      if (ogMatch && ogMatch[1]) {
        images.push(ogMatch[1].split('?')[0]);
      }
    }

    if (images.length === 0) {
      return { success: false, error: "Gambar tidak dapat diekstrak otomatis. Gunakan tombol 'Buka di Browser'." };
    }

    return { success: true, images: images };
  } catch (e) {
    return { success: false, error: 'Gagal memuat preview Imgur: ' + e.message };
  }
}

function updateItemIndicators(spreadsheetId, sheetName, indCol, updates) {
  try {
    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheets().find(function(s) {
      return s.getName().trim().toUpperCase() === sheetName.trim().toUpperCase();
    });
    if (!sheet) return { success: false, error: "Sheet '" + sheetName + "' tidak ditemukan." };

    const targetCol = Number(indCol) || 8; // Default kolom H (COLOR INDICATOR)

    updates.forEach(function(u) {
      const cell = sheet.getRange(Number(u.row), targetCol);
      const val = String(u.status || '').trim().toUpperCase();
      const noteText = String(u.comment || '').trim();

      cell.setValue(val);

      if (val === 'CLEAR') {
        cell.setBackground('#00ff00');
        cell.setFontWeight('bold');
        cell.clearNote(); // Bersihkan catatan sel saat sudah CLEAR
      } else if (val === 'TO BE CONFIRM') {
        cell.setBackground('#ffff00');
        cell.setFontWeight('bold');
        if (noteText) {
          cell.setNote('Cost Control: ' + noteText);
        }
      } else if (val === 'NOT CLEAR') {
        cell.setBackground('#ff0000');
        cell.setFontColor('#ffffff');
        cell.setFontWeight('bold');
        if (noteText) {
          cell.setNote('Cost Control: ' + noteText);
        }
      } else {
        cell.setBackground(null);
        cell.setFontColor('#000000');
        cell.clearNote();
      }
    });

    SpreadsheetApp.flush();
    return { success: true };
  } catch (e) {
    return { success: false, error: 'Gagal menyimpan status: ' + e.message };
  }
}