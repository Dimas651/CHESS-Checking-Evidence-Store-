function getPeriodAndStores(year, month) {
  try {
    const years = getAvailableYears_();
    const now = new Date();
    let selectedYear = String(year || '').trim();

    if (!selectedYear) {
      selectedYear = years.indexOf(String(now.getFullYear())) > -1
        ? String(now.getFullYear())
        : (years.length ? years[years.length - 1] : String(now.getFullYear()));
    }

    const availability = getMonthAvailability_(selectedYear);
    let selectedMonth = Number(month || 0);

    if (!selectedMonth) {
      selectedMonth = (Number(selectedYear) === now.getFullYear()) ? now.getMonth() + 1 : 12;
      if (!availability[selectedMonth] || !availability[selectedMonth].data) {
        for (let m = 12; m >= 1; m--) {
          if (availability[m] && availability[m].data) {
            selectedMonth = m;
            break;
          }
        }
      }
    }

    const monthsOut = MONTHS.map(function(m) {
      return {
        value: m.value,
        name: m.name,
        hasData: !!(availability[m.value] && availability[m.value].data)
      };
    });

    let regionMap = {};
    try {
      const findingInfo = findMonthlyFindingFile_(selectedYear, selectedMonth);
      if (findingInfo) {
        regionMap = buildStoreRegionMap_(SpreadsheetApp.openById(findingInfo.id));
      }
    } catch (e) {}

    const sourceMonthFolders = findMonthFolders_(APP_CFG.DATA_ANALYSIS_ROOT_ID, selectedYear, selectedMonth);
    if (!sourceMonthFolders.length) {
      return {
        success: true,
        years: years,
        months: monthsOut,
        selectedYear: selectedYear,
        selectedMonth: selectedMonth,
        stores: [],
        warning: 'Folder Data Analysis untuk ' + monthLabel_(selectedMonth) + ' ' + selectedYear + ' belum tersedia.'
      };
    }

    const built = buildStoreEntries_(sourceMonthFolders, regionMap);
    const stores = built.entries.map(function(e) {
      return {
        id: e.info.id,
        name: e.name,
        region: e.region,
        fileName: e.fileName,
        isGoogleSheet: e.info.isGoogleSheet
      };
    });

    return {
      success: true,
      years: years,
      months: monthsOut,
      selectedYear: selectedYear,
      selectedMonth: selectedMonth,
      stores: stores,
      warning: stores.length ? '' : 'Tidak ada file store di folder ' + monthLabel_(selectedMonth) + ' ' + selectedYear + '.'
    };
  } catch (e) {
    return { success: false, error: 'Gagal memuat periode & daftar store: ' + e.message };
  }
}

function openStoreSpreadsheetSafe_(fileId) {
  const file = DriveApp.getFileById(fileId);
  const mime = file.getMimeType();
  if (mime === MimeType.GOOGLE_SHEETS) {
    return { ss: SpreadsheetApp.openById(fileId), tempId: null };
  }
  if (typeof Drive !== 'undefined' && Drive.Files) {
    try {
      const temp = Drive.Files.copy(
        { title: '[TEMP_CHECKER] ' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS },
        fileId
      );
      return { ss: SpreadsheetApp.openById(temp.id), tempId: temp.id };
    } catch (e) {
      throw new Error('File Excel (.xlsx) gagal dikonversi sementara: ' + e.message);
    }
  }
  throw new Error("File '" + file.getName() + "' masih berformat Excel (.xlsx). Konversi ke Google Sheets terlebih dahulu.");
}

function getAvailableYears_() {
  const set = {};
  const it = DriveApp.getFolderById(APP_CFG.DATA_ANALYSIS_ROOT_ID).getFolders();
  while (it.hasNext()) {
    const name = it.next().getName().trim();
    if (/^20\d{2}$/.test(name)) set[name] = true;
  }
  return Object.keys(set).sort();
}

function getMonthAvailability_(year) {
  const out = {};
  MONTHS.forEach(function(m) { out[m.value] = { data: false }; });

  const dataYear = findChildFolderByName_(DriveApp.getFolderById(APP_CFG.DATA_ANALYSIS_ROOT_ID), year);
  if (dataYear) {
    const names = [];
    const it = dataYear.getFolders();
    while (it.hasNext()) names.push(it.next().getName());
    MONTHS.forEach(function(m) {
      out[m.value].data = names.some(function(n) { return folderMatchesMonth_(n, m.value); });
    });
  }
  return out;
}

function monthLabel_(month) {
  return MONTHS[Number(month) - 1].name;
}

function normalizeKey_(s) {
  return String(s || '').toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim();
}

function normalizeFolderName_(name) {
  return normalizeKey_(name).replace(/\s+/g, '');
}

function monthTextMatches_(text, month) {
  const m = MONTHS[month - 1];
  const tokens = normalizeKey_(text).split(' ').filter(Boolean);
  const aliases = m.aliases.map(normalizeKey_);
  const two = ('0' + month).slice(-2);
  return tokens.some(function(t) {
    if (t === String(month) || t === two) return true;
    return aliases.some(function(a) {
      return t === a || (a.length >= 4 && t.indexOf(a) === 0);
    });
  });
}

function folderMatchesMonth_(folderName, month) {
  return monthTextMatches_(folderName, month);
}

function findChildFolderByName_(parent, name) {
  const it = parent.getFolders();
  const target = normalizeFolderName_(name);
  while (it.hasNext()) {
    const f = it.next();
    if (normalizeFolderName_(f.getName()) === target) return f;
  }
  return null;
}

function findMonthFolders_(rootId, year, month) {
  const out = [];
  const root = DriveApp.getFolderById(rootId);
  const yearFolder = findChildFolderByName_(root, year);
  if (!yearFolder) return out;
  const it = yearFolder.getFolders();
  while (it.hasNext()) {
    const f = it.next();
    if (folderMatchesMonth_(f.getName(), month)) out.push(f);
  }
  return out;
}

function collectFilesDeep_(folder, depth, files, seen) {
  const fit = folder.getFiles();
  while (fit.hasNext()) {
    const f = fit.next();
    let id = f.getId();
    let mt = f.getMimeType();
    let name = f.getName();

    if (mt === 'application/vnd.google-apps.shortcut') {
      try {
        id = f.getTargetId();
        mt = f.getTargetMimeType();
      } catch (e) {
        continue;
      }
    }

    if (seen[id]) continue;
    seen[id] = true;

    const isSheet = mt === MimeType.GOOGLE_SHEETS ||
      mt === MimeType.MICROSOFT_EXCEL ||
      mt === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
      mt === 'application/vnd.ms-excel';

    if (isSheet) {
      files.push({ id: id, name: name, mimeType: mt });
    }
  }
  if (depth <= 0) return;
  const dit = folder.getFolders();
  while (dit.hasNext()) {
    collectFilesDeep_(dit.next(), depth - 1, files, seen);
  }
}

function readMonthFolders_(monthFolders) {
  const files = [], seen = {};
  monthFolders.forEach(function(mf) {
    collectFilesDeep_(mf, 2, files, seen);
  });
  return files;
}

function extractStoreName_(fileName, protectedTokens) {
  protectedTokens = protectedTokens || {};
  const base = String(fileName || '').replace(/\.(xlsx?|xlsm|gsheet)$/i, '').trim().replace(/^\d{1,3}\s*[.)]\s*/, '');
  const tokens = base.split(/[\s\-\u2013\u2014:_]+/).filter(Boolean);

  const monthTokens = {};
  MONTHS.forEach(function(m) {
    m.aliases.forEach(function(a) { monthTokens[normalizeKey_(a)] = true; });
  });
  const wrapperWords = { DATA: 1, ANALYSIS: 1, ANALISIS: 1, ANALISA: 1, COPY: 1, OF: 1, SALINAN: 1, DARI: 1 };

  const isNoise = function(t) {
    const k = normalizeKey_(t);
    if (!k) return true;
    if (protectedTokens[k]) return false;
    if (/^20\d{2}$/.test(k) || monthTokens[k] || wrapperWords[k]) return true;
    const glued = k.match(/^([A-Z]+)(20\d{2})$/);
    return !!(glued && monthTokens[glued[1]]);
  };

  while (tokens.length && isNoise(tokens[0])) tokens.shift();
  while (tokens.length && isNoise(tokens[tokens.length - 1])) tokens.pop();
  const name = tokens.join(' ').trim();
  return name || null;
}

function compactKey_(name) {
  return normalizeKey_(name).replace(/ /g, '');
}

function storeMatchKey_(name) {
  return normalizeKey_(name).split(' ').filter(Boolean).sort().join(' ');
}

function buildStoreEntries_(monthFolders, regionMap) {
  regionMap = regionMap || {};
  const handleByCompact = {}, handleByTokens = {}, protectedTokens = {};
  Object.keys(regionMap).forEach(function(n) {
    const h = { name: n, region: regionMap[n] };
    handleByCompact[compactKey_(n)] = h;
    handleByTokens[storeMatchKey_(n)] = h;
    normalizeKey_(n).split(' ').forEach(function(t) { if (t) protectedTokens[t] = true; });
  });

  const byKey = {};
  readMonthFolders_(monthFolders).forEach(function(f) {
    const raw = extractStoreName_(f.name, protectedTokens);
    if (!raw) return;
    const compact = compactKey_(raw);
    if (!compact) return;
    const h = handleByCompact[compact] || handleByTokens[storeMatchKey_(raw)] || null;
    const key = h ? 'H:' + h.name : 'F:' + compact;
    const isGs = (f.mimeType === MimeType.GOOGLE_SHEETS);
    if (byKey[key] && (byKey[key].info.isGoogleSheet || !isGs)) return;
    byKey[key] = {
      h: h,
      label: raw.toUpperCase(),
      info: { id: f.id, name: f.name, mimeType: f.mimeType, isGoogleSheet: isGs }
    };
  });

  const entries = Object.keys(byKey).map(function(k) {
    const e = byKey[k];
    const h = e.h;
    return {
      name: h ? h.name : e.label,
      region: h ? h.region : '',
      fileName: e.info.name,
      info: e.info
    };
  }).sort(function(a, b) {
    return a.name < b.name ? -1 : (a.name > b.name ? 1 : 0);
  });

  return { entries: entries };
}

function findMonthlyFindingFile_(year, month) {
  const root = DriveApp.getFolderById(APP_CFG.FINDING_ROOT_ID);
  const yearFolder = findChildFolderByName_(root, year);
  if (!yearFolder) return null;

  let candidates = [];
  const fit = yearFolder.getFiles();
  while (fit.hasNext()) {
    const f = fit.next();
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS && monthTextMatches_(f.getName().replace(/\.xlsx?$/i, ''), month)) {
      candidates.push(f);
    }
  }
  const monthFolders = yearFolder.getFolders();
  while (monthFolders.hasNext()) {
    const mf = monthFolders.next();
    if (folderMatchesMonth_(mf.getName(), month)) {
      const mfit = mf.getFiles();
      while (mfit.hasNext()) {
        const f = mfit.next();
        if (f.getMimeType() === MimeType.GOOGLE_SHEETS) candidates.push(f);
      }
    }
  }
  if (!candidates.length) return null;
  if (candidates.length > 1) {
    const named = candidates.filter(function(f) { return normalizeKey_(f.getName()).indexOf('FINDING') > -1; });
    if (named.length) candidates = named;
  }
  return { id: candidates[0].getId(), name: candidates[0].getName() };
}

function buildStoreRegionMap_(masterSs) {
  const sheet = masterSs.getSheetByName('STORE HANDLE');
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues();
  let colR1 = 1, colR2 = 2;

  for (let c = 0; c < Math.min(3, data.length); c++) {
    for (let col = 0; col < data[c].length; col++) {
      const h = String(data[c][col] || '').trim().toUpperCase();
      if (h === 'REGION 1') colR1 = col;
      if (h === 'REGION 2') colR2 = col;
    }
  }

  const map = {};
  for (let r = 1; r < data.length; r++) {
    const reg1 = String(data[r][colR1] || '').trim().toUpperCase();
    const reg2 = String(data[r][colR2] || '').trim().toUpperCase();
    if (reg1 && reg1 !== 'REGION 1') map[reg1] = 'REGION 1';
    if (reg2 && reg2 !== 'REGION 2') map[reg2] = 'REGION 2';
  }
  return map;
}