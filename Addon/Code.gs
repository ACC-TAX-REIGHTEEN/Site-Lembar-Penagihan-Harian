function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Pembuat Tagihan LHT - PTM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function cleanText(val) {
  if (val === undefined || val === null) return '';
  return String(val).trim();
}

function getServerSortableDateNum(tglStr) {
  var clean = cleanText(tglStr);
  if (!clean) return 99999999;
  var parts = clean.split('/');
  if (parts.length === 3) {
    var dd = parseInt(parts[0], 10);
    var mm = parseInt(parts[1], 10);
    var yyyy = parseInt(parts[2], 10);
    if (!isNaN(dd) && !isNaN(mm) && !isNaN(yyyy)) {
      return (yyyy * 10000) + (mm * 100) + dd;
    }
  }
  return 99999999;
}

function sortServerItemsByMode(itemsArray, sortMode) {
  if (!Array.isArray(itemsArray)) return [];
  var mode = cleanText(sortMode) || 'nama_az';

  return itemsArray.slice().sort(function(a, b) {
    if (a.isRowEmpty && !b.isRowEmpty) return 1;
    if (!a.isRowEmpty && b.isRowEmpty) return -1;
    if (a.isRowEmpty && b.isRowEmpty) return 0;

    var nameA = cleanText(a.namaPelanggan).toLowerCase();
    var nameB = cleanText(b.namaPelanggan).toLowerCase();

    var fakA = cleanText(a.noFaktur).toLowerCase();
    var fakB = cleanText(b.noFaktur).toLowerCase();

    var dateNumA = getServerSortableDateNum(a.tglFaktur);
    var dateNumB = getServerSortableDateNum(b.tglFaktur);

    var umurA = !isNaN(Number(a.umurHariNum)) ? Number(a.umurHariNum) : (!isNaN(Number(a.umur)) ? Number(a.umur) : 0);
    var umurB = !isNaN(Number(b.umurHariNum)) ? Number(b.umurHariNum) : (!isNaN(Number(b.umur)) ? Number(b.umur) : 0);

    function compareDateOldestFirst() {
      if (dateNumA !== dateNumB) return dateNumA - dateNumB;
      if (umurA !== umurB) return umurB - umurA;
      return 0;
    }

    function compareCustomerAZ() {
      if (nameA < nameB) return -1;
      if (nameA > nameB) return 1;
      return 0;
    }

    function compareFakturAZ() {
      return fakA.localeCompare(fakB, undefined, { numeric: true, sensitivity: 'base' });
    }

    if (mode === 'no_faktur') {
      var resFak = compareFakturAZ();
      if (resFak !== 0) return resFak;
      var resCust = compareCustomerAZ();
      if (resCust !== 0) return resCust;
      return compareDateOldestFirst();
    } else if (mode === 'tgl_faktur') {
      var resDate = compareDateOldestFirst();
      if (resDate !== 0) return resDate;
      var resCust2 = compareCustomerAZ();
      if (resCust2 !== 0) return resCust2;
      return compareFakturAZ();
    } else {
      var resCust3 = compareCustomerAZ();
      if (resCust3 !== 0) return resCust3;
      var resDate2 = compareDateOldestFirst();
      if (resDate2 !== 0) return resDate2;
      return compareFakturAZ();
    }
  });
}

function sortServerItemsByCustomerAZ(itemsArray) {
  return sortServerItemsByMode(itemsArray, 'nama_az');
}

function getConfData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var confSheet = ss.getSheetByName('conf');
    if (!confSheet) return { success: false, message: 'Sheet conf tidak ditemukan!' };

    var values = confSheet.getDataRange().getValues();
    if (values.length <= 1) return { success: false, message: 'Data konfigurasi pada sheet conf masih kosong!' };

    var admins = [], penagihs = [], depos = [], perusahaans = [], divisis = [];
    var saveTargets = [];
    var tautanLHT = '';
    var lhtSheet = '';

    var headers = values[0];
    var colPerusahaanIdx = 3;
    var colNamaSimpanIdx = 8;
    var colTautanIdx = 9;
    var colSheetIdx = 10;

    for (var h = 0; h < headers.length; h++) {
      var headerText = cleanText(headers[h]).toLowerCase();
      if (headerText === 'perusahaan') {
        colPerusahaanIdx = h;
      }
      if (headerText === 'nama simpan data') {
        colNamaSimpanIdx = h;
      }
      if (headerText === 'tautan lht') {
        colTautanIdx = h;
      }
      if (headerText === 'lht sheet') {
        colSheetIdx = h;
      }
    }

    for (var i = 1; i < values.length; i++) {
      if (values[i][0]) admins.push(cleanText(values[i][0]));
      if (values[i][1]) penagihs.push(cleanText(values[i][1]));
      if (values[i][2]) depos.push(cleanText(values[i][2]));
      if (colPerusahaanIdx < values[i].length && values[i][colPerusahaanIdx]) {
        perusahaans.push(cleanText(values[i][colPerusahaanIdx]));
      }
      if (values[i][4]) divisis.push(cleanText(values[i][4]));

      var namaTargetRow = colNamaSimpanIdx < values[i].length ? cleanText(values[i][colNamaSimpanIdx]) : '';
      var tautanRow = colTautanIdx < values[i].length ? cleanText(values[i][colTautanIdx]) : '';
      var sheetRow = colSheetIdx < values[i].length ? cleanText(values[i][colSheetIdx]) : '';

      if (namaTargetRow && tautanRow && sheetRow) {
        saveTargets.push({
          id: 'target_' + i,
          nama: namaTargetRow,
          url: tautanRow,
          sheet: sheetRow
        });
      }

      if (!tautanLHT && tautanRow) {
        tautanLHT = tautanRow;
      }

      if (!lhtSheet && sheetRow) {
        lhtSheet = sheetRow;
      }
    }

    function unique(arr) { return Array.from(new Set(arr)).filter(Boolean); }

    var uniquePerusahaans = unique(perusahaans);
    var headerPerusahaan = uniquePerusahaans.length > 0 ? uniquePerusahaans[0] : '';

    var smartFillRules = [];
    if (typeof parseSmartFillFromConfValues === 'function') {
      smartFillRules = parseSmartFillFromConfValues(values);
    }

    return {
      success: true,
      admins: unique(admins),
      penagihs: unique(penagihs),
      depos: unique(depos),
      perusahaans: uniquePerusahaans,
      divisis: unique(divisis),
      headerPerusahaan: headerPerusahaan,
      saveTargets: saveTargets,
      tautanLHT: tautanLHT,
      lhtSheet: lhtSheet,
      smartFillRules: smartFillRules
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat konfigurasi: ' + err.message };
  }
}

function getPiutangData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Piutang');
    if (!sheet) return { success: false, message: 'Sheet Piutang tidak ditemukan!' };

    var values = sheet.getDataRange().getValues();
    if (values.length <= 1) return { success: true, items: [], waktuPembaruan: '-' };

    var waktuPembaruan = '-';
    var headers = values[0];
    var colWaktuIdx = -1;
    for (var h = 0; h < headers.length; h++) {
      if (cleanText(headers[h]).toLowerCase() === 'waktu pembaruan') {
        colWaktuIdx = h;
        break;
      }
    }

    if (colWaktuIdx !== -1 && values.length > 1) {
      var dispWaktu = sheet.getRange(2, colWaktuIdx + 1).getDisplayValue();
      waktuPembaruan = dispWaktu ? dispWaktu : '-';
    } else {
      var dispL2 = sheet.getRange('L2').getDisplayValue();
      waktuPembaruan = dispL2 ? dispL2 : '-';
    }

    var today = new Date();
    today.setHours(0, 0, 0, 0);

    var items = [];
    var rawRows = values.slice(1);

    rawRows.forEach(function(row) {
      var noPelanggan = cleanText(row[0]);
      var noFaktur = cleanText(row[1]);
      if (!noPelanggan && !noFaktur) return;

      var tglFakturRaw = row[2];
      var tglFakturDate = parseIndoDate(tglFakturRaw);

      var umurHari = 0;
      var formattedTglFaktur = '';
      if (tglFakturDate && !isNaN(tglFakturDate.getTime())) {
        tglFakturDate.setHours(0, 0, 0, 0);
        var diffTime = today.getTime() - tglFakturDate.getTime();
        umurHari = Math.floor(diffTime / (1000 * 60 * 60 * 24));

        var dd = ('0' + tglFakturDate.getDate()).slice(-2);
        var mm = ('0' + (tglFakturDate.getMonth() + 1)).slice(-2);
        var yyyy = tglFakturDate.getFullYear();
        formattedTglFaktur = dd + '/' + mm + '/' + yyyy;
      } else {
        formattedTglFaktur = formatDateDMY(tglFakturRaw);
      }

      var nilaiFaktur = Number(row[4]) ? Number(row[4]) : 0;
      var sisaPiutang = Number(row[5]) ? Number(row[5]) : 0;
      var terbayar = nilaiFaktur - sisaPiutang;

      items.push({
        noPelanggan: noPelanggan,
        noFaktur: noFaktur,
        tglFaktur: formattedTglFaktur,
        jatuhTempo: formatDateDMY(row[3]),
        nilaiFaktur: nilaiFaktur,
        sisaPiutang: sisaPiutang,
        terbayar: terbayar > 0 ? terbayar : 0,
        umur: umurHari,
        umurHariNum: umurHari,
        namaPelanggan: cleanText(row[7]),
        namaPenjual: cleanText(row[8]),
        namaKontak: cleanText(row[9])
      });
    });

    var sortedItems = sortServerItemsByMode(items, 'nama_az');

    return {
      success: true,
      items: sortedItems,
      waktuPembaruan: waktuPembaruan
    };
  } catch (err) {
    return { success: false, message: 'Gagal memuat data piutang: ' + err.message };
  }
}

function parseServerManualValue(val) {
  var str = cleanText(val);
  if (!str) return '';
  var cleaned = str.replace(/^rp\s*/i, '').replace(/\s+/g, '');
  if (!cleaned) return '';
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(cleaned)) {
    var n1 = Number(cleaned.replace(/\./g, '').replace(',', '.'));
    if (!isNaN(n1)) return n1;
  }
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(cleaned)) {
    var n2 = Number(cleaned.replace(/,/g, ''));
    if (!isNaN(n2)) return n2;
  }
  if (/^-?\d+(,\d+)?$/.test(cleaned)) {
    var n3 = Number(cleaned.replace(',', '.'));
    if (!isNaN(n3)) return n3;
  }
  if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
    var n4 = Number(cleaned);
    if (!isNaN(n4)) return n4;
  }
  return str;
}

function simpanKeSpreadsheetTarget(headerConfig, itemsData) {
  try {
    var confRes = getConfData();
    if (!confRes || !confRes.success) {
      return { success: false, message: confRes ? confRes.message : 'Gagal memuat konfigurasi!' };
    }

    var targetUrl = confRes.tautanLHT;
    var targetSheetName = confRes.lhtSheet;
    var targetLabel = '';

    var saveTargets = Array.isArray(confRes.saveTargets) ? confRes.saveTargets : [];
    if (saveTargets.length > 0) {
      var selectedTargetId = (headerConfig && headerConfig.saveTargetId) ? cleanText(headerConfig.saveTargetId) : '';
      var matchedTarget = null;
      for (var t = 0; t < saveTargets.length; t++) {
        if (saveTargets[t].id === selectedTargetId) {
          matchedTarget = saveTargets[t];
          break;
        }
      }
      if (!matchedTarget) {
        matchedTarget = saveTargets[0];
      }
      targetUrl = matchedTarget.url;
      targetSheetName = matchedTarget.sheet;
      targetLabel = matchedTarget.nama;
    }

    if (!targetUrl) return { success: false, message: 'Tautan LHT pada sheet conf belum diisi!' };

    if (!itemsData || !Array.isArray(itemsData) || itemsData.length === 0) {
      return { success: false, message: 'Tidak ada data atau baris yang dipilih!' };
    }

    var validItems = itemsData.filter(function(item) {
      if (!item) return false;
      if (item.isRowEmpty) return true;
      var hasFaktur = Boolean(item.noFaktur);
      var hasNo = Boolean(item.noPelanggan);
      var hasNama = Boolean(item.namaPelanggan);
      return hasFaktur || hasNo || hasNama;
    });

    if (validItems.length === 0) {
      return { success: false, message: 'Tidak ada baris yang valid untuk disimpan!' };
    }

    var preserveOrder = Boolean(headerConfig && headerConfig.preserveRowOrder);
    if (!preserveOrder) {
      var activeSortMode = (headerConfig && headerConfig.sortMode) ? headerConfig.sortMode : 'nama_az';
      validItems = sortServerItemsByMode(validItems, activeSortMode);
    }

    var targetSS = SpreadsheetApp.openByUrl(targetUrl);
    var targetSheet = null;

    if (targetSheetName) {
      targetSheet = targetSS.getSheetByName(targetSheetName);
      if (!targetSheet) {
        return {
          success: false,
          message: 'Sheet dengan nama "' + targetSheetName + '" tidak ditemukan pada Spreadsheet tujuan! Pastikan nama sheet di kolom "LHT Sheet" sudah sesuai.'
        };
      }
    } else {
      targetSheet = targetSS.getSheets()[0];
    }

    var lastRow = targetSheet.getLastRow();

    var insertRowIndex = lastRow;
    var finder = targetSheet.createTextFinder('TOTAL')
      .matchCase(false)
      .useRegularExpression(false);
    var allMatches = finder.findAll();
    if (allMatches && allMatches.length > 0) {
      var lastTotalCell = allMatches[allMatches.length - 1];
      insertRowIndex = lastTotalCell.getRow() - 1;
      if (insertRowIndex < 3) insertRowIndex = lastRow;
    }

    var GUNAKAN_NOMOR_KANVAS = true;
    var ISI_IDENTITAS_PADA_BARIS_KOSONG = true;

    var startNo = 1;
    if (!GUNAKAN_NOMOR_KANVAS && insertRowIndex >= 4) {
      var prevNoVal = targetSheet.getRange(insertRowIndex, 6).getValue();
      if (!isNaN(prevNoVal) && prevNoVal > 0) {
        startNo = parseInt(prevNoVal, 10) + 1;
      }
    }

    var formattedTanggal = formatDateDMY(headerConfig.tanggal);

    var rowsToInsert = [];
    var mergedRowOffsets = [];
    validItems.forEach(function(item, index) {
      var nomorBaris = GUNAKAN_NOMOR_KANVAS
        ? (index + 1)
        : (startNo + index);

      if (item.isRowEmpty) {
        var isMerged = Boolean(item.isMergedNilai);
        if (isMerged) {
          mergedRowOffsets.push(index);
        }
        var umurRaw = cleanText(item.umur);
        var umurCell = umurRaw === '' ? '' : (/^-?\d+$/.test(umurRaw) ? Number(umurRaw) : umurRaw);
        var colNilai = isMerged ? '' : parseServerManualValue(item.nilaiFaktur);
        var colTerbayar = isMerged ? '' : parseServerManualValue(item.terbayar);
        var colTerhutang = isMerged ? '' : parseServerManualValue(item.sisaPiutang);

        rowsToInsert.push([
          ISI_IDENTITAS_PADA_BARIS_KOSONG ? cleanText(headerConfig.perusahaan) : '',
          ISI_IDENTITAS_PADA_BARIS_KOSONG ? cleanText(headerConfig.penagih) : '',
          ISI_IDENTITAS_PADA_BARIS_KOSONG ? cleanText(headerConfig.divisi) : '',
          ISI_IDENTITAS_PADA_BARIS_KOSONG ? formattedTanggal : '',
          ISI_IDENTITAS_PADA_BARIS_KOSONG ? cleanText(headerConfig.admin) : '',
          nomorBaris,
          cleanText(item.noPelanggan),
          cleanText(item.namaPelanggan),
          umurCell,
          cleanText(item.noFaktur),
          cleanText(item.tglFaktur),
          colNilai,
          colTerbayar,
          colTerhutang,
          cleanText(item.bgBank),
          cleanText(item.noBgRek),
          cleanText(item.tglBayar),
          parseServerManualValue(item.nilaiTfBg),
          parseServerManualValue(item.nilaiTunai),
          cleanText(item.ket)
        ]);
      } else {
        rowsToInsert.push([
          cleanText(headerConfig.perusahaan),
          cleanText(headerConfig.penagih),
          cleanText(headerConfig.divisi),
          formattedTanggal,
          cleanText(headerConfig.admin),
          nomorBaris,
          cleanText(item.noPelanggan),
          cleanText(item.namaPelanggan),
          item.umurHariNum ? item.umurHariNum : 0,
          cleanText(item.noFaktur),
          cleanText(item.tglFaktur),
          item.nilaiFaktur ? item.nilaiFaktur : 0,
          item.terbayar ? item.terbayar : 0,
          item.sisaPiutang ? item.sisaPiutang : 0,
          '', '', '', '', '', ''
        ]);
      }
    });

    targetSheet.insertRowsAfter(insertRowIndex, rowsToInsert.length);
    var destRange = targetSheet.getRange(insertRowIndex + 1, 1, rowsToInsert.length, rowsToInsert[0].length);
    var sourceIsMergedLN = false;

    if (insertRowIndex >= 3) {
      var sourceRange = targetSheet.getRange(insertRowIndex, 1, 1, rowsToInsert[0].length);
      sourceRange.copyTo(destRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sourceIsMergedLN = targetSheet.getRange(insertRowIndex, 12, 1, 3).isPartOfMerge();
    }

    var nilaiColsRange = targetSheet.getRange(insertRowIndex + 1, 12, rowsToInsert.length, 3);
    nilaiColsRange.breakApart();

    if (sourceIsMergedLN) {
      var formatDonorRow = -1;
      var scanStart = insertRowIndex - 1;
      var scanEnd = Math.max(4, insertRowIndex - 15);
      for (var sr = scanStart; sr >= scanEnd; sr--) {
        if (!targetSheet.getRange(sr, 12, 1, 3).isPartOfMerge()) {
          formatDonorRow = sr;
          break;
        }
      }
      if (formatDonorRow !== -1) {
        var donorRange = targetSheet.getRange(formatDonorRow, 12, 1, 3);
        donorRange.copyTo(nilaiColsRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      } else {
        nilaiColsRange.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
        nilaiColsRange.setHorizontalAlignment('right');
      }
    }

    var HAPUS_VALIDASI_BARIS_BARU = true;
    if (HAPUS_VALIDASI_BARIS_BARU) {
      destRange.clearDataValidations();
    } else {
      var rules = destRange.getDataValidations();
      for (var r = 0; r < rules.length; r++) {
        for (var c = 0; c < rules[r].length; c++) {
          if (rules[r][c] != null) {
            rules[r][c] = rules[r][c].copy().setAllowInvalid(true).build();
          }
        }
      }
      destRange.setDataValidations(rules);
    }

    destRange.setValues(rowsToInsert);

    for (var m = 0; m < mergedRowOffsets.length; m++) {
      var offsetIdx = mergedRowOffsets[m];
      var mergeTargetRow = insertRowIndex + 1 + offsetIdx;
      var mergeText = cleanText(validItems[offsetIdx].mergedNilaiText);
      var mergeRange = targetSheet.getRange(mergeTargetRow, 12, 1, 3);
      mergeRange.merge();
      mergeRange.setNumberFormat('@');
      targetSheet.getRange(mergeTargetRow, 12).setValue(mergeText);
      mergeRange.setHorizontalAlignment('center');
      mergeRange.setVerticalAlignment('middle');
      mergeRange.setWrap(true);
    }

    SpreadsheetApp.flush();

    var destinationInfo = targetLabel
      ? targetLabel + ' - ' + targetSheet.getName()
      : targetSheet.getName();

    return {
      success: true,
      message: 'Berhasil menyimpan ' + validItems.length + ' baris ke sheet [' + destinationInfo + ']!'
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan ke Spreadsheet: ' + err.message };
  }
}

function parseIndoDate(val) {
  if (!val) return null;
  if (val instanceof Date) {
    return new Date(val.getTime());
  }
  var str = cleanText(val);
  if (!str) return null;

  var indoMonths = {
    'jan': 'Jan', 'feb': 'Feb', 'mar': 'Mar', 'apr': 'Apr',
    'mei': 'May', 'jun': 'Jun', 'jul': 'Jul', 'agu': 'Aug', 'agt': 'Aug',
    'sep': 'Sep', 'okt': 'Oct', 'nov': 'Nov', 'des': 'Dec'
  };

  var normalized = str.replace(/\b([a-zA-Z]{3})\b/g, function(match) {
    var lower = match.toLowerCase();
    return indoMonths[lower] ? indoMonths[lower] : match;
  });

  var parsed = new Date(normalized);
  if (!isNaN(parsed.getTime())) return parsed;

  var slashParts = str.split('/');
  if (slashParts.length === 3) {
    return new Date(Number(slashParts[2]), Number(slashParts[1]) - 1, Number(slashParts[0]));
  }
  return null;
}

function formatDateDMY(val) {
  if (!val) return '';
  var parsed = parseIndoDate(val);
  if (parsed && !isNaN(parsed.getTime())) {
    var dd = ('0' + parsed.getDate()).slice(-2);
    var mm = ('0' + (parsed.getMonth() + 1)).slice(-2);
    var yyyy = parsed.getFullYear();
    return dd + '/' + mm + '/' + yyyy;
  }
  var str = cleanText(val);
  if (str.indexOf('-') !== -1) {
    var parts = str.split('T')[0].split('-');
    if (parts.length === 3) return parts[2] + '/' + parts[1] + '/' + parts[0];
  }
  return str;
}