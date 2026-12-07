/**
 * TCDD 2. Bölge Puantaj Defteri (4011) & Manevra / İş Treni Cetveli (M.2062 / M.5513)
 * İki sayfalı gerçek .xlsx üreticisi (ExcelJS)
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('./calculator.js'), require('exceljs'));
  } else {
    root.PuantajExcel = factory(root.PuantajCore, root.ExcelJS);
  }
})(typeof self !== 'undefined' ? self : this, function (Core, ExcelJS) {
  'use strict';

  const THIN_BORDER = {
    top: { style: 'thin', color: { argb: 'FF222222' } },
    left: { style: 'thin', color: { argb: 'FF222222' } },
    bottom: { style: 'thin', color: { argb: 'FF222222' } },
    right: { style: 'thin', color: { argb: 'FF222222' } }
  };

  const MED_BORDER = {
    top: { style: 'medium', color: { argb: 'FF111111' } },
    left: { style: 'medium', color: { argb: 'FF111111' } },
    bottom: { style: 'medium', color: { argb: 'FF111111' } },
    right: { style: 'medium', color: { argb: 'FF111111' } }
  };

  const FILL_HEADER = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDEDED' } };
  const FILL_WEEKEND = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9D9D9' } };
  const FILL_SUMMARY = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F7F7' } };

  const FONT_TITLE = { name: 'Calibri', size: 10, bold: true };
  const FONT_SUBTITLE = { name: 'Calibri', size: 9, bold: true };
  const FONT_HEADER = { name: 'Calibri', size: 7.5, bold: true };
  const FONT_LABEL = { name: 'Calibri', size: 8, bold: true };
  const FONT_DATA = { name: 'Calibri', size: 9, bold: false };
  const FONT_DATA_BOLD = { name: 'Calibri', size: 9, bold: true };
  const FONT_WEEKEND = { name: 'Calibri', size: 7.5, bold: true };

  function applyBoxBorder(ws, r1, c1, r2, c2, borderStyle) {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const cell = ws.getCell(r, c);
        const existing = cell.border ? { ...cell.border } : {};
        if (r === r1) existing.top = borderStyle.top;
        if (r === r2) existing.bottom = borderStyle.bottom;
        if (c === c1) existing.left = borderStyle.left;
        if (c === c2) existing.right = borderStyle.right;
        cell.border = existing;
      }
    }
  }

  function styleRange(ws, r1, c1, r2, c2, opts) {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const cell = ws.getCell(r, c);
        if (opts.font) cell.font = opts.font;
        if (opts.alignment) cell.alignment = opts.alignment;
        if (opts.fill) cell.fill = opts.fill;
        if (opts.border) cell.border = opts.border;
        if (opts.numFmt) cell.numFmt = opts.numFmt;
      }
    }
  }

  function setMergedCell(ws, r1, c1, r2, c2, value, opts = {}) {
    if (r1 !== r2 || c1 !== c2) {
      ws.mergeCells(r1, c1, r2, c2);
    }
    const cell = ws.getCell(r1, c1);
    if (value !== undefined) cell.value = value;
    styleRange(ws, r1, c1, r2, c2, {
      font: opts.font || FONT_DATA,
      alignment: opts.alignment || { horizontal: 'center', vertical: 'middle', wrapText: true },
      fill: opts.fill,
      border: opts.border || THIN_BORDER,
      numFmt: opts.numFmt
    });
    return cell;
  }

  function writeTimePair(ws, row, colHour, colMin, hhmm) {
    const mins = Core.parseTimeToMinutes(hhmm);
    if (mins === null) return;
    const h = Math.floor(mins / 60);
    const m = mins % 60;
    const cH = ws.getCell(row, colHour);
    const cM = ws.getCell(row, colMin);
    cH.value = h;
    cM.value = m;
    cH.numFmt = '00';
    cM.numFmt = '00';
    cH.alignment = { horizontal: 'center', vertical: 'middle' };
    cM.font = FONT_DATA;
    cM.border = THIN_BORDER;
    cM.alignment = { horizontal: 'center', vertical: 'middle' };
    cM.font = FONT_DATA;
    cM.border = THIN_BORDER;
  }

  function writeDurationPair(ws, row, colHour, colMin, totalMinutes) {
    const { saat, dakika } = Core.minutesToTimeParts(totalMinutes);
    const cH = ws.getCell(row, colHour);
    const cM = ws.getCell(row, colMin);
    cH.value = saat;
    cM.value = dakika;
    cH.numFmt = '00';
    cM.numFmt = '00';
    cH.alignment = { horizontal: 'center', vertical: 'middle' };
    cH.font = FONT_DATA;
    cH.border = THIN_BORDER;
    cM.alignment = { horizontal: 'center', vertical: 'middle' };
    cM.font = FONT_DATA;
    cM.border = THIN_BORDER;
  }

  async function buildWorkbook(state) {
    if (!ExcelJS) {
      throw new Error('ExcelJS kütüphanesi yüklenemedi.');
    }

    const wb = new ExcelJS.Workbook();
    wb.creator = 'TCDD Puantaj 4011 Web';
    wb.created = new Date();

    const year = Number(state.year);
    const monthIndex = Number(state.monthIndex);
    const monthName = Core.MONTH_NAMES_TR[monthIndex] || '';
    const daysCount = Core.getDaysInMonth(year, monthIndex);
    const profile = { ...Core.DEFAULT_PROFILE, ...(state.profile || {}) };
    const summary = Core.calculateSummary(state);

    // =========================================================================
    // SAYFA 1: PUANTAJ DEFTERİ (4011)
    // =========================================================================
    const ws1 = wb.addWorksheet('Puantaj (4011)', {
      pageSetup: {
        paperSize: 9, // A4
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1,
        margins: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25, header: 0.1, footer: 0.1 }
      }
    });

    // Sütun genişlikleri (1..15 Sol yarı, 16..30 Sağ yarı)
    const halfColWidths = [
      8.5, // TARİH
      13.0, // VERİLEN GÖREV
      7.5, // VEKALET İŞYERİ
      3.8, // BAŞ SAAT
      3.8, // BAŞ DK
      3.8, // BİT SAAT
      3.8, // BİT DK
      3.8, // FİİLİ SAAT
      3.8, // FİİLİ DK
      3.8, // GECE SAAT
      3.8, // GECE DK
      4.0, // HAFTA TATİLİ
      4.0, // VARDİYA DEĞİŞİMİ
      4.0, // ULUSAL BAYRAM
      6.5  // İŞYERİ AMİRİ
    ];
    for (let i = 0; i < 15; i++) {
      ws1.getColumn(i + 1).width = halfColWidths[i];
      ws1.getColumn(i + 16).width = halfColWidths[i];
    }

    // Üst başlık satırları (1..5)
    ws1.getRow(1).height = 20;
    ws1.getRow(2).height = 17;
    ws1.getRow(3).height = 17;
    ws1.getRow(4).height = 17;
    ws1.getRow(5).height = 17;

    setMergedCell(ws1, 1, 1, 1, 7, profile.bolge, { font: FONT_TITLE, fill: FILL_HEADER });
    setMergedCell(ws1, 1, 8, 1, 21, profile.servis, { font: FONT_TITLE, fill: FILL_HEADER });
    setMergedCell(ws1, 1, 22, 1, 30, profile.mudurluk, { font: FONT_TITLE, fill: FILL_HEADER });

    setMergedCell(ws1, 2, 1, 2, 15, 'FAAL PERSONELİN AYLIK ÇALIŞMA SAATLERİNE AİT PUANTAJ DEFTERİ (4011)', {
      font: FONT_SUBTITLE,
      fill: FILL_SUMMARY
    });

    // Sol personel bilgi kutusu (Satır 3..5)
    setMergedCell(ws1, 3, 1, 3, 2, 'ADI SOYADI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 3, 3, 3, 7, profile.adSoyad, { font: FONT_DATA_BOLD });
    setMergedCell(ws1, 3, 8, 3, 11, 'PERSONEL NO', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 3, 12, 3, 15, profile.personelNo, { font: FONT_DATA_BOLD });

    setMergedCell(ws1, 4, 1, 4, 2, 'UNVANI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 4, 3, 4, 7, profile.unvan, { font: FONT_DATA_BOLD });
    setMergedCell(ws1, 4, 8, 4, 11, 'SİCİL NO', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 4, 12, 4, 15, profile.sicilNo, { font: FONT_DATA_BOLD });

    setMergedCell(ws1, 5, 1, 5, 2, 'AYI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 5, 3, 5, 7, `${monthName} ${year}`, { font: FONT_DATA_BOLD });
    setMergedCell(ws1, 5, 8, 5, 11, 'PERSONEL İMZASI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 5, 12, 5, 15, '', { font: FONT_DATA });

    const FONT_LABEL_SM = { name: 'Calibri', size: 7, bold: true };

    // Sağ üst özet kutusu (Satır 2..5) -> alt toplam hücrelerine formülle bağlı
    setMergedCell(ws1, 2, 16, 2, 19, 'FAZLA MESAİ SAATİ', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 2, 20, 2, 21, { formula: 'T44', result: summary.overtimeHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 2, 22, 2, 26, 'VARDİYALI ÇALIŞMA SAATİ', { font: FONT_LABEL_SM, alignment: { horizontal: 'left', vertical: 'middle', wrapText: true } });
    setMergedCell(ws1, 2, 27, 2, 30, { formula: 'Z42', result: summary.totalFiiliHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });

    setMergedCell(ws1, 3, 16, 3, 19, 'GECE ÇALIŞMA GÜNÜ / SAATİ', { font: FONT_LABEL_SM, alignment: { horizontal: 'left', vertical: 'middle', wrapText: true } });
    setMergedCell(ws1, 3, 20, 3, 21, { formula: 'Z45', result: summary.totalGeceHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 3, 22, 3, 26, 'HAFTA TATİLİ ÇALIŞMA SAATİ', { font: FONT_LABEL_SM, alignment: { horizontal: 'left', vertical: 'middle', wrapText: true } });
    setMergedCell(ws1, 3, 27, 3, 30, { formula: 'Z46', result: summary.haftaTatiliHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });

    setMergedCell(ws1, 4, 16, 4, 19, 'MANEVRA TAZ. SAATİ', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 4, 20, 4, 21, {
      formula: "'Manevra & İş Treni'!G40+'Manevra & İş Treni'!I41",
      result: summary.manevraTotalHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 4, 22, 4, 26, 'VARDİYA DEĞİŞİMİ ÇAL.SAATİ', { font: FONT_LABEL_SM, alignment: { horizontal: 'left', vertical: 'middle', wrapText: true } });
    setMergedCell(ws1, 4, 27, 4, 30, { formula: 'Z47', result: summary.vardiyaDegisimiHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });

    setMergedCell(ws1, 5, 16, 5, 19, 'İŞ TRENİ SAYISI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 5, 20, 5, 21, {
      formula: "'Manevra & İş Treni'!N40",
      result: summary.isTreniCount
    }, { font: FONT_DATA_BOLD, numFmt: '0' });
    setMergedCell(ws1, 5, 22, 5, 26, 'ULUSAL BAYRAM GENEL TATİL ÇAL. SAATİ', { font: FONT_LABEL_SM, alignment: { horizontal: 'left', vertical: 'middle', wrapText: true } });
    setMergedCell(ws1, 5, 27, 5, 30, {
      formula: 'SUM(N9:N40)+SUM(AC9:AC40)',
      result: summary.ulusalBayramHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General' });

    // Tablo başlıkları (Satır 6..8) - Sol (offset 0) ve Sağ (offset 15)
    ws1.getRow(6).height = 14;
    ws1.getRow(7).height = 16;
    ws1.getRow(8).height = 14;

    for (const offset of [0, 15]) {
      setMergedCell(ws1, 6, 1 + offset, 8, 1 + offset, 'TARİH', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 6, 2 + offset, 8, 2 + offset, 'VERİLEN\nGÖREV', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 6, 3 + offset, 8, 3 + offset, 'VEKALET İŞYERİ', { font: FONT_HEADER, fill: FILL_HEADER });

      setMergedCell(ws1, 6, 4 + offset, 6, 7 + offset, 'GÖREVİN', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 7, 4 + offset, 7, 5 + offset, 'BAŞLADIĞI', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 4 + offset, 8, 4 + offset, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 5 + offset, 8, 5 + offset, 'DK', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 7, 6 + offset, 7, 7 + offset, 'BİTTİĞİ', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 6 + offset, 8, 6 + offset, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 7 + offset, 8, 7 + offset, 'DK', { font: FONT_HEADER, fill: FILL_HEADER });

      setMergedCell(ws1, 6, 8 + offset, 7, 9 + offset, 'FİİLİ ÇAL.', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 8 + offset, 8, 8 + offset, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 9 + offset, 8, 9 + offset, 'DK', { font: FONT_HEADER, fill: FILL_HEADER });

      setMergedCell(ws1, 6, 10 + offset, 6, 11 + offset, 'GECE ÇAL.', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 7, 10 + offset, 7, 11 + offset, 'EK-1/GÜN', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 10 + offset, 8, 10 + offset, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
      setMergedCell(ws1, 8, 11 + offset, 8, 11 + offset, 'DK', { font: FONT_HEADER, fill: FILL_HEADER });

      setMergedCell(ws1, 6, 12 + offset, 8, 12 + offset, 'HAFTA TATİLİ', {
        font: FONT_HEADER,
        fill: FILL_HEADER,
        alignment: { horizontal: 'center', vertical: 'middle', textRotation: 90, wrapText: true }
      });
      setMergedCell(ws1, 6, 13 + offset, 8, 13 + offset, 'VARDİYA DEĞİŞİMİ', {
        font: FONT_HEADER,
        fill: FILL_HEADER,
        alignment: { horizontal: 'center', vertical: 'middle', textRotation: 90, wrapText: true }
      });
      setMergedCell(ws1, 6, 14 + offset, 8, 14 + offset, 'ULUSAL BAYRAM', {
        font: FONT_HEADER,
        fill: FILL_HEADER,
        alignment: { horizontal: 'center', vertical: 'middle', textRotation: 90, wrapText: true }
      });
      setMergedCell(ws1, 6, 15 + offset, 8, 15 + offset, 'İŞYERİ\nAMİRİ', { font: FONT_HEADER, fill: FILL_HEADER });
    }

    // Gün satırları (Her gün 2 satır: 9..40)
    for (let r = 9; r <= 40; r++) {
      ws1.getRow(r).height = 14.5;
    }

    function renderDayBlock(day, startRow, offset) {
      const mDay = (state.modelDays && state.modelDays[day]) || Core.createEmptyModelDay(day);
      const r1 = startRow;
      const r2 = startRow + 1;
      const weekendLabel = Core.getWeekendLabel(year, monthIndex, day);

      // Tarih
      setMergedCell(ws1, r1, 1 + offset, r2, 1 + offset, Core.formatDateTR(year, monthIndex, day, false), {
        font: { name: 'Calibri', size: 8, bold: Boolean(weekendLabel) },
        fill: weekendLabel ? FILL_WEEKEND : undefined
      });

      // Verilen Görev (Hafta sonu ise üst satır CUMARTESİ/PAZAR gri, alt satır görev)
      if (weekendLabel) {
        setMergedCell(ws1, r1, 2 + offset, r1, 2 + offset, weekendLabel, {
          font: FONT_WEEKEND,
          fill: FILL_WEEKEND
        });
        setMergedCell(ws1, r2, 2 + offset, r2, 2 + offset, mDay.verilenGorev || '', {
          font: FONT_DATA
        });
      } else {
        setMergedCell(ws1, r1, 2 + offset, r2, 2 + offset, mDay.verilenGorev || '', {
          font: FONT_DATA
        });
      }

      // Vekalet işyeri
      setMergedCell(ws1, r1, 3 + offset, r2, 3 + offset, mDay.vekaletIsyeri || '', { font: FONT_DATA });

      // Vardiya alanı (4..11)
      if (mDay.isDinlenme) {
        setMergedCell(ws1, r1, 4 + offset, r2, 11 + offset, 'Dinlenme', {
          font: { name: 'Calibri', size: 9, bold: true, italic: true }
        });
      } else {
        const segs = Array.isArray(mDay.segments) ? mDay.segments : [];
        for (let idx = 0; idx < 2; idx++) {
          const row = idx === 0 ? r1 : r2;
          const seg = segs[idx];
          for (let c = 4 + offset; c <= 11 + offset; c++) {
            ws1.getCell(row, c).border = THIN_BORDER;
          }
          if (seg) {
            writeTimePair(ws1, row, 4 + offset, 5 + offset, seg.start);
            writeTimePair(ws1, row, 6 + offset, 7 + offset, seg.end);
            const metrics = Core.computeSegmentMetrics(seg);
            writeDurationPair(ws1, row, 8 + offset, 9 + offset, metrics.fiiliMin);
            if (metrics.geceMin > 0) {
              writeDurationPair(ws1, row, 10 + offset, 11 + offset, metrics.geceMin);
            }
          }
        }
      }

      // Hafta tatili / Vardiya değişimi / Ulusal bayram / İşyeri amiri
      setMergedCell(ws1, r1, 12 + offset, r2, 12 + offset, mDay.haftaTatili ? Number(mDay.haftaTatili) : '', { font: FONT_DATA });
      setMergedCell(ws1, r1, 13 + offset, r2, 13 + offset, mDay.vardiyaDegisimi ? Number(mDay.vardiyaDegisimi) : '', { font: FONT_DATA });
      setMergedCell(ws1, r1, 14 + offset, r2, 14 + offset, mDay.ulusalBayram ? Number(mDay.ulusalBayram) : '', { font: FONT_DATA });
      setMergedCell(ws1, r1, 15 + offset, r2, 15 + offset, '', { font: FONT_DATA });
    }

    // Sol yarı: 1..16
    for (let d = 1; d <= 16; d++) {
      renderDayBlock(d, 9 + (d - 1) * 2, 0);
    }

    // Sağ yarı: 17..daysCount (kalan slotlar boş çizili)
    for (let idx = 0; idx < 16; idx++) {
      const d = 17 + idx;
      const startRow = 9 + idx * 2;
      if (d <= daysCount) {
        renderDayBlock(d, startRow, 15);
      } else {
        for (let r = startRow; r <= startRow + 1; r++) {
          for (let c = 16; c <= 30; c++) {
            ws1.getCell(r, c).border = THIN_BORDER;
          }
        }
      }
    }

    // Alt özet satırları (Satır 41..47)
    for (let r = 41; r <= 47; r++) {
      ws1.getRow(r).height = 15.5;
    }

    // Sol alt özet
    setMergedCell(ws1, 41, 1, 41, 2, 'İŞYERİ AMİRİ', { font: FONT_LABEL, fill: FILL_HEADER });
    setMergedCell(ws1, 41, 3, 41, 7, 'MINTIKA GAR MÜDÜRÜ', { font: FONT_LABEL, fill: FILL_HEADER });
    setMergedCell(ws1, 41, 8, 42, 9, {
      formula: 'SUM(H9:H40)+SUM(I9:I40)/60',
      result: summary.leftFiiliHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });
    setMergedCell(ws1, 41, 10, 42, 11, {
      formula: 'SUM(J9:J40)+SUM(K9:K40)/60',
      result: summary.leftGeceHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });
    setMergedCell(ws1, 41, 12, 42, 13, '', {});
    setMergedCell(ws1, 41, 14, 42, 15, '', {});
    setMergedCell(ws1, 42, 1, 47, 2, '', {});
    setMergedCell(ws1, 42, 3, 47, 7, '', {});
    setMergedCell(ws1, 43, 8, 47, 15, 'ÇALIŞMA SAATLERİ TOPLAMI', { font: FONT_SUBTITLE });

    // Sağ alt özet
    setMergedCell(ws1, 41, 16, 41, 18, 'ULUSAL BAY. GEN. TATİL', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws1, 41, 19, 41, 19, { formula: 'SUM(N9:N40)', result: 0 }, { font: FONT_DATA, numFmt: 'General' });
    setMergedCell(ws1, 41, 20, 41, 20, '+', { font: FONT_LABEL });
    setMergedCell(ws1, 41, 21, 41, 21, { formula: 'SUM(AC9:AC40)', result: 0 }, { font: FONT_DATA, numFmt: 'General' });
    setMergedCell(ws1, 41, 22, 41, 22, 'ÇAL. SAATİ TOP.', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws1, 41, 23, 41, 24, {
      formula: 'SUM(W9:W40)+SUM(X9:X40)/60',
      result: summary.rightFiiliHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });
    setMergedCell(ws1, 41, 25, 41, 26, {
      formula: 'SUM(Y9:Y40)+SUM(Z9:Z40)/60',
      result: summary.rightGeceHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });
    setMergedCell(ws1, 41, 27, 41, 30, '', {});

    // Satır 42: FİİLİ ÇALIŞMA SAATİ
    setMergedCell(ws1, 42, 16, 42, 19, 'FİİLİ ÇALIŞMA SAATİ', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 42, 20, 42, 21, { formula: 'H41', result: summary.leftFiiliHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 42, 22, 42, 22, '+', { font: FONT_LABEL });
    setMergedCell(ws1, 42, 23, 42, 24, { formula: 'W41', result: summary.rightFiiliHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 42, 25, 42, 25, '=', { font: FONT_LABEL });
    setMergedCell(ws1, 42, 26, 42, 27, { formula: 'T42+W42', result: summary.totalFiiliHours }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });
    setMergedCell(ws1, 42, 28, 42, 29, 'HAFTA TATİLİ GÜNÜ', { font: FONT_HEADER });
    setMergedCell(ws1, 42, 30, 42, 30, '', {});

    // Satır 43: AYLIK ÇALIŞMA SAATİ
    setMergedCell(ws1, 43, 16, 43, 19, 'AYLIK ÇALIŞMA SAATİ', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 43, 20, 43, 21, 7.5, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 43, 22, 43, 22, 'X', { font: FONT_LABEL });
    setMergedCell(ws1, 43, 23, 43, 24, summary.monthlyWorkingDays, { font: FONT_DATA_BOLD, numFmt: '0' });
    setMergedCell(ws1, 43, 25, 43, 25, '=', { font: FONT_LABEL });
    setMergedCell(ws1, 43, 26, 43, 27, { formula: 'T43*W43', result: summary.monthlyTargetHours }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });
    setMergedCell(ws1, 43, 28, 43, 30, 'SERVİS MÜDÜRÜ', { font: FONT_LABEL, fill: FILL_HEADER });

    // Satır 44: FAZLA MESAİ SAATİ
    setMergedCell(ws1, 44, 16, 44, 19, 'FAZLA MESAİ SAATİ', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 44, 20, 44, 27, { formula: 'MAX(0,Z42-Z43)', result: summary.overtimeHours }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });

    // Satır 45: GECE ÇALIŞMASI
    setMergedCell(ws1, 45, 16, 45, 19, 'GECE ÇALIŞMASI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 45, 20, 45, 21, { formula: 'J41', result: summary.leftGeceHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 45, 22, 45, 22, '+', { font: FONT_LABEL });
    setMergedCell(ws1, 45, 23, 45, 24, { formula: 'Y41', result: summary.rightGeceHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });
    setMergedCell(ws1, 45, 25, 45, 25, '=', { font: FONT_LABEL });
    setMergedCell(ws1, 45, 26, 45, 27, { formula: 'T45+W45', result: summary.totalGeceHours }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });

    // Satır 46: HAFTA TATİLİ ÇALIŞMA SAATİ
    setMergedCell(ws1, 46, 16, 46, 19, 'HAFTA TATİLİ ÇALIŞMA SAATİ', { font: FONT_HEADER, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 46, 20, 46, 21, { formula: 'SUM(L9:L40)', result: 0 }, { font: FONT_DATA, numFmt: 'General' });
    setMergedCell(ws1, 46, 22, 46, 22, '+', { font: FONT_LABEL });
    setMergedCell(ws1, 46, 23, 46, 24, { formula: 'SUM(AA9:AA40)', result: 0 }, { font: FONT_DATA, numFmt: 'General' });
    setMergedCell(ws1, 46, 25, 46, 25, '=', { font: FONT_LABEL });
    setMergedCell(ws1, 46, 26, 46, 27, { formula: 'T46+W46', result: summary.haftaTatiliHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });

    // Satır 47: VARDİYA DEĞİŞİMİ ÇAL. SAATİ
    setMergedCell(ws1, 47, 16, 47, 19, 'VARDİYA DEĞİŞİMİ ÇAL. SAATİ', { font: FONT_HEADER, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws1, 47, 20, 47, 21, { formula: 'SUM(M9:M40)', result: 0 }, { font: FONT_DATA, numFmt: 'General' });
    setMergedCell(ws1, 47, 22, 47, 22, '+', { font: FONT_LABEL });
    setMergedCell(ws1, 47, 23, 47, 24, { formula: 'SUM(AB9:AB40)', result: 0 }, { font: FONT_DATA, numFmt: 'General' });
    setMergedCell(ws1, 47, 25, 47, 25, '=', { font: FONT_LABEL });
    setMergedCell(ws1, 47, 26, 47, 27, { formula: 'T47+W47', result: summary.vardiyaDegisimiHours }, { font: FONT_DATA_BOLD, numFmt: 'General' });

    // Servis müdürü imza alanı (AB44:AD47)
    setMergedCell(ws1, 44, 28, 47, 30, '', {});

    // Orta ayırıcı ve dış çerçeve kalın çizgileri
    applyBoxBorder(ws1, 1, 1, 47, 15, MED_BORDER);
    applyBoxBorder(ws1, 1, 16, 47, 30, MED_BORDER);

    // =========================================================================
    // SAYFA 2: MANEVRA TAZMİNAT CETVELİ (M.2062) & İŞ TRENİ ÖDENEĞİ (M.5513)
    // =========================================================================
    const ws2 = wb.addWorksheet('Manevra & İş Treni', {
      pageSetup: {
        paperSize: 9, // A4
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1,
        margins: { left: 0.25, right: 0.25, top: 0.25, bottom: 0.25, header: 0.1, footer: 0.1 }
      }
    });

    const sheet2Widths = [
      9.0,  // A: TARİH
      13.5, // B: İSTASYON
      5.0,  // C: BAŞ SAAT
      5.0,  // D: BAŞ DAK
      5.0,  // E: BİT SAAT
      5.0,  // F: BİT DAK
      5.5,  // G: KENDİ SAAT
      5.5,  // H: KENDİ DAK
      5.5,  // I: BAŞKA SAAT
      5.5,  // J: BAŞKA DAK
      12.5, // K: İŞYERİ AMİRİ İMZASI
      11.0, // L: TREN TARİHİ
      9.5,  // M: TREN NO
      22.0, // N: ÇALIŞTIĞI GÜZERGAH
      10.5, // O: İŞYERİ KAŞESİ
      8.0,  // P: SİCİL
      9.5   // Q: İMZA
    ];
    for (let i = 0; i < sheet2Widths.length; i++) {
      ws2.getColumn(i + 1).width = sheet2Widths[i];
    }

    ws2.getRow(1).height = 20;
    ws2.getRow(2).height = 17;
    ws2.getRow(3).height = 17;
    ws2.getRow(4).height = 17;
    ws2.getRow(5).height = 18;
    ws2.getRow(6).height = 15;
    ws2.getRow(7).height = 16;
    ws2.getRow(8).height = 14;

    setMergedCell(ws2, 1, 1, 1, 4, profile.bolge, { font: FONT_TITLE, fill: FILL_HEADER });
    setMergedCell(ws2, 1, 5, 1, 12, profile.servis, { font: FONT_TITLE, fill: FILL_HEADER });
    setMergedCell(ws2, 1, 13, 1, 17, profile.mudurluk, { font: FONT_TITLE, fill: FILL_HEADER });

    setMergedCell(ws2, 2, 1, 2, 1, 'ADI SOYADI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws2, 2, 2, 2, 4, profile.adSoyad, { font: FONT_DATA_BOLD });
    setMergedCell(ws2, 2, 5, 2, 6, 'PERSONEL NO', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws2, 2, 7, 2, 9, profile.personelNo, { font: FONT_DATA_BOLD });
    setMergedCell(ws2, 2, 10, 2, 13, 'İŞYERİ AMİRİ İMZASI', { font: FONT_LABEL, fill: FILL_HEADER });
    setMergedCell(ws2, 2, 14, 2, 17, 'MINTIKA GAR MÜDÜRÜ', { font: FONT_LABEL, fill: FILL_HEADER });

    setMergedCell(ws2, 3, 1, 3, 1, 'UNVANI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws2, 3, 2, 3, 4, profile.unvan, { font: FONT_DATA_BOLD });
    setMergedCell(ws2, 3, 5, 3, 6, 'SİCİL NO', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws2, 3, 7, 3, 9, profile.sicilNo, { font: FONT_DATA_BOLD });
    setMergedCell(ws2, 3, 10, 4, 13, '', {});
    setMergedCell(ws2, 3, 14, 4, 17, '', {});

    setMergedCell(ws2, 4, 1, 4, 1, 'AYI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws2, 4, 2, 4, 4, `${monthName} ${year}`, { font: FONT_DATA_BOLD });
    setMergedCell(ws2, 4, 5, 4, 6, 'PERSONEL İMZASI', { font: FONT_LABEL, alignment: { horizontal: 'left', vertical: 'middle' } });
    setMergedCell(ws2, 4, 7, 4, 9, '', {});

    // Form başlıkları (Satır 5)
    setMergedCell(ws2, 5, 1, 5, 10, 'MANEVRA TAZMİNAT CETVELİ', { font: FONT_SUBTITLE, fill: FILL_SUMMARY });
    setMergedCell(ws2, 5, 11, 5, 11, '(M.2062)', { font: FONT_SUBTITLE, fill: FILL_SUMMARY });
    setMergedCell(ws2, 5, 12, 5, 16, 'FAAL PERSONEL İÇİN ÖDENEK TANZİM BONOSU', { font: FONT_SUBTITLE, fill: FILL_SUMMARY });
    setMergedCell(ws2, 5, 17, 5, 17, '(M.5513)', { font: FONT_SUBTITLE, fill: FILL_SUMMARY });

    // Sütun başlıkları (Satır 6..8)
    setMergedCell(ws2, 6, 1, 8, 1, 'TARİH', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 6, 2, 8, 2, 'İSTASYON', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 6, 3, 6, 6, 'MANEVRANIN', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 3, 7, 4, 'BAŞLADIĞI', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 3, 8, 3, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 4, 8, 4, 'DAK.', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 5, 7, 6, 'BİTTİĞİ', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 5, 8, 5, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 6, 8, 6, 'DAK.', { font: FONT_HEADER, fill: FILL_HEADER });

    setMergedCell(ws2, 6, 7, 6, 10, 'MANEVRA MÜDDETİ', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 7, 7, 8, 'KENDİ MERKEZİNDE', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 7, 8, 7, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 8, 8, 8, 'DAK.', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 9, 7, 10, 'BAŞKA MERKEZDE', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 9, 8, 9, 'SAAT', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 10, 8, 10, 'DAK.', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 6, 11, 8, 11, 'İŞYERİ\nAMİRİ\nİMZASI', { font: FONT_HEADER, fill: FILL_HEADER });

    // Sağ tablo başlıkları (M.5513)
    setMergedCell(ws2, 6, 12, 6, 17, 'İŞ TRENİ ÖDENEĞİ', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 12, 8, 12, 'TREN\nTARİHİ', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 13, 8, 13, 'TREN\nNO', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 14, 8, 14, 'ÇALIŞTIĞI GÜZERGAH', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 7, 15, 7, 17, 'ONAYLAYAN', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 15, 8, 15, 'İŞYERİ KAŞESİ', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 16, 8, 16, 'SİCİL', { font: FONT_HEADER, fill: FILL_HEADER });
    setMergedCell(ws2, 8, 17, 8, 17, 'İMZA', { font: FONT_HEADER, fill: FILL_HEADER });

    // Manevra satırları (Satır 9..39)
    const manevraByDay = {};
    for (const row of state.manevraRows || []) {
      if (!manevraByDay[row.day]) manevraByDay[row.day] = row;
    }

    const validTrains = (state.isTreniRows || [])
      .filter(r => r && r.day)
      .slice()
      .sort((a, b) => a.day - b.day);

    for (let idx = 0; idx < 31; idx++) {
      const r = 9 + idx;
      const d = idx + 1;
      ws2.getRow(r).height = 15;

      for (let c = 1; c <= 17; c++) {
        ws2.getCell(r, c).border = THIN_BORDER;
        ws2.getCell(r, c).font = FONT_DATA;
        ws2.getCell(r, c).alignment = { horizontal: 'center', vertical: 'middle' };
      }

      if (d <= daysCount) {
        const isWknd = Boolean(Core.getWeekendLabel(year, monthIndex, d));
        const dateCell = ws2.getCell(r, 1);
        dateCell.value = Core.formatDateTR(year, monthIndex, d, true);
        if (isWknd) {
          dateCell.fill = FILL_WEEKEND;
          dateCell.font = { name: 'Calibri', size: 8.5, bold: true };
        }

        const mRow = manevraByDay[d];
        if (mRow) {
          ws2.getCell(r, 2).value = mRow.istasyon || '';
          writeTimePair(ws2, r, 3, 4, mRow.start);
          writeTimePair(ws2, r, 5, 6, mRow.end);
          const sMin = Core.parseTimeToMinutes(mRow.start);
          const eMin = Core.parseTimeToMinutes(mRow.end);
          if (sMin !== null && eMin !== null && eMin > sMin) {
            const durMin = eMin - sMin;
            if (mRow.scope === 'baska') {
              writeDurationPair(ws2, r, 9, 10, durMin);
            } else {
              writeDurationPair(ws2, r, 7, 8, durMin);
            }
          }
        }
      }

      // Sağ taraf İş Treni kaydı
      const tr = validTrains[idx];
      if (tr) {
        ws2.getCell(r, 12).value = Core.formatDateTR(year, monthIndex, Number(tr.day), false);
        ws2.getCell(r, 13).value = tr.trenNo || '';
        ws2.getCell(r, 14).value = tr.guzergah || '';
        ws2.getCell(r, 14).alignment = { horizontal: 'left', vertical: 'middle' };
      }
    }

    // Alt toplam satırları (Satır 40..41)
    ws2.getRow(40).height = 17;
    ws2.getRow(41).height = 17;

    setMergedCell(ws2, 40, 1, 40, 6, 'TOPLAM MANEVRA SAATİ (KENDİ MERKEZİNDE)', {
      font: FONT_LABEL,
      fill: FILL_HEADER,
      alignment: { horizontal: 'left', vertical: 'middle' }
    });
    setMergedCell(ws2, 40, 7, 40, 8, {
      formula: 'SUM(G9:G39)+SUM(H9:H39)/60',
      result: summary.manevraKendiHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });
    setMergedCell(ws2, 40, 9, 40, 10, '', {});
    setMergedCell(ws2, 40, 11, 41, 11, '', {});

    setMergedCell(ws2, 41, 1, 41, 6, 'TOPLAM MANEVRA SAATİ (BAŞKA MERKEZDE)', {
      font: FONT_LABEL,
      fill: FILL_HEADER,
      alignment: { horizontal: 'left', vertical: 'middle' }
    });
    setMergedCell(ws2, 41, 7, 41, 8, '', {});
    setMergedCell(ws2, 41, 9, 41, 10, {
      formula: 'SUM(I9:I39)+SUM(J9:J39)/60',
      result: summary.manevraBaskaHours
    }, { font: FONT_DATA_BOLD, numFmt: 'General', fill: FILL_SUMMARY });

    setMergedCell(ws2, 40, 12, 41, 13, 'TOPLAM İŞTRENİ SAYISI', { font: FONT_LABEL, fill: FILL_HEADER });
    setMergedCell(ws2, 40, 14, 41, 17, {
      formula: 'COUNTA(L9:L39)',
      result: summary.isTreniCount
    }, { font: FONT_DATA_BOLD, numFmt: '0', fill: FILL_SUMMARY });

    applyBoxBorder(ws2, 1, 1, 41, 11, MED_BORDER);
    applyBoxBorder(ws2, 1, 12, 41, 17, MED_BORDER);

    return wb;
  }

  async function downloadExcel(state) {
    const wb = await buildWorkbook(state);
    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const monthName = Core.MONTH_NAMES_TR[Number(state.monthIndex)] || 'Ay';
    const rawName = (state.profile && state.profile.adSoyad) ? state.profile.adSoyad.trim() : 'Puantaj';
    const safeName = rawName.replace(/[\\/:*?"<>|]+/g, '_').replace(/\s+/g, '_');
    const fileName = `TCDD_4011_${safeName}_${monthName}_${state.year}.xlsx`;

    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    return fileName;
  }

  return {
    buildWorkbook,
    downloadExcel
  };
});
