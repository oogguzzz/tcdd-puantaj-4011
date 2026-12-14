/**
 * TCDD 2. Bölge - Faal Personel Aylık Puantaj Defteri (4011),
 * Manevra Tazminat Cetveli (M.2062) ve İş Treni Ödeneği (M.5513)
 * Hesaplama, Dönüştürme ve Doğrulama Motoru
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.PuantajCore = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const MONTH_NAMES_TR = [
    'Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran',
    'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'
  ];

  const DAY_NAMES_UPPER_TR = [
    'PAZAR', 'PAZARTESİ', 'SALI', 'ÇARŞAMBA', 'PERŞEMBE', 'CUMA', 'CUMARTESİ'
  ];

  const DEFAULT_PROFILE = {
    bolge: 'TCDD 2. BÖLGE',
    servis: 'TRAFİK ve İSTASYON SERVİS MÜDÜRLÜĞÜ',
    mudurluk: 'MARŞANDİZ GAR MÜDÜRLÜĞÜ ( 2580 )',
    unvan: 'TREN TEŞKİL İŞÇİSİ',
    adSoyad: '',
    personelNo: '',
    sicilNo: ''
  };

  const DEFAULT_MANEVRA_STATIONS = ['ADF', 'Anaikmal', 'Raykaynak'];

  function pad2(n) {
    return String(Math.trunc(Number(n) || 0)).padStart(2, '0');
  }

  function getDaysInMonth(year, monthIndex) {
    return new Date(year, monthIndex + 1, 0).getDate();
  }

  function getDayOfWeek(year, monthIndex, day) {
    return new Date(year, monthIndex, day).getDay(); // 0 = Pazar, 6 = Cumartesi
  }

  function getWeekendLabel(year, monthIndex, day) {
    const dow = getDayOfWeek(year, monthIndex, day);
    if (dow === 6) return 'CUMARTESİ';
    if (dow === 0) return 'PAZAR';
    return '';
  }

  function countSundays(year, monthIndex) {
    const days = getDaysInMonth(year, monthIndex);
    let count = 0;
    for (let d = 1; d <= days; d++) {
      if (getDayOfWeek(year, monthIndex, d) === 0) count++;
    }
    return count;
  }

  function formatDateTR(year, monthIndex, day, shortYear) {
    const y = shortYear ? String(year).slice(-2) : String(year);
    return `${day}.${monthIndex + 1}.${y}`;
  }

  function parseTimeToMinutes(hhmm) {
    if (!hhmm || typeof hhmm !== 'string') return null;
    const m = hhmm.trim().match(/^(\d{1,2}):(\d{2})$/);
    if (!m) return null;
    const h = Number(m[1]);
    const min = Number(m[2]);
    if (h < 0 || h > 24 || min < 0 || min > 59) return null;
    if (h === 24 && min > 0) return null;
    return h * 60 + min;
  }

  function minutesToTimeParts(totalMinutes) {
    const safe = Math.max(0, Math.round(totalMinutes));
    return {
      saat: Math.floor(safe / 60),
      dakika: safe % 60
    };
  }

  function minutesToHHMM(totalMinutes) {
    const { saat, dakika } = minutesToTimeParts(totalMinutes);
    return `${pad2(saat)}:${pad2(dakika)}`;
  }

  function minutesToDecimalHours(totalMinutes) {
    return Math.round((totalMinutes / 60) * 100) / 100;
  }

  function formatDecimalHoursTR(hours) {
    if (hours === null || hours === undefined || isNaN(hours)) return '0';
    const rounded = Math.round(hours * 100) / 100;
    if (Number.isInteger(rounded)) return String(rounded);
    return String(rounded);
  }

  /**
   * 20:00 - 06:00 arası gece çalışması dakikasını hesaplar (mola hariç ham kesişim).
   * Not: 4011 standart gece kalıbında 23:00-00:00 -> 60 dk, 00:00-07:00 -> 360 dk kesişimden 30 dk mola düşülerek 330 dk (05:30) yazılır.
   */
  function computeSegmentMetrics(seg) {
    if (!seg) return { fiiliMin: 0, geceMin: 0, grossMin: 0 };
    const startMin = parseTimeToMinutes(seg.start);
    let endMin = parseTimeToMinutes(seg.end);
    if (startMin === null || endMin === null) {
      return { fiiliMin: 0, geceMin: 0, grossMin: 0 };
    }
    if (endMin <= startMin && seg.end === '00:00') {
      endMin = 24 * 60;
    }
    if (endMin <= startMin) {
      return { fiiliMin: 0, geceMin: 0, grossMin: 0 };
    }

    const grossMin = endMin - startMin;
    const breakMin = Math.max(0, Number(seg.breakMin) || 0);
    const fiiliMin = Math.max(0, grossMin - breakMin);

    let geceMin = 0;
    if (seg.nightMinOverride !== undefined && seg.nightMinOverride !== null && seg.nightMinOverride !== '') {
      geceMin = Math.max(0, Number(seg.nightMinOverride) || 0);
    } else if (seg.isNight) {
      // Gece penceresi: 00:00-06:00 (0..360) ve 20:00-24:00 (1200..1440)
      const overlapMorning = Math.max(0, Math.min(endMin, 360) - Math.max(startMin, 0));
      const overlapEvening = Math.max(0, Math.min(endMin, 1440) - Math.max(startMin, 1200));
      const rawNight = overlapMorning + overlapEvening;
      geceMin = Math.max(0, Math.min(fiiliMin, rawNight - breakMin));
    }

    return { fiiliMin, geceMin, grossMin };
  }

  function createShiftSegment(preset, custom) {
    switch (preset) {
      case 'gunduz':
        return { start: '08:00', end: '19:00', breakMin: 60, isNight: false };
      case 'gunduz_9':
        return { start: '08:00', end: '18:00', breakMin: 60, isNight: false };
      case 'gunduz_8':
        return { start: '08:00', end: '17:00', breakMin: 60, isNight: false };
      case 'ambar':
        return { start: '08:00', end: '18:00', breakMin: 60, isNight: false };
      case 'sincan':
        return { start: '08:00', end: '18:00', breakMin: 0, isNight: false };
      case 'gece_bas':
        return { start: '23:00', end: '00:00', breakMin: 0, isNight: true };
      case 'gece_bit':
        return { start: '00:00', end: '07:00', breakMin: 30, isNight: true };
      case 'istreni': {
        const start = (custom && custom.start) || '08:00';
        const end = (custom && custom.end) || '18:30';
        return { start, end, breakMin: 0, isNight: false };
      }
      default:
        return {
          start: (custom && custom.start) || '08:00',
          end: (custom && custom.end) || '19:00',
          breakMin: custom && custom.breakMin !== undefined ? Number(custom.breakMin) : 60,
          isNight: Boolean(custom && custom.isNight)
        };
    }
  }

  function createEmptyRealDay(day) {
    return {
      day,
      type: 'empty', // 'empty' | 'gunduz' | 'ambar' | 'gece' | 'istreni' | 'dinlenme'
      vekaletIsyeri: '',
      manevra: {
        enabled: false,
        istasyon: 'ADF',
        start: '10:00',
        end: '12:00',
        scope: 'kendi' // 'kendi' | 'baska'
      },
      isTreni: {
        start: '08:00',
        garDonus: '18:00',
        addHalfHour: true,
        trenNo: '',
        guzergah: 'Marşandiz-Esenkent'
      }
    };
  }

  function createEmptyModelDay(day) {
    return {
      day,
      verilenGorev: '',
      vekaletIsyeri: '',
      isDinlenme: false,
      segments: [],
      haftaTatili: '',
      vardiyaDegisimi: '',
      ulusalBayram: ''
    };
  }

  function createInitialState(year, monthIndex) {
    const now = new Date();
    const y = year !== undefined ? year : now.getFullYear();
    const m = monthIndex !== undefined ? monthIndex : now.getMonth();
    const daysCount = getDaysInMonth(y, m);
    const realDays = {};
    const modelDays = {};
    for (let d = 1; d <= daysCount; d++) {
      realDays[d] = createEmptyRealDay(d);
      modelDays[d] = createEmptyModelDay(d);
    }
    return {
      version: 2,
      profile: { ...DEFAULT_PROFILE },
      year: y,
      monthIndex: m,
      resmiTatilGun: 0,
      overflowMode: 'auto',
      autoSummary: {
        totalHours: 196.5,
        nightCount: 4,
        ambarCount: 3,
        sincanCount: 0,
        adfHours: 4,
        anaikmalHours: 2,
        raykaynakHours: 0,
        isTreniItems: []
      },
      realDays,
      modelDays,
      manevraRows: [], // { id, day, istasyon, start, end, scope }
      isTreniRows: []  // { id, day, trenNo, guzergah }
    };
  }

  function hasWorkOnModelDay(mDay) {
    return Boolean(mDay && !mDay.isDinlenme && Array.isArray(mDay.segments) && mDay.segments.length > 0);
  }

  /**
   * 6 günde 1 Dinlenme kuralı kontrolü: Ardışık çalışma gün sayısı 6'yı geçemez.
   */
  function getMaxConsecutiveWorkStreak(workBoolArray) {
    let maxStreak = 0;
    let cur = 0;
    const violations = [];
    for (let i = 1; i < workBoolArray.length; i++) {
      if (workBoolArray[i]) {
        cur++;
        if (cur > maxStreak) maxStreak = cur;
        if (cur > 6) violations.push(i);
      } else {
        cur = 0;
      }
    }
    return { maxStreak, violations };
  }

  /**
   * Artan fazla dakikaları (4.5s * gece) uygun günlere böler.
   */
  function decomposeOverflowMinutes(totalMinutes, mode, realNightCount) {
    const blocks = [];
    let rem = Math.round(totalMinutes);
    if (rem <= 0) return blocks;

    const useNights =
      mode === 'night' ||
      (mode === 'auto' && rem % 450 === 0 && realNightCount % 2 === 1);

    if (useNights) {
      while (rem >= 450) {
        blocks.push({ kind: 'night', fiiliMin: 450 });
        rem -= 450;
      }
    }

    if (rem <= 0) return blocks;

    // Gündüz bloklarına böl (tercihen 8-10 saatlik standart kalıplar: 10s, 9s, 8s)
    if (rem % 540 === 0) {
      while (rem >= 540) {
        blocks.push({ kind: 'day', fiiliMin: 540 }); // 08:00 - 18:00 (9s)
        rem -= 540;
      }
      return blocks;
    }

    while (rem > 0) {
      if (rem >= 1080) { // >= 18 saat ise 10 saat al, kalan 8+ kalır
        blocks.push({ kind: 'day', fiiliMin: 600 });
        rem -= 600;
      } else if (rem > 600) {
        // örn: 13.5 saat (810 dk) -> 9s (540) + 4.5s (270) veya 7.5s gece + 6s
        if (rem >= 960) { // 16s..17.5s -> 10s + kalan
          blocks.push({ kind: 'day', fiiliMin: 600 });
          rem -= 600;
        } else {
          const first = Math.min(540, rem - 240);
          const safeFirst = first >= 480 ? first : Math.floor(rem / 2 / 30) * 30;
          blocks.push({ kind: 'day', fiiliMin: safeFirst });
          rem -= safeFirst;
        }
      } else {
        blocks.push({ kind: 'day', fiiliMin: rem });
        rem = 0;
      }
    }

    return blocks;
  }

  function makeDayShiftFromFiili(fiiliMin) {
    // 8 saat ve üzeri ise 1 saat mola ekle (örn: 10s -> 08:00-19:00, 9s -> 08:00-18:00, 8s -> 08:00-17:00)
    // 5..7.5 saat arası ise 30 dk mola ekle, <5 saat ise molasız yaz
    let breakMin = 0;
    if (fiiliMin >= 480) breakMin = 60;
    else if (fiiliMin >= 300) breakMin = 30;

    const startMin = 8 * 60;
    const endMin = startMin + fiiliMin + breakMin;
    return {
      start: minutesToHHMM(startMin),
      end: minutesToHHMM(endMin),
      breakMin,
      isNight: false
    };
  }

  function computeIsTreniEndTime(isTreniCfg) {
    const donusMin = parseTimeToMinutes((isTreniCfg && isTreniCfg.garDonus) || '18:00');
    if (donusMin === null) return '18:30';
    const extra = isTreniCfg && isTreniCfg.addHalfHour !== false ? 30 : 0;
    return minutesToHHMM(Math.min(24 * 60, donusMin + extra));
  }

  /**
   * Gerçek çalışma planından (realDays) resmi 4011 tablosunu ve arka sayfa cetvellerini üretir.
   */
  function generateModelFromRealPlan(state) {
    const year = Number(state.year);
    const monthIndex = Number(state.monthIndex);
    const daysCount = getDaysInMonth(year, monthIndex);
    const realDays = state.realDays || {};
    const overflowMode = state.overflowMode || 'auto';

    const modelDays = {};
    const lockedRest = {};
    for (let d = 1; d <= daysCount; d++) {
      modelDays[d] = createEmptyModelDay(d);
      const r = realDays[d];
      if (r && r.vekaletIsyeri) {
        modelDays[d].vekaletIsyeri = r.vekaletIsyeri;
      }
      if (r && r.type === 'dinlenme') {
        lockedRest[d] = true;
      }
    }

    const manevraRows = [];
    const isTreniRows = [];
    let realNightCount = 0;

    for (let d = 1; d <= daysCount; d++) {
      const r = realDays[d] || createEmptyRealDay(d);
      if (r.type === 'gunduz') {
        modelDays[d].verilenGorev = 'Gar Manevra';
        modelDays[d].segments.push(createShiftSegment('gunduz'));
        if (r.manevra && r.manevra.enabled && r.manevra.istasyon) {
          manevraRows.push({
            id: `m-${d}`,
            day: d,
            istasyon: r.manevra.istasyon,
            start: r.manevra.start || '10:00',
            end: r.manevra.end || '12:00',
            scope: r.manevra.scope || 'kendi'
          });
        }
      } else if (r.type === 'ambar') {
        modelDays[d].verilenGorev = 'Ambar Manevra';
        modelDays[d].segments.push(createShiftSegment('ambar'));
        manevraRows.push({
          id: `m-${d}`,
          day: d,
          istasyon: 'Akımtek',
          start: (r.manevra && r.manevra.start) || '10:00',
          end: (r.manevra && r.manevra.end) || '12:00',
          scope: 'kendi'
        });
      } else if (r.type === 'sincan') {
        modelDays[d].verilenGorev = 'Sincan Kursu';
        modelDays[d].segments.push(createShiftSegment('sincan'));
        manevraRows.push({
          id: `m-${d}`,
          day: d,
          istasyon: 'Sincan Kursu',
          start: (r.manevra && r.manevra.start) || '10:00',
          end: (r.manevra && r.manevra.end) || '15:00',
          scope: 'kendi'
        });
      } else if (r.type === 'istreni') {
        const start = (r.isTreni && r.isTreni.start) || '08:00';
        const end = computeIsTreniEndTime(r.isTreni);
        modelDays[d].verilenGorev = 'İş treni';
        modelDays[d].segments.push(createShiftSegment('istreni', { start, end }));
        isTreniRows.push({
          id: `it-${d}`,
          day: d,
          trenNo: (r.isTreni && r.isTreni.trenNo) || '',
          guzergah: (r.isTreni && r.isTreni.guzergah) || ''
        });
      } else if (r.type === 'gece') {
        realNightCount++;
        modelDays[d].segments.push(createShiftSegment('gece_bas'));
        if (d + 1 <= daysCount) {
          // Ertesi günün üst satırına 00:00 - 07:00 yerleşir
          modelDays[d + 1].segments.unshift(createShiftSegment('gece_bit'));
        }
      }
    }

    // Artan 4.5 saatlik gece sürelerini yerleştir
    const overflowMinutes = realNightCount * 270;
    const blocks = decomposeOverflowMinutes(overflowMinutes, overflowMode, realNightCount);
    const unplacedBlocks = [];

    const workArr = new Array(daysCount + 1).fill(false);
    for (let d = 1; d <= daysCount; d++) {
      workArr[d] = hasWorkOnModelDay(modelDays[d]);
    }

    function canPlaceWork(daysToActivate) {
      const copy = workArr.slice();
      for (const dayIdx of daysToActivate) {
        if (dayIdx < 1 || dayIdx > daysCount) return false;
        copy[dayIdx] = true;
      }
      return getMaxConsecutiveWorkStreak(copy).violations.length === 0;
    }

    for (const blk of blocks) {
      let placed = false;
      if (blk.kind === 'day') {
        // Önce boş ve dinlenme olarak kilitlenmemiş günlere yerleştir
        for (const allowLockedRest of [false, true]) {
          if (placed) break;
          for (let d = daysCount; d >= 1; d--) {
            if (workArr[d]) continue;
            if (!allowLockedRest && lockedRest[d]) continue;
            if (canPlaceWork([d])) {
              modelDays[d].isDinlenme = false;
              modelDays[d].verilenGorev = 'Gar Manevra';
              modelDays[d].segments.push(makeDayShiftFromFiili(blk.fiiliMin));
              workArr[d] = true;
              placed = true;
              break;
            }
          }
        }
      } else if (blk.kind === 'night') {
        for (const allowLockedRest of [false, true]) {
          if (placed) break;
          for (let d = daysCount - 1; d >= 1; d--) {
            if (!allowLockedRest && (lockedRest[d] || lockedRest[d + 1])) continue;
            const hasStart = modelDays[d].segments.some(s => s.start === '23:00');
            const hasEnd = modelDays[d + 1].segments.some(s => s.start === '00:00');
            // Çakışmayı önle: aynı gün içinde gündüz çalışması olmayan günleri tercih et
            if (workArr[d] || workArr[d + 1] || hasStart || hasEnd) continue;
            if (canPlaceWork([d, d + 1])) {
              modelDays[d].isDinlenme = false;
              modelDays[d + 1].isDinlenme = false;
              modelDays[d].segments.push(createShiftSegment('gece_bas'));
              modelDays[d + 1].segments.unshift(createShiftSegment('gece_bit'));
              workArr[d] = true;
              workArr[d + 1] = true;
              placed = true;
              break;
            }
          }
        }
      }
      if (!placed) {
        unplacedBlocks.push(blk);
      }
    }

    // Boş kalan çalışma olmayan günleri Dinlenme olarak işaretle
    for (let d = 1; d <= daysCount; d++) {
      if (!hasWorkOnModelDay(modelDays[d])) {
        modelDays[d].isDinlenme = true;
      }
    }

    manevraRows.sort((a, b) => a.day - b.day);
    isTreniRows.sort((a, b) => a.day - b.day);

    return {
      modelDays,
      manevraRows,
      isTreniRows,
      meta: {
        realNightCount,
        overflowMinutes,
        unplacedMinutes: unplacedBlocks.reduce((acc, b) => acc + b.fiiliMin, 0)
      }
    };
  }

  /**
   * Mevcut modelDays, manevraRows ve isTreniRows üzerinden tüm özet metrikleri hesaplar.
   */
  function calculateSummary(state) {
    const year = Number(state.year);
    const monthIndex = Number(state.monthIndex);
    const daysCount = getDaysInMonth(year, monthIndex);
    const sundayCount = countSundays(year, monthIndex);
    const resmiTatilGun = Math.max(0, Number(state.resmiTatilGun) || 0);
    const monthlyWorkingDays = Math.max(0, daysCount - sundayCount - resmiTatilGun);
    const monthlyTargetHours = monthlyWorkingDays * 7.5;

    let leftFiiliMin = 0;
    let leftGeceMin = 0;
    let rightFiiliMin = 0;
    let rightGeceMin = 0;
    let haftaTatiliMin = 0;
    let vardiyaDegisimiMin = 0;
    let ulusalBayramMin = 0;

    const modelDays = state.modelDays || {};
    for (let d = 1; d <= daysCount; d++) {
      const mDay = modelDays[d];
      if (!mDay || mDay.isDinlenme) continue;

      for (const seg of mDay.segments || []) {
        const { fiiliMin, geceMin } = computeSegmentMetrics(seg);
        if (d <= 16) {
          leftFiiliMin += fiiliMin;
          leftGeceMin += geceMin;
        } else {
          rightFiiliMin += fiiliMin;
          rightGeceMin += geceMin;
        }
      }

      haftaTatiliMin += (Number(mDay.haftaTatili) || 0) * 60;
      vardiyaDegisimiMin += (Number(mDay.vardiyaDegisimi) || 0) * 60;
      ulusalBayramMin += (Number(mDay.ulusalBayram) || 0) * 60;
    }

    const totalFiiliMin = leftFiiliMin + rightFiiliMin;
    const totalGeceMin = leftGeceMin + rightGeceMin;
    const leftFiiliHours = minutesToDecimalHours(leftFiiliMin);
    const rightFiiliHours = minutesToDecimalHours(rightFiiliMin);
    const totalFiiliHours = minutesToDecimalHours(totalFiiliMin);
    const leftGeceHours = minutesToDecimalHours(leftGeceMin);
    const rightGeceHours = minutesToDecimalHours(rightGeceMin);
    const totalGeceHours = minutesToDecimalHours(totalGeceMin);
    const overtimeHours = Math.max(0, Math.round((totalFiiliHours - monthlyTargetHours) * 100) / 100);

    // Manevra toplamları
    let manevraKendiMin = 0;
    let manevraBaskaMin = 0;
    for (const row of state.manevraRows || []) {
      const s = parseTimeToMinutes(row.start);
      const e = parseTimeToMinutes(row.end);
      if (s !== null && e !== null && e > s) {
        const dur = e - s;
        if (row.scope === 'baska') manevraBaskaMin += dur;
        else manevraKendiMin += dur;
      }
    }

    const manevraKendiHours = minutesToDecimalHours(manevraKendiMin);
    const manevraBaskaHours = minutesToDecimalHours(manevraBaskaMin);
    const manevraTotalHours = Math.round((manevraKendiHours + manevraBaskaHours) * 100) / 100;
    const isTreniCount = (state.isTreniRows || []).filter(r => r.day).length;

    return {
      daysCount,
      sundayCount,
      resmiTatilGun,
      monthlyWorkingDays,
      monthlyTargetHours,
      leftFiiliMin,
      rightFiiliMin,
      totalFiiliMin,
      leftFiiliHours,
      rightFiiliHours,
      totalFiiliHours,
      leftGeceMin,
      rightGeceMin,
      totalGeceMin,
      leftGeceHours,
      rightGeceHours,
      totalGeceHours,
      overtimeHours,
      manevraKendiMin,
      manevraBaskaMin,
      manevraKendiHours,
      manevraBaskaHours,
      manevraTotalHours,
      isTreniCount,
      haftaTatiliHours: minutesToDecimalHours(haftaTatiliMin),
      vardiyaDegisimiHours: minutesToDecimalHours(vardiyaDegisimiMin),
      ulusalBayramHours: minutesToDecimalHours(ulusalBayramMin)
    };
  }

  /**
   * 4011 tablosu ve arka sayfa arası tutarlılık kontrollerini çalıştırır.
   */
  function validateState(state) {
    const warnings = [];
    const daysCount = getDaysInMonth(Number(state.year), Number(state.monthIndex));
    const modelDays = state.modelDays || {};

    // 1. 6 günde 1 Dinlenme kuralı
    const workArr = new Array(daysCount + 1).fill(false);
    for (let d = 1; d <= daysCount; d++) {
      workArr[d] = hasWorkOnModelDay(modelDays[d]);
    }
    const { violations } = getMaxConsecutiveWorkStreak(workArr);
    if (violations.length > 0) {
      warnings.push({
        level: 'error',
        code: 'CONSECUTIVE_WORK_LIMIT',
        message: `6 günde 1 Dinlenme kuralı ihlali: ${violations.map(d => `${d}.${state.monthIndex + 1}`).join(', ')} tarihlerinde aralıksız çalışma 6 günü aşıyor.`
      });
    }

    // 2. Arka sayfa manevra tarihlerinin ön sayfa görevleri ile eşleşmesi
    for (const row of state.manevraRows || []) {
      const mDay = modelDays[row.day];
      const dateStr = formatDateTR(state.year, state.monthIndex, row.day, false);
      if (!mDay || mDay.isDinlenme || !hasWorkOnModelDay(mDay)) {
        warnings.push({
          level: 'error',
          code: 'MANEVRA_ON_REST_DAY',
          message: `Arka sayfa (${dateStr} - ${row.istasyon}): Ön sayfada bu tarih Dinlenme/Boş görünüyor. Manevra tazminatı çalışılan güne denk gelmelidir.`
        });
        continue;
      }

      const gorev = (mDay.verilenGorev || '').trim().toLowerCase();
      const ist = (row.istasyon || '').trim().toLowerCase();
      const isAmbar = gorev === 'ambar' || gorev === 'ambar manevra';
      const isIsTreni = gorev === 'iş tren' || gorev === 'iş treni';

      if (ist === 'akımtek' && !isAmbar) {
        warnings.push({
          level: 'warning',
          code: 'AKIMTEK_NOT_AMBAR',
          message: `${dateStr}: Arka sayfada Akımtek var ancak ön sayfada 'Ambar Manevra' yazmıyor.`
        });
      } else if (['adf', 'anaikmal', 'raykaynak'].includes(ist)) {
        const dow = getDayOfWeek(state.year, state.monthIndex, row.day);
        if (dow === 0 || dow === 6) {
          warnings.push({
            level: 'error',
            code: 'MANEVRA_ON_WEEKEND',
            message: `${dateStr} (${row.istasyon}): Cumartesi ve Pazar günleri ADF / Anaikmal / Raykaynak gidilmez; yalnızca hafta içi Gündüz günlerine yazılmalıdır.`
          });
        }
        const hasDayShift = (mDay.segments || []).some(s => !s.isNight);
        if (isAmbar || isIsTreni || !hasDayShift) {
          warnings.push({
            level: 'error',
            code: 'MANEVRA_NOT_GUNDUZ',
            message: `${dateStr} (${row.istasyon}): ADF / Anaikmal / Raykaynak kayıtları ön sayfada Gündüz (Gar Manevra) çalışılan bir güne denk gelmelidir.`
          });
        }
      }
    }

    // 3. Ön sayfada Ambar olup arka sayfada Akımtek olmayan günler
    for (let d = 1; d <= daysCount; d++) {
      const mDay = modelDays[d];
      if (!mDay || mDay.isDinlenme) continue;
      const gorev = (mDay.verilenGorev || '').trim().toLowerCase();
      if (gorev === 'ambar' || gorev === 'ambar manevra') {
        const hasAkimtek = (state.manevraRows || []).some(r => r.day === d && r.istasyon.toLowerCase() === 'akımtek');
        if (!hasAkimtek) {
          warnings.push({
            level: 'warning',
            code: 'AMBAR_MISSING_AKIMTEK',
            message: `${formatDateTR(state.year, state.monthIndex, d, false)}: Ön sayfada Ambar yazılı ancak arka sayfada Akımtek manevra kaydı eksik.`
          });
        }
      }
      if (gorev === 'iş tren' || gorev === 'iş treni') {
        const hasTrain = (state.isTreniRows || []).some(r => Number(r.day) === d);
        if (!hasTrain) {
          warnings.push({
            level: 'warning',
            code: 'ISTRENI_MISSING_BACK',
            message: `${formatDateTR(state.year, state.monthIndex, d, false)}: Ön sayfada İş treni yazılı ancak arka sayfada (M.5513) Tren No / Güzergah eksik.`
          });
        }
      }
    }

    return warnings;
  }

  /**
   * Kullanıcının paylaştığı Kasım fotoğrafındaki birebir örnek veriyi döndürür.
   */
  function getNovemberPhotoSample() {
    const state = createInitialState(2026, 10); // 10 = Kasım
    state.profile = {
      ...DEFAULT_PROFILE,
      adSoyad: 'Oğuzhan Bıçakçı',
      personelNo: '10006644',
      sicilNo: '111090'
    };

    // Gerçek günler (ön sayfa ile uyumlu şekilde)
    const setModel = (d, cfg) => {
      state.modelDays[d] = {
        day: d,
        verilenGorev: cfg.verilenGorev || '',
        vekaletIsyeri: cfg.vekaletIsyeri || '',
        isDinlenme: Boolean(cfg.isDinlenme),
        segments: cfg.segments || [],
        haftaTatili: '',
        vardiyaDegisimi: '',
        ulusalBayram: ''
      };
    };

    for (const d of [1, 2, 3, 4, 5, 13, 23, 24, 26, 29, 30]) {
      state.realDays[d].type = 'gunduz';
      setModel(d, { verilenGorev: 'Gar Manevra', segments: [createShiftSegment('gunduz')] });
    }
    for (const d of [6, 11, 12]) {
      state.realDays[d].type = 'ambar';
      setModel(d, { verilenGorev: 'Ambar Manevra', segments: [createShiftSegment('ambar')] });
    }
    for (const d of [7, 14, 19, 22, 25, 27]) {
      state.realDays[d].type = 'dinlenme';
      setModel(d, { isDinlenme: true });
    }

    // Gece vardiyaları (8->9, 9->10, 17->18, 20->21)
    state.realDays[8].type = 'gece';
    state.realDays[9].type = 'gece';
    state.realDays[17].type = 'gece';
    state.realDays[20].type = 'gece';

    setModel(8, { segments: [createShiftSegment('gece_bas')] });
    setModel(9, { segments: [createShiftSegment('gece_bit'), createShiftSegment('gece_bas')] });
    setModel(10, { segments: [createShiftSegment('gece_bit')] });

    setModel(17, { segments: [createShiftSegment('gece_bas')] });
    setModel(18, { segments: [createShiftSegment('gece_bit')] });

    setModel(20, { segments: [createShiftSegment('gece_bas')] });
    setModel(21, { segments: [createShiftSegment('gece_bit')] });

    // 28.11: 08:00-17:00 (8 saat)
    setModel(28, { verilenGorev: 'Gar Manevra', segments: [createShiftSegment('gunduz_8')] });

    // İş trenleri (15.11 ve 16.11)
    state.realDays[15].type = 'istreni';
    state.realDays[15].isTreni = { start: '08:00', garDonus: '18:00', addHalfHour: true, trenNo: '23005', guzergah: 'Marşandiz-Esenkent' };
    setModel(15, { verilenGorev: 'İş treni', segments: [createShiftSegment('istreni', { start: '08:00', end: '18:30' })] });

    state.realDays[16].type = 'istreni';
    state.realDays[16].isTreni = { start: '08:00', garDonus: '18:30', addHalfHour: true, trenNo: '23005', guzergah: 'Marşandiz-Esenkent' };
    setModel(16, { verilenGorev: 'İş treni', segments: [createShiftSegment('istreni', { start: '08:00', end: '19:00' })] });

    // Gerçek gündüz manevraları
    state.realDays[23].manevra = { enabled: true, istasyon: 'ADF', start: '13:00', end: '15:00', scope: 'kendi' };
    state.realDays[24].manevra = { enabled: true, istasyon: 'Anaikmal', start: '09:00', end: '11:00', scope: 'kendi' };

    state.manevraRows = [
      { id: 'm-6', day: 6, istasyon: 'Akımtek', start: '10:00', end: '12:00', scope: 'kendi' },
      { id: 'm-11', day: 11, istasyon: 'Akımtek', start: '10:00', end: '12:00', scope: 'kendi' },
      { id: 'm-12', day: 12, istasyon: 'Akımtek', start: '09:00', end: '11:00', scope: 'kendi' },
      { id: 'm-23', day: 23, istasyon: 'ADF', start: '13:00', end: '15:00', scope: 'kendi' },
      { id: 'm-24', day: 24, istasyon: 'Anaikmal', start: '09:00', end: '11:00', scope: 'kendi' },
      { id: 'm-25', day: 25, istasyon: 'ADF', start: '10:00', end: '12:00', scope: 'kendi' }
    ];

    state.isTreniRows = [
      { id: 'it-15', day: 15, trenNo: '23005', guzergah: 'Marşandiz-Esenkent' },
      { id: 'it-16', day: 16, trenNo: '23005', guzergah: 'Marşandiz-Esenkent' }
    ];

    state.autoSummary = {
      totalHours: 196.5,
      nightCount: 2,
      ambarCount: 3,
      adfHours: 4,
      anaikmalHours: 2,
      raykaynakHours: 0,
      isTreniItems: [
        { id: 'it-15', day: 15, start: '08:00', garDonus: '18:00', trenNo: '23005', guzergah: 'Marşandiz-Esenkent' },
        { id: 'it-16', day: 16, start: '08:00', garDonus: '18:30', trenNo: '23005', guzergah: 'Marşandiz-Esenkent' }
      ]
    };

    return state;
  }

  /**
   * Kalan Gündüz dakikasını standart 10 saatlik (600 dk) vardiyalara böler;
   * gece dengelemesi veya küsurat sebebiyle düşülmesi gereken süreyi günlerden 1-2 saat düşerek yayar.
   */
  function splitDaytimeMinutes(dayTotalMin) {
    const total = Math.max(0, Math.round(dayTotalMin));
    if (total === 0) return [];

    const count = Math.ceil(total / 600);
    const shifts = new Array(count).fill(600);
    let excess = count * 600 - total;

    // Önce günlerden 60 dk (1 saat) ve gerekirse 120 dk (2 saat) düş
    for (let pass = 0; pass < 2 && excess >= 60; pass++) {
      for (let i = count - 1; i >= 0 && excess >= 60; i--) {
        if (shifts[i] > 480 || pass === 1) {
          shifts[i] -= 60;
          excess -= 60;
        }
      }
    }

    // Hala >= 60 dk veya 30 dk küsurat varsa kalan farkı dengeli düş
    let guard = 0;
    while (excess > 0 && guard < 100) {
      guard++;
      const step = excess >= 60 ? 60 : excess;
      let bestIdx = count - 1;
      for (let i = count - 1; i >= 0; i--) {
        if (shifts[i] > shifts[bestIdx]) bestIdx = i;
      }
      const deduct = Math.min(step, Math.max(0, shifts[bestIdx] - 60));
      if (deduct <= 0) break;
      shifts[bestIdx] -= deduct;
      excess -= deduct;
    }

    return shifts;
  }

  /**
   * Toplam manevra saatini (ör. ADF 4 saat -> [2, 2]) günlük dilimlere böler.
   */
  function splitManevraHoursToChunks(totalHours, istasyon) {
    const chunks = [];
    let remMin = Math.round((Number(totalHours) || 0) * 60);
    while (remMin > 0) {
      const durMin = remMin >= 120 ? 120 : remMin;
      chunks.push({ istasyon, durMin });
      remMin -= durMin;
    }
    return chunks;
  }

  /**
   * Özet girişten (toplam saat, gece sayısı, ambar günü, iş treni tarihleri, ADF/Anaikmal/Raykaynak saatleri)
   * tüm ayın 4011 tablosunu ve arka sayfa cetvellerini otomatik oluşturur.
   */
  function generateAutoScheduleFromSummary(state, summaryInput) {
    const year = Number(state.year);
    const monthIndex = Number(state.monthIndex);
    const daysCount = getDaysInMonth(year, monthIndex);

    const targetTotalMin = Math.round((Number(summaryInput.totalHours) || 0) * 60);
    const realNightCount = Math.max(0, Math.trunc(Number(summaryInput.nightCount) || 0));
    const ambarCount = Math.max(0, Math.trunc(Number(summaryInput.ambarCount) || 0));
    const sincanCount = Math.max(0, Math.trunc(Number(summaryInput.sincanCount) || 0));
    const isTreniItems = Array.isArray(summaryInput.isTreniItems) ? summaryInput.isTreniItems : [];

    // 1. İş Treni saatleri (Gar dönüş + otomatik 30 dk, mola yok)
    const isTreniByDay = {};
    let isTreniTotalMin = 0;
    const isTreniRows = [];

    for (const item of isTreniItems) {
      const d = Math.trunc(Number(item.day));
      if (!d || d < 1 || d > daysCount) continue;
      if (isTreniByDay[d]) {
        return { error: `${d}.${monthIndex + 1}.${year} tarihinde birden fazla İş Treni kaydı var.` };
      }
      const startStr = item.start || '08:00';
      const startMin = parseTimeToMinutes(startStr);
      const endStr = computeIsTreniEndTime({ garDonus: item.garDonus || '18:00', addHalfHour: true });
      const endMin = parseTimeToMinutes(endStr);
      if (startMin === null || endMin === null || endMin <= startMin) {
        return { error: `${d}.${monthIndex + 1}.${year} İş Treni başlangıç/dönüş saatleri geçersiz.` };
      }
      const fiiliMin = endMin - startMin;
      isTreniTotalMin += fiiliMin;
      isTreniByDay[d] = { start: startStr, end: endStr, trenNo: item.trenNo || '', guzergah: item.guzergah || '' };
      isTreniRows.push({
        id: item.id || `it-${d}`,
        day: d,
        trenNo: item.trenNo || '',
        guzergah: item.guzergah || ''
      });
    }

    // 2. Gece vardiyaları: N gerçek gece (12s) -> K = ceil(N*12 / 7.5) adet 23:00-07:00 (7.5s) gece
    const modelNightCount = realNightCount === 0 ? 0 : Math.ceil((realNightCount * 720) / 450);
    const nightTotalMin = modelNightCount * 450;

    // 3. Ambar günleri: her biri 9 saat (08:00-18:00, 1s mola)
    const ambarTotalMin = ambarCount * 540;

    // 3b. Sincan Kursu günleri: her biri 10 saat (08:00-18:00, 0 mola)
    const sincanTotalMin = sincanCount * 600;

    // 4. Kalan Gündüz (Gar) saati -> gece eklemesinden gelen fark otomatik düşülmüş olur
    const dayTotalMin = targetTotalMin - isTreniTotalMin - nightTotalMin - ambarTotalMin - sincanTotalMin;
    if (dayTotalMin < 0) {
      const minNeeded = minutesToDecimalHours(isTreniTotalMin + nightTotalMin + ambarTotalMin + sincanTotalMin);
      return {
        error: `Girilen Toplam Saat (${formatDecimalHoursTR(summaryInput.totalHours)}s), Gece + Ambar + Sincan Kursu + İş Treni toplamından (${formatDecimalHoursTR(minNeeded)}s) küçük olamaz.`
      };
    }

    const dayShiftsMin = splitDaytimeMinutes(dayTotalMin);
    const modelDays = {};
    const realDays = {};
    for (let d = 1; d <= daysCount; d++) {
      modelDays[d] = createEmptyModelDay(d);
      realDays[d] = createEmptyRealDay(d);
    }

    // Sabit İş Treni günlerini yerleştir
    const fixedWork = new Array(daysCount + 1).fill(false);
    for (const dStr of Object.keys(isTreniByDay)) {
      const d = Number(dStr);
      const it = isTreniByDay[d];
      fixedWork[d] = true;
      modelDays[d].verilenGorev = 'İş treni';
      modelDays[d].segments.push(createShiftSegment('istreni', { start: it.start, end: it.end }));
      realDays[d].type = 'istreni';
      realDays[d].isTreni = {
        start: it.start,
        garDonus: it.garDonus || '18:00',
        addHalfHour: true,
        trenNo: it.trenNo,
        guzergah: it.guzergah
      };
    }

    // Gece bloklarını yerleştir: Sol (1-16) ve Sağ (17-son) yarılar arasında dengeli dağıt
    function tryPlaceNights(kNights) {
      if (kNights === 0) return { segmentsByDay: {}, occupied: fixedWork.slice() };

      const leftTarget = kNights >= 2 ? Math.ceil(kNights / 2) : kNights;
      const rightTarget = kNights - leftTarget;

      function placeChunksInRange(occ, segMap, count, minDay, maxDay, maxChunk) {
        if (count === 0) return true;
        const chunks = [];
        let rem = count;
        while (rem > 0) {
          const take = Math.min(maxChunk, rem);
          chunks.push(take);
          rem -= take;
        }
        for (const m of chunks) {
          const span = m + 1;
          let placedStart = -1;
          for (let s = minDay; s <= maxDay - span + 1; s++) {
            let clash = false;
            for (let k = 0; k < span; k++) {
              if (occ[s + k]) { clash = true; break; }
            }
            if (clash) continue;
            const testArr = occ.slice();
            for (let k = 0; k < span; k++) testArr[s + k] = true;
            if (getMaxConsecutiveWorkStreak(testArr).violations.length === 0) {
              placedStart = s;
              break;
            }
          }
          if (placedStart === -1) return false;
          for (let k = 0; k < span; k++) {
            occ[placedStart + k] = true;
            if (!segMap[placedStart + k]) segMap[placedStart + k] = [];
          }
          for (let n = 0; n < m; n++) {
            segMap[placedStart + n].push(createShiftSegment('gece_bas'));
            segMap[placedStart + n + 1].unshift(createShiftSegment('gece_bit'));
          }
        }
        return true;
      }

      // Önce Sol (1-16) + Sağ (17-daysCount) dengeli yerleşimi dene
      for (const maxChunk of [3, 5, 1]) {
        const occ = fixedWork.slice();
        const segMap = {};
        if (
          placeChunksInRange(occ, segMap, leftTarget, 1, 16, maxChunk) &&
          placeChunksInRange(occ, segMap, rightTarget, 17, daysCount, maxChunk)
        ) {
          return { segmentsByDay: segMap, occupied: occ };
        }
      }

      // Sıkışırsa tüm ay içinde esnek yerleşimi dene
      for (const maxChunk of [3, 5, 1]) {
        const occ = fixedWork.slice();
        const segMap = {};
        if (placeChunksInRange(occ, segMap, kNights, 1, daysCount, maxChunk)) {
          return { segmentsByDay: segMap, occupied: occ };
        }
      }
      return null;
    }

    const nightPlacement = tryPlaceNights(modelNightCount);
    if (!nightPlacement) {
      return {
        error: `${modelNightCount} gece vardiyası (${daysCount} günlük takvimde) İş Treni tarihleri ve 6 günde 1 Dinlenme kuralıyla çakışmadan yerleştirilemedi.`
      };
    }

    for (const dStr of Object.keys(nightPlacement.segmentsByDay)) {
      const d = Number(dStr);
      modelDays[d].segments = nightPlacement.segmentsByDay[d];
      if (modelDays[d].segments.some(s => s.start === '23:00')) {
        realDays[d].type = 'gece';
      }
    }

    // Ambar + Sincan Kursu + Gündüz için boş günlerden needOther adet gün seç (6 günde 1 Dinlenme kesin korunur)
    const needOther = ambarCount + sincanCount + dayShiftsMin.length;
    const occupied = nightPlacement.occupied;
    const freeDays = [];
    for (let d = 1; d <= daysCount; d++) {
      if (!occupied[d]) freeDays.push(d);
    }

    if (freeDays.length < needOther) {
      return {
        error: `Bu ay ${needOther} gün (Ambar + Gündüz) gerekiyor ancak gece ve iş treni sonrası yalnızca ${freeDays.length} boş gün kaldı. Toplam saati veya gün sayılarını kontrol edin.`
      };
    }

    const workArr = occupied.slice();
    const restTarget = freeDays.length - needOther;
    const reservedRest = new Set();

    // Önce Pazar günlerini (ve eşit aralıklı günleri) dinlenme adayı olarak rezerve et
    const sundayFree = freeDays.filter(d => getDayOfWeek(year, monthIndex, d) === 0);
    for (const sd of sundayFree) {
      if (reservedRest.size < restTarget) reservedRest.add(sd);
    }

    // Gerekirse eşit aralıklı ek dinlenme günleri seç
    if (reservedRest.size < restTarget) {
      const remainingFree = freeDays.filter(d => !reservedRest.has(d));
      const needMoreRest = restTarget - reservedRest.size;
      const step = remainingFree.length / (needMoreRest + 1);
      for (let i = 1; i <= needMoreRest; i++) {
        const idx = Math.min(remainingFree.length - 1, Math.floor(i * step));
        reservedRest.add(remainingFree[idx]);
      }
    }

    let selectedOther = [];
    const candidateWork = occupied.slice();
    for (const d of freeDays) {
      if (!reservedRest.has(d)) {
        candidateWork[d] = true;
        selectedOther.push(d);
      }
    }

    // Rezerve dinlenme dağılımı >6 ardışık çalışma doğurursa veya eksik kalırsa garantili açgözlü yerleşim yap
    if (
      selectedOther.length !== needOther ||
      getMaxConsecutiveWorkStreak(candidateWork).violations.length > 0
    ) {
      selectedOther = [];
      const fallbackWork = occupied.slice();
      // İlk turda Pazar olmayan günleri dene, sonra Pazar günlerini dene
      const orderedFree = [
        ...freeDays.filter(d => getDayOfWeek(year, monthIndex, d) !== 0),
        ...freeDays.filter(d => getDayOfWeek(year, monthIndex, d) === 0)
      ];
      // Takvim sırası ardışık sığdırma için daha iyi kapasite verir
      const tryOrderList = [freeDays, orderedFree];
      let success = false;

      for (const order of tryOrderList) {
        const testWork = occupied.slice();
        const picked = [];
        for (const d of order) {
          if (picked.length >= needOther) break;
          testWork[d] = true;
          if (getMaxConsecutiveWorkStreak(testWork).violations.length === 0) {
            picked.push(d);
          } else {
            testWork[d] = false;
          }
        }
        if (picked.length === needOther) {
          selectedOther = picked.sort((a, b) => a - b);
          success = true;
          break;
        }
      }

      if (!success) {
        return {
          error: `${needOther} çalışma günü 6 günde 1 Dinlenme kuralını ihlal etmeden bu aya sığdırılamadı.`
        };
      }
    }

    selectedOther.sort((a, b) => a - b);

    // Seçilen çalışma günlerinin bir kısmına Ambar (eşit aralıkla), kalanına Gündüz ata
    const ambarDaySet = new Set();
    if (ambarCount > 0) {
      const step = selectedOther.length / ambarCount;
      for (let i = 0; i < ambarCount; i++) {
        let idx = Math.min(selectedOther.length - 1, Math.floor(i * step));
        while (ambarDaySet.has(selectedOther[idx]) && idx < selectedOther.length - 1) idx++;
        ambarDaySet.add(selectedOther[idx]);
      }
    }

    const sincanDaySet = new Set();
    if (sincanCount > 0) {
      const availForSincan = selectedOther.filter(d => !ambarDaySet.has(d));
      const step = availForSincan.length / sincanCount;
      for (let i = 0; i < sincanCount; i++) {
        let idx = Math.min(availForSincan.length - 1, Math.floor(i * step));
        while (sincanDaySet.has(availForSincan[idx]) && idx < availForSincan.length - 1) idx++;
        sincanDaySet.add(availForSincan[idx]);
      }
    }

    const gunduzDays = [];
    const manevraRows = [];

    let gIdx = 0;
    for (const d of selectedOther) {
      if (ambarDaySet.has(d)) {
        modelDays[d].verilenGorev = 'Ambar Manevra';
        modelDays[d].segments.push(createShiftSegment('ambar'));
        realDays[d].type = 'ambar';
        manevraRows.push({
          id: `m-${d}`,
          day: d,
          istasyon: 'Akımtek',
          start: '10:00',
          end: '12:00',
          scope: 'kendi'
        });
      } else if (sincanDaySet.has(d)) {
        modelDays[d].verilenGorev = 'Sincan Kursu';
        modelDays[d].segments.push(createShiftSegment('sincan'));
        realDays[d].type = 'sincan';
        manevraRows.push({
          id: `m-${d}`,
          day: d,
          istasyon: 'Sincan Kursu',
          start: '10:00',
          end: '15:00',
          scope: 'kendi'
        });
      } else {
        const fiiliMin = dayShiftsMin[gIdx++];
        modelDays[d].verilenGorev = 'Gar Manevra';
        modelDays[d].segments.push(makeDayShiftFromFiili(fiiliMin));
        realDays[d].type = 'gunduz';
        gunduzDays.push(d);
      }
    }

    // Boş kalan günleri Dinlenme işaretle
    for (let d = 1; d <= daysCount; d++) {
      if (!hasWorkOnModelDay(modelDays[d])) {
        modelDays[d].isDinlenme = true;
        if (realDays[d].type === 'empty') {
          realDays[d].type = 'dinlenme';
        }
      }
    }

    // Arka sayfa ADF / Anaikmal / Raykaynak kayıtlarını YALNIZCA hafta içi Gündüz (Gar) günlerine yerleştir
    const extraChunks = [
      ...splitManevraHoursToChunks(summaryInput.adfHours, 'ADF'),
      ...splitManevraHoursToChunks(summaryInput.anaikmalHours, 'Anaikmal'),
      ...splitManevraHoursToChunks(summaryInput.raykaynakHours, 'Raykaynak')
    ];

    const weekdayGunduzDays = gunduzDays.filter((d) => {
      const dow = getDayOfWeek(year, monthIndex, d);
      return dow !== 0 && dow !== 6;
    });

    if (extraChunks.length > weekdayGunduzDays.length) {
      return {
        error: `Arka sayfa için ${extraChunks.length} adet hafta içi Gündüz manevra günü gerekiyor (Cumartesi/Pazar günleri ADF/Anaikmal/Raykaynak yazılmaz), ancak tabloda yalnızca ${weekdayGunduzDays.length} hafta içi Gündüz günü var.`
      };
    }

    for (let i = 0; i < extraChunks.length; i++) {
      const gDay = weekdayGunduzDays[i];
      const ch = extraChunks[i];
      const startMin = 10 * 60;
      const endMin = startMin + ch.durMin;
      const startStr = minutesToHHMM(startMin);
      const endStr = minutesToHHMM(endMin);
      manevraRows.push({
        id: `m-${gDay}`,
        day: gDay,
        istasyon: ch.istasyon,
        start: startStr,
        end: endStr,
        scope: 'kendi'
      });
      realDays[gDay].manevra = {
        enabled: true,
        istasyon: ch.istasyon,
        start: startStr,
        end: endStr,
        scope: 'kendi'
      };
    }

    manevraRows.sort((a, b) => a.day - b.day);
    isTreniRows.sort((a, b) => a.day - b.day);

    return {
      modelDays,
      realDays,
      manevraRows,
      isTreniRows,
      meta: {
        realNightCount,
        modelNightCount,
        nightAddedMinutes: modelNightCount * 450 - realNightCount * 720,
        ambarCount,
        gunduzCount: gunduzDays.length,
        isTreniCount: isTreniRows.length
      }
    };
  }

  return {
    MONTH_NAMES_TR,
    DAY_NAMES_UPPER_TR,
    DEFAULT_PROFILE,
    DEFAULT_MANEVRA_STATIONS,
    pad2,
    getDaysInMonth,
    getDayOfWeek,
    getWeekendLabel,
    countSundays,
    formatDateTR,
    parseTimeToMinutes,
    minutesToTimeParts,
    minutesToHHMM,
    minutesToDecimalHours,
    formatDecimalHoursTR,
    computeSegmentMetrics,
    createShiftSegment,
    createEmptyRealDay,
    createEmptyModelDay,
    createInitialState,
    hasWorkOnModelDay,
    getMaxConsecutiveWorkStreak,
    decomposeOverflowMinutes,
    splitDaytimeMinutes,
    splitManevraHoursToChunks,
    computeIsTreniEndTime,
    generateModelFromRealPlan,
    generateAutoScheduleFromSummary,
    calculateSummary,
    validateState,
    getNovemberPhotoSample
  };
});
