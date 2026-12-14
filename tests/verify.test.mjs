import test from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const Core = require('../js/calculator.js');
const ExcelExporter = require('../js/excel-export.js');
const ExcelJS = require('exceljs');

test('Kasım 2026 aylık çalışma saati (30 gün - 5 Pazar = 25 * 7.5 = 187.5)', () => {
  assert.equal(Core.getDaysInMonth(2026, 10), 30);
  assert.equal(Core.countSundays(2026, 10), 5);
  const state = Core.createInitialState(2026, 10);
  const s = Core.calculateSummary(state);
  assert.equal(s.monthlyWorkingDays, 25);
  assert.equal(s.monthlyTargetHours, 187.5);
});

test('Fotoğraftaki Kasım örneği toplamları birebir tutuyor', () => {
  const sample = Core.getNovemberPhotoSample();
  const s = Core.calculateSummary(sample);

  assert.equal(s.leftFiiliHours, 123.5);
  assert.equal(s.rightFiiliHours, 73);
  assert.equal(s.totalFiiliHours, 196.5);
  assert.equal(s.monthlyTargetHours, 187.5);
  assert.equal(s.overtimeHours, 9);
  assert.equal(s.leftGeceHours, 13);
  assert.equal(s.rightGeceHours, 13);
  assert.equal(s.totalGeceHours, 26);
  assert.equal(s.manevraTotalHours, 12);
  assert.equal(s.isTreniCount, 2);

  // Fotoğraftaki 25.11 Dinlenme + ADF uyumsuzluğu yakalanmalı
  const warnings = Core.validateState(sample);
  assert.ok(warnings.some(w => w.code === 'MANEVRA_ON_REST_DAY' && w.message.includes('25.11.2026')));
});

test('2 gerçek gece vardiyası -> 9 saat artan süre 1 gündüz (08:00-18:00) olarak dağılır', () => {
  const state = Core.createInitialState(2026, 10);
  state.realDays[1].type = 'gunduz';
  state.realDays[2].type = 'gunduz';
  state.realDays[3].type = 'gece'; // 12s (7.5s gece + 4.5s fazla)
  state.realDays[4].type = 'gece'; // 12s (7.5s gece + 4.5s fazla)
  // Toplam gerçek fiili: 10 + 10 + 12 + 12 = 44 saat

  const res = Core.generateModelFromRealPlan(state);
  state.modelDays = res.modelDays;
  const s = Core.calculateSummary(state);

  assert.equal(s.totalFiiliHours, 44);
  assert.equal(s.totalGeceHours, 13); // 2 * 6.5 = 13
  assert.equal(Core.validateState(state).length, 0);
});

test('Sincan Kursu: 08:00-18:00 (0 mola = 10s fiili) ve arka sayfada aynı tarihe 10:00-15:00 (5s)', () => {
  const state = Core.createInitialState(2026, 10);
  const res = Core.generateAutoScheduleFromSummary(state, {
    totalHours: 100,
    nightCount: 0,
    ambarCount: 0,
    sincanCount: 2,
    adfHours: 0,
    anaikmalHours: 0,
    raykaynakHours: 0,
    isTreniItems: []
  });

  assert.equal(res.error, undefined);
  state.modelDays = res.modelDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 100);
  assert.equal(s.manevraTotalHours, 10); // 2 * 5s Sincan Kursu
  const sincanRows = res.manevraRows.filter(r => r.istasyon === 'Sincan Kursu');
  assert.equal(sincanRows.length, 2);
  for (const r of sincanRows) {
    assert.equal(res.modelDays[r.day].verilenGorev, 'Sincan Kursu');
    assert.equal(r.start, '10:00');
    assert.equal(r.end, '15:00');
  }
  assert.equal(Core.validateState(state).length, 0);
});

test('5 gerçek gece vardiyası -> 22.5 saat artan süre 3 ekstra gece vardiyasına dönüşür', () => {
  const state = Core.createInitialState(2026, 10);
  // 5 gece (her biri 12s = 60s toplam fiili)
  // Aralarda 6 gün kuralını koruyacak boşluk bırakalım
  state.realDays[1].type = 'gece';
  state.realDays[2].type = 'gece';
  state.realDays[4].type = 'dinlenme';
  state.realDays[5].type = 'gece';
  state.realDays[6].type = 'gece';
  state.realDays[8].type = 'dinlenme';
  state.realDays[9].type = 'gece';

  const res = Core.generateModelFromRealPlan(state);
  state.modelDays = res.modelDays;
  const s = Core.calculateSummary(state);

  assert.equal(res.meta.unplacedMinutes, 0);
  assert.equal(s.totalFiiliHours, 60); // 5 * 12 = 60
  assert.equal(s.totalGeceHours, 52); // (5 + 3) * 6.5 = 52
  assert.equal(Core.validateState(state).length, 0);
});

test('Sincan Kursu: 08:00-18:00 (0 mola = 10s fiili) ve arka sayfada aynı tarihe 10:00-15:00 (5s)', () => {
  const state = Core.createInitialState(2026, 10);
  const res = Core.generateAutoScheduleFromSummary(state, {
    totalHours: 100,
    nightCount: 0,
    ambarCount: 0,
    sincanCount: 2,
    adfHours: 0,
    anaikmalHours: 0,
    raykaynakHours: 0,
    isTreniItems: []
  });

  assert.equal(res.error, undefined);
  state.modelDays = res.modelDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 100);
  assert.equal(s.manevraTotalHours, 10); // 2 * 5s Sincan Kursu
  const sincanRows = res.manevraRows.filter(r => r.istasyon === 'Sincan Kursu');
  assert.equal(sincanRows.length, 2);
  for (const r of sincanRows) {
    assert.equal(res.modelDays[r.day].verilenGorev, 'Sincan Kursu');
    assert.equal(r.start, '10:00');
    assert.equal(r.end, '15:00');
  }
  assert.equal(Core.validateState(state).length, 0);
});

test('Ambar, İş Treni (+30 dk) ve Gündüz Manevra otomatik arka sayfa eşleşmesi', () => {
  const state = Core.createInitialState(2026, 10);
  state.realDays[6].type = 'ambar';
  state.realDays[15].type = 'istreni';
  state.realDays[15].isTreni = {
    start: '08:00',
    garDonus: '18:00',
    addHalfHour: true,
    trenNo: '23005',
    guzergah: 'Marşandiz-Esenkent'
  };
  state.realDays[23].type = 'gunduz';
  state.realDays[23].manevra = {
    enabled: true,
    istasyon: 'Raykaynak',
    start: '13:00',
    end: '16:00', // 3 saat değişken manevra
    scope: 'kendi'
  };

  const res = Core.generateModelFromRealPlan(state);
  state.modelDays = res.modelDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 9 + 10.5 + 10); // 29.5 saat
  assert.equal(s.manevraTotalHours, 5); // 2s Akımtek + 3s Raykaynak
  assert.equal(s.isTreniCount, 1);
  assert.equal(state.manevraRows.find(r => r.day === 6)?.istasyon, 'Akımtek');
  assert.equal(state.manevraRows.find(r => r.day === 23)?.istasyon, 'Raykaynak');
  assert.equal(Core.validateState(state).length, 0);
});

test('Sincan Kursu: 08:00-18:00 (0 mola = 10s fiili) ve arka sayfada aynı tarihe 10:00-15:00 (5s)', () => {
  const state = Core.createInitialState(2026, 10);
  const res = Core.generateAutoScheduleFromSummary(state, {
    totalHours: 100,
    nightCount: 0,
    ambarCount: 0,
    sincanCount: 2,
    adfHours: 0,
    anaikmalHours: 0,
    raykaynakHours: 0,
    isTreniItems: []
  });

  assert.equal(res.error, undefined);
  state.modelDays = res.modelDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 100);
  assert.equal(s.manevraTotalHours, 10); // 2 * 5s Sincan Kursu
  const sincanRows = res.manevraRows.filter(r => r.istasyon === 'Sincan Kursu');
  assert.equal(sincanRows.length, 2);
  for (const r of sincanRows) {
    assert.equal(res.modelDays[r.day].verilenGorev, 'Sincan Kursu');
    assert.equal(r.start, '10:00');
    assert.equal(r.end, '15:00');
  }
  assert.equal(Core.validateState(state).length, 0);
});

test('6 günde 1 Dinlenme ihlali doğrulama tarafından yakalanır', () => {
  const state = Core.createInitialState(2026, 10);
  for (let d = 1; d <= 7; d++) {
    state.modelDays[d].segments = [Core.createShiftSegment('gunduz')];
  }
  const warnings = Core.validateState(state);
  assert.ok(warnings.some(w => w.code === 'CONSECUTIVE_WORK_LIMIT'));
});

test('2 sayfalı gerçek Excel (.xlsx) çıktısı doğru formüller ve değerlerle üretilir', async () => {
  const sample = Core.getNovemberPhotoSample();
  const wb = await ExcelExporter.buildWorkbook(sample);
  const buffer = await wb.xlsx.writeBuffer();

  // Üretilen buffer'ı sıfırdan ExcelJS ile geri oku
  const wbRead = new ExcelJS.Workbook();
  await wbRead.xlsx.load(buffer);

  assert.equal(wbRead.worksheets.length, 2);
  const ws1 = wbRead.getWorksheet('Puantaj (4011)');
  const ws2 = wbRead.getWorksheet('Manevra & İş Treni');
  assert.ok(ws1, 'Puantaj (4011) sayfası mevcut olmalı');
  assert.ok(ws2, 'Manevra & İş Treni sayfası mevcut olmalı');

  // Personel adı ve no
  assert.equal(ws1.getCell('C3').value, 'Oğuzhan Bıçakçı');
  assert.equal(ws1.getCell('L3').value, '10006644');

  // 1.11.2026 gündüz saati: 08:00 - 19:00 -> 10:00 fiili
  assert.equal(ws1.getCell('D9').value, 8);
  assert.equal(ws1.getCell('F9').value, 19);
  assert.equal(ws1.getCell('H9').value, 10);

  // Alt toplam formülleri ve önbellek sonuçları
  assert.equal(ws1.getCell('H41').formula, 'SUM(H9:H40)+SUM(I9:I40)/60');
  assert.equal(ws1.getCell('H41').result, 123.5);
  assert.equal(ws1.getCell('W41').result, 73);
  assert.equal(ws1.getCell('Z42').result, 196.5);
  assert.equal(ws1.getCell('Z43').result, 187.5);
  assert.equal(ws1.getCell('T44').result, 9);
  assert.equal(ws1.getCell('Z45').result, 26);

  // Üst sağ özet çapraz sayfa formülleri
  assert.equal(ws1.getCell('T4').formula, "'Manevra & İş Treni'!G40+'Manevra & İş Treni'!I41");
  assert.equal(ws1.getCell('T4').result, 12);
  assert.equal(ws1.getCell('T5').formula, "'Manevra & İş Treni'!N40");
  assert.equal(ws1.getCell('T5').result, 2);

  // Arka sayfa değerleri (6.11 Akımtek -> satır 9 + 5 = 14)
  assert.equal(ws2.getCell('B14').value, 'Akımtek');
  assert.equal(ws2.getCell('G14').value, 2);
  assert.equal(ws2.getCell('G40').formula, 'SUM(G9:G39)+SUM(H9:H39)/60');
  assert.equal(ws2.getCell('G40').result, 12);

  // İş Treni satırı 9
  assert.equal(ws2.getCell('L9').value, '15.11.2026');
  assert.equal(ws2.getCell('M9').value, '23005');
  assert.equal(ws2.getCell('N9').value, 'Marşandiz-Esenkent');
  assert.equal(ws2.getCell('N40').result, 2);
});

test('Özet girişten otomatik oluşturma: 1 gece -> 2 gece (15s) ve gündüzden 3s dengeleme', () => {
  const state = Core.createInitialState(2026, 10); // Kasım 2026 (30 gün)
  const res = Core.generateAutoScheduleFromSummary(state, {
    totalHours: 112, // 1 gece (12s gerçek -> 15s model) + 100s gündüzden 3s düşülünce = 97s -> 15 + 97 = 112s
    nightCount: 1,
    ambarCount: 0,
    adfHours: 0,
    anaikmalHours: 0,
    raykaynakHours: 0,
    isTreniItems: []
  });

  assert.equal(res.error, undefined);
  state.modelDays = res.modelDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 112);
  assert.equal(s.totalGeceHours, 13); // 2 adet 23:00-07:00 = 2 * 6.5 = 13s
  assert.equal(Core.validateState(state).length, 0);
});

test('Sincan Kursu: 08:00-18:00 (0 mola = 10s fiili) ve arka sayfada aynı tarihe 10:00-15:00 (5s)', () => {
  const state = Core.createInitialState(2026, 10);
  const res = Core.generateAutoScheduleFromSummary(state, {
    totalHours: 100,
    nightCount: 0,
    ambarCount: 0,
    sincanCount: 2,
    adfHours: 0,
    anaikmalHours: 0,
    raykaynakHours: 0,
    isTreniItems: []
  });

  assert.equal(res.error, undefined);
  state.modelDays = res.modelDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 100);
  assert.equal(s.manevraTotalHours, 10); // 2 * 5s Sincan Kursu
  const sincanRows = res.manevraRows.filter(r => r.istasyon === 'Sincan Kursu');
  assert.equal(sincanRows.length, 2);
  for (const r of sincanRows) {
    assert.equal(res.modelDays[r.day].verilenGorev, 'Sincan Kursu');
    assert.equal(r.start, '10:00');
    assert.equal(r.end, '15:00');
  }
  assert.equal(Core.validateState(state).length, 0);
});

test('Özet girişten otomatik oluşturma: Ambar->Akımtek, İş Treni (+30dk), ADF 4s (2+2), Anaikmal 2s, Raykaynak 2s', () => {
  const state = Core.createInitialState(2026, 10);
  const res = Core.generateAutoScheduleFromSummary(state, {
    totalHours: 196.5,
    nightCount: 2, // 2 gerçek gece -> 4 model gece (30s fiili, 26s gece)
    ambarCount: 3, // 3*9 = 27s + 3*2s Akımtek
    adfHours: 4,   // 2s + 2s ayrı Gündüz günlerine
    anaikmalHours: 2,
    raykaynakHours: 2,
    isTreniItems: [
      { id: 't1', day: 15, start: '08:00', garDonus: '18:00', trenNo: '23005', guzergah: 'Marşandiz-Esenkent' }, // 10.5s
      { id: 't2', day: 16, start: '08:00', garDonus: '18:30', trenNo: '23005', guzergah: 'Marşandiz-Esenkent' }  // 11s
    ]
  });

  assert.equal(res.error, undefined);
  state.modelDays = res.modelDays;
  state.realDays = res.realDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 196.5);
  assert.equal(s.overtimeHours, 9);
  assert.equal(s.totalGeceHours, 26);
  // Gece çalışmaları sol (1-16) ve sağ (17-30) tarafa dengeli dağılmalı
  assert.equal(s.leftGeceHours, 13);
  assert.equal(s.rightGeceHours, 13);
  assert.equal(s.isTreniCount, 2);
  // 3*2 Akımtek + 4 ADF + 2 Anaikmal + 2 Raykaynak = 14 saat manevra
  assert.equal(s.manevraTotalHours, 14);
  assert.equal(res.manevraRows.filter(r => r.istasyon === 'ADF').length, 2);
  // Hafta sonu (Cumartesi/Pazar) ADF/Anaikmal/Raykaynak yazılmamalı
  for (const r of res.manevraRows) {
    if (['ADF', 'Anaikmal', 'Raykaynak'].includes(r.istasyon)) {
      const dow = Core.getDayOfWeek(2026, 10, r.day);
      assert.notEqual(dow, 0);
      assert.notEqual(dow, 6);
    }
  }
  assert.equal(Core.validateState(state).length, 0);
});

test('Sincan Kursu: 08:00-18:00 (0 mola = 10s fiili) ve arka sayfada aynı tarihe 10:00-15:00 (5s)', () => {
  const state = Core.createInitialState(2026, 10);
  const res = Core.generateAutoScheduleFromSummary(state, {
    totalHours: 100,
    nightCount: 0,
    ambarCount: 0,
    sincanCount: 2,
    adfHours: 0,
    anaikmalHours: 0,
    raykaynakHours: 0,
    isTreniItems: []
  });

  assert.equal(res.error, undefined);
  state.modelDays = res.modelDays;
  state.manevraRows = res.manevraRows;
  state.isTreniRows = res.isTreniRows;

  const s = Core.calculateSummary(state);
  assert.equal(s.totalFiiliHours, 100);
  assert.equal(s.manevraTotalHours, 10); // 2 * 5s Sincan Kursu
  const sincanRows = res.manevraRows.filter(r => r.istasyon === 'Sincan Kursu');
  assert.equal(sincanRows.length, 2);
  for (const r of sincanRows) {
    assert.equal(res.modelDays[r.day].verilenGorev, 'Sincan Kursu');
    assert.equal(r.start, '10:00');
    assert.equal(r.end, '15:00');
  }
  assert.equal(Core.validateState(state).length, 0);
});
