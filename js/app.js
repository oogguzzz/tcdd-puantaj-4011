(function () {
  'use strict';

  const Core = window.PuantajCore;
  const ExcelExporter = window.PuantajExcel;
  const STORAGE_KEY = 'tcdd_puantaj_4011_state_v2';

  let state = loadState();
  let lastGenMeta = null;

  function escapeHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function showToast(msg) {
    const el = document.getElementById('toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => el.classList.remove('show'), 2800);
  }

  function normalizeStateDays(s) {
    const daysCount = Core.getDaysInMonth(Number(s.year), Number(s.monthIndex));
    if (!s.realDays) s.realDays = {};
    if (!s.modelDays) s.modelDays = {};
    if (!s.autoSummary) {
      s.autoSummary = Core.createInitialState(s.year, s.monthIndex).autoSummary;
    }
    if (!Array.isArray(s.autoSummary.isTreniItems)) {
      s.autoSummary.isTreniItems = [];
    }
    for (let d = 1; d <= daysCount; d++) {
      if (!s.realDays[d]) s.realDays[d] = Core.createEmptyRealDay(d);
      if (!s.modelDays[d]) s.modelDays[d] = Core.createEmptyModelDay(d);
    }
    return s;
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY) || localStorage.getItem('tcdd_puantaj_4011_state_v1');
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object' && parsed.year && parsed.monthIndex !== undefined) {
          return normalizeStateDays(parsed);
        }
      }
    } catch (e) {
      console.warn('Kayıt okunamadı:', e);
    }
    return Core.createInitialState();
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
      const status = document.getElementById('saveStatus');
      if (status) {
        const now = new Date();
        status.textContent = `Son kayıt: ${Core.pad2(now.getHours())}:${Core.pad2(now.getMinutes())}:${Core.pad2(now.getSeconds())}`;
      }
    } catch (e) {
      console.warn('Kaydedilemedi:', e);
    }
  }

  function switchTab(tabId) {
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === tabId));
    document.querySelectorAll('.tab-panel').forEach(p => p.classList.toggle('active', p.id === tabId));
  }

  function rebuildModelFromRealPlan(notify) {
    const generated = Core.generateModelFromRealPlan(state);
    state.modelDays = generated.modelDays;
    state.manevraRows = generated.manevraRows;
    state.isTreniRows = generated.isTreniRows;
    lastGenMeta = generated.meta;
    saveState();
    renderSummaryAndAlerts();
    renderModelSection();
    if (notify) {
      showToast('4011 tablosu ve arka sayfa güncellendi.');
    }
  }

  function syncAutoInputsFromState() {
    const a = state.autoSummary || {};
    document.getElementById('autoTotalHours').value = a.totalHours ?? 196.5;
    document.getElementById('autoNightCount').value = a.nightCount ?? 0;
    document.getElementById('autoAmbarCount').value = a.ambarCount ?? 0;
    document.getElementById('autoSincanCount').value = a.sincanCount ?? 0;
    document.getElementById('autoAdfHours').value = a.adfHours ?? 0;
    document.getElementById('autoAnaikmalHours').value = a.anaikmalHours ?? 0;
    document.getElementById('autoRaykaynakHours').value = a.raykaynakHours ?? 0;
  }

  function bindProfileInputs() {
    const selMonth = document.getElementById('selMonth');
    selMonth.innerHTML = Core.MONTH_NAMES_TR
      .map((name, idx) => `<option value="${idx}">${name}</option>`)
      .join('');

    const syncProfileFields = () => {
      document.getElementById('inpAdSoyad').value = state.profile.adSoyad || '';
      document.getElementById('inpPersonelNo').value = state.profile.personelNo || '';
      document.getElementById('inpSicilNo').value = state.profile.sicilNo || '';
      document.getElementById('selMonth').value = String(state.monthIndex);
      document.getElementById('inpYear').value = String(state.year);
      document.getElementById('inpResmiTatil').value = String(state.resmiTatilGun || 0);
      document.getElementById('inpBolge').value = state.profile.bolge || '';
      document.getElementById('inpServis').value = state.profile.servis || '';
      document.getElementById('inpMudurluk').value = state.profile.mudurluk || '';
      document.getElementById('inpUnvan').value = state.profile.unvan || '';
      document.getElementById('selOverflowMode').value = state.overflowMode || 'auto';
      syncAutoInputsFromState();
    };

    syncProfileFields();

    const bindText = (id, key) => {
      document.getElementById(id).addEventListener('input', (e) => {
        state.profile[key] = e.target.value;
        saveState();
      });
    };
    bindText('inpAdSoyad', 'adSoyad');
    bindText('inpPersonelNo', 'personelNo');
    bindText('inpSicilNo', 'sicilNo');
    bindText('inpBolge', 'bolge');
    bindText('inpServis', 'servis');
    bindText('inpMudurluk', 'mudurluk');
    bindText('inpUnvan', 'unvan');

    const handlePeriodChange = () => {
      state.monthIndex = Number(document.getElementById('selMonth').value);
      state.year = Number(document.getElementById('inpYear').value) || new Date().getFullYear();
      state.resmiTatilGun = Math.max(0, Number(document.getElementById('inpResmiTatil').value) || 0);
      normalizeStateDays(state);
      saveState();
      renderAll();
    };

    document.getElementById('selMonth').addEventListener('change', handlePeriodChange);
    document.getElementById('inpYear').addEventListener('change', handlePeriodChange);
    document.getElementById('inpResmiTatil').addEventListener('input', () => {
      state.resmiTatilGun = Math.max(0, Number(document.getElementById('inpResmiTatil').value) || 0);
      saveState();
      renderSummaryAndAlerts();
    });

    document.getElementById('selOverflowMode').addEventListener('change', (e) => {
      state.overflowMode = e.target.value;
      rebuildModelFromRealPlan(true);
    });

    return syncProfileFields;
  }

  function renderAutoPreviewHint() {
    const a = state.autoSummary || {};
    const daysCount = Core.getDaysInMonth(Number(state.year), Number(state.monthIndex));
    const totalMin = Math.round((Number(a.totalHours) || 0) * 60);
    const realNights = Math.max(0, Math.trunc(Number(a.nightCount) || 0));
    const modelNights = realNights === 0 ? 0 : Math.ceil((realNights * 720) / 450);
    const nightMin = modelNights * 450;
    const nightDiffMin = nightMin - realNights * 720;
    const ambarCount = Math.max(0, Math.trunc(Number(a.ambarCount) || 0));
    const ambarMin = ambarCount * 540;
    const sincanCount = Math.max(0, Math.trunc(Number(a.sincanCount) || 0));
    const sincanMin = sincanCount * 600;

    let isTreniMin = 0;
    for (const it of a.isTreniItems || []) {
      const s = Core.parseTimeToMinutes(it.start || '08:00');
      const e = Core.parseTimeToMinutes(Core.computeIsTreniEndTime({ garDonus: it.garDonus || '18:00', addHalfHour: true }));
      if (s !== null && e !== null && e > s) isTreniMin += e - s;
    }

    const remDayMin = totalMin - isTreniMin - nightMin - ambarMin - sincanMin;
    const hintEl = document.getElementById('autoPreviewHint');

    if (remDayMin < 0) {
      hintEl.className = 'alert alert-error';
      hintEl.innerHTML = `<strong>Dikkat:</strong> Gece (${Core.formatDecimalHoursTR(nightMin / 60)}s) + Ambar (${Core.formatDecimalHoursTR(ambarMin / 60)}s) + Sincan Kursu (${Core.formatDecimalHoursTR(sincanMin / 60)}s) + İş Treni (${Core.formatDecimalHoursTR(isTreniMin / 60)}s) toplamı girilen toplam saati (${Core.formatDecimalHoursTR(totalMin / 60)}s) aşıyor.`;
      return;
    }

    const dayShifts = Core.splitDaytimeMinutes(remDayMin);
    const shiftSummary = dayShifts.length === 0
      ? '0 gün'
      : `${dayShifts.length} gün (${Core.formatDecimalHoursTR(remDayMin / 60)}s)`;

    const nightText = realNights === 0
      ? '0 gece'
      : `${realNights} gerçek gece → <strong>${modelNights} adet 23:00–07:00</strong> (${Core.formatDecimalHoursTR(nightMin / 60)}s fiili, ${Core.formatDecimalHoursTR(modelNights * 6.5)}s gece taz.)` +
        (nightDiffMin > 0 ? ` — <em>+${Core.formatDecimalHoursTR(nightDiffMin / 60)}s fark Gündüz günlerinden otomatik dengelenecek</em>` : '');

    hintEl.className = 'alert alert-info';
    hintEl.innerHTML = `
      <strong>Otomatik Plan Özeti (${daysCount} gün):</strong>
      Gece: ${nightText} &bull;
      Ambar: <strong>${ambarCount} gün</strong> (${Core.formatDecimalHoursTR(ambarMin / 60)}s + Akımtek) &bull;
      Sincan Kursu: <strong>${sincanCount} gün</strong> (${Core.formatDecimalHoursTR(sincanMin / 60)}s + arka 5s) &bull;
      İş Treni: <strong>${(a.isTreniItems || []).length} gün</strong> (${Core.formatDecimalHoursTR(isTreniMin / 60)}s) &bull;
      Kalan Gündüz (Gar Manevra): <strong>${shiftSummary}</strong>
    `;
  }

  function renderAutoIsTreniRows() {
    const tbody = document.getElementById('autoIsTreniBody');
    const daysCount = Core.getDaysInMonth(Number(state.year), Number(state.monthIndex));
    const items = (state.autoSummary && state.autoSummary.isTreniItems) || [];

    if (items.length === 0) {
      tbody.innerHTML = `<tr><td colspan="7" class="muted" style="text-align:center;">İş treni günü eklenmedi. Varsa "+ İş Treni Günü Ekle" butonunu kullanın.</td></tr>`;
      renderAutoPreviewHint();
      return;
    }

    tbody.innerHTML = items.map((item) => {
      const startStr = item.start || '08:00';
      const donusStr = item.garDonus || '18:00';
      const endStr = Core.computeIsTreniEndTime({ garDonus: donusStr, addHalfHour: true });
      const sMin = Core.parseTimeToMinutes(startStr);
      const eMin = Core.parseTimeToMinutes(endStr);
      const fiiliText = (sMin !== null && eMin !== null && eMin > sMin)
        ? Core.minutesToHHMM(eMin - sMin)
        : '-';

      return `
        <tr>
          <td><input type="number" class="inline-input auto-it-day" data-id="${escapeHtml(item.id)}" min="1" max="${daysCount}" value="${item.day}" style="width:62px;" /></td>
          <td><input type="time" class="inline-input time-input auto-it-start" data-id="${escapeHtml(item.id)}" value="${escapeHtml(startStr)}" /></td>
          <td><input type="time" class="inline-input time-input auto-it-donus" data-id="${escapeHtml(item.id)}" value="${escapeHtml(donusStr)}" /></td>
          <td><span class="badge badge-istreni">${endStr} (${fiiliText} fiili)</span></td>
          <td><input type="text" class="inline-input text-input-sm auto-it-trenno" data-id="${escapeHtml(item.id)}" value="${escapeHtml(item.trenNo || '')}" placeholder="23005" /></td>
          <td><input type="text" class="inline-input text-input-md auto-it-guzergah" data-id="${escapeHtml(item.id)}" value="${escapeHtml(item.guzergah || '')}" placeholder="Marşandiz-Esenkent" /></td>
          <td><button type="button" class="btn btn-danger-outline btn-sm auto-it-del" data-id="${escapeHtml(item.id)}">Sil</button></td>
        </tr>
      `;
    }).join('');

    renderAutoPreviewHint();
  }

  function renderSummaryAndAlerts() {
    const s = Core.calculateSummary(state);
    const kpiGrid = document.getElementById('kpiGrid');
    const overtimeClass = s.overtimeHours > 0 ? 'overtime-positive' : '';

    kpiGrid.innerHTML = `
      <div class="kpi highlight">
        <div class="kpi-label">Fiili Çalışma</div>
        <div class="kpi-value">${Core.formatDecimalHoursTR(s.totalFiiliHours)} sa</div>
        <div class="kpi-sub">1–16: ${Core.formatDecimalHoursTR(s.leftFiiliHours)} sa | 17–${s.daysCount}: ${Core.formatDecimalHoursTR(s.rightFiiliHours)} sa</div>
      </div>
      <div class="kpi">
        <div class="kpi-label">Aylık Zorunlu Saat</div>
        <div class="kpi-value">${Core.formatDecimalHoursTR(s.monthlyTargetHours)} sa</div>
        <div class="kpi-sub">7.5 × ${s.monthlyWorkingDays} gün (${s.sundayCount} Pazar hariç)</div>
      </div>
      <div class="kpi ${overtimeClass}">
        <div class="kpi-label">Fazla Mesai</div>
        <div class="kpi-value">${Core.formatDecimalHoursTR(s.overtimeHours)} sa</div>
        <div class="kpi-sub">${s.overtimeHours > 0 ? 'Aylık hedef aşıldı' : 'Fazla mesai yok'}</div>
      </div>
      <div class="kpi">
        <div class="kpi-label">Gece Çalışması</div>
        <div class="kpi-value">${Core.formatDecimalHoursTR(s.totalGeceHours)} sa</div>
        <div class="kpi-sub">1–16: ${Core.formatDecimalHoursTR(s.leftGeceHours)} sa | 17–${s.daysCount}: ${Core.formatDecimalHoursTR(s.rightGeceHours)} sa</div>
      </div>
      <div class="kpi">
        <div class="kpi-label">Manevra Tazminatı</div>
        <div class="kpi-value">${Core.formatDecimalHoursTR(s.manevraTotalHours)} sa</div>
        <div class="kpi-sub">Kendi: ${Core.formatDecimalHoursTR(s.manevraKendiHours)} sa | Başka: ${Core.formatDecimalHoursTR(s.manevraBaskaHours)} sa</div>
      </div>
      <div class="kpi">
        <div class="kpi-label">İş Treni Sayısı</div>
        <div class="kpi-value">${s.isTreniCount} adet</div>
        <div class="kpi-sub">M.5513 Ödenek Bonosu</div>
      </div>
    `;

    const warnings = Core.validateState(state);
    const alertsBox = document.getElementById('alertsBox');
    const items = [];

    if (lastGenMeta && lastGenMeta.unplacedMinutes > 0) {
      items.push({
        level: 'error',
        message: `Gece vardiyalarından artan ${Core.formatDecimalHoursTR(lastGenMeta.unplacedMinutes / 60)} saatlik süre, 6 günde 1 Dinlenme kuralı sebebiyle boş günlere sığdırılamadı. Sekme 2'den elle düzenleyebilirsiniz.`
      });
    }

    for (const w of warnings) {
      items.push(w);
    }

    if (items.length === 0) {
      alertsBox.innerHTML = `<div class="alert alert-success">Kurallar kontrol edildi: Ön sayfa ve arka sayfa tarihleri ile 6 günde 1 Dinlenme kuralı tamamen uyumlu.</div>`;
    } else {
      alertsBox.innerHTML = items
        .map(item => `<div class="alert alert-${item.level === 'error' ? 'error' : 'warning'}">${escapeHtml(item.message)}</div>`)
        .join('');
    }
  }

  function renderRealPlan() {
    const tbody = document.getElementById('realPlanBody');
    const daysCount = Core.getDaysInMonth(Number(state.year), Number(state.monthIndex));
    const rowsHtml = [];

    for (let d = 1; d <= daysCount; d++) {
      const r = state.realDays[d] || Core.createEmptyRealDay(d);
      const dow = Core.getDayOfWeek(state.year, state.monthIndex, d);
      const dayName = Core.DAY_NAMES_UPPER_TR[dow];
      const isWknd = dow === 0 || dow === 6;

      let detailHtml = '';
      if (r.type === 'gunduz') {
        const m = r.manevra || { enabled: false, istasyon: 'ADF', start: '10:00', end: '12:00', scope: 'kendi' };
        const isCustomStation = !Core.DEFAULT_MANEVRA_STATIONS.includes(m.istasyon);
        detailHtml = `
          <div class="detail-row">
            <span class="muted">08:00–19:00 (10s fiili)</span>
            <label style="display:inline-flex;align-items:center;gap:4px;font-weight:600;">
              <input type="checkbox" class="real-manevra-toggle" data-day="${d}" ${m.enabled ? 'checked' : ''} />
              Arka Sayfa Manevra
            </label>
            ${m.enabled ? `
              <select class="inline-select real-manevra-station" data-day="${d}">
                ${Core.DEFAULT_MANEVRA_STATIONS.map(st => `<option value="${st}" ${m.istasyon === st ? 'selected' : ''}>${st}</option>`).join('')}
                <option value="__custom__" ${isCustomStation ? 'selected' : ''}>Diğer...</option>
              </select>
              ${isCustomStation ? `<input type="text" class="inline-input text-input-sm real-manevra-custom" data-day="${d}" value="${escapeHtml(m.istasyon)}" placeholder="İstasyon adı" />` : ''}
              <input type="time" class="inline-input time-input real-manevra-start" data-day="${d}" value="${escapeHtml(m.start || '10:00')}" />
              <span>–</span>
              <input type="time" class="inline-input time-input real-manevra-end" data-day="${d}" value="${escapeHtml(m.end || '12:00')}" />
              <select class="inline-select real-manevra-scope" data-day="${d}">
                <option value="kendi" ${m.scope !== 'baska' ? 'selected' : ''}>Kendi Merk.</option>
                <option value="baska" ${m.scope === 'baska' ? 'selected' : ''}>Başka Merk.</option>
              </select>
            ` : ''}
          </div>
        `;
      } else if (r.type === 'ambar') {
        const m = r.manevra || { start: '10:00', end: '12:00' };
        detailHtml = `
          <div class="detail-row">
            <span class="badge badge-ambar">Ambar (08:00–18:00 / 9s)</span>
            <span class="muted">Arka sayfa: <strong>Akımtek</strong></span>
            <input type="time" class="inline-input time-input real-manevra-start" data-day="${d}" value="${escapeHtml(m.start || '10:00')}" />
            <span>–</span>
            <input type="time" class="inline-input time-input real-manevra-end" data-day="${d}" value="${escapeHtml(m.end || '12:00')}" />
          </div>
        `;
      } else if (r.type === 'gece') {
        detailHtml = `
          <div class="detail-row">
            <span class="badge badge-gece">Gerçek Gece (18:00–08:00)</span>
            <span class="muted">4011: ${d}.${state.monthIndex + 1} (23:00–00:00) + ${d + 1 <= daysCount ? `${d + 1}.${state.monthIndex + 1} (00:00–07:00)` : 'ertesi ay'} &bull; +4.30s aktarılır</span>
          </div>
        `;
      } else if (r.type === 'istreni') {
        const it = r.isTreni || { start: '08:00', garDonus: '18:00', addHalfHour: true, trenNo: '', guzergah: 'Marşandiz-Esenkent' };
        const finalEnd = Core.computeIsTreniEndTime({ garDonus: it.garDonus, addHalfHour: true });
        const startMin = Core.parseTimeToMinutes(it.start || '08:00') || 480;
        const endMin = Core.parseTimeToMinutes(finalEnd) || 1110;
        const fiiliStr = Core.minutesToHHMM(Math.max(0, endMin - startMin));
        detailHtml = `
          <div class="detail-row">
            <span class="badge badge-istreni">İş Treni (${fiiliStr} fiili)</span>
            <label class="muted">Başl:</label>
            <input type="time" class="inline-input time-input real-it-start" data-day="${d}" value="${escapeHtml(it.start || '08:00')}" />
            <label class="muted">Gar Dönüş:</label>
            <input type="time" class="inline-input time-input real-it-donus" data-day="${d}" value="${escapeHtml(it.garDonus || '18:00')}" />
            <span class="muted">Bitiş (+0:30): <strong>${finalEnd}</strong></span>
            <input type="text" class="inline-input text-input-sm real-it-trenno" data-day="${d}" value="${escapeHtml(it.trenNo || '')}" placeholder="Tren No" />
            <input type="text" class="inline-input text-input-md real-it-guzergah" data-day="${d}" value="${escapeHtml(it.guzergah || '')}" placeholder="Güzergah" />
          </div>
        `;
      } else if (r.type === 'dinlenme') {
        detailHtml = `<span class="muted">Haftalık / Vardiya Dinlenme Günü</span>`;
      } else {
        detailHtml = `<span class="muted">Boş (Dinlenme sayılır)</span>`;
      }

      const pills = [
        { type: 'gunduz', label: 'Gündüz (10s)' },
        { type: 'ambar', label: 'Ambar (9s)' },
        { type: 'sincan', label: 'Sincan Kursu (10s)' },
        { type: 'gece', label: 'Gece (18-08)' },
        { type: 'istreni', label: 'İş Treni' },
        { type: 'dinlenme', label: 'Dinlenme' },
        { type: 'empty', label: 'Boş' }
      ].map(p => `<button type="button" class="pill ${r.type === p.type ? 'active' : ''}" data-day="${d}" data-type="${p.type}">${p.label}</button>`).join('');

      rowsHtml.push(`
        <tr class="${isWknd ? 'is-weekend' : ''} ${r.type === 'dinlenme' ? 'is-dinlenme' : ''}">
          <td class="date-cell">
            ${Core.formatDateTR(state.year, state.monthIndex, d, false)}
            <span class="badge badge-weekend">${dayName}</span>
          </td>
          <td><div class="type-pills">${pills}</div></td>
          <td>${detailHtml}</td>
        </tr>
      `);
    }

    tbody.innerHTML = rowsHtml.join('');
  }

  function renderModelSection() {
    const daysCount = Core.getDaysInMonth(Number(state.year), Number(state.monthIndex));
    const summary = Core.calculateSummary(state);

    document.getElementById('modelSubtotals').textContent =
      `Sol (1–16): ${Core.formatDecimalHoursTR(summary.leftFiiliHours)}s Fiili / ${Core.formatDecimalHoursTR(summary.leftGeceHours)}s Gece  |  ` +
      `Sağ (17–${daysCount}): ${Core.formatDecimalHoursTR(summary.rightFiiliHours)}s Fiili / ${Core.formatDecimalHoursTR(summary.rightGeceHours)}s Gece`;

    const buildRows = (fromDay, toDay) => {
      const html = [];
      for (let d = fromDay; d <= toDay; d++) {
        const mDay = state.modelDays[d] || Core.createEmptyModelDay(d);
        const wknd = Core.getWeekendLabel(state.year, state.monthIndex, d);
        let dayFiili = 0;
        let dayGece = 0;
        if (!mDay.isDinlenme) {
          for (const seg of mDay.segments || []) {
            const metrics = Core.computeSegmentMetrics(seg);
            dayFiili += metrics.fiiliMin;
            dayGece += metrics.geceMin;
          }
        }

        let segHtml = '';
        if (mDay.isDinlenme) {
          segHtml = `<em class="muted">Dinlenme</em>`;
        } else {
          const segs = mDay.segments || [];
          segHtml = segs.map((seg, idx) => `
            <div class="seg-line">
              <input type="time" class="m-seg-start" data-day="${d}" data-idx="${idx}" value="${escapeHtml(seg.start)}" />
              <span>-</span>
              <input type="time" class="m-seg-end" data-day="${d}" data-idx="${idx}" value="${escapeHtml(seg.end)}" />
              <input type="number" class="m-seg-break" data-day="${d}" data-idx="${idx}" min="0" max="240" step="15" value="${Number(seg.breakMin) || 0}" title="Mola (dk)" />
              <label title="Gece çalışması (20:00-06:00)" style="font-size:11px;display:inline-flex;align-items:center;gap:2px;">
                <input type="checkbox" class="m-seg-night" data-day="${d}" data-idx="${idx}" ${seg.isNight ? 'checked' : ''} />G
              </label>
              <button type="button" class="btn btn-outline btn-sm m-seg-del" data-day="${d}" data-idx="${idx}" title="Sil" style="padding:1px 5px;">×</button>
            </div>
          `).join('');
          if (segs.length < 2) {
            segHtml += `<button type="button" class="btn btn-outline btn-sm m-seg-add" data-day="${d}" style="padding:1px 7px;font-size:11px;">+ Saat Ekle</button>`;
          }
        }

        html.push(`
          <tr class="${wknd ? 'is-weekend' : ''}">
            <td class="date-cell" style="font-size:11.5px;">
              ${Core.formatDateTR(state.year, state.monthIndex, d, true)}
              ${wknd ? `<div style="font-size:9.5px;color:#475569;">${wknd}</div>` : ''}
            </td>
            <td><input type="text" class="m-gorev" data-day="${d}" value="${escapeHtml(mDay.verilenGorev || '')}" placeholder="-" /></td>
            <td><input type="checkbox" class="m-dinlenme" data-day="${d}" ${mDay.isDinlenme ? 'checked' : ''} /></td>
            <td>${segHtml}</td>
            <td style="font-weight:700;">${mDay.isDinlenme || dayFiili === 0 ? '-' : Core.minutesToHHMM(dayFiili)}</td>
            <td>${mDay.isDinlenme || dayGece === 0 ? '-' : Core.minutesToHHMM(dayGece)}</td>
          </tr>
        `);
      }
      return html.join('');
    };

    document.getElementById('modelLeftBody').innerHTML = buildRows(1, 16);
    document.getElementById('modelRightBody').innerHTML = buildRows(17, daysCount);

    const manevraBody = document.getElementById('backManevraBody');
    const manevraRows = (state.manevraRows || []).slice().sort((a, b) => a.day - b.day);
    manevraBody.innerHTML = manevraRows.length === 0
      ? `<tr><td colspan="7" class="muted" style="text-align:center;">Henüz manevra kaydı yok.</td></tr>`
      : manevraRows.map((row) => {
        const sMin = Core.parseTimeToMinutes(row.start);
        const eMin = Core.parseTimeToMinutes(row.end);
        const dur = (sMin !== null && eMin !== null && eMin > sMin) ? Core.minutesToHHMM(eMin - sMin) : '-';
        return `
          <tr>
            <td><input type="number" class="inline-input bm-day" data-id="${escapeHtml(row.id)}" min="1" max="${daysCount}" value="${row.day}" style="width:56px;" /></td>
            <td><input type="text" class="inline-input bm-istasyon" data-id="${escapeHtml(row.id)}" value="${escapeHtml(row.istasyon)}" style="width:110px;" /></td>
            <td><input type="time" class="inline-input bm-start" data-id="${escapeHtml(row.id)}" value="${escapeHtml(row.start)}" style="width:82px;" /></td>
            <td><input type="time" class="inline-input bm-end" data-id="${escapeHtml(row.id)}" value="${escapeHtml(row.end)}" style="width:82px;" /></td>
            <td>
              <select class="inline-select bm-scope" data-id="${escapeHtml(row.id)}">
                <option value="kendi" ${row.scope !== 'baska' ? 'selected' : ''}>Kendi</option>
                <option value="baska" ${row.scope === 'baska' ? 'selected' : ''}>Başka</option>
              </select>
            </td>
            <td><strong>${dur}</strong></td>
            <td><button type="button" class="btn btn-danger-outline btn-sm bm-del" data-id="${escapeHtml(row.id)}">Sil</button></td>
          </tr>
        `;
      }).join('');

    const itBody = document.getElementById('backIsTreniBody');
    const itRows = (state.isTreniRows || []).slice().sort((a, b) => a.day - b.day);
    itBody.innerHTML = itRows.length === 0
      ? `<tr><td colspan="4" class="muted" style="text-align:center;">Henüz iş treni kaydı yok.</td></tr>`
      : itRows.map((row) => `
        <tr>
          <td><input type="number" class="inline-input bit-day" data-id="${escapeHtml(row.id)}" min="1" max="${daysCount}" value="${row.day}" style="width:58px;" /></td>
          <td><input type="text" class="inline-input bit-no" data-id="${escapeHtml(row.id)}" value="${escapeHtml(row.trenNo)}" placeholder="23005" style="width:92px;" /></td>
          <td><input type="text" class="inline-input bit-guz" data-id="${escapeHtml(row.id)}" value="${escapeHtml(row.guzergah)}" placeholder="Marşandiz-Esenkent" style="width:180px;" /></td>
          <td><button type="button" class="btn btn-danger-outline btn-sm bit-del" data-id="${escapeHtml(row.id)}">Sil</button></td>
        </tr>
      `).join('');
  }

  function renderAll() {
    renderSummaryAndAlerts();
    renderAutoIsTreniRows();
    renderRealPlan();
    renderModelSection();
  }

  function runAutoGenerate(andDownload) {
    const res = Core.generateAutoScheduleFromSummary(state, state.autoSummary);
    if (res.error) {
      alert(res.error);
      return false;
    }
    state.modelDays = res.modelDays;
    state.realDays = res.realDays;
    state.manevraRows = res.manevraRows;
    state.isTreniRows = res.isTreniRows;
    lastGenMeta = null;
    saveState();
    renderAll();

    if (andDownload) {
      ExcelExporter.downloadExcel(state).then(fileName => {
        showToast(`Otomatik oluşturuldu ve indirildi: ${fileName}`);
      }).catch(err => {
        alert('Excel hatası: ' + err.message);
      });
    } else {
      switchTab('tab-model');
      showToast('4011 tablosu ve arka sayfa otomatik oluşturuldu!');
    }
    return true;
  }

  function setupEventListeners(syncProfileFields) {
    document.querySelectorAll('.tab-btn').forEach(btn => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    // Sekme 1: Özet Giriş (Hızlı Otomatik Oluştur)
    const bindAutoNum = (id, key, isFloat) => {
      document.getElementById(id).addEventListener('input', (e) => {
        const val = isFloat ? parseFloat(e.target.value) : parseInt(e.target.value, 10);
        state.autoSummary[key] = isNaN(val) ? 0 : Math.max(0, val);
        saveState();
        renderAutoPreviewHint();
      });
    };
    bindAutoNum('autoTotalHours', 'totalHours', true);
    bindAutoNum('autoNightCount', 'nightCount', false);
    bindAutoNum('autoAmbarCount', 'ambarCount', false);
    bindAutoNum('autoSincanCount', 'sincanCount', false);
    bindAutoNum('autoAdfHours', 'adfHours', true);
    bindAutoNum('autoAnaikmalHours', 'anaikmalHours', true);
    bindAutoNum('autoRaykaynakHours', 'raykaynakHours', true);

    document.getElementById('btnAddAutoIsTreni').addEventListener('click', () => {
      const daysCount = Core.getDaysInMonth(Number(state.year), Number(state.monthIndex));
      const used = new Set((state.autoSummary.isTreniItems || []).map(x => Number(x.day)));
      let nextDay = 1;
      while (used.has(nextDay) && nextDay < daysCount) nextDay++;
      state.autoSummary.isTreniItems.push({
        id: `ait-${Date.now()}`,
        day: nextDay,
        start: '08:00',
        garDonus: '18:00',
        trenNo: '23005',
        guzergah: 'Marşandiz-Esenkent'
      });
      saveState();
      renderAutoIsTreniRows();
    });

    const autoItBody = document.getElementById('autoIsTreniBody');
    autoItBody.addEventListener('change', (e) => {
      const t = e.target;
      const item = (state.autoSummary.isTreniItems || []).find(x => x.id === t.dataset.id);
      if (!item) return;
      if (t.classList.contains('auto-it-day')) item.day = Number(t.value) || 1;
      if (t.classList.contains('auto-it-start')) item.start = t.value || '08:00';
      if (t.classList.contains('auto-it-donus')) item.garDonus = t.value || '18:00';
      saveState();
      renderAutoIsTreniRows();
    });

    autoItBody.addEventListener('input', (e) => {
      const t = e.target;
      const item = (state.autoSummary.isTreniItems || []).find(x => x.id === t.dataset.id);
      if (!item) return;
      if (t.classList.contains('auto-it-trenno')) item.trenNo = t.value;
      if (t.classList.contains('auto-it-guzergah')) item.guzergah = t.value;
      saveState();
    });

    autoItBody.addEventListener('click', (e) => {
      const btn = e.target.closest('.auto-it-del');
      if (!btn) return;
      state.autoSummary.isTreniItems = state.autoSummary.isTreniItems.filter(x => x.id !== btn.dataset.id);
      saveState();
      renderAutoIsTreniRows();
    });

    document.getElementById('btnGenerateAuto').addEventListener('click', () => runAutoGenerate(false));
    document.getElementById('btnGenerateAndDownload').addEventListener('click', () => runAutoGenerate(true));

    // Sekme 3: Günlük Takvim
    const realBody = document.getElementById('realPlanBody');
    realBody.addEventListener('click', (e) => {
      const pill = e.target.closest('.pill');
      if (!pill) return;
      const day = Number(pill.dataset.day);
      const type = pill.dataset.type;
      state.realDays[day].type = type;
      if (type === 'ambar') {
        state.realDays[day].manevra.istasyon = 'Akımtek';
        if (!state.realDays[day].manevra.start) state.realDays[day].manevra.start = '10:00';
        if (!state.realDays[day].manevra.end) state.realDays[day].manevra.end = '12:00';
      }
      renderRealPlan();
      rebuildModelFromRealPlan(false);
    });

    realBody.addEventListener('change', (e) => {
      const t = e.target;
      const day = Number(t.dataset.day);
      if (!day) return;
      const r = state.realDays[day];

      if (t.classList.contains('real-manevra-toggle')) {
        r.manevra.enabled = t.checked;
        if (t.checked && (!r.manevra.istasyon || r.manevra.istasyon === 'Akımtek')) {
          r.manevra.istasyon = 'ADF';
        }
        renderRealPlan();
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-manevra-station')) {
        r.manevra.istasyon = t.value === '__custom__' ? '' : t.value;
        renderRealPlan();
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-manevra-scope')) {
        r.manevra.scope = t.value;
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-manevra-start')) {
        r.manevra.start = t.value;
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-manevra-end')) {
        r.manevra.end = t.value;
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-it-start')) {
        r.isTreni.start = t.value;
        renderRealPlan();
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-it-donus')) {
        r.isTreni.garDonus = t.value;
        r.isTreni.addHalfHour = true;
        renderRealPlan();
        rebuildModelFromRealPlan(false);
      }
    });

    realBody.addEventListener('input', (e) => {
      const t = e.target;
      const day = Number(t.dataset.day);
      if (!day) return;
      const r = state.realDays[day];

      if (t.classList.contains('real-manevra-custom')) {
        r.manevra.istasyon = t.value;
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-it-trenno')) {
        r.isTreni.trenNo = t.value;
        rebuildModelFromRealPlan(false);
      } else if (t.classList.contains('real-it-guzergah')) {
        r.isTreni.guzergah = t.value;
        rebuildModelFromRealPlan(false);
      }
    });

    // Sekme 2: 4011 elle düzenleme
    const tabModel = document.getElementById('tab-model');
    tabModel.addEventListener('change', (e) => {
      const t = e.target;
      const day = Number(t.dataset.day);
      const idx = Number(t.dataset.idx);

      if (t.classList.contains('m-dinlenme')) {
        state.modelDays[day].isDinlenme = t.checked;
        if (t.checked) state.modelDays[day].verilenGorev = '';
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.classList.contains('m-seg-start')) {
        state.modelDays[day].segments[idx].start = t.value;
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.classList.contains('m-seg-end')) {
        state.modelDays[day].segments[idx].end = t.value;
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.classList.contains('m-seg-break')) {
        state.modelDays[day].segments[idx].breakMin = Number(t.value) || 0;
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.classList.contains('m-seg-night')) {
        state.modelDays[day].segments[idx].isNight = t.checked;
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.dataset.id) {
        const id = t.dataset.id;
        if (t.classList.contains('bm-day') || t.classList.contains('bm-start') || t.classList.contains('bm-end') || t.classList.contains('bm-scope')) {
          const row = state.manevraRows.find(r => r.id === id);
          if (!row) return;
          if (t.classList.contains('bm-day')) row.day = Number(t.value) || 1;
          if (t.classList.contains('bm-start')) row.start = t.value;
          if (t.classList.contains('bm-end')) row.end = t.value;
          if (t.classList.contains('bm-scope')) row.scope = t.value;
          saveState();
          renderSummaryAndAlerts();
          renderModelSection();
        } else if (t.classList.contains('bit-day')) {
          const row = state.isTreniRows.find(r => r.id === id);
          if (row) {
            row.day = Number(t.value) || 1;
            saveState();
            renderSummaryAndAlerts();
            renderModelSection();
          }
        }
      }
    });

    tabModel.addEventListener('input', (e) => {
      const t = e.target;
      if (t.classList.contains('m-gorev')) {
        const day = Number(t.dataset.day);
        state.modelDays[day].verilenGorev = t.value;
        saveState();
        renderSummaryAndAlerts();
      } else if (t.classList.contains('bm-istasyon')) {
        const row = state.manevraRows.find(r => r.id === t.dataset.id);
        if (row) {
          row.istasyon = t.value;
          saveState();
          renderSummaryAndAlerts();
        }
      } else if (t.classList.contains('bit-no')) {
        const row = state.isTreniRows.find(r => r.id === t.dataset.id);
        if (row) {
          row.trenNo = t.value;
          saveState();
        }
      } else if (t.classList.contains('bit-guz')) {
        const row = state.isTreniRows.find(r => r.id === t.dataset.id);
        if (row) {
          row.guzergah = t.value;
          saveState();
        }
      }
    });

    tabModel.addEventListener('click', (e) => {
      const t = e.target;
      if (t.classList.contains('m-seg-add')) {
        const day = Number(t.dataset.day);
        state.modelDays[day].isDinlenme = false;
        state.modelDays[day].segments.push(Core.createShiftSegment('gunduz'));
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.classList.contains('m-seg-del')) {
        const day = Number(t.dataset.day);
        const idx = Number(t.dataset.idx);
        state.modelDays[day].segments.splice(idx, 1);
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.classList.contains('bm-del')) {
        state.manevraRows = state.manevraRows.filter(r => r.id !== t.dataset.id);
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      } else if (t.classList.contains('bit-del')) {
        state.isTreniRows = state.isTreniRows.filter(r => r.id !== t.dataset.id);
        saveState();
        renderSummaryAndAlerts();
        renderModelSection();
      }
    });

    document.getElementById('btnAddManevra').addEventListener('click', () => {
      state.manevraRows.push({
        id: `m-${Date.now()}`,
        day: 1,
        istasyon: 'ADF',
        start: '10:00',
        end: '12:00',
        scope: 'kendi'
      });
      saveState();
      renderSummaryAndAlerts();
      renderModelSection();
    });

    document.getElementById('btnAddIsTreni').addEventListener('click', () => {
      state.isTreniRows.push({
        id: `it-${Date.now()}`,
        day: 1,
        trenNo: '23005',
        guzergah: 'Marşandiz-Esenkent'
      });
      saveState();
      renderSummaryAndAlerts();
      renderModelSection();
    });

    document.getElementById('btnRebuildModel').addEventListener('click', () => {
      rebuildModelFromRealPlan(true);
    });

    // Üst aksiyonlar
    document.getElementById('btnLoadSample').addEventListener('click', () => {
      state = Core.getNovemberPhotoSample();
      lastGenMeta = null;
      saveState();
      syncProfileFields();
      renderAll();
      showToast('Fotoğraftaki Kasım örneği yüklendi.');
    });

    document.getElementById('btnResetMonth').addEventListener('click', () => {
      if (!confirm('Bu aya ait tüm girişler temizlensin mi? (Personel bilgileriniz korunur)')) return;
      const fresh = Core.createInitialState(state.year, state.monthIndex);
      fresh.profile = { ...state.profile };
      state = fresh;
      lastGenMeta = null;
      saveState();
      syncProfileFields();
      renderAll();
      showToast('Ay temizlendi.');
    });

    document.getElementById('btnDownloadExcel').addEventListener('click', async () => {
      try {
        const fileName = await ExcelExporter.downloadExcel(state);
        showToast(`Excel indirildi: ${fileName}`);
      } catch (err) {
        console.error(err);
        alert('Excel oluşturulurken hata oluştu: ' + err.message);
      }
    });

    // Yedekleme
    document.getElementById('btnExportJson').addEventListener('click', () => {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `puantaj_yedek_${state.year}_${state.monthIndex + 1}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      showToast('JSON yedeği indirildi.');
    });

    document.getElementById('inpImportJson').addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        try {
          const imported = JSON.parse(reader.result);
          if (!imported || !imported.realDays || !imported.modelDays) {
            throw new Error('Geçersiz yedek dosyası.');
          }
          state = normalizeStateDays(imported);
          saveState();
          syncProfileFields();
          renderAll();
          showToast('Yedek başarıyla yüklendi.');
        } catch (err) {
          alert('Yedek yüklenemedi: ' + err.message);
        }
      };
      reader.readAsText(file);
      e.target.value = '';
    });

    document.getElementById('btnHardReset').addEventListener('click', () => {
      if (!confirm('Tarayıcıdaki tüm kayıtlı veriler silinecek. Emin misiniz?')) return;
      localStorage.removeItem(STORAGE_KEY);
      localStorage.removeItem('tcdd_puantaj_4011_state_v1');
      state = Core.createInitialState();
      lastGenMeta = null;
      syncProfileFields();
      renderAll();
      showToast('Tüm veriler sıfırlandı.');
    });
  }

  document.addEventListener('DOMContentLoaded', () => {
    const syncProfileFields = bindProfileInputs();
    setupEventListeners(syncProfileFields);
    renderAll();
  });
})();
