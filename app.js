/* ============================================================
   Telegram Mini App — Калькулятор компенсации
   Business logic & reactive calculations
   ============================================================ */

(function () {
  'use strict';

  // ── Telegram Web App Integration ──
  const tg = window.Telegram?.WebApp;
  if (tg) {
    tg.ready();
    tg.expand();
  }

  // ── Analytics / Logging ──
  const LOG_URL = new URLSearchParams(window.location.search).get('log');

  function getTgUser() {
    const u = tg?.initDataUnsafe?.user;
    if (!u) return { userName: 'Аноним', userId: 0, username: '' };
    return {
      userName: [u.first_name, u.last_name].filter(Boolean).join(' ') || '?',
      userId: u.id || 0,
      username: u.username || ''
    };
  }

  function sendLog(data) {
    if (!LOG_URL) return;
    try {
      fetch(LOG_URL + '/log', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ ...getTgUser(), ...data })
      }).catch(() => {});
    } catch (e) { /* silent */ }
  }

  // Log app open
  sendLog({ action: 'open' });

  // ── Theme Toggle ──
  const THEMES = {
    dark:  { bg: '#0a0e17', name: 'dark' },
    light: { bg: '#f0f2f5', name: 'light' }
  };

  function getInitialTheme() {
    const saved = localStorage.getItem('app-theme');
    if (saved) return saved;
    // Respect Telegram's color scheme if available
    if (tg?.colorScheme) return tg.colorScheme;
    return 'dark';
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem('app-theme', theme);
    
    const colors = THEMES[theme];
    if (tg) {
      try {
        tg.setHeaderColor(colors.bg);
        tg.setBackgroundColor(colors.bg);
      } catch (e) { /* ignore */ }
    }
    // Update meta theme-color
    const meta = document.querySelector('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', colors.bg);
  }

  // Apply initial theme
  applyTheme(getInitialTheme());

  // Toggle button
  document.getElementById('themeToggle').addEventListener('click', () => {
    const current = document.documentElement.getAttribute('data-theme') || 'dark';
    const next = current === 'dark' ? 'light' : 'dark';
    applyTheme(next);
    
    if (tg?.HapticFeedback) {
      tg.HapticFeedback.impactOccurred('light');
    }
  });

  // ── Baseline defaults (from Excel row 2, columns A/B/C) ──
  const DEFAULTS = {
    baseOil: 48,
    baseTrash: 3,
    baseMoisture: 8,
    coefficient: 0.815
  };

  // ── DOM References ──
  const inputs = {
    // Baseline settings
    baseOil:      document.getElementById('baseOil'),
    baseTrash:    document.getElementById('baseTrash'),
    baseMoisture: document.getElementById('baseMoisture'),

    // Manager inputs
    oilActual:     document.getElementById('oilActual'),
    trashActual:   document.getElementById('trashActual'),
    moistureActual:document.getElementById('moistureActual'),
    contractPrice: document.getElementById('contractPrice'),
    farmerPrice:   document.getElementById('farmerPrice'),
    profitDeclared:document.getElementById('profitDeclared'),
    weight:        document.getElementById('weight'),
    weightAccepted:document.getElementById('weightAccepted')
  };

  const results = {
    statusBanner:   document.getElementById('statusBanner'),
    statusLabel:    document.getElementById('statusLabel'),
    statusText:     document.getElementById('statusText'),
    totalCard:      document.getElementById('totalCard'),
    totalValue:     document.getElementById('totalValue'),
    factoryPrice:   document.getElementById('resultFactoryPrice'),
    profitActual:   document.getElementById('resultProfitActual'),
    compensationTn: document.getElementById('resultCompensationTn'),
    compensationQuality: document.getElementById('resultCompensationQuality'),
    compensationWeight:  document.getElementById('resultCompensationWeight'),
    resultsContent: document.getElementById('resultsContent'),
    resultsEmpty:   document.getElementById('resultsEmpty')
  };

  // ── Settings toggle ──
  const settingsToggle = document.getElementById('settingsToggle');
  const settingsPanel = document.getElementById('settingsPanel');

  settingsToggle.addEventListener('click', () => {
    const isOpen = settingsPanel.dataset.open === 'true';
    settingsPanel.dataset.open = !isOpen;
    settingsToggle.setAttribute('aria-expanded', !isOpen);
  });

  // ── Format numbers nicely ──
  function formatNumber(value, decimals = 2) {
    if (value === null || value === undefined || isNaN(value)) return '—';
    
    const formatted = Math.abs(value).toFixed(decimals);
    // Add thousand separators
    const parts = formatted.split('.');
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
    
    const sign = value < 0 ? '-' : '';
    return sign + parts.join('.');
  }

  function formatCurrency(value) {
    if (value === null || value === undefined || isNaN(value)) return '—';
    return formatNumber(value, 2) + ' грн';
  }

  // ── Get numeric value from input ──
  function getVal(input) {
    const v = parseFloat(input.value);
    return isNaN(v) ? null : v;
  }

  // ── Check if we have enough data to calculate ──
  function hasMinimumData() {
    return (
      getVal(inputs.oilActual) !== null &&
      getVal(inputs.contractPrice) !== null &&
      getVal(inputs.farmerPrice) !== null
    );
  }

  // ── Core calculation (Excel formulas) ──
  function calculate() {
    // Get baseline values
    const baseOil      = getVal(inputs.baseOil) ?? DEFAULTS.baseOil;
    const baseTrash    = getVal(inputs.baseTrash) ?? DEFAULTS.baseTrash;
    const baseMoisture = getVal(inputs.baseMoisture) ?? DEFAULTS.baseMoisture;

    // Get input values
    const D = getVal(inputs.oilActual);       // Масло принятое
    const E = getVal(inputs.trashActual);     // Сор принятый
    const F = getVal(inputs.moistureActual);  // Влага принятая
    const G = getVal(inputs.contractPrice);   // Цена контракта
    const I = getVal(inputs.farmerPrice);     // Цена фермера
    const J = getVal(inputs.profitDeclared);  // Заявленная рентабельность %
    const N = getVal(inputs.weight);          // Вес, тн
    const P = getVal(inputs.weightAccepted);  // Вес принятый, тн

    // If not enough data, show empty state
    if (!hasMinimumData()) {
      showEmpty();
      return;
    }

    // ── H: Цена на заводе ──
    // H = G × (1 + (D - baseOil) × 1% - MAX(0, E - baseTrash) × 1% - MAX(0, F - baseMoisture) × 1%)
    const dOil = D !== null ? (D - baseOil) * 0.01 : 0;
    const dTrash = E !== null ? Math.max(0, E - baseTrash) * 0.01 : 0;
    const dMoist = F !== null ? Math.max(0, F - baseMoisture) * 0.01 : 0;
    const H = G * (1 + dOil - dTrash - dMoist);

    // ── K: Фактическая рентабельность % ──
    // K = ((H × 0.815) - I) / H × 100
    const K = H !== 0 ? ((H * DEFAULTS.coefficient) - I) / H * 100 : 0;

    // ── L: Компенсация за тн, грн ──
    // L = (J - K) / 100 × H
    const L = J !== null ? (J - K) / 100 * H : null;

    // ── M: Кто кому должен ──
    let M = '';
    let statusType = 'empty';
    if (L !== null) {
      if (L > 0.005) {
        M = 'Фермер должен нам';
        statusType = 'positive';
      } else if (L < -0.005) {
        M = 'Мы должны фермеру';
        statusType = 'negative';
      } else {
        M = 'Расчёт закрыт';
        statusType = 'neutral';
      }
    }

    // ── O: Итого компенсация масло/сор/влага ──
    // O = -(N × L)
    const O = (N !== null && L !== null) ? -(N * L) : null;

    // ── Q: Компенсация вес ──
    // Q = (P - N) × I
    const Q = (P !== null && N !== null) ? (P - N) * I : null;

    // ── R: Итого компенсация ──
    // R = O + Q
    let R = null;
    if (O !== null && Q !== null) {
      R = O + Q;
    } else if (O !== null) {
      R = O;
    } else if (Q !== null) {
      R = Q;
    }

    // ── Update UI ──
    showResults({
      H, K, L, M, O, Q, R, statusType
    });
  }

  // ── Show empty state ──
  function showEmpty() {
    results.resultsContent.style.display = 'none';
    results.resultsEmpty.style.display = 'flex';
  }

  // ── Show results ──
  function showResults(data) {
    const { H, K, L, M, O, Q, R, statusType } = data;

    results.resultsEmpty.style.display = 'none';
    results.resultsContent.style.display = 'flex';

    // Status banner
    results.statusBanner.className = 'status-banner status-banner--' + statusType;
    results.statusLabel.textContent = 'Статус расчёта';
    results.statusText.textContent = M || '—';

    // Total card
    if (R !== null) {
      results.totalValue.textContent = formatNumber(R, 2);
      results.totalValue.className = 'total-card__value' + 
        (R > 0 ? ' total-card__value--positive' : R < 0 ? ' total-card__value--negative' : '');
    } else {
      results.totalValue.textContent = '—';
      results.totalValue.className = 'total-card__value';
    }

    // Detail items
    results.factoryPrice.textContent = formatNumber(H, 2);
    
    results.profitActual.textContent = formatNumber(K, 2) + '%';
    results.profitActual.className = 'detail-item__value' + 
      (K >= 0 ? ' detail-item__value--positive' : ' detail-item__value--negative');

    if (L !== null) {
      results.compensationTn.textContent = formatNumber(L, 2);
      results.compensationTn.className = 'detail-item__value' + 
        (L > 0 ? ' detail-item__value--negative' : L < 0 ? ' detail-item__value--positive' : '');
    } else {
      results.compensationTn.textContent = '—';
      results.compensationTn.className = 'detail-item__value';
    }

    results.compensationQuality.textContent = O !== null ? formatNumber(O, 2) : '—';
    results.compensationWeight.textContent = Q !== null ? formatNumber(Q, 2) : '—';

    // Re-trigger animation
    results.resultsContent.querySelectorAll('.animate-in').forEach(el => {
      el.style.animation = 'none';
      el.offsetHeight; // force reflow
      el.style.animation = '';
    });
  }

  // ── Bind inputs to recalculate ──
  let calcLogTimer = null;
  Object.values(inputs).forEach(input => {
    if (input) {
      input.addEventListener('input', () => {
        calculate();
        // Debounce log: send only after 2s pause
        clearTimeout(calcLogTimer);
        calcLogTimer = setTimeout(() => {
          if (!hasMinimumData()) return;
          sendLog({
            action: 'calculate',
            oil: getVal(inputs.oilActual),
            trash: getVal(inputs.trashActual),
            moisture: getVal(inputs.moistureActual),
            contractPrice: getVal(inputs.contractPrice),
            farmerPrice: getVal(inputs.farmerPrice),
            profitDeclared: getVal(inputs.profitDeclared),
            profitActual: results.profitActual.textContent,
            weight: getVal(inputs.weight),
            weightAccepted: getVal(inputs.weightAccepted),
            status: results.statusText.textContent,
            total: results.totalValue.textContent
          });
        }, 2000);
      });
    }
  });

  // ── Clear button ──
  document.getElementById('btnClear').addEventListener('click', () => {
    // Clear only manager inputs, not baselines
    ['oilActual', 'trashActual', 'moistureActual', 'contractPrice',
     'farmerPrice', 'profitDeclared', 'weight', 'weightAccepted'
    ].forEach(id => {
      inputs[id].value = '';
    });
    calculate();
    sendLog({ action: 'clear' });
    
    // Haptic feedback
    if (tg?.HapticFeedback) {
      tg.HapticFeedback.impactOccurred('light');
    }
  });

  // ── Copy / Share result ──
  document.getElementById('btnShare').addEventListener('click', () => {
    if (!hasMinimumData()) return;

    const lines = [];
    lines.push('📊 Расчёт компенсации');
    lines.push('');

    const D = getVal(inputs.oilActual);
    const E = getVal(inputs.trashActual);
    const F = getVal(inputs.moistureActual);
    const G = getVal(inputs.contractPrice);
    const I = getVal(inputs.farmerPrice);

    if (D !== null) lines.push(`Масло: ${D}%`);
    if (E !== null) lines.push(`Сор: ${E}%`);
    if (F !== null) lines.push(`Влага: ${F}%`);
    lines.push(`Цена контракта: ${formatNumber(G, 0)} грн`);
    lines.push(`Цена фермера: ${formatNumber(I, 0)} грн`);
    lines.push('');
    lines.push(`Цена на заводе: ${results.factoryPrice.textContent} грн`);
    lines.push(`Факт. рентабельность: ${results.profitActual.textContent}`);
    lines.push('');
    lines.push(`✅ ${results.statusText.textContent}`);
    lines.push(`💰 Итого: ${results.totalValue.textContent} грн`);

    const text = lines.join('\n');

    if (navigator.clipboard) {
      navigator.clipboard.writeText(text).then(() => {
        const btn = document.getElementById('btnShare');
        const originalText = btn.innerHTML;
        btn.innerHTML = '✓ Скопировано';
        setTimeout(() => { btn.innerHTML = originalText; }, 1500);
      });
    }

    sendLog({ action: 'copy' });

    if (tg?.HapticFeedback) {
      tg.HapticFeedback.notificationOccurred('success');
    }
  });

  // ── Initial state ──
  calculate();

})();
