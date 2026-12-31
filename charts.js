/* Interactive SVG & HTML Charts Engine (Zero External Dependencies) */
(function (global) {
  'use strict';

  const PALETTE = [
    '#0f766e', '#2563eb', '#d97706', '#dc2626', '#7c3aed',
    '#0891b2', '#16a34a', '#e11d48', '#4f46e5', '#ca8a04',
    '#0284c7', '#059669', '#9333ea', '#ea580c', '#475569'
  ];

  function esc(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function fmt(num) {
    return Number(num || 0).toLocaleString('en-US');
  }

  function getTooltip() {
    let el = document.getElementById('chartTooltip');
    if (!el) {
      el = document.createElement('div');
      el.id = 'chartTooltip';
      document.body.appendChild(el);
    }
    return el;
  }

  function bindTooltip(container) {
    const tip = getTooltip();
    container.querySelectorAll('[data-tip]').forEach(node => {
      node.addEventListener('mouseenter', () => {
        tip.innerHTML = node.getAttribute('data-tip');
        tip.style.display = 'block';
      });
      node.addEventListener('mousemove', (e) => {
        const w = tip.offsetWidth || 160;
        const h = tip.offsetHeight || 40;
        let x = e.clientX + 14;
        let y = e.clientY + 14;
        if (x + w > window.innerWidth - 10) x = e.clientX - w - 14;
        if (y + h > window.innerHeight - 10) y = e.clientY - h - 14;
        tip.style.left = x + 'px';
        tip.style.top = y + 'px';
      });
      node.addEventListener('mouseleave', () => {
        tip.style.display = 'none';
      });
    });
  }

  function renderDonut(container, items, opts) {
    if (!container) return;
    const total = items.reduce((s, it) => s + it.value, 0);
    if (total === 0) {
      container.innerHTML = '<div class="empty-state">لا توجد بيانات مطابقة للفلاتر الحالية</div>';
      return;
    }

    const r = 72;
    const cx = 95;
    const cy = 95;
    const circ = 2 * Math.PI * r;
    let offset = 0;

    const slices = items.map((it, i) => {
      const color = it.color || PALETTE[i % PALETTE.length];
      const frac = it.value / total;
      const dash = frac * circ;
      const pct = (frac * 100).toFixed(1);
      const tip = `<strong>${esc(it.label)}</strong><br>${fmt(it.value)} (${pct}%)`;
      const svg = `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${color}" stroke-width="26"
        stroke-dasharray="${dash.toFixed(2)} ${(circ - dash).toFixed(2)}"
        stroke-dashoffset="${(-offset).toFixed(2)}"
        transform="rotate(-90 ${cx} ${cy})"
        style="cursor:${opts && opts.onClick ? 'pointer' : 'default'};transition:opacity 0.15s"
        data-idx="${i}" data-tip="${esc(tip)}" />`;
      offset += dash;
      return svg;
    }).join('');

    const legend = items.map((it, i) => {
      const color = it.color || PALETTE[i % PALETTE.length];
      const pct = ((it.value / total) * 100).toFixed(1);
      return `<div class="legend-item" data-idx="${i}" data-tip="${esc(it.label + ': ' + fmt(it.value))}">
        <span class="legend-dot" style="background:${color}"></span>
        <span class="legend-name">${esc(it.label)}</span>
        <span class="legend-count">${fmt(it.value)}</span>
        <span class="legend-pct">${pct}%</span>
      </div>`;
    }).join('');

    container.innerHTML = `
      <div class="donut-layout">
        <div class="donut-svg-wrap">
          <svg viewBox="0 0 190 190" width="190" height="190">${slices}</svg>
          <div class="donut-center">
            <strong>${fmt(total)}</strong>
            <span>${esc((opts && opts.centerLabel) || 'إجمالي')}</span>
          </div>
        </div>
        <div class="legend-list">${legend}</div>
      </div>`;

    bindTooltip(container);
    if (opts && opts.onClick) {
      container.querySelectorAll('[data-idx]').forEach(el => {
        el.addEventListener('click', () => {
          const item = items[Number(el.getAttribute('data-idx'))];
          if (item) opts.onClick(item);
        });
      });
    }
  }

  function renderHorizontalBars(container, items, opts) {
    if (!container) return;
    if (!items.length) {
      container.innerHTML = '<div class="empty-state">لا توجد بيانات للعرض</div>';
      return;
    }
    const maxVal = Math.max(1, ...items.map(it => it.value));
    const total = items.reduce((s, it) => s + it.value, 0) || 1;
    const clickable = opts && opts.onClick;

    const html = items.map((it, i) => {
      const pctOfMax = (it.value / maxVal) * 100;
      const pctOfAll = ((it.value / total) * 100).toFixed(1);
      let segs = '';
      if (it.segments && it.segments.length) {
        segs = it.segments.map(seg => {
          const w = (seg.value / maxVal) * 100;
          if (w <= 0) return '';
          const tip = `<strong>${esc(it.label)}</strong><br>${esc(seg.label)}: ${fmt(seg.value)}`;
          return `<div class="hbar-seg" style="width:${w.toFixed(2)}%;background:${seg.color}" data-tip="${esc(tip)}"></div>`;
        }).join('');
      } else {
        const color = it.color || PALETTE[i % PALETTE.length];
        const tip = `<strong>${esc(it.label)}</strong><br>${fmt(it.value)} (${pctOfAll}%)`;
        segs = `<div class="hbar-seg" style="width:${pctOfMax.toFixed(2)}%;background:${color}" data-tip="${esc(tip)}"></div>`;
      }
      return `<div class="hbar-row ${clickable ? 'clickable' : ''}" data-idx="${i}">
        <div class="hbar-label" title="${esc(it.label)}">${esc(it.label)}</div>
        <div class="hbar-track">${segs}</div>
        <div class="hbar-val">${fmt(it.value)}${opts && opts.showPct ? ` <span style="color:var(--text-soft);font-weight:500">(${pctOfAll}%)</span>` : ''}</div>
      </div>`;
    }).join('');

    container.innerHTML = `<div class="hbar-list">${html}</div>`;
    bindTooltip(container);
    if (clickable) {
      container.querySelectorAll('.hbar-row').forEach(row => {
        row.addEventListener('click', () => {
          const item = items[Number(row.getAttribute('data-idx'))];
          if (item) opts.onClick(item);
        });
      });
    }
  }

  function renderVerticalBars(container, items, opts) {
    if (!container) return;
    if (!items.length) {
      container.innerHTML = '<div class="empty-state">لا توجد بيانات للعرض</div>';
      return;
    }
    const maxVal = Math.max(1, ...items.map(it => it.value));
    const singleColor = (opts && opts.color) || null;

    const bars = items.map((it, i) => {
      const h = (it.value / maxVal) * 86;
      const color = it.color || singleColor || PALETTE[i % PALETTE.length];
      const tip = `<strong>${esc(it.label)}</strong><br>${fmt(it.value)}`;
      return `<div class="vbar-col" data-idx="${i}" data-tip="${esc(tip)}">
        <div class="vbar-num">${fmt(it.value)}</div>
        <div class="vbar-fill" style="height:${h.toFixed(1)}%;background:${color}"></div>
      </div>`;
    }).join('');

    const labels = items.map(it => `<div class="vbar-xlabel" title="${esc(it.label)}">${esc(it.shortLabel || it.label)}</div>`).join('');

    container.innerHTML = `<div class="vbar-chart">${bars}</div><div class="vbar-xlabels">${labels}</div>`;
    bindTooltip(container);
    if (opts && opts.onClick) {
      container.querySelectorAll('.vbar-col').forEach(el => {
        el.addEventListener('click', () => {
          const item = items[Number(el.getAttribute('data-idx'))];
          if (item) opts.onClick(item);
        });
      });
    }
  }

  function renderStackedVerticalSvg(items, seriesKeys, colors, width, height) {
    const padL = 44, padR = 20, padT = 24, padB = 96;
    const w = Math.max(width || 740, items.length * 52 + padL + padR);
    const h = height || 350;
    const plotW = w - padL - padR;
    const plotH = h - padT - padB;
    const maxVal = Math.max(1, ...items.map(it => it.total));
    const bw = Math.min(48, Math.max(14, (plotW / Math.max(1, items.length)) * 0.68));
    const step = plotW / Math.max(1, items.length);

    let grid = '';
    for (let g = 0; g <= 4; g++) {
      const y = padT + plotH - (g / 4) * plotH;
      const v = Math.round((g / 4) * maxVal);
      grid += `<line x1="${padL}" y1="${y}" x2="${w - padR}" y2="${y}" stroke="currentColor" stroke-opacity="0.1"/>`;
      grid += `<text x="${padL - 6}" y="${y + 4}" text-anchor="end" font-size="11" fill="currentColor" opacity="0.65">${fmt(v)}</text>`;
    }

    let bars = '';
    items.forEach((it, i) => {
      const x = padL + i * step + (step - bw) / 2;
      let yCursor = padT + plotH;
      seriesKeys.forEach((sk, si) => {
        const val = (it.stacks && it.stacks[sk]) || 0;
        if (!val) return;
        const bh = (val / maxVal) * plotH;
        yCursor -= bh;
        const tip = `<strong>${esc(it.label)}</strong><br>${esc(sk)}: ${fmt(val)}`;
        bars += `<rect x="${x.toFixed(1)}" y="${yCursor.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${colors[si % colors.length]}" data-tip="${esc(tip)}"/>`;
      });
      bars += `<text x="${(x + bw / 2).toFixed(1)}" y="${Math.max(12, yCursor - 5).toFixed(1)}" text-anchor="middle" font-size="10.5" font-weight="700" fill="currentColor">${fmt(it.total)}</text>`;
      const lbl = it.label.length > 14 ? it.label.slice(0, 13) + '…' : it.label;
      bars += `<text x="${(x + bw / 2).toFixed(1)}" y="${(padT + plotH + 14).toFixed(1)}" text-anchor="end" font-size="10.5" fill="currentColor" transform="rotate(-28 ${(x + bw / 2).toFixed(1)} ${(padT + plotH + 14).toFixed(1)})">${esc(lbl)}</text>`;
    });

    return `<svg viewBox="0 0 ${w} ${h}" width="100%" style="min-width:${Math.min(w, 600)}px;max-height:360px;font-family:inherit;color:var(--text)">${grid}${bars}</svg>`;
  }

  function renderMatrix(container, rowLabels, colLabels, counts, onCellClick) {
    if (!container) return;
    if (!rowLabels.length || !colLabels.length) {
      container.innerHTML = '<div class="empty-state">لا توجد بيانات للعرض</div>';
      return;
    }
    let maxVal = 1;
    rowLabels.forEach(rl => colLabels.forEach(cl => {
      const v = (counts[rl] && counts[rl][cl]) || 0;
      if (v > maxVal) maxVal = v;
    }));

    const thead = `<tr><th class="row-hdr">البند \\ الفئة</th>${colLabels.map(cl => `<th>${esc(cl)}</th>`).join('')}<th>المجموع</th></tr>`;
    const tbody = rowLabels.map(rl => {
      let rowSum = 0;
      const cells = colLabels.map(cl => {
        const v = (counts[rl] && counts[rl][cl]) || 0;
        rowSum += v;
        const alpha = v > 0 ? (0.1 + 0.72 * (v / maxVal)) : 0;
        const bg = v > 0 ? `rgba(15, 118, 110, ${alpha.toFixed(2)})` : 'transparent';
        const fg = alpha > 0.48 ? '#ffffff' : 'var(--text)';
        const tip = `<strong>${esc(rl)}</strong> × ${esc(cl)}<br>العدد: ${fmt(v)}`;
        return `<td class="matrix-cell" data-row="${esc(rl)}" data-col="${esc(cl)}" style="background:${bg};color:${fg}" data-tip="${esc(tip)}">${v ? fmt(v) : '—'}</td>`;
      }).join('');
      return `<tr><th class="row-hdr">${esc(rl)}</th>${cells}<td><strong>${fmt(rowSum)}</strong></td></tr>`;
    }).join('');

    container.innerHTML = `<div style="overflow-x:auto"><table class="matrix-table"><thead>${thead}</thead><tbody>${tbody}</tbody></table></div>`;
    bindTooltip(container);
    if (onCellClick) {
      container.querySelectorAll('.matrix-cell').forEach(td => {
        td.addEventListener('click', () => {
          onCellClick(td.getAttribute('data-row'), td.getAttribute('data-col'));
        });
      });
    }
  }

  function downloadSvg(svgEl, filename) {
    if (!svgEl) return;
    const clone = svgEl.cloneNode(true);
    clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    const serialized = new XMLSerializer().serializeToString(clone);
    const blob = new Blob([serialized], { type: 'image/svg+xml;charset=utf-8' });
    global.XlsxIO.triggerDownload(blob, filename.endsWith('.svg') ? filename : filename + '.svg');
  }

  const SEMANTIC_COLORS = {
    'جاهز تماما': '#16a34a',
    'جاهز تماماً': '#16a34a',
    'جاهز جزئيا': '#d97706',
    'جاهز جزئياً': '#d97706',
    'غير جاهز': '#dc2626',
    'مقبول': '#16a34a',
    'مرفوض': '#dc2626',
    'غير محدد': '#94a3b8',
    'بلا قرار': '#94a3b8',
    'ذكر': '#2563eb',
    'أنثى': '#e11d48',
    'عالية': '#16a34a',
    'متوسطة': '#d97706',
    'منخفضة': '#dc2626'
  };

  function colorFor(label, idx) {
    return SEMANTIC_COLORS[String(label || '').trim()] || PALETTE[idx % PALETTE.length];
  }

  global.DashCharts = {
    PALETTE,
    colorFor,
    renderDonut,
    renderHorizontalBars,
    renderVerticalBars,
    renderStackedVerticalSvg,
    renderMatrix,
    bindTooltip,
    downloadSvg,
    esc,
    fmt
  };
})(window);
