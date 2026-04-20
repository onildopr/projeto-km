/* global XLSX, $ */
/*
  KM – Correção por Cidade (novo fluxo)
  - Importa XLSX (incompleto) com coluna "Nr de controle" (ROUTEID)
  - Gera LINK LOGISTICS e mostra lista para abrir 1 por 1
  - Usuário cadastra Cidade -> (Link Google + KM desloc)
  - KM ENTREGA é fixo em 35
  - Cola HTML da rota e o sistema:
      * detecta ROUTEID automaticamente (do HTML ou casando com a lista do XLSX)
      * extrai Km percorridos
      * conta ocorrências de cidade em relatedEntities
      * ignora substatus que não devem contar cidade
  - Rotas mistas:
      * se existir cadastro "CIDADE A / CIDADE B", usa esse cadastro
      * se NÃO existir cadastro misto, usuário escolhe qual cidade usar para KM
      * DESTINO permanece com o nome misto detectado
  - Preenche na planilha original (sem recriar):
      DESTINO, LINK GOOGLE MELI, KM DESLOCAMENTO, KM ENTREGA, KM PERCORRIDOS
  - Exporta XLSX igual ao importado, apenas preenchido
*/



let STOP_PROCESS = false;
(function () {
  'use strict';

  const LS_KEY = 'km_city_config_v4';
  const DEFAULT_KM_ENTREGA = 35;

  const IGNORED_SUBSTATUS = new Set([
    'transferred',
    'missrouted',
    'unvisited_address',
    'inaccessible_address',
    'picked_up'
  ]);

  // ---------- Utils ----------
  function stripAccents(s) {
    return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }

  function getCellDisplayValue(ws, r, c) {
    const cell = getCell(ws, r, c);
    if (!cell) return '';

    if (cell.l && cell.l.Target) return String(cell.l.Target);
    if (cell.v === null || cell.v === undefined) return '';
    return cell.v;
  }

  function normKey(s) {
    return stripAccents(String(s || '').trim()).toUpperCase();
  }

  function normalizeCity(s) {
    let k = normKey(s);
    k = k.replace(/\s*[-/]\s*RO\b/g, '').trim();
    return k;
  }

  function normalizeCityKeyInput(value) {
    return String(value || '')
      .split('/')
      .map(part => normalizeCity(part))
      .filter(Boolean)
      .join(' / ');
  }

  function safeNumber(v) {
    if (v === null || v === undefined) return null;
    const s = String(v).trim().replace(/\s/g, '');
    if (!s) return null;

    let t = s;
    if (t.includes(',') && t.includes('.')) {
      t = t.replace(/\./g, '').replace(',', '.');
    } else {
      t = t.replace(',', '.');
    }

    const n = Number(t);
    return Number.isFinite(n) ? n : null;
  }

  function normalizeKm(value) {
    if (value === null || value === undefined) return null;

    if (typeof value === 'number') {
      if (!Number.isFinite(value)) return null;
      if (value >= 1000) return value / 100;
      return value;
    }

    const s = String(value).trim();
    if (!s) return null;

    let n = null;

    if (s.includes(',') && s.includes('.')) {
      n = Number(s.replace(/\./g, '').replace(',', '.'));
    } else if (s.includes(',')) {
      n = Number(s.replace(',', '.'));
    } else if (s.includes('.')) {
      n = Number(s);
    } else if (/^\d+$/.test(s)) {
      n = Number(s) / 100;
    }

    return Number.isFinite(n) ? n : null;
  }

  function makeLogisticsUrl(routeId) {
    return `https://envios.adminml.com/logistics/monitoring-distribution/detail/${routeId}`;
  }

  function makeCellHyperlink(url) {
    return { t: 's', v: String(url), l: { Target: String(url) } };
  }

  function getMixedRouteKey(parsed) {
    if (!parsed || !(parsed.citiesCount instanceof Map) || parsed.citiesCount.size <= 1) {
      return '';
    }

    return Array.from(parsed.citiesCount.entries())
      .sort((a, b) => (b[1] - a[1]) || a[0].localeCompare(b[0]))
      .map(([city]) => normalizeCity(city))
      .join(' / ');
  }

  // ---------- Backend (Playwright) ----------
  const BACKEND_BASE = 'http://127.0.0.1:3030';

  async function fetchRouteHtmlFromBackend(routeId) {
    const id = String(routeId || '').trim();
    if (!id) throw new Error('ROUTEID inválido para buscar no backend.');

    const url = `${BACKEND_BASE}/fetch-route?routeId=${encodeURIComponent(id)}`;
    const res = await fetch(url);

    let data;
    try {
      data = await res.json();
    } catch {
      data = null;
    }

    if (!res.ok) {
      const msg = data && data.error ? data.error : `HTTP ${res.status}`;
      throw new Error(`Backend: ${msg}`);
    }

    if (!data) throw new Error('Backend não retornou JSON.');

    return {
      html: String(data.html || ''),
      km_logistcs:
        data.km_logistcs === null || data.km_logistcs === undefined
          ? null
          : Number(data.km_logistcs)
    };
  }

  function normalizeHtmlToText(html) {
    let s = String(html || '');
    s = s.replace(/<script[\s\S]*?<\/script>/gi, ' ');
    s = s.replace(/<style[\s\S]*?<\/style>/gi, ' ');
    s = s.replace(/<[^>]+>/g, ' ');
    s = s.replace(/&nbsp;/gi, ' ').replace(/&#160;/g, ' ');
    s = s.replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&#34;/g, '"')
      .replace(/&#39;/g, "'")
      .replace(/&#38;/g, '&')
      .replace(/&#60;/g, '<')
      .replace(/&#62;/g, '>');
    s = s.replace(/\s+/g, ' ').trim();
    return s;
  }

  // 0-indexed column to A1
  function colToA1(col) {
    let n = col + 1;
    let s = '';
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function addr(r, c) {
    return `${colToA1(c)}${r + 1}`;
  }

  function decodeRange(ws) {
    const ref = ws['!ref'] || 'A1:A1';
    return XLSX.utils.decode_range(ref);
  }

  function updateRef(ws, r, c) {
    const rng = decodeRange(ws);
    if (r < rng.s.r) rng.s.r = r;
    if (c < rng.s.c) rng.s.c = c;
    if (r > rng.e.r) rng.e.r = r;
    if (c > rng.e.c) rng.e.c = c;
    ws['!ref'] = XLSX.utils.encode_range(rng);
  }

  function getCell(ws, r, c) {
    return ws[addr(r, c)];
  }

  function getCellValue(ws, r, c) {
    const cell = getCell(ws, r, c);
    return cell ? cell.v : '';
  }

  function setCell(ws, r, c, cellObj, overwrite) {
    const a = addr(r, c);
    if (!overwrite && ws[a] && ws[a].v !== undefined && ws[a].v !== '') return;
    ws[a] = cellObj;
    updateRef(ws, r, c);
  }

  function setCellValue(ws, r, c, value, overwrite) {
    const a = addr(r, c);
    if (!overwrite && ws[a] && ws[a].v !== undefined && ws[a].v !== '') return;
    ws[a] = { t: 's', v: value === null || value === undefined ? '' : String(value) };
    updateRef(ws, r, c);
  }

  function setCellNumber(ws, r, c, value, overwrite) {
    const a = addr(r, c);
    if (!overwrite && ws[a] && ws[a].v !== undefined && ws[a].v !== '') return;

    if (value === null || value === undefined || value === '') {
      ws[a] = { t: 's', v: '' };
    } else {
      ws[a] = { t: 'n', v: Number(value) };
    }

    updateRef(ws, r, c);
  }

  // ---------- Header detection ----------
  const HEADERS = {
    route: ['NR DE CONTROLE', 'NR CONTROLE', 'Nº DE CONTROLE', 'NUMERO DE CONTROLE', 'NÚMERO DE CONTROLE', 'ROUTEID', 'ROUTE ID'],
    origem: ['ORIGEM'],
    destino: ['DESTINO'],
    linkLog: ['LINK LOGISTICS', 'LINK LOGISTCS', 'LINK LOGISTICO', 'LINK LOGÍSTICO', 'LOGISTICS'],
    linkMeli: ['LINK GOOGLE MELI', 'LINK GOOGLE', 'LINK MELI', 'LINK MAPS'],
    kmDesloc: ['KM DESLOCAMENTO', 'KM DESLOC'],
    kmEntrega: ['KM ENTREGA'],
    kmLog: ['KM LOGISTCS', 'KM LOGISTICS', 'KM LOGISTIC', 'KM LOGISTC', 'KM LOG'],
    kmPerc: ['KM PERCORRIDOS', 'KM PERCORRIDO', 'KM PERCORR']
  };

  function findHeaderRowAndCols(ws) {
    const rng = decodeRange(ws);
    const maxRow = Math.min(rng.e.r, 40);
    const maxCol = rng.e.c;

    function isMatch(v, variants) {
      const k = normKey(v);
      return variants.some(x => k === normKey(x));
    }

    for (let r = rng.s.r; r <= maxRow; r++) {
      const cols = {};
      for (let c = rng.s.c; c <= maxCol; c++) {
        const v = getCellValue(ws, r, c);
        if (!v) continue;

        if (cols.route === undefined && isMatch(v, HEADERS.route)) cols.route = c;
        if (cols.origem === undefined && isMatch(v, HEADERS.origem)) cols.origem = c;
        if (cols.destino === undefined && isMatch(v, HEADERS.destino)) cols.destino = c;
        if (cols.linkLog === undefined && isMatch(v, HEADERS.linkLog)) cols.linkLog = c;
        if (cols.linkMeli === undefined && isMatch(v, HEADERS.linkMeli)) cols.linkMeli = c;
        if (cols.kmDesloc === undefined && isMatch(v, HEADERS.kmDesloc)) cols.kmDesloc = c;
        if (cols.kmEntrega === undefined && isMatch(v, HEADERS.kmEntrega)) cols.kmEntrega = c;
        if (cols.kmLog === undefined && isMatch(v, HEADERS.kmLog)) cols.kmLog = c;
        if (cols.kmPerc === undefined && isMatch(v, HEADERS.kmPerc)) cols.kmPerc = c;
      }

      if (cols.route !== undefined) return { headerRow: r, cols };
    }

    throw new Error('Não encontrei a coluna "Nr de controle" (ou equivalente) no XLSX.');
  }

  // ---------- HTML parsing ----------
  function detectRouteIdFromText(text, knownRouteIds) {
    const ids = Array.isArray(knownRouteIds) ? knownRouteIds : [];
    if (ids.length === 0) return '';

    const len = String(ids[0]).length;
    const set = new Set(ids.map(x => String(x)));
    const rx = new RegExp(`\\b\\d{${len}}\\b`, 'g');

    let m;
    while ((m = rx.exec(text)) !== null) {
      const candidate = m[0];
      if (set.has(candidate)) return candidate;
    }

    return '';
  }

  function parseRouteHtml(htmlRaw, knownRouteIds, forcedRouteId) {
    const html = String(htmlRaw || '');
    if (!html.trim()) throw new Error('Cole o HTML da rota.');

    const text = normalizeHtmlToText(html);

    const routePatterns = [
      /\brouteId\s*[:=]\s*["']?(\d{5,})["']?/i,
      /\broute_id\s*[:=]\s*["']?(\d{5,})["']?/i,
      /\brouteID\s*[:=]\s*["']?(\d{5,})["']?/i,
      /monitoring-distribution\/detail\/(\d{5,})/i,
      /\bNr\s*de\s*controle\b[^0-9]{0,80}(\d{5,})/i,
      /\bN[úu]mero\s*de\s*controle\b[^0-9]{0,80}(\d{5,})/i,
      /\/detail\/(\d{5,})/i
    ];

    let routeId = '';

    if (forcedRouteId) {
      routeId = String(forcedRouteId).trim();
    }

    if (!routeId) {
      for (const rx of routePatterns) {
        const m = text.match(rx);
        if (m && m[1]) {
          routeId = String(m[1]).trim();
          if (/^4\d{10}$/.test(routeId)) routeId = '';
          if (routeId) break;
        }
      }
    }

    if (!routeId) {
      routeId = detectRouteIdFromText(text, knownRouteIds);
    }

    if (!routeId) {
      throw new Error('Não consegui detectar o ROUTEID desta rota pelo HTML.');
    }

    let kmPerc = null;
    const kmPatterns = [
      /Km\s*percorridos\s*:\s*([0-9][0-9\.,]{0,15})/i,
      /Km\s*percorridos\b[^0-9]{0,50}([0-9][0-9\.,]{0,15})/i,
      /\bKM\s*percorridos\b[^0-9]{0,50}([0-9][0-9\.,]{0,15})/i,
      /\bDist[âa]ncia\b[^0-9]{0,50}([0-9][0-9\.,]{0,15})\s*km\b/i
    ];

    for (const rx of kmPatterns) {
      const m = text.match(rx);
      if (m && m[1]) {
        kmPerc = safeNumber(m[1]);
        if (kmPerc !== null) break;
      }
    }

    if (kmPerc === null) {
      const idx = text.toLowerCase().indexOf('km percorr');
      if (idx >= 0) {
        const windowTxt = text.slice(idx, idx + 120);
        const m2 = windowTxt.match(/([0-9][0-9\.,]{0,15})/);
        if (m2 && m2[1]) kmPerc = safeNumber(m2[1]);
      }
    }

    const citiesCount = new Map();

    function extractRelatedEntitiesArray(sourceHtml) {
      const keyIndex = sourceHtml.indexOf('"relatedEntities"');
      if (keyIndex === -1) return null;

      const startBracket = sourceHtml.indexOf('[', keyIndex);
      if (startBracket === -1) return null;

      let bracketCount = 0;
      let endIndex = -1;

      for (let i = startBracket; i < sourceHtml.length; i++) {
        if (sourceHtml[i] === '[') bracketCount++;
        if (sourceHtml[i] === ']') bracketCount--;

        if (bracketCount === 0) {
          endIndex = i;
          break;
        }
      }

      if (endIndex === -1) return null;
      return sourceHtml.substring(startBracket, endIndex + 1);
    }

    const relatedJsonString = extractRelatedEntitiesArray(html);

    if (relatedJsonString) {
      try {
        const relatedArray = JSON.parse(relatedJsonString);

        for (const item of relatedArray) {
          if (!item) continue;

          const substatus = String(item.substatus || '').trim().toLowerCase();
          if (IGNORED_SUBSTATUS.has(substatus)) continue;

          const cityRaw = item?.receiver_info?.city;
          if (!cityRaw) continue;

          const city = normalizeCity(cityRaw);
          if (!city) continue;

          citiesCount.set(city, (citiesCount.get(city) || 0) + 1);
        }
      } catch (e) {
        console.warn('Erro ao parsear relatedEntities:', e);
      }
    }

    let dominantCity = null;

    if (citiesCount.size === 1) {
      dominantCity = Array.from(citiesCount.keys())[0];
    } else if (citiesCount.size > 1) {
      dominantCity = Array.from(citiesCount.entries())
        .sort((a, b) => (b[1] - a[1]) || a[0].localeCompare(b[0]))[0][0];
    }

    return { routeId, kmPercorridos: kmPerc, citiesCount, dominantCity };
  }

  // ---------- App ----------
  const App = {
    wb: null,
    ws: null,
    wsName: null,
    headerRow: 0,
    cols: {},
    routeRowById: new Map(),
    routeStatus: new Map(),
    cityConfig: {},
    parsed: null,

    setStatus(type, msg) {
      const $b = $('#app-status');
      $b.removeClass('badge-secondary badge-success badge-danger badge-info')
        .addClass(
          type === 'success'
            ? 'badge-success'
            : type === 'danger'
              ? 'badge-danger'
              : type === 'info'
                ? 'badge-info'
                : 'badge-secondary'
        );
      $b.text(msg);
    },

    loadCityConfig() {
      try {
        const raw = localStorage.getItem(LS_KEY);
        if (!raw) return {};
        const obj = JSON.parse(raw);
        return obj && typeof obj === 'object' ? obj : {};
      } catch {
        return {};
      }
    },

    saveCityConfig() {
      localStorage.setItem(LS_KEY, JSON.stringify(this.cityConfig));
    },

    renderCityTable() {
      const $body = $('#city-table-body');
      $body.empty();

      const entries = Object.entries(this.cityConfig).sort((a, b) => a[0].localeCompare(b[0]));
      if (entries.length === 0) {
        $body.append('<tr><td colspan="4" class="text-center text-muted">Nenhuma cidade cadastrada.</td></tr>');
        return;
      }

      for (const [city, cfg] of entries) {
        $body.append(`
          <tr>
            <td class="mono">${city}</td>
            <td title="${cfg.link}">${cfg.link}</td>
            <td>${cfg.kmDesloc}</td>
            <td class="text-right">
              <button class="btn btn-sm btn-outline-danger" data-action="del-city" data-city="${city}">Excluir</button>
            </td>
          </tr>
        `);
      }
    },

    upsertCityFromForm() {
      const city = normalizeCityKeyInput($('#city-name').val());
      const link = String($('#city-link').val() || '').trim();
      const kmD = safeNumber($('#city-km-desloc').val());

      if (!city) throw new Error('Informe a cidade.');
      if (!link) throw new Error('Informe o link da cidade.');
      if (kmD === null) throw new Error('KM deslocamento deve ser número.');

      this.cityConfig[city] = {
        link,
        kmDesloc: kmD
      };

      this.saveCityConfig();
      this.renderCityTable();

      $('#city-name, #city-link, #city-km-desloc').val('');
    },

    async handleXlsxUpload(file) {
      if (!file) throw new Error('Selecione um arquivo XLSX.');

      const buf = await file.arrayBuffer();
      this.wb = XLSX.read(buf, {
        type: 'array',
        cellStyles: true,
        cellFormula: true,
        cellDates: true,
        cellNF: true
      });

      this.wsName = this.wb.SheetNames[0];
      this.ws = this.wb.Sheets[this.wsName];

      const { headerRow, cols } = findHeaderRowAndCols(this.ws);
      this.headerRow = headerRow;
      this.cols = cols;

      if (this.cols.destino === undefined) {
        throw new Error('Não encontrei a coluna DESTINO no XLSX.');
      }

      let nextCol = decodeRange(this.ws).e.c;
      const ensure = (name, existing) => {
        if (existing !== undefined) return existing;
        nextCol += 1;
        setCellValue(this.ws, headerRow, nextCol, name, true);
        return nextCol;
      };

      this.cols.linkLog = ensure('LINK LOGISTICS', this.cols.linkLog);
      this.cols.linkMeli = ensure('LINK GOOGLE MELI', this.cols.linkMeli);
      this.cols.kmDesloc = ensure('KM DESLOCAMENTO', this.cols.kmDesloc);
      this.cols.kmEntrega = ensure('KM ENTREGA', this.cols.kmEntrega);
      this.cols.kmLog = ensure('KM LOGISTCS', this.cols.kmLog);
      this.cols.kmPerc = ensure('KM PERCORRIDOS', this.cols.kmPerc);

      this.buildRouteMaps();
      this.generateLogisticsLinks();
      this.renderLinksList();

      this.setStatus(
        'success',
        `XLSX carregado (${this.routeRowById.size} rotas). Agora abra os links 1 por 1 e cole o HTML.`
      );

      $('#btn-export').prop('disabled', false);
      $('#btn-parse').prop('disabled', false);
      $('#btn-copy-links').prop('disabled', false);
      $('#btn-process-all').prop('disabled', false);

      this.setBatchProgress(0, this.routeRowById.size);
    },

    buildRouteMaps() {
      this.routeRowById = new Map();
      this.routeStatus = new Map();

      const rng = decodeRange(this.ws);
      for (let r = this.headerRow + 1; r <= rng.e.r; r++) {
        const v = getCellValue(this.ws, r, this.cols.route);
        const routeId = String(v || '').trim();
        if (!routeId) continue;

        if (!this.routeRowById.has(routeId)) {
          this.routeRowById.set(routeId, r);
          this.routeStatus.set(routeId, 'PENDENTE');
        }
      }
    },

    generateLogisticsLinks() {
      for (const [routeId, r] of this.routeRowById.entries()) {
        const url = makeLogisticsUrl(routeId);
        setCell(this.ws, r, this.cols.linkLog, makeCellHyperlink(url), true);
      }
    },

    renderLinksList(filter = '') {
      const f = normKey(filter);
      const $body = $('#routes-table');
      $body.empty();

      let shown = 0;
      for (const [routeId] of this.routeRowById.entries()) {
        if (f && !normKey(routeId).includes(f)) continue;

        const url = makeLogisticsUrl(routeId);
        const st = this.routeStatus.get(routeId) || 'PENDENTE';
        const cls =
          st === 'PROCESSADO'
            ? 'badge-success'
            : st === 'MISTA'
              ? 'badge-warning'
              : st === 'BASICO'
                ? 'badge-info'
                : 'badge-secondary';

        $body.append(`
          <tr>
            <td class="mono">${routeId}</td>
            <td><a href="${url}" target="_blank" rel="noopener noreferrer">Abrir</a></td>
            <td class="text-right">
              <span class="badge ${cls} mr-2">${st}</span>
              <button class="btn btn-sm btn-outline-primary" data-action="auto" data-routeid="${routeId}" ${st === 'PROCESSADO' ? 'disabled' : ''}>Auto</button>
              <button class="btn btn-sm btn-outline-dark" data-action="copy-link" data-link="${url}">Copiar</button>
            </td>
          </tr>
        `);

        shown++;
      }

      if (!shown) {
        $body.append('<tr><td colspan="3" class="text-center text-muted">Nada para mostrar.</td></tr>');
      }
    },

    async enrichKmFromBackend(parsed) {
      if (!parsed || !parsed.routeId) return parsed;

      try {
        const resp = await fetchRouteHtmlFromBackend(parsed.routeId);
        if (resp.km_logistcs !== null && Number.isFinite(resp.km_logistcs)) {
          parsed.kmPercorridos = normalizeKm(resp.km_logistcs);
        }
      } catch (err) {
        console.warn('Não consegui puxar KM do backend:', err.message);
      }

      return parsed;
    },

    renderParsedPreview(parsed) {
      $('#detected-routeid').text(parsed.routeId);
      $('#km-perc').text(parsed.kmPercorridos ?? '(não encontrado)');

      const entries = Array.from(parsed.citiesCount.entries()).sort((a, b) => b[1] - a[1]);
      const $sel = $('#city-select');
      $sel.empty();

      for (const [city, qtd] of entries) {
        const selected = city === parsed.dominantCity ? 'selected' : '';
        $sel.append(`<option value="${city}" ${selected}>${city} (${qtd})</option>`);
      }

      const $list = $('#cities-summary');
      $list.empty();

      for (const [city, qtd] of entries) {
        $list.append(`<li><span class="mono">${city}</span>: <strong>${qtd}</strong></li>`);
      }

      $('#parse-preview').removeClass('d-none');
    },

    async processHtml() {
      if (!this.ws) throw new Error('Importe o XLSX primeiro.');

      const html = $('#route-html').val();
      const known = Array.from(this.routeRowById.keys());

      let parsed = parseRouteHtml(html, known);
      parsed = await this.enrichKmFromBackend(parsed);

      this.parsed = parsed;

      try {
        this.applyBasicToWorkbook(parsed);
      } catch (e) {
        console.warn('Manual: não consegui aplicar básico:', e.message);
      }

      $('#detected-routeid').text(parsed.routeId);
      $('#km-perc').text(parsed.kmPercorridos ?? '(não encontrado)');

      const entries = Array.from(parsed.citiesCount.entries()).sort((a, b) => b[1] - a[1]);
      const $sel = $('#city-select');
      $sel.empty();

      for (const [city, qtd] of entries) {
        const selected = city === parsed.dominantCity ? 'selected' : '';
        $sel.append(`<option value="${city}" ${selected}>${city} (${qtd})</option>`);
      }

      const $list = $('#cities-summary');
      $list.empty();
      for (const [city, qtd] of entries) {
        $list.append(`<li><span class="mono">${city}</span>: <strong>${qtd}</strong></li>`);
      }

      $('#parse-preview').removeClass('d-none');

      const mixedKey = getMixedRouteKey(parsed);
      const hasMixedConfig = mixedKey && this.cityConfig[mixedKey];

      if (parsed.citiesCount.size > 1 && !hasMixedConfig) {
        this.routeStatus.set(String(parsed.routeId), 'MISTA');
        this.renderLinksList($('#routes-filter').val());
        $('#btn-apply').prop('disabled', false);
        this.setStatus(
          'info',
          `Rota ${parsed.routeId} tem mais de 1 cidade e não possui cadastro misto. Selecione a cidade que deve ser considerada no KM e clique em "Aplicar".`
        );
        return;
      }

      try {
        this.applyToWorkbook({ auto: true });
        $('#route-html').val('');
        $('#btn-apply').prop('disabled', true);

        const destinoFinal = mixedKey || normalizeCity($('#city-select').val());
        this.setStatus('success', `Aplicado automaticamente: ${parsed.routeId} → ${destinoFinal}.`);
      } catch (e) {
        $('#btn-apply').prop('disabled', false);
        this.setStatus('info', `HTML processado. ROUTEID: ${parsed.routeId}. ${e.message}`);
      }
    },

    applyBasicToWorkbook(parsed) {
      if (!parsed) throw new Error('Sem dados parseados.');

      const routeId = String(parsed.routeId).trim();
      const row = this.routeRowById.get(routeId);
      if (row === undefined) {
        throw new Error(`ROUTEID ${routeId} não existe no XLSX importado.`);
      }

      const mixedKey = getMixedRouteKey(parsed);
      let destino = '';

      if (mixedKey) {
        destino = mixedKey;
      } else if (parsed.dominantCity) {
        destino = parsed.dominantCity;
      }

      if (this.cols.destino !== undefined) {
        setCellValue(this.ws, row, this.cols.destino, destino, true);
      }

      if (
        parsed.kmPercorridos !== null &&
        parsed.kmPercorridos !== undefined &&
        Number.isFinite(Number(parsed.kmPercorridos))
      ) {
        if (this.cols.kmLog !== undefined) {
          setCellNumber(this.ws, row, this.cols.kmLog, parsed.kmPercorridos, true);
        }
        if (this.cols.kmPerc !== undefined) {
          setCellNumber(this.ws, row, this.cols.kmPerc, parsed.kmPercorridos, true);
        }
      }
    },

    applyToWorkbook(opts = {}) {
      if (!this.parsed) throw new Error('Processe o HTML primeiro.');

      const routeId = String(this.parsed.routeId).trim();
      const row = this.routeRowById.get(routeId);
      if (row === undefined) {
        throw new Error(`ROUTEID ${routeId} não existe no XLSX importado.`);
      }

      const chosenCity = normalizeCity($('#city-select').val());
      const mixedKey = getMixedRouteKey(this.parsed);

      if (!chosenCity && !mixedKey) {
        throw new Error('Selecione a cidade.');
      }

      const hasMixedConfig = mixedKey && this.cityConfig[mixedKey];
      const configKey = hasMixedConfig ? mixedKey : chosenCity;
      const cfg = this.cityConfig[configKey];

      if (!cfg) {
        if (mixedKey) {
          throw new Error(
            `Não encontrei cadastro para "${mixedKey}". Se não for cadastrar a rota mista, selecione uma cidade para usar no KM.`
          );
        }
        throw new Error(`Cidade ${chosenCity} não está cadastrada. Cadastre no painel de cidades.`);
      }

      const destinoFinal = mixedKey || chosenCity;

      setCellValue(this.ws, row, this.cols.destino, destinoFinal, true);
      setCell(this.ws, row, this.cols.linkMeli, makeCellHyperlink(cfg.link), true);
      setCellNumber(this.ws, row, this.cols.kmDesloc, cfg.kmDesloc, true);
      setCellNumber(this.ws, row, this.cols.kmEntrega, DEFAULT_KM_ENTREGA, true);

      if (
        this.parsed.kmPercorridos !== null &&
        this.parsed.kmPercorridos !== undefined &&
        Number.isFinite(Number(this.parsed.kmPercorridos))
      ) {
        if (this.cols.kmLog !== undefined) {
          setCellNumber(this.ws, row, this.cols.kmLog, this.parsed.kmPercorridos, true);
        }
        if (this.cols.kmPerc !== undefined) {
          setCellNumber(this.ws, row, this.cols.kmPerc, this.parsed.kmPercorridos, true);
        }
      }

      this.routeStatus.set(routeId, 'PROCESSADO');
      this.renderLinksList($('#routes-filter').val());

      if (!opts.auto) {
        $('#route-html').val('');
        this.setStatus('success', `Aplicado: ${routeId} → ${destinoFinal}.`);
      }
    },

  exportXlsx() {
    if (!this.wb || !this.ws) throw new Error('Importe o XLSX primeiro.');

    const rows = [];
    const rng = decodeRange(this.ws);

    for (let r = this.headerRow + 1; r <= rng.e.r; r++) {
      const destino = getCellDisplayValue(this.ws, r, this.cols.destino);
      const linkLog = getCellDisplayValue(this.ws, r, this.cols.linkLog);
      const kmLog = getCellDisplayValue(this.ws, r, this.cols.kmLog);
      const linkMeli = getCellDisplayValue(this.ws, r, this.cols.linkMeli);
      const kmDesloc = getCellDisplayValue(this.ws, r, this.cols.kmDesloc);
      const kmEntrega = getCellDisplayValue(this.ws, r, this.cols.kmEntrega);

      const isEmpty =
        String(destino ?? '').trim() === '' &&
        String(linkLog ?? '').trim() === '' &&
        String(kmLog ?? '').trim() === '' &&
        String(linkMeli ?? '').trim() === '' &&
        String(kmDesloc ?? '').trim() === '' &&
        String(kmEntrega ?? '').trim() === '';

      if (isEmpty) continue;

      rows.push({
        DESTINO: destino ?? '',
        'LINK LOGISTCS': linkLog ?? '',
        'KM LOGISTCS': kmLog ?? '',
        'LINK GOOGLE MELI': linkMeli ?? '',
        'KM DESLOCAMENTO': kmDesloc ?? '',
        'KM ENTREGA': kmEntrega ?? ''
      });
    }

    if (rows.length === 0) {
      throw new Error('Nenhuma linha com dados nas colunas de exportação. Processe/aplique ao menos uma rota antes de exportar.');
    }

    const newWb = XLSX.utils.book_new();
    const newWs = XLSX.utils.json_to_sheet(rows, {
      header: [
        'DESTINO',
        'LINK LOGISTCS',
        'KM LOGISTCS',
        'LINK GOOGLE MELI',
        'KM DESLOCAMENTO',
        'KM ENTREGA'
      ]
    });

    newWs['!cols'] = [
      { wch: 28 },
      { wch: 45 },
      { wch: 14 },
      { wch: 45 },
      { wch: 18 },
      { wch: 14 }
    ];

    XLSX.utils.book_append_sheet(newWb, newWs, 'EXPORTADO');

    const inName = document.getElementById('xlsx-input').files[0]?.name || 'BASE.xlsx';
    const baseName = inName.replace(/\.xlsx$/i, '').replace(/_EXPORTADO$/i, '').replace(/_PREENCHIDO$/i, '');
    const outName = `${baseName}_EXPORTADO.xlsx`;

    XLSX.writeFile(newWb, outName);
  },
    

    copyAllLinks() {
      const links = Array.from(this.routeRowById.keys())
        .map(id => makeLogisticsUrl(id))
        .join('\n');

      navigator.clipboard.writeText(links);
      this.setStatus('success', 'Todos os links foram copiados.');
    },

    // ---------- Lote (Auto) ----------
    setBatchProgress(done, total) {
      const $wrap = $('#batch-progress-wrap');
      const $text = $('#batch-progress-text');
      const $bar = $('#batch-progress-bar');

      if (total <= 0) {
        $wrap.addClass('d-none');
        return;
      }

      $wrap.removeClass('d-none');
      const pct = Math.max(0, Math.min(100, Math.round((done / total) * 100)));
      $text.text(`${done}/${total}`);
      $bar.css('width', `${pct}%`).text(`${pct}%`);
    },

    async processRouteAuto(routeId) {
      if (!this.ws) throw new Error('Importe o XLSX primeiro.');

      const id = String(routeId || '').trim();
      if (!id) throw new Error('ROUTEID inválido.');

      this.setStatus('info', `Buscando HTML no backend: ${id}...`);

      const resp = await fetchRouteHtmlFromBackend(id);
      const html = resp.html;
      const known = Array.from(this.routeRowById.keys());
      const parsed = parseRouteHtml(html, known, id);

      parsed.routeId = id;
      parsed.kmPercorridos =
        resp.km_logistcs !== null && Number.isFinite(resp.km_logistcs)
          ? normalizeKm(resp.km_logistcs)
          : parsed.kmPercorridos;

      this.parsed = parsed;
      this.applyBasicToWorkbook(parsed);
      this.renderParsedPreview(parsed);

      const mixedKey = getMixedRouteKey(parsed);
      const hasMixedConfig = mixedKey && this.cityConfig[mixedKey];

      if (parsed.citiesCount.size > 1 && !hasMixedConfig) {
        this.routeStatus.set(String(parsed.routeId), 'MISTA');
        this.renderLinksList($('#routes-filter').val());
        $('#btn-apply').prop('disabled', false);
        this.setStatus(
          'info',
          `Rota ${parsed.routeId} tem mais de 1 cidade e não possui cadastro misto. Selecione a cidade que deve ser considerada no KM e clique em "Aplicar".`
        );
        return { status: 'MISTA' };
      }

      try {
        this.applyToWorkbook({ auto: true });
        const destinoFinal = mixedKey || normalizeCity($('#city-select').val());
        this.setStatus('success', `Auto OK: ${parsed.routeId} → ${destinoFinal}.`);
        return { status: 'PROCESSADO' };
      } catch (e) {
        this.routeStatus.set(String(parsed.routeId), 'BASICO');
        this.renderLinksList($('#routes-filter').val());
        $('#btn-apply').prop('disabled', false);
        this.setStatus('info', `Auto: ${parsed.routeId} processado, mas não aplicado. ${e.message}`);
        return { status: 'BASICO', error: e.message };
      }
    },

    async processAllAuto() {
      if (!this.ws) throw new Error('Importe o XLSX primeiro.');

      const routeIds = Array.from(this.routeRowById.keys());
      const pending = routeIds.filter(id => (this.routeStatus.get(id) || 'PENDENTE') === 'PENDENTE');
      const total = pending.length;

      if (total === 0) {
        this.setBatchProgress(0, 0);
        this.setStatus('secondary', 'Nenhuma rota pendente para processar.');
        return;
      }

      $('#btn-process-all').prop('disabled', true);

      let done = 0;
      this.setBatchProgress(done, total);

      for (const id of pending) {
          if (STOP_PROCESS) {
          STOP_PROCESS = false;
          $('#btn-process-all').prop('disabled', false);
          this.setStatus('info', `Processamento interrompido pelo usuário. Concluídas ${done} de ${total}.`);
          this.setBatchProgress(done, total);
          return;
        }
        try {
          await this.processRouteAuto(id);
        } catch (e) {
          this.routeStatus.set(String(id), 'PENDENTE');
          this.setStatus('danger', `Falha na rota ${id}: ${e.message}`);
        }

        done++;
        this.setBatchProgress(done, total);
        await new Promise(r => setTimeout(r, 400));
      }

      $('#btn-process-all').prop('disabled', false);
      this.setStatus('success', `Lote concluído: ${done}/${total}. Rotas mistas sem cadastro misto precisam escolha manual.`);
    },

    bindUI() {
      this.cityConfig = this.loadCityConfig();
      this.renderCityTable();

      $('#xlsx-input').on('change', async (ev) => {
        try {
          const f = ev.target.files[0];
          await this.handleXlsxUpload(f);
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });
      $('#btn-login').on('click', async () => {
        try {
          await fetch(`${BACKEND_BASE}/login`);
          this.setStatus('info', 'Página de login aberta. Faça login no navegador do Mercado Livre.');
        } catch (e) {
          this.setStatus('danger', 'Erro ao abrir a página de login.');
        }
      });

      $('#btn-stop').on('click', () => {
        STOP_PROCESS = true;
        this.setStatus('info', 'Solicitação de parada enviada. O lote será interrompido após a rota atual.');
      });
      $('#btn-add-city').on('click', () => {
        try {
          this.upsertCityFromForm();
          this.setStatus('success', 'Cidade cadastrada/atualizada.');
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });

      $('#city-table-body').on('click', 'button[data-action="del-city"]', (ev) => {
        try {
          const city = $(ev.currentTarget).data('city');
          delete this.cityConfig[city];
          this.saveCityConfig();
          this.renderCityTable();
          this.setStatus('info', `Cidade removida: ${city}`);
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });

      $('#routes-filter').on('input', (ev) => this.renderLinksList(ev.target.value));

      $('#routes-table').on('click', 'button[data-action="copy-link"]', (ev) => {
        const link = $(ev.currentTarget).data('link');
        navigator.clipboard.writeText(String(link));
        this.setStatus('success', 'Link copiado.');
      });

      $('#routes-table').on('click', 'button[data-action="auto"]', async (ev) => {
        try {
          const rid = $(ev.currentTarget).data('routeid');
          await this.processRouteAuto(rid);
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });

      $('#btn-copy-links').on('click', () => {
        try {
          this.copyAllLinks();
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });

      $('#btn-process-all').on('click', async () => {
        try {
          await this.processAllAuto();
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });

      $('#btn-parse').on('click', async () => {
        try {
          await this.processHtml();
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });

      $('#btn-apply').on('click', () => {
        try {
          this.applyToWorkbook();
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });

      $('#btn-export').on('click', () => {
        try {
          this.exportXlsx();
        } catch (e) {
          this.setStatus('danger', e.message);
        }
      });
    }
  };
  $(document).ready(function () {
    App.bindUI();
    App.setStatus('secondary', 'Importe o XLSX para começar.');
  });


})();