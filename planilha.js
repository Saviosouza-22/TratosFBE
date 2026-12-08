/* Tratos FBE — gera a planilha CONFINAMENTO_FBE no formato original.
 * Abre a planilha-modelo (a mesma usada antes do app), acrescenta os dias que vieram do app
 * e devolve o arquivo com todas as abas, fórmulas, gráficos e formatação originais.
 *  - consumo lotes: um bloco por dia (cabeçalho, linha "total" das cargas, um curral por linha, 1º…13º trato)
 *  - abas dos currais: nota da sobra (coluna P) e mudanças de lote / cabeças / dieta
 *  - vagao: cargas com os ingredientes
 * O Excel recalcula tudo ao abrir (Dashboard, Trato do dia, Roteiro vagão etc.). */
(function (global) {
  'use strict';

  /* ---------- utilidades ---------- */
  const colNum = c => { let n = 0; for (const ch of c) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const colStr = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const serial = iso => (Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 864e5;
  const isoDe = ser => new Date(Date.UTC(1899, 11, 30) + Math.round(ser) * 864e5).toISOString().slice(0, 10);
  const addDia = (s, n) => isoDe(serial(s) + n);
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const unesc = s => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const norm = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
  const horaFrac = h => { const m = String(h || '').match(/(\d+):(\d+)/); return m ? (+m[1] * 60 + +m[2]) / 1440 : null; };

  /* desloca referências relativas de uma fórmula (para fórmulas compartilhadas) */
  function moverFormula(f, dr, dc) {
    return f.replace(/("[^"]*")|(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, str, d1, c, d2, r, off, all) => {
      if (str) return str;
      const prev = all[off - 1];
      if (prev && /[A-Za-z0-9_.]/.test(prev)) return m;
      const nc = d1 ? c : colStr(colNum(c) + dc);
      const nr = d2 ? r : String(+r + dr);
      return d1 + nc + d2 + nr;
    });
  }

  /* ---------- planilha (XML de uma aba) ---------- */
  class Aba {
    constructor(xml, strings) {
      this.strings = strings;
      const i = xml.indexOf('<sheetData'), j = xml.indexOf('</sheetData>');
      if (i < 0) throw new Error('aba sem sheetData');
      const abre = xml.indexOf('>', i) + 1;
      this.pre = xml.slice(0, abre); this.pos = xml.slice(j);
      this.rows = new Map();
      const corpo = xml.slice(abre, j);
      const re = /<row\b[^>]*?\br="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g;
      let m; while ((m = re.exec(corpo))) this.rows.set(+m[1], m[0]);
      this.cache = new Map();
    }
    toString() {
      const ns = [...this.rows.keys()].sort((a, b) => a - b);
      for (const n of ns) if (this.cache.has(n)) this.rows.set(n, this._montar(n));
      return this.pre + ns.map(n => this.rows.get(n)).join('') + this.pos;
    }
    maxRow() { return Math.max(0, ...this.rows.keys()); }
    _cells(n) {
      if (this.cache.has(n)) return this.cache.get(n);
      if (!this.rows.has(n)) this.rows.set(n, `<row r="${n}"></row>`);
      const xml = this.rows.get(n);
      const head = xml.match(/^<row\b[^>]*?(\/?)>/);
      let attrs = head[0].replace(/\/?>$/, '').replace(/^<row/, '');
      attrs = attrs.replace(/\sspans="[^"]*"/, '');
      const cells = [];
      if (!head[1]) {
        const re = /<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g; let m;
        while ((m = re.exec(xml))) cells.push({ col: m[1], xml: m[0] });
      }
      const o = { attrs, cells };
      this.cache.set(n, o);
      return o;
    }
    _montar(n) {
      const o = this.cache.get(n);
      o.cells.sort((a, b) => colNum(a.col) - colNum(b.col));
      return `<row${o.attrs}>` + o.cells.map(c => c.xml).join('') + '</row>';
    }
    celulaXml(col, n) { const c = this._cells(n).cells.find(x => x.col === col); return c ? c.xml : null; }
    estilo(col, n) { const x = this.celulaXml(col, n); const m = x && x.match(/\ss="(\d+)"/); return m ? m[1] : null; }
    /* valor gravado (ou o último calculado) */
    valor(col, n) {
      const x = this.celulaXml(col, n); if (!x) return null;
      const t = (x.match(/\st="(\w+)"/) || [])[1];
      if (t === 'inlineStr') { const m = x.match(/<t[^>]*>([\s\S]*?)<\/t>/); return m ? unesc(m[1]) : ''; }
      const v = x.match(/<v>([\s\S]*?)<\/v>/); if (!v) return null;
      if (t === 's') return this.strings.lista[+v[1]];
      if (t === 'str' || t === 'e') return unesc(v[1]);
      if (t === 'b') return v[1] === '1';
      return +v[1];
    }
    temFormula(col, n) { const x = this.celulaXml(col, n); return !!(x && /<f\b/.test(x)); }
    /* grava: {n: número} | {s: texto} | {f: fórmula} | null (vazio) ; s = estilo */
    set(col, n, val, estilo) {
      const o = this._cells(n);
      const idx = o.cells.findIndex(c => c.col === col);
      const velho = idx >= 0 ? o.cells[idx].xml : null;
      if (velho) this._liberarCompartilhada(col, n, velho);
      let s = estilo != null ? estilo : (velho && (velho.match(/\ss="(\d+)"/) || [])[1]);
      const sa = s != null ? ` s="${s}"` : '';
      const ref = col + n;
      let xml;
      if (val == null || val === '') xml = `<c r="${ref}"${sa}/>`;
      else if (val.f != null) xml = `<c r="${ref}"${sa}><f>${esc(val.f)}</f></c>`;
      else if (val.s != null) {
        const k = this.strings.indice(val.s);
        xml = k != null ? `<c r="${ref}"${sa} t="s"><v>${k}</v></c>` : `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${esc(val.s)}</t></is></c>`;
      } else xml = `<c r="${ref}"${sa}><v>${val.n}</v></c>`;
      if (idx >= 0) o.cells[idx] = { col, xml }; else o.cells.push({ col, xml });
    }
    copiarCelula(col, de, para) {   // copia uma célula constante de outra linha (sem fórmula)
      const x = this.celulaXml(col, de); if (!x || /<f\b/.test(x)) return;
      const o = this._cells(para);
      const xml = x.replace(/\br="[A-Z]+\d+"/, `r="${col}${para}"`);
      const idx = o.cells.findIndex(c => c.col === col);
      if (idx >= 0) { this._liberarCompartilhada(col, para, o.cells[idx].xml); o.cells[idx] = { col, xml }; } else o.cells.push({ col, xml });
    }
    /* se a célula é a "mestre" de uma fórmula compartilhada, passa a mestre para a próxima célula */
    _liberarCompartilhada(col, n, xml) {
      const m = xml.match(/<f\b[^>]*\bt="shared"[^>]*>([\s\S]*?)<\/f>/);
      if (!m) return;
      const tag = m[0];
      const ref = (tag.match(/\bref="([^"]+)"/) || [])[1];
      const si = (tag.match(/\bsi="(\d+)"/) || [])[1];
      if (!ref) return;
      const [a, b] = ref.split(':'); if (!b) return;
      const pa = a.match(/([A-Z]+)(\d+)/), pb = b.match(/([A-Z]+)(\d+)/);
      const vertical = pa[1] === pb[1];
      const formula = unesc(m[1]);
      let nc = col, nn = n;
      if (vertical) nn = n + 1; else nc = colStr(colNum(col) + 1);
      if (vertical ? nn > +pb[2] : colNum(nc) > colNum(pb[1])) return;
      const prox = this._cells(nn).cells.find(c => c.col === nc);
      if (!prox || !new RegExp(`<f\\b[^>]*\\bsi="${si}"`).test(prox.xml)) return;
      const nf = moverFormula(formula, nn - n, colNum(nc) - colNum(col));
      const novoRef = `${nc}${nn}:${pb[1]}${pb[2]}`;
      const novaTag = `<f t="shared" ref="${novoRef}" si="${si}">${esc(nf)}</f>`;
      prox.xml = prox.xml.replace(/<f\b[^>]*?\bsi="\d+"[^>]*?(\/>|>[\s\S]*?<\/f>)/, novaTag);
    }
  }

  class Strings {
    constructor(xml) {
      this.lista = []; this.mapa = new Map();
      const re = /<si>([\s\S]*?)<\/si>/g; let m;
      while ((m = re.exec(xml))) {
        const t = unesc((m[1].match(/<t[^>]*>[\s\S]*?<\/t>/g) || []).map(x => x.replace(/<[^>]+>/g, '')).join(''));
        if (!this.mapa.has(t)) this.mapa.set(t, this.lista.length);
        this.lista.push(t);
      }
    }
    indice(t) { return this.mapa.has(t) ? this.mapa.get(t) : null; }
  }

  /* ---------- montagem ---------- */
  async function abrirModelo(JSZip, bytes) {
    const zip = await JSZip.loadAsync(bytes);
    const wb = await zip.file('xl/workbook.xml').async('string');
    const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const alvo = {};
    for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
      const id = (m[0].match(/\bId="([^"]+)"/) || [])[1], t = (m[0].match(/\bTarget="([^"]+)"/) || [])[1];
      alvo[id] = t.replace(/^\/?xl\//, '').replace(/^\//, '');
    }
    const abas = {};
    for (const m of wb.matchAll(/<sheet\b[^>]*>/g)) {
      const nome = unesc((m[0].match(/\bname="([^"]+)"/) || [])[1]);
      const id = (m[0].match(/\br:id="([^"]+)"/) || [])[1];
      abas[nome] = 'xl/' + alvo[id];
    }
    const ssFile = zip.file('xl/sharedStrings.xml');
    const strings = new Strings(ssFile ? await ssFile.async('string') : '');
    return { zip, wb, rels, abas, strings };
  }

  const NOME_ABA = c => (c === 'ADAPTAÇÃO' || norm(c) === 'adaptacao') ? 'Adaptação' : c;
  const CODIGO = b => {
    const t = String(b || '').trim();
    const m = t.match(/^curral\s+(\d+)/i);
    if (m) return 'C' + String(+m[1]).padStart(2, '0');
    if (norm(t) === 'adaptacao') return 'ADAPTAÇÃO';
    return null;
  };

  /* datas de cada linha de uma aba de curral (coluna B: data fixa ou "anterior + 1") */
  function datasDoCurral(aba) {
    const out = new Map(); let ant = null;
    const max = aba.maxRow();
    for (let r = 2; r <= max; r++) {
      const formula = aba.temFormula('B', r);
      let d = null;
      if (!formula) { const v = aba.valor('B', r); if (typeof v === 'number' && v > 30000) d = v; }
      else if (ant != null) d = ant + 1;
      if (d == null) { if (!formula) break; continue; }
      out.set(isoDe(d), r); ant = d;
    }
    return out;
  }

  /**
   * dados = {
   *   hoje, obterDias: async (datas) => [{data, currais:[{curral, dieta, cab, lancamentos:[{kg,hora}]}], cargas:[{hora,dieta,leitura,total,ingredientes}]}],
   *   hist: [{data, curral, lote, entrada, cab, pesoEntrada, gpd, dieta, ms, nota}],
   *   ms: {ENG:71,…}
   * }
   */
  async function gerar(JSZip, bytesModelo, dados, log) {
    log = log || (() => {});
    const M = await abrirModelo(JSZip, bytesModelo);
    const { zip, strings } = M;
    const abrir = async nome => { const p = M.abas[nome]; if (!p) return null; return new Aba(await zip.file(p).async('string'), strings); };
    const salvar = (nome, aba) => zip.file(M.abas[nome], aba.toString());
    const aviso = [];

    /* ---- consumo lotes ---- */
    const cons = await abrir('consumo lotes');
    if (!cons) throw new Error('A planilha-modelo não tem a aba "consumo lotes".');
    let ultimaData = null, ultimaLinha = 0, cab = null;
    for (const [r] of cons.rows) {
      const a = cons.valor('A', r), b = cons.valor('B', r);
      if (typeof a === 'number' && a > 30000) { const d = isoDe(a); if (!ultimaData || d >= ultimaData) ultimaData = d; }
      if (a === 'data' && r > (cab || 0)) cab = r;
      if ((a != null && a !== '') || (b != null && b !== '')) ultimaLinha = Math.max(ultimaLinha, r);
    }
    if (!cab) throw new Error('Não achei o cabeçalho "data / lotes" na aba consumo lotes.');
    // bloco-modelo: cabeçalho, total, currais
    const modelo = { cab, total: cab + 1, currais: [] };
    for (let r = cab + 2; r <= ultimaLinha; r++) { const c = CODIGO(cons.valor('B', r)); if (c) modelo.currais.push({ r, c }); }
    const ultCol = 30; // até AD
    const desde = ultimaData ? addDia(ultimaData, 1) : null;
    const datasNovas = []; for (let d = desde || dados.hoje; d <= dados.hoje; d = addDia(d, 1)) datasNovas.push(d);
    if (datasNovas.length > 120) throw new Error('A planilha-modelo está muito desatualizada (último dia ' + ultimaData + ').');
    log('buscando ' + datasNovas.length + ' dia(s) no app…');
    const diasNovos = (await dados.obterDias(datasNovas)).sort((a, b) => a.data < b.data ? -1 : 1);
    let linha = ultimaLinha + 1;
    const COLS = 'DEFGHIJKLMNOP'.split('');
    for (const dia of diasNovos) {
      const porCurral = {}; dia.currais.forEach(c => porCurral[c.curral] = c);
      const blocoTam = 2 + modelo.currais.length;
      if (linha + blocoTam - 1 > 12000) { aviso.push('A aba consumo lotes chegou ao fim (linha 12000); dias a partir de ' + dia.data + ' não couberam.'); break; }
      // cabeçalho
      for (let k = 1; k <= 19; k++) cons.copiarCelula(colStr(k), modelo.cab, linha);
      // total (cargas do vagão)
      cons.copiarCelula('B', modelo.total, linha + 1);
      const cargas = (dia.cargas || []).slice().sort((a, b) => (a.hora || '') < (b.hora || '') ? -1 : 1);
      cargas.slice(0, 13).forEach((c, i) => cons.set(COLS[i], linha + 1, { n: c.total != null ? c.total : c.leitura }, cons.estilo(COLS[i], modelo.total)));
      // currais
      modelo.currais.forEach((mc, i) => {
        const r = linha + 2 + i;
        ['B', 'C', 'R', 'S'].forEach(col => cons.copiarCelula(col, mc.r, r));
        if (i === 0) cons.set('A', r, { n: serial(dia.data) }, cons.estilo('A', mc.r));
        const c = porCurral[mc.c];
        if (c && c.dieta) cons.set('C', r, { s: c.dieta }, cons.estilo('C', mc.r));
        const kgs = c ? c.lancamentos.map(l => +l.kg).filter(v => v) : [];
        if (kgs.length > 13) { const extra = kgs.splice(12).reduce((s, v) => s + v, 0); kgs.push(extra); }
        COLS.forEach((col, j) => cons.set(col, r, j < kgs.length ? { n: kgs[j] } : null, cons.estilo(col, mc.r)));
        cons.set('Q', r, { f: `SUM(D${r}:P${r})` }, cons.estilo('Q', mc.r));
      });
      log('consumo lotes: ' + dia.data);
      linha += blocoTam;
    }
    salvar('consumo lotes', cons);

    /* ---- abas dos currais ---- */
    const histPor = {};
    dados.hist.forEach(h => { (histPor[h.curral] = histPor[h.curral] || {})[h.data] = h; });
    for (const curral of Object.keys(histPor)) {
      const nome = NOME_ABA(curral);
      const aba = await abrir(nome);
      if (!aba) { aviso.push('Aba ' + nome + ' não existe na planilha-modelo.'); continue; }
      const linhas = datasDoCurral(aba);
      const hs = histPor[curral];
      let mudou = false;
      // sobra (coluna P): só preenche onde está vazia
      for (const d of Object.keys(hs)) {
        const h = hs[d]; const r = linhas.get(d);
        if (h.nota == null || !r || d > dados.hoje) continue;
        const v = aba.valor('P', r);
        if (v === null || v === '') { aba.set('P', r, { n: h.nota }); mudou = true; }
      }
      // mudanças de lote, cabeças e dieta depois do último dia da planilha
      if (ultimaData) {
        const rBase = linhas.get(ultimaData);
        let est = rBase ? { entrada: aba.valor('D', rBase), cab: aba.valor('C', rBase), dieta: aba.valor('G', rBase) } : null;
        const datas = Object.keys(hs).filter(d => d > ultimaData && d <= dados.hoje).sort();
        for (const d of datas) {
          const h = hs[d]; const r = linhas.get(d);
          if (!r) { aviso.push(nome + ': sem linha para ' + d); continue; }
          const ent = h.entrada ? serial(h.entrada) : null;
          const cabN = +h.cab || 0;
          if (!est) est = { entrada: null, cab: null, dieta: null };
          if (ent && ent !== est.entrada && cabN > 0) {
            aba.set('A', r, { s: h.lote || curral });
            aba.set('C', r, { n: cabN });
            aba.set('D', r, { n: ent });
            if (h.pesoEntrada) aba.set('E', r, { n: +h.pesoEntrada });
            if (h.gpd) aba.set('F', r, { n: +h.gpd });
            if (h.dieta) aba.set('G', r, { s: h.dieta });
            if (h.ms) aba.set('H', r, { n: +h.ms });
            aba.set('J', r, { n: +(h.pesoProj || h.pesoEntrada || 0) });
            est = { entrada: ent, cab: cabN, dieta: h.dieta };
            mudou = true; continue;
          }
          if (cabN !== +est.cab && (cabN > 0 || +est.cab > 0)) { aba.set('C', r, { n: cabN }); est.cab = cabN; mudou = true; }
          if (h.dieta && h.dieta !== est.dieta && cabN > 0) {
            aba.set('G', r, { s: h.dieta });
            const ms = h.ms || (dados.ms || {})[h.dieta];
            if (ms) aba.set('H', r, { n: +ms });
            est.dieta = h.dieta; mudou = true;
          }
        }
      }
      if (mudou) salvar(nome, aba);
    }

    /* ---- vagao (cargas com ingredientes) ---- */
    const vag = await abrir('vagao');
    if (vag) {
      const cabV = 2; const colIng = {};
      for (let k = 1; k <= 15; k++) { const t = vag.valor(colStr(k), cabV); if (t) colIng[norm(t)] = colStr(k); }
      const ALIAS = { milhoumido: 'milhoumido', ddg: 'ddg', milho: 'milho', milhograo: 'milho', milhomoido: 'milho', soja: 'soja', farelodesoja: 'soja',
        premistura: 'premistura', premix: 'premistura', nucleo: 'premistura', feno: 'feno', silagem: 'silagem' };
      let ultV = cabV, ultDataV = null;
      for (const [r] of vag.rows) { const a = vag.valor('A', r); if (r > cabV && a != null && a !== '') { ultV = Math.max(ultV, r); if (typeof a === 'number') { const d = isoDe(a); if (!ultDataV || d > ultDataV) ultDataV = d; } } }
      const lim = [ultimaData, ultDataV].filter(Boolean).sort().pop();
      let r = ultV + 1; let n = 0;
      const colTotal = Object.entries(colIng).find(([k]) => k === 'total');
      for (const dia of diasNovos.filter(d => !lim || d.data > lim)) {
        for (const c of (dia.cargas || []).slice().sort((a, b) => (a.hora || '') < (b.hora || '') ? -1 : 1)) {
          vag.set('A', r, { n: serial(dia.data) }, vag.estilo('A', ultV));
          const hf = horaFrac(c.hora); vag.set('B', r, hf != null ? { n: hf } : null, vag.estilo('B', ultV));
          vag.set('C', r, { s: c.dieta }, vag.estilo('C', ultV));
          let cols = [];
          for (const [ing, kg] of Object.entries(c.ingredientes || {})) {
            const k = ALIAS[norm(ing)] || norm(ing); const col = colIng[k];
            if (col) { vag.set(col, r, { n: +kg }, vag.estilo(col, ultV)); cols.push(colNum(col)); }
            else aviso.push('vagao: ingrediente "' + ing + '" não tem coluna na planilha.');
          }
          if (colTotal) {
            const ingCols = Object.entries(colIng).filter(([k]) => Object.values(ALIAS).includes(k)).map(([, c]) => colNum(c));
            const a = colStr(Math.min(...ingCols)), b = colStr(Math.max(...ingCols));
            vag.set(colTotal[1], r, { f: `SUM(${a}${r}:${b}${r})` }, vag.estilo(colTotal[1], ultV));
          }
          r++; n++;
        }
      }
      if (n) {
        salvar('vagao', vag);
        // estende a tabela da aba vagao
        const relsP = M.abas['vagao'].replace(/worksheets\/(sheet\d+\.xml)$/, 'worksheets/_rels/$1.rels');
        const rf = zip.file(relsP);
        if (rf) {
          const rx = await rf.async('string');
          for (const m of rx.matchAll(/Target="([^"]*tables\/[^"]+)"/g)) {
            const tp = 'xl/' + m[1].replace(/^(\.\.\/)+/, '');
            const tf = zip.file(tp); if (!tf) continue;
            let tx = await tf.async('string');
            tx = tx.replace(/(\bref="[A-Z]+\d+:[A-Z]+)(\d+)"/g, (mm, a, b) => +b === ultV ? `${a}${r - 1}"` : mm);
            zip.file(tp, tx);
          }
        }
      }
    }

    /* ---- recalcular ao abrir ---- */
    let wb = M.wb;
    if (/<calcPr\b/.test(wb)) wb = wb.replace(/<calcPr\b([^>]*?)\/?>/, (m, a) => `<calcPr${a.replace(/\s(fullCalcOnLoad|forceFullCalc)="[^"]*"/g, '')} fullCalcOnLoad="1"/>`);
    else wb = wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
    zip.file('xl/workbook.xml', wb);
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      zip.file('xl/_rels/workbook.xml.rels', M.rels.replace(/<Relationship\b[^>]*calcChain[^>]*\/>/, ''));
      const ct = await zip.file('[Content_Types].xml').async('string');
      zip.file('[Content_Types].xml', ct.replace(/<Override\b[^>]*calcChain[^>]*\/>/, ''));
    }
    const out = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 },
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    return { blob: out, ultimaData, diasNovos: diasNovos.map(d => d.data), avisos: aviso };
  }

  global.PlanilhaFBE = { gerar, moverFormula, _Aba: Aba };
})(typeof window !== 'undefined' ? window : globalThis);
