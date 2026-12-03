// Leitura do retorno de saldo (planilha que a pessoa do saldo devolve) e
// montagem do Excel de exportação. Funciona no navegador (window.SaldosLib).
(function (root) {
'use strict';

const CATS = {
  MF: { nome: 'M FÁCIL', fill: 'FFE6F5C8', head: 'FF2E7D32' },
  BN: { nome: 'BENEFÍCIO', fill: 'FFDCEBF7', head: 'FF1F5F99' },
  OU: { nome: 'OUTROS CARTÕES', fill: 'FFEFEFEF', head: 'FF6B6B6B' }
};
const CAT_KEYS = ['MF', 'BN', 'OU'];

const norm = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
const digits = v => String(v ?? '').replace(/\D/g, '');
const cpfFmt = v => { const d = digits(v).padStart(11, '0'); return d.length === 11 ? d.replace(/(\d{3})(\d{3})(\d{3})(\d{2})/, '$1.$2.$3-$4') : String(v ?? '').trim(); };
const r2 = n => Math.round((Number(n) || 0) * 100) / 100;
const pad = n => String(n).padStart(2, '0');
const isoOf = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const toIso = v => {
  if (v instanceof Date && !isNaN(v)) return isoOf(v);
  const s = String(v ?? '').trim();
  let m = s.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); if (m) return m[3] + '-' + pad(m[2]) + '-' + pad(m[1]);
  m = s.match(/^\d{4}-\d{2}-\d{2}/); return m ? m[0] : null;
};
const toNum = v => {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  const s = String(v ?? '').replace(/[R$\s]/g, ''); if (!s) return null;
  const n = Number(s.includes(',') ? s.replace(/\./g, '').replace(',', '.') : s); return isFinite(n) ? n : null;
};

// Grupo do produto → categoria. MFACIL (consignado ou cartão) = M FÁCIL;
// CREDCESTA (cartão benefício e operações) = BENEFÍCIO; o resto = OUTROS CARTÕES.
function categoria(grupo, produto) {
  const g = norm(grupo) + ' ' + norm(produto);
  if (g.includes('MFACIL')) return 'MF';
  if (g.includes('CREDCEST')) return 'BN';
  return 'OU';
}

// É a planilha de retorno? (tem uma aba com a coluna "VP Hoje")
function ehRetorno(XLSX, wb) { return !!acharAbaRetorno(XLSX, wb); }
function acharAbaRetorno(XLSX, wb) {
  for (const n of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '', raw: true, blankrows: false });
    for (let i = 0; i < Math.min(rows.length, 6); i++) {
      const h = rows[i].map(norm);
      if (h.includes('CPF') && h.some(x => x === 'VP HOJE')) return { nome: n, rows, hi: i };
    }
  }
  return null;
}

// Lê o retorno e devolve um registro por CPF, com os saldos separados.
function lerRetorno(XLSX, wb, arquivo) {
  const aba = acharAbaRetorno(XLSX, wb);
  if (!aba) throw new Error('Não achei a aba com as colunas CPF e VP Hoje.');
  const H = aba.rows[aba.hi].map(norm);
  const col = (...nomes) => { for (const n of nomes) { const i = H.indexOf(n); if (i >= 0) return i; } return -1; };
  const iFut = H.findIndex(x => /^VP \d{1,2}\/\d{1,2}\/\d{4}/.test(x));
  const C = {
    cpf: col('CPF'), nome: col('NOME'), conv: col('CONVENIO'), grupo: col('GRUPO PRODUTO'), prod: col('PRODUTO'),
    contrato: col('NR CONTRATO', 'CONTRATO'), mat: col('MATRICULA'), tipo: col('TIPO'), atraso: col('DIAS ATRASO'),
    parcela: col('VLR PARCELA'), hoje: col('VP HOJE'), fut: iFut, taxa: col('TAXA MENSAL %', 'TAXA MENSAL', 'TAXA')
  };
  let vencimento = iFut >= 0 ? toIso(aba.rows[aba.hi][iFut]) : null;

  // Aba Info: data em que o retorno foi gerado e data-alvo da projeção.
  let gerado = null;
  const info = wb.SheetNames.find(n => norm(n) === 'INFO');
  if (info) {
    for (const r of XLSX.utils.sheet_to_json(wb.Sheets[info], { header: 1, defval: '', raw: true })) {
      const k = norm(r[0]);
      if (k === 'GERADO EM') gerado = toIso(r[1]);
      if (k.startsWith('DATA-ALVO') || k.startsWith('DATA ALVO')) vencimento = toIso(r[1]) || vencimento;
    }
  }
  if (!gerado) { const m = String(arquivo || '').match(/(20\d{2})(\d{2})(\d{2})/); if (m) gerado = m[1] + '-' + m[2] + '-' + m[3]; }

  const porCpf = new Map();
  const novo = (cpf, nome) => ({ cpf: cpfFmt(cpf), nome: String(nome || '').trim().toUpperCase(), convenio: null, situacao: null,
    mf_hoje: 0, mf_futuro: 0, bn_hoje: 0, bn_futuro: 0, ou_hoje: 0, ou_futuro: 0, contratos: [] });
  const g = (r, i) => i >= 0 ? r[i] : '';
  for (const r of aba.rows.slice(aba.hi + 1)) {
    const d = digits(g(r, C.cpf)); if (!d) continue;
    const k = d.padStart(11, '0');
    if (!porCpf.has(k)) porCpf.set(k, novo(k, g(r, C.nome)));
    const p = porCpf.get(k);
    const cat = categoria(g(r, C.grupo), g(r, C.prod));
    const hoje = r2(toNum(g(r, C.hoje))), fut = r2(toNum(g(r, C.fut)));
    p[cat.toLowerCase() + '_hoje'] = r2(p[cat.toLowerCase() + '_hoje'] + hoje);
    p[cat.toLowerCase() + '_futuro'] = r2(p[cat.toLowerCase() + '_futuro'] + fut);
    // o convênio da linha do cartão vem por extenso ("Gov MA"); o das operações vem cortado
    const cv = String(g(r, C.conv) || '').trim();
    if (cv && (!p.convenio || (norm(g(r, C.tipo)) === 'CARTAO' && !p.convCartao))) { p.convenio = cv; if (norm(g(r, C.tipo)) === 'CARTAO') p.convCartao = true; }
    p.contratos.push({
      cat, convenio: String(g(r, C.conv) || '').trim(), grupo: String(g(r, C.grupo) || '').trim(), produto: String(g(r, C.prod) || '').trim(),
      contrato: String(g(r, C.contrato) || '').trim(), matricula: String(g(r, C.mat) || '').trim(), tipo: String(g(r, C.tipo) || '').trim(),
      atraso: toNum(g(r, C.atraso)), parcela: toNum(g(r, C.parcela)), hoje, futuro: fut, taxa: toNum(g(r, C.taxa))
    });
  }

  // Aba "Resumo por CPF": traz também quem foi consultado e não tem saldo (quitado).
  const res = wb.SheetNames.find(n => norm(n).startsWith('RESUMO'));
  if (res) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[res], { header: 1, defval: '', raw: true, blankrows: false });
    const h = (rows[0] || []).map(norm), ic = h.indexOf('CPF'), inm = h.indexOf('NOME'), isit = h.indexOf('SITUACAO');
    if (ic >= 0) for (const r of rows.slice(1)) {
      const d = digits(r[ic]); if (!d) continue; const k = d.padStart(11, '0');
      if (!porCpf.has(k)) porCpf.set(k, novo(k, inm >= 0 ? r[inm] : ''));
      if (isit >= 0 && String(r[isit]).trim()) porCpf.get(k).situacao = String(r[isit]).trim().toUpperCase();
    }
  }

  const clientes = [...porCpf.values()].map(p => {
    p.total_hoje = r2(p.mf_hoje + p.bn_hoje + p.ou_hoje);
    p.total_futuro = r2(p.mf_futuro + p.bn_futuro + p.ou_futuro);
    delete p.convCartao;
    p.categorias = CAT_KEYS.filter(c => p.contratos.some(x => x.cat === c));
    return p;
  }).sort((a, b) => a.nome.localeCompare(b.nome));
  return { arquivo: arquivo || '', gerado, vencimento, clientes };
}

function somar(lista) {
  const t = { clientes: 0, contratos: 0, SS: { hoje: 0, clientes: 0 } };
  for (const c of CAT_KEYS) { t[c] = { hoje: 0, futuro: 0, clientes: 0, contratos: 0 }; }
  for (const r of lista) {
    t.clientes++;
    const cs = Array.isArray(r.contratos) ? r.contratos : [];
    t.contratos += cs.length;
    for (const c of CAT_KEYS) {
      const k = c.toLowerCase();
      t[c].hoje = r2(t[c].hoje + (Number(r[k + '_hoje']) || 0));
      t[c].futuro = r2(t[c].futuro + (Number(r[k + '_futuro']) || 0));
      const n = cs.filter(x => x.cat === c).length;
      t[c].contratos += n; if (n || Number(r[k + '_hoje'])) t[c].clientes++;
    }
    // saldo lançado à mão, sem separação por produto
    if (r.mf_hoje == null && r.bn_hoje == null && r.ou_hoje == null && r.valor != null && r.valor !== '') {
      t.SS.hoje = r2(t.SS.hoje + (Number(r.valor) || 0)); t.SS.clientes++;
    }
  }
  t.hoje = r2(CAT_KEYS.reduce((a, c) => a + t[c].hoje, 0) + t.SS.hoje);
  t.futuro = r2(CAT_KEYS.reduce((a, c) => a + t[c].futuro, 0));
  return t;
}

// ---------------------------------------------------------------- Excel ----
const MONEY = '"R$" #,##0.00;[Red]-"R$" #,##0.00';
const DATE = 'dd/mm/yyyy';
const brData = s => s ? String(s).slice(0, 10).split('-').reverse().join('/') : '';
const asDate = s => { if (!s) return null; const [y, m, d] = String(s).slice(0, 10).split('-').map(Number); return new Date(Date.UTC(y, m - 1, d, 12)); };
const colL = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const thin = { style: 'thin', color: { argb: 'FFBFC9C5' } };
const box = { top: thin, left: thin, bottom: thin, right: thin };
const fill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const VERDE = 'FF00463C', LIMA = 'FFE6F5C8', CORAL = 'FFFFE3DE', CORAL_H = 'FFC0442F', CINZA = 'FFF3F7F5';

function cabecalho(cell, bg, cor = 'FFFFFFFF') {
  cell.font = { bold: true, color: { argb: cor }, size: 11 };
  cell.fill = fill(bg); cell.border = box;
  cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
}

// lista: solicitações já filtradas; ctx: { filtro, operador: fn(id)->nome, geradoPor }
async function montarExcel(ExcelJS, lista, ctx) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Controle de Saldos'; wb.created = new Date();
  const opName = ctx.operador || (() => '');
  const venc = [...new Set(lista.map(r => r.data_projecao).filter(Boolean))].sort();
  const vencTxt = venc.length === 1 ? brData(venc[0]) : venc.length ? 'ver coluna' : '—';
  const tot = somar(lista);

  // ====================== Aba 1: RESUMO ======================
  const R = wb.addWorksheet('Resumo', { views: [{ showGridLines: false }], properties: { tabColor: { argb: VERDE } } });
  R.columns = [{ width: 34 }, { width: 22 }, { width: 26 }, { width: 24 }, { width: 13 }, { width: 13 }, { width: 22 }, { width: 22 }, { width: 22 }, { width: 18 }];
  R.mergeCells('A1:F1');
  Object.assign(R.getCell('A1'), { value: 'RELATÓRIO DE SALDOS DEVEDORES' });
  R.getCell('A1').font = { bold: true, size: 18, color: { argb: 'FFFFFFFF' } }; R.getCell('A1').fill = fill(VERDE);
  R.getCell('A1').alignment = { vertical: 'middle', indent: 1 }; R.getRow(1).height = 34;
  R.mergeCells('A2:F2');
  R.getCell('A2').value = ctx.filtro || '';
  R.getCell('A2').font = { size: 11, color: { argb: 'FF00463C' } }; R.getCell('A2').fill = fill(LIMA);
  R.getCell('A2').alignment = { indent: 1, wrapText: true }; R.getRow(2).height = 32;

  R.mergeCells('A4:F4');
  R.getCell('A4').value = 'SALDO POR PRODUTO';
  R.getCell('A4').font = { bold: true, size: 13, color: { argb: VERDE } };
  const h1 = ['PRODUTO', 'SALDO HOJE\n(data do retorno)', 'SALDO NO VENCIMENTO\n(à frente: ' + vencTxt + ')', 'DIFERENÇA\n(juros até o vencimento)', 'CLIENTES', 'CONTRATOS'];
  const hr = R.getRow(5); h1.forEach((t, i) => { const c = hr.getCell(i + 1); c.value = t; cabecalho(c, i === 2 || i === 3 ? CORAL_H : VERDE); });
  hr.height = 36;
  let row = 6; const first = row;
  const cats = CAT_KEYS.filter(c => c !== 'OU' || tot.OU.hoje || tot.OU.futuro || tot.OU.contratos);
  for (const c of cats) {
    const r = R.getRow(row);
    r.values = [CATS[c].nome, tot[c].hoje, tot[c].futuro, { formula: `C${row}-B${row}`, result: r2(tot[c].futuro - tot[c].hoje) }, tot[c].clientes, tot[c].contratos];
    r.eachCell({ includeEmpty: true }, (cell, i) => { if (i > 6) return; cell.border = box; cell.fill = fill(i === 1 ? CATS[c].fill : i === 3 || i === 4 ? CORAL : 'FFFFFFFF'); });
    r.getCell(1).font = { bold: true, color: { argb: CATS[c].head } };
    [2, 3, 4].forEach(i => r.getCell(i).numFmt = MONEY); r.height = 22; row++;
  }
  if (tot.SS.clientes) {
    const r = R.getRow(row);
    r.values = ['SEM SEPARAÇÃO (lançado à mão)', tot.SS.hoje, null, null, tot.SS.clientes, 0];
    r.eachCell({ includeEmpty: true }, (cell, i) => { if (i > 6) return; cell.border = box; cell.font = { italic: true, color: { argb: 'FF5B6B66' } }; });
    [2, 3, 4].forEach(i => r.getCell(i).numFmt = MONEY); row++;
  }
  {
    const r = R.getRow(row), l = row - 1;
    r.values = ['TOTAL GERAL', { formula: `SUM(B${first}:B${l})`, result: tot.hoje }, { formula: `SUM(C${first}:C${l})`, result: tot.futuro },
      { formula: `SUM(D${first}:D${l})`, result: r2(tot.futuro - tot.hoje + tot.SS.hoje) }, tot.clientes, tot.contratos];
    r.eachCell({ includeEmpty: true }, (cell, i) => { if (i > 6) return; cell.border = box; cell.fill = fill(VERDE); cell.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }; });
    [2, 3, 4].forEach(i => r.getCell(i).numFmt = MONEY); r.height = 26; row++;
  }
  row++;
  R.mergeCells(`A${row}:F${row}`);
  R.getCell(`A${row}`).value = 'SALDO HOJE = valor para quitar na data em que o retorno foi gerado.   SALDO NO VENCIMENTO = valor estimado na data à frente informada no retorno.';
  R.getCell(`A${row}`).font = { italic: true, size: 10, color: { argb: 'FF5B6B66' } };
  R.getCell(`A${row}`).alignment = { wrapText: true }; R.getRow(row).height = 30;
  row += 2;

  // Por dia de retorno
  R.mergeCells(`A${row}:J${row}`);
  R.getCell(`A${row}`).value = 'SALDO POR DIA DE RETORNO';
  R.getCell(`A${row}`).font = { bold: true, size: 13, color: { argb: VERDE } }; row++;
  const h2 = [['DATA DO RETORNO', VERDE], ['M FÁCIL\nHOJE', CATS.MF.head], ['BENEFÍCIO\nHOJE', CATS.BN.head], ['OUTROS\nHOJE', CATS.OU.head], ['CLIENTES', VERDE], ['CONTRATOS', VERDE],
    ['TOTAL HOJE', VERDE], ['TOTAL NO\nVENCIMENTO', CORAL_H], ['DIFERENÇA', CORAL_H], ['VENCIMENTO', CORAL_H]];
  const hr2 = R.getRow(row); h2.forEach(([t, bg], i) => { const c = hr2.getCell(i + 1); c.value = t; cabecalho(c, bg); }); hr2.height = 36; row++;
  const dias = new Map();
  for (const r of lista) { const k = r.data_retorno || ''; if (!dias.has(k)) dias.set(k, []); dias.get(k).push(r); }
  const d0 = row;
  for (const k of [...dias.keys()].sort().reverse()) {
    const g = dias.get(k), t = somar(g), vs = [...new Set(g.map(x => x.data_projecao).filter(Boolean))];
    const r = R.getRow(row);
    r.values = [k ? asDate(k) : 'SEM RETORNO', t.MF.hoje, t.BN.hoje, t.OU.hoje, t.clientes, t.contratos,
      t.hoje, t.futuro, { formula: `H${row}-G${row}`, result: r2(t.futuro - t.hoje) },
      vs.length === 1 ? asDate(vs[0]) : vs.map(brData).join(' / ')];
    r.eachCell({ includeEmpty: true }, (cell, i) => {
      if (i > 10) return; cell.border = box;
      cell.fill = fill(i === 2 ? CATS.MF.fill : i === 3 ? CATS.BN.fill : i === 4 ? CATS.OU.fill : i >= 8 ? CORAL : i === 7 ? LIMA : 'FFFFFFFF');
      if ([2, 3, 4, 7, 8, 9].includes(i)) cell.numFmt = MONEY;
      if (i === 1 || i === 10) { cell.numFmt = DATE; cell.alignment = { horizontal: 'center' }; }
    });
    r.getCell(1).font = { bold: true }; r.getCell(7).font = { bold: true }; row++;
  }
  if (row > d0) {
    const r = R.getRow(row), l = row - 1, S = c => ({ formula: `SUM(${c}${d0}:${c}${l})`, result: 0 });
    r.values = ['TOTAL', S('B'), S('C'), S('D'), S('E'), S('F'), S('G'), S('H'), S('I'), ''];
    [['B', tot.MF.hoje], ['C', tot.BN.hoje], ['D', tot.OU.hoje], ['E', tot.clientes], ['F', tot.contratos], ['G', tot.hoje], ['H', tot.futuro], ['I', r2(tot.futuro - tot.hoje)]]
      .forEach(([c, v]) => { R.getCell(c + row).value = { formula: `SUM(${c}${d0}:${c}${l})`, result: v }; });
    r.eachCell({ includeEmpty: true }, (cell, i) => { if (i > 10) return; cell.border = box; cell.fill = fill(VERDE); cell.font = { bold: true, color: { argb: 'FFFFFFFF' } }; if ([2, 3, 4, 7, 8, 9].includes(i)) cell.numFmt = MONEY; });
    row++;
  }

  // ====================== Aba 2: SOLICITAÇÕES ======================
  const S = wb.addWorksheet('Solicitações', { views: [{ state: 'frozen', xSplit: 3, ySplit: 2 }], properties: { tabColor: { argb: CATS.BN.head } } });
  const grupos = [
    ['DADOS DA SOLICITAÇÃO', 8, VERDE], ['M FÁCIL', 2, CATS.MF.head], ['BENEFÍCIO', 2, CATS.BN.head], ['OUTROS CARTÕES', 2, CATS.OU.head],
    ['TOTAL', 2, VERDE], ['RETORNO', 5, CORAL_H]
  ];
  const sub = ['DATA SOLICITAÇÃO', 'NOME', 'CPF', 'CONVÊNIO', 'PRODUTO', 'BANCO', 'OPERADOR', 'STATUS',
    'SALDO HOJE', 'SALDO NO VENCIMENTO', 'SALDO HOJE', 'SALDO NO VENCIMENTO', 'SALDO HOJE', 'SALDO NO VENCIMENTO', 'SALDO HOJE', 'SALDO NO VENCIMENTO',
    'DATA RETORNO', 'VENCIMENTO (À FRENTE)', 'PROTOCOLO', 'ARQUIVO DO RETORNO', 'OBS'];
  const larg = [13, 34, 16, 22, 18, 11, 16, 12, 15, 17, 15, 17, 15, 17, 16, 18, 13, 15, 14, 28, 34];
  S.columns = larg.map(w => ({ width: w }));
  let c0 = 1;
  for (const [t, n, bg] of grupos) {
    if (n > 1) S.mergeCells(1, c0, 1, c0 + n - 1);
    const cell = S.getCell(1, c0); cell.value = t; cabecalho(cell, bg);
    for (let i = 0; i < n; i++) { const sc = S.getCell(2, c0 + i); sc.value = sub[c0 - 1 + i]; cabecalho(sc, bg); }
    c0 += n;
  }
  S.getRow(1).height = 22; S.getRow(2).height = 32;
  const sorted = lista.slice();
  let sr = 3, somaH = 0, somaF = 0;
  for (const r of sorted) {
    const x = S.getRow(sr);
    x.values = [asDate(r.data_solicitacao), r.nome, r.cpf, r.convenio || '', r.produto || '', r.banco || '', opName(r.operador_id), r.status,
      num0(r.mf_hoje), num0(r.mf_futuro), num0(r.bn_hoje), num0(r.bn_futuro), num0(r.ou_hoje), num0(r.ou_futuro),
      null, null, asDate(r.data_retorno), asDate(r.data_projecao), r.protocolo || '', r.retorno_arquivo || '', r.obs || ''];
    const temQuebra = r.mf_hoje != null || r.bn_hoje != null || r.ou_hoje != null;
    x.getCell(15).value = temQuebra ? { formula: `I${sr}+K${sr}+M${sr}`, result: r2((+r.mf_hoje || 0) + (+r.bn_hoje || 0) + (+r.ou_hoje || 0)) } : (r.valor != null ? Number(r.valor) : null);
    x.getCell(16).value = temQuebra ? { formula: `J${sr}+L${sr}+N${sr}`, result: r2((+r.mf_futuro || 0) + (+r.bn_futuro || 0) + (+r.ou_futuro || 0)) } : null;
    somaH += temQuebra ? x.getCell(15).value.result : (+r.valor || 0);
    somaF += temQuebra ? x.getCell(16).value.result : 0;
    for (let i = 1; i <= 21; i++) {
      const cell = x.getCell(i); cell.border = box;
      if (i >= 9 && i <= 16) cell.numFmt = MONEY;
      if (i === 1 || i === 17 || i === 18) { cell.numFmt = DATE; cell.alignment = { horizontal: 'center' }; }
      if (i === 9 || i === 10) cell.fill = fill(CATS.MF.fill);
      else if (i === 11 || i === 12) cell.fill = fill(CATS.BN.fill);
      else if (i === 13 || i === 14) cell.fill = fill(CATS.OU.fill);
      else if (i === 15 || i === 16) { cell.fill = fill(LIMA); cell.font = { bold: true }; }
      else if (sr % 2 === 0) cell.fill = fill(CINZA);
    }
    sr++;
  }
  if (sr > 3) {
    const x = S.getRow(sr); x.getCell(2).value = 'TOTAL (' + (sr - 3) + ' solicitações)';
    const vals = { 9: tot.MF.hoje, 10: tot.MF.futuro, 11: tot.BN.hoje, 12: tot.BN.futuro, 13: tot.OU.hoje, 14: tot.OU.futuro, 15: r2(somaH), 16: r2(somaF) };
    for (let i = 9; i <= 16; i++) { const L = colL(i); x.getCell(i).value = { formula: `SUM(${L}3:${L}${sr - 1})`, result: vals[i] }; }
    for (let i = 1; i <= 21; i++) { const cell = x.getCell(i); cell.fill = fill(VERDE); cell.font = { bold: true, color: { argb: 'FFFFFFFF' } }; cell.border = box; if (i >= 9 && i <= 16) cell.numFmt = MONEY; }
    x.height = 22;
  }
  S.autoFilter = { from: { row: 2, column: 1 }, to: { row: Math.max(2, sr - 1), column: 21 } };

  // ====================== Aba 3: CONTRATOS ======================
  const K = wb.addWorksheet('Contratos', { views: [{ state: 'frozen', ySplit: 1 }], properties: { tabColor: { argb: CATS.MF.head } } });
  const kh = ['DATA RETORNO', 'NOME', 'CPF', 'OPERADOR', 'PRODUTO', 'CONVÊNIO', 'PRODUTO NO BANCO', 'CONTRATO', 'TIPO', 'DIAS ATRASO', 'PARCELA', 'SALDO HOJE', 'SALDO NO VENCIMENTO', 'VENCIMENTO (À FRENTE)', 'TAXA % A.M.'];
  K.columns = [13, 34, 16, 16, 16, 30, 34, 22, 11, 11, 13, 15, 17, 15, 11].map(w => ({ width: w }));
  const khr = K.getRow(1); kh.forEach((t, i) => { const c = khr.getCell(i + 1); c.value = t; cabecalho(c, i === 12 || i === 13 ? CORAL_H : VERDE); }); khr.height = 32;
  let kr = 2;
  for (const r of sorted) for (const ct of (Array.isArray(r.contratos) ? r.contratos : [])) {
    const x = K.getRow(kr), cat = CATS[ct.cat] || CATS.OU;
    x.values = [asDate(r.data_retorno), r.nome, r.cpf, opName(r.operador_id), cat.nome, ct.convenio, ct.produto, ct.contrato, ct.tipo,
      ct.atraso ?? null, ct.parcela ?? null, ct.hoje ?? null, ct.futuro ?? null, asDate(r.data_projecao), ct.taxa ?? null];
    for (let i = 1; i <= 15; i++) {
      const cell = x.getCell(i); cell.border = box; cell.fill = fill(cat.fill);
      if ([11, 12, 13].includes(i)) cell.numFmt = MONEY;
      if (i === 1 || i === 14) { cell.numFmt = DATE; cell.alignment = { horizontal: 'center' }; }
    }
    x.getCell(5).font = { bold: true, color: { argb: cat.head } };
    kr++;
  }
  if (kr > 2) {
    const x = K.getRow(kr); x.getCell(2).value = 'TOTAL';
    x.getCell(12).value = { formula: `SUM(L2:L${kr - 1})`, result: tot.hoje };
    x.getCell(13).value = { formula: `SUM(M2:M${kr - 1})`, result: tot.futuro };
    for (let i = 1; i <= 15; i++) { const cell = x.getCell(i); cell.fill = fill(VERDE); cell.font = { bold: true, color: { argb: 'FFFFFFFF' } }; cell.border = box; if (i === 12 || i === 13) cell.numFmt = MONEY; }
  } else {
    K.getCell('B2').value = 'Nenhum contrato: os retornos de saldo ainda não foram importados para estas solicitações.';
  }
  K.autoFilter = { from: { row: 1, column: 1 }, to: { row: Math.max(1, kr - 1), column: 15 } };

  return wb;
}
const num0 = v => v == null || v === '' ? null : Number(v);

root.SaldosLib = { CATS, CAT_KEYS, categoria, ehRetorno, lerRetorno, somar, montarExcel, cpfFmt, digits, toIso };
})(typeof window !== 'undefined' ? window : globalThis);
