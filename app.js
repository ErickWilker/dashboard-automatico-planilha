'use strict';
/* ============================================================
   Dashboard Automático a partir de Planilha
   Núcleo 100% local (CSV) — nenhuma biblioteca externa.
   O .xlsx é bônus: tenta a SheetJS via CDN só quando há arquivo
   .xlsx e internet; se falhar, pede para salvar como CSV.
   Recursos: múltiplos dashboards em abas (persistidos no
   navegador), download do dashboard em HTML editável, relatório
   em Excel (.xls) e snapshots salvos com comparativo.
   ============================================================ */

/* ---------- Utilidades de número / data (formato brasileiro) ---------- */

function parseNumeroBR(v) {
  if (typeof v === 'number') return isFinite(v) ? v : NaN;
  if (v === null || v === undefined) return NaN;
  let s = String(v).trim().replace(/R\$\s*/gi, '').replace(/\s+/g, '');
  if (!s) return NaN;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.'); // 1.234,56 ou 1.234
  else if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');                  // 1234,56
  const n = parseFloat(s);
  return isFinite(n) ? n : NaN;
}

function formatarMoeda(n) {
  if (!isFinite(n)) return '—';
  return n.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
}
function formatarNumero(n) {
  if (!isFinite(n)) return '—';
  return n.toLocaleString('pt-BR', { maximumFractionDigits: 2 });
}

function parseDataBR(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  if (v === null || v === undefined) return null;
  const s = String(v).trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/); // DD/MM/AAAA
  if (m) {
    let ano = parseInt(m[3], 10); if (ano < 100) ano += 2000;
    const d = new Date(ano, parseInt(m[2], 10) - 1, parseInt(m[1], 10));
    return (d.getFullYear() === ano && d.getMonth() === parseInt(m[2], 10) - 1 && d.getDate() === parseInt(m[1], 10)) ? d : null;
  }
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); // AAAA-MM-DD
  if (m) {
    const d = new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
    return isNaN(d) ? null : d;
  }
  return null;
}

function chaveMes(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); }
function rotuloMes(chave) {
  const meses = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
  const [a, m] = chave.split('-');
  return meses[parseInt(m, 10) - 1] + '/' + a.slice(2);
}
function chaveDia(d) { return chaveMes(d) + '-' + String(d.getDate()).padStart(2, '0'); }
function rotuloDia(chave) { const p = chave.split('-'); return p[2] + '/' + p[1]; }

function escapar(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/* ---------- CSV ---------- */

function detectarSeparador(texto) {
  const primeira = (texto.split(/\r?\n/)[0] || '');
  let pontoVirgula = 0, virgula = 0, aspas = false;
  for (const c of primeira) {
    if (c === '"') aspas = !aspas;
    else if (!aspas && c === ';') pontoVirgula++;
    else if (!aspas && c === ',') virgula++;
  }
  return pontoVirgula >= virgula ? ';' : ',';
}

function parseCSV(texto, separador) {
  const sep = separador || detectarSeparador(texto);
  const linhas = [];
  let campo = '', linha = [], dentroAspas = false;
  const s = String(texto).replace(/^\uFEFF/, '');
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (dentroAspas) {
      if (c === '"') {
        if (s[i + 1] === '"') { campo += '"'; i++; }
        else dentroAspas = false;
      } else campo += c;
    } else if (c === '"') dentroAspas = true;
    else if (c === sep) { linha.push(campo); campo = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && s[i + 1] === '\n') i++;
      linha.push(campo); campo = '';
      if (linha.some(x => String(x).trim() !== '')) linhas.push(linha);
      linha = [];
    } else campo += c;
  }
  linha.push(campo);
  if (linha.some(x => String(x).trim() !== '')) linhas.push(linha);
  if (!linhas.length) return { cabecalho: [], registros: [] };
  const cabecalho = linhas[0].map(h => String(h).trim());
  const registros = linhas.slice(1).map(r => {
    const obj = {};
    cabecalho.forEach((h, i) => { obj[h] = r[i] !== undefined ? String(r[i]).trim() : ''; });
    return obj;
  });
  return { cabecalho, registros };
}

/* ---------- Detecção de tipos e sugestão de colunas ---------- */

function detectarTipoColuna(valores) {
  const limpos = valores.filter(v => v !== null && v !== undefined && String(v).trim() !== '');
  if (!limpos.length) return 'categoria';
  let datas = 0, numeros = 0;
  for (const v of limpos) {
    if (parseDataBR(v)) datas++;
    if (isFinite(parseNumeroBR(v))) numeros++;
  }
  if (datas / limpos.length >= 0.7) return 'data';
  if (numeros / limpos.length >= 0.7) return 'numero';
  return 'categoria';
}

function analisarColunas(cabecalho, registros) {
  const tipos = {};
  cabecalho.forEach(h => { tipos[h] = detectarTipoColuna(registros.map(r => r[h])); });
  const nome = h => h.toLowerCase();
  const colData = cabecalho.find(h => tipos[h] === 'data') || '';
  const numericas = cabecalho.filter(h => tipos[h] === 'numero');
  const colValor =
    numericas.find(h => /valor|total|preço|preco|receita|faturamento|venda/.test(nome(h))) ||
    numericas.slice().sort((a, b) =>
      registros.reduce((s, r) => s + (parseNumeroBR(r[b]) || 0), 0) -
      registros.reduce((s, r) => s + (parseNumeroBR(r[a]) || 0), 0))[0] || '';
  const colCategoria =
    cabecalho.find(h => tipos[h] === 'categoria' && /categoria|produto|item|segmento|tipo/.test(nome(h))) ||
    cabecalho.find(h => tipos[h] === 'categoria') || '';
  return { tipos, colData, colValor, colCategoria };
}

/* ---------- Agregações ---------- */

function valorDe(registro, colValor) { return parseNumeroBR(registro[colValor]); }

function calcularKPIs(registros, colValor, colData) {
  const valores = registros.map(r => valorDe(r, colValor)).filter(isFinite);
  const total = valores.reduce((s, v) => s + v, 0);
  const kpi = {
    total,
    media: valores.length ? total / valores.length : NaN,
    maior: valores.length ? Math.max.apply(null, valores) : NaN,
    menor: valores.length ? Math.min.apply(null, valores) : NaN,
    registros: registros.length,
    variacao: null
  };
  if (colData) {
    const porMes = agregarPorTempo(registros, colValor, colData, 'mes');
    if (porMes.length >= 2) {
      const primeiro = porMes[0].total, ultimo = porMes[porMes.length - 1].total;
      if (primeiro !== 0) kpi.variacao = ((ultimo - primeiro) / Math.abs(primeiro)) * 100;
    }
  }
  return kpi;
}

function agregarPorCategoria(registros, colValor, colCategoria) {
  const mapa = new Map();
  for (const r of registros) {
    const cat = (colCategoria && String(r[colCategoria]).trim()) || '(sem categoria)';
    const v = valorDe(r, colValor);
    if (!mapa.has(cat)) mapa.set(cat, { categoria: cat, total: 0, registros: 0, somaMedia: 0 });
    const item = mapa.get(cat);
    if (isFinite(v)) { item.total += v; item.somaMedia += v; }
    item.registros++;
  }
  const lista = Array.from(mapa.values()).map(i => ({
    categoria: i.categoria, total: i.total, registros: i.registros,
    media: i.registros ? i.somaMedia / i.registros : 0
  }));
  lista.sort((a, b) => b.total - a.total);
  const totalGeral = lista.reduce((s, i) => s + i.total, 0);
  lista.forEach(i => { i.participacao = totalGeral ? (i.total / totalGeral) * 100 : 0; });
  return lista;
}

function agregarPorTempo(registros, colValor, colData, granularidade) {
  if (!colData) return [];
  const comData = registros.map(r => ({ d: parseDataBR(r[colData]), v: valorDe(r, colValor) })).filter(x => x.d && isFinite(x.v));
  if (!comData.length) return [];
  let gran = granularidade;
  if (!gran) {
    const diasDistintos = new Set(comData.map(x => chaveDia(x.d))).size;
    gran = diasDistintos > 31 ? 'mes' : 'dia';
  }
  const mapa = new Map();
  for (const x of comData) {
    const chave = gran === 'mes' ? chaveMes(x.d) : chaveDia(x.d);
    mapa.set(chave, (mapa.get(chave) || 0) + x.v);
  }
  return Array.from(mapa.entries()).sort((a, b) => a[0] < b[0] ? -1 : 1)
    .map(([chave, total]) => ({ chave, rotulo: gran === 'mes' ? rotuloMes(chave) : rotuloDia(chave), total }));
}

function participacaoTop(porCategoria, topN) {
  const n = topN || 5;
  const top = porCategoria.slice(0, n).map(i => ({ categoria: i.categoria, total: i.total, participacao: i.participacao }));
  const resto = porCategoria.slice(n);
  if (resto.length) {
    top.push({
      categoria: 'Outros',
      total: resto.reduce((s, i) => s + i.total, 0),
      participacao: resto.reduce((s, i) => s + i.participacao, 0)
    });
  }
  return top;
}

function filtrarRegistros(registros, opcoes) {
  const { colCategoria, categoria, colData, de, ate } = opcoes;
  return registros.filter(r => {
    if (categoria && colCategoria && String(r[colCategoria]).trim() !== categoria) return false;
    if (colData && (de || ate)) {
      const d = parseDataBR(r[colData]);
      if (!d) return false;
      if (de && d < de) return false;
      if (ate) { const fim = new Date(ate); fim.setHours(23, 59, 59, 999); if (d > fim) return false; }
    }
    return true;
  });
}

/* ---------- HTML dos cartões de KPI (usado no site e no arquivo exportado) ---------- */

function htmlKPIsTexto(kpi, rotuloValor) {
  let html =
    '<div class="kpi"><div class="rotulo">Total (' + escapar(rotuloValor) + ')</div><div class="valor">' + formatarMoeda(kpi.total) + '</div></div>' +
    '<div class="kpi"><div class="rotulo">Média por registro</div><div class="valor">' + formatarMoeda(kpi.media) + '</div></div>' +
    '<div class="kpi"><div class="rotulo">Maior valor</div><div class="valor">' + formatarMoeda(kpi.maior) + '</div></div>' +
    '<div class="kpi"><div class="rotulo">Menor valor</div><div class="valor">' + formatarMoeda(kpi.menor) + '</div></div>' +
    '<div class="kpi"><div class="rotulo">Registros</div><div class="valor">' + kpi.registros + '</div></div>';
  if (kpi.variacao !== null && kpi.variacao !== undefined && isFinite(kpi.variacao)) {
    const cls = kpi.variacao >= 0 ? 'positivo' : 'negativo';
    const sinal = kpi.variacao >= 0 ? '▲ +' : '▼ ';
    html += '<div class="kpi"><div class="rotulo">Variação 1º → último mês</div><div class="valor ' + cls + '">' +
      sinal + kpi.variacao.toFixed(1).replace('.', ',') + '%</div></div>';
  }
  return html;
}

/* ---------- Dados de demonstração (distribuidora de bebidas/higiene) ---------- */

function mulberry32(seed) {
  return function () {
    seed |= 0; seed = seed + 0x6D2B79F5 | 0;
    let t = Math.imul(seed ^ seed >>> 15, 1 | seed);
    t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t;
    return ((t ^ t >>> 14) >>> 0) / 4294967296;
  };
}

function gerarCSVDemo() {
  const rnd = mulberry32(42);
  const produtos = [
    ['Refrigerante 2L (fardo)', 'Bebidas', 42], ['Cerveja lata (cx)', 'Bebidas', 68],
    ['Água mineral 500ml (fardo)', 'Bebidas', 18], ['Suco 1L (cx)', 'Bebidas', 35],
    ['Fralda infantil M (fardo)', 'Higiene', 95], ['Fralda geriátrica G (fardo)', 'Higiene', 120],
    ['Sabonete (cx)', 'Higiene', 28], ['Shampoo 350ml (cx)', 'Higiene', 54],
    ['Arroz 5kg (fardo)', 'Alimentos', 110], ['Feijão 1kg (fardo)', 'Alimentos', 88],
    ['Óleo de soja (cx)', 'Alimentos', 72], ['Café 500g (cx)', 'Alimentos', 64],
    ['Detergente (cx)', 'Limpeza', 24], ['Água sanitária (cx)', 'Limpeza', 19]
  ];
  const vendedores = ['Carlos', 'Mariana', 'Roberto', 'Juliana'];
  const regioes = ['Uberaba', 'Uberlândia', 'Araxá', 'Franca'];
  const linhas = ['Data;Produto;Categoria;Vendedor;Região;Quantidade;Valor'];
  for (let mes = 0; mes < 6; mes++) {
    for (let i = 0; i < 14; i++) {
      const dia = 1 + Math.floor(rnd() * 27);
      const p = produtos[Math.floor(rnd() * produtos.length)];
      const qtd = 2 + Math.floor(rnd() * 22);
      const crescimento = 1 + mes * 0.07; // tendência de alta no semestre
      const valor = qtd * p[2] * (0.9 + rnd() * 0.25) * crescimento;
      const data = String(dia).padStart(2, '0') + '/' + String(mes + 1).padStart(2, '0') + '/2026';
      const valorBR = valor.toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.');
      linhas.push([data, p[0], p[1], vendedores[Math.floor(rnd() * vendedores.length)], regioes[Math.floor(rnd() * regioes.length)], qtd, valorBR].join(';'));
    }
  }
  return linhas.join('\n');
}

/* ---------- Gráficos em SVG (sem biblioteca) ---------- */

const CORES = ['#F2C811', '#4e79a7', '#59a14f', '#e15759', '#f28e2b', '#b07aa1', '#76b7b2', '#edc948'];

function graficoBarrasSVG(dados, largura, altura) {
  largura = largura || 640; altura = altura || 300;
  if (!dados.length) return '<p class="sem-dados">Sem dados para exibir.</p>';
  const max = Math.max.apply(null, dados.map(d => d.total)) || 1;
  const margemE = 8, areaGraf = largura - 170;
  const bh = Math.min(30, (altura - 20) / dados.length - 8);
  let y = 10, partes = '';
  dados.forEach((d, i) => {
    const w = Math.max(2, (d.total / max) * areaGraf);
    partes += '<text x="' + margemE + '" y="' + (y + bh - 8) + '">' + escapar(d.categoria.length > 24 ? d.categoria.slice(0, 23) + '…' : d.categoria) + '</text>';
    partes += '<rect x="160" y="' + y + '" width="' + w + '" height="' + bh + '" rx="3" fill="' + CORES[i % CORES.length] + '"></rect>';
    partes += '<text x="' + (168 + w) + '" y="' + (y + bh - 8) + '">' + escapar(formatarMoeda(d.total)) + '</text>';
    y += bh + 10;
  });
  return '<svg viewBox="0 0 ' + largura + ' ' + Math.max(altura, y + 6) + '" role="img">' + partes + '</svg>';
}

function graficoLinhaSVG(dados, largura, altura) {
  largura = largura || 640; altura = altura || 280;
  if (!dados.length) return '<p class="sem-dados">Sem coluna de data para montar a evolução.</p>';
  const max = Math.max.apply(null, dados.map(d => d.total)) || 1;
  const min = Math.min(0, Math.min.apply(null, dados.map(d => d.total)));
  const padE = 46, padD = 12, padT = 14, padB = 30;
  const iw = largura - padE - padD, ih = altura - padT - padB;
  const px = i => padE + (dados.length === 1 ? iw / 2 : (i / (dados.length - 1)) * iw);
  const py = v => padT + ih - ((v - min) / ((max - min) || 1)) * ih;
  let pontos = '', area = '', marcas = '';
  dados.forEach((d, i) => {
    pontos += px(i).toFixed(1) + ',' + py(d.total).toFixed(1) + ' ';
    marcas += '<circle cx="' + px(i) + '" cy="' + py(d.total) + '" r="3.5" fill="#F2C811"><title>' + escapar(d.rotulo + ': ' + formatarMoeda(d.total)) + '</title></circle>';
    if (dados.length <= 14 || i % Math.ceil(dados.length / 12) === 0)
      marcas += '<text x="' + px(i) + '" y="' + (altura - 8) + '" text-anchor="middle">' + escapar(d.rotulo) + '</text>';
  });
  area = 'M' + px(0) + ',' + py(dados[0].total) + ' L' + pontos.trim().split(' ').join(' L') + ' L' + px(dados.length - 1) + ',' + (padT + ih) + ' L' + px(0) + ',' + (padT + ih) + ' Z';
  const grade = '<line x1="' + padE + '" y1="' + (padT + ih) + '" x2="' + (largura - padD) + '" y2="' + (padT + ih) + '" stroke="#2e3644"/>' +
    '<text x="2" y="' + (padT + 8) + '">' + escapar(formatarNumero(max)) + '</text>';
  return '<svg viewBox="0 0 ' + largura + ' ' + altura + '" role="img">' + grade +
    '<path d="' + area + '" fill="rgba(242,200,17,0.18)"></path>' +
    '<polyline points="' + pontos.trim() + '" fill="none" stroke="#F2C811" stroke-width="2.5"></polyline>' + marcas + '</svg>';
}

function graficoRoscaSVG(dados, tamanho) {
  tamanho = tamanho || 210;
  if (!dados.length) return '<p class="sem-dados">Sem dados para exibir.</p>';
  const r = 78, c = 2 * Math.PI * r, cx = tamanho / 2, cy = tamanho / 2;
  let acumulado = 0, circulos = '', legenda = '<ul class="legenda">';
  dados.forEach((d, i) => {
    const fracao = Math.max(0, d.participacao) / 100;
    const traco = fracao * c;
    circulos += '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="none" stroke="' + CORES[i % CORES.length] +
      '" stroke-width="26" stroke-dasharray="' + traco.toFixed(1) + ' ' + (c - traco).toFixed(1) +
      '" stroke-dashoffset="' + (-acumulado * c).toFixed(1) + '" transform="rotate(-90 ' + cx + ' ' + cy + ')"><title>' +
      escapar(d.categoria + ': ' + d.participacao.toFixed(1).replace('.', ',') + '%') + '</title></circle>';
    acumulado += fracao;
    legenda += '<li><span class="cor" style="background:' + CORES[i % CORES.length] + '"></span>' +
      escapar(d.categoria) + ' — <b>' + d.participacao.toFixed(1).replace('.', ',') + '%</b></li>';
  });
  legenda += '</ul>';
  return '<svg viewBox="0 0 ' + tamanho + ' ' + tamanho + '" style="max-width:' + tamanho + 'px" role="img">' + circulos + '</svg>' + legenda;
}

/* ============================================================
   SNAPSHOTS SALVOS + COMPARATIVO (totais gerais, sem filtro)
   ============================================================ */

function criarSnapshot(op) {
  return {
    id: op.id || ('snap-' + Date.now() + '-' + Math.floor(Math.random() * 1e6)),
    titulo: op.titulo || 'Dashboard',
    aba: op.aba || '',
    salvoEm: op.salvoEm || new Date().toISOString(),
    colunas: { data: op.colunas.data || '', valor: op.colunas.valor || '', categoria: op.colunas.categoria || '' },
    kpi: {
      total: op.kpi.total, media: op.kpi.media, maior: op.kpi.maior, menor: op.kpi.menor,
      registros: op.kpi.registros, variacao: (op.kpi.variacao === undefined ? null : op.kpi.variacao)
    },
    porCategoria: (op.porCategoria || []).map(c => ({
      categoria: c.categoria, total: c.total, participacao: c.participacao, media: c.media, registros: c.registros
    })),
    porPeriodo: (op.porPeriodo || []).map(p => ({ chave: p.chave, rotulo: p.rotulo, total: p.total }))
  };
}

function diferenca(anterior, atual) {
  const a = isFinite(anterior) ? anterior : 0;
  const b = isFinite(atual) ? atual : 0;
  const dif = b - a;
  return { anterior: a, atual: b, dif, difPct: a !== 0 ? (dif / Math.abs(a)) * 100 : null };
}

function compararDashboards(base, atual) {
  const campos = [
    ['total', 'Total'], ['media', 'Média por registro'], ['maior', 'Maior valor'],
    ['menor', 'Menor valor'], ['registros', 'Registros']
  ];
  const kpis = campos.map(([chave, rotulo]) => {
    const d = diferenca(base.kpi[chave], atual.kpi[chave]);
    return { chave, rotulo, anterior: d.anterior, atual: d.atual, dif: d.dif, difPct: d.difPct };
  });
  const nomes = new Set();
  (base.porCategoria || []).forEach(c => nomes.add(c.categoria));
  (atual.porCategoria || []).forEach(c => nomes.add(c.categoria));
  const categorias = Array.from(nomes).map(nome => {
    const b = (base.porCategoria || []).find(c => c.categoria === nome);
    const a = (atual.porCategoria || []).find(c => c.categoria === nome);
    const d = diferenca(b ? b.total : 0, a ? a.total : 0);
    return {
      categoria: nome, anterior: d.anterior, atual: d.atual, dif: d.dif, difPct: d.difPct,
      situacao: b && a ? 'ambos' : (a ? 'novo' : 'sumiu')
    };
  });
  categorias.sort((x, y) => y.atual - x.atual || y.anterior - x.anterior);
  return { kpis, categorias };
}

/* ============================================================
   RELATÓRIO EM EXCEL (.xls — planilha HTML com células de verdade)
   Números vão com ponto decimal para o Excel ler como número.
   ============================================================ */

function numXLS(n, casas) {
  if (n === null || n === undefined || !isFinite(n)) return '';
  return Number(n).toFixed(casas === undefined ? 2 : casas);
}

function gerarXLS(dados) {
  const k = dados.kpi;
  const linhas = [];
  const titulo = escapar(dados.titulo || 'Relatório');
  linhas.push('<table>');
  linhas.push('<tr><td colspan="5" style="font-size:16pt;font-weight:bold">' + titulo + '</td></tr>');
  linhas.push('<tr><td colspan="5">Relatório gerado pelo Dashboard Automático a partir de Planilha</td></tr>');
  linhas.push('<tr><td></td></tr>');
  linhas.push('<tr><td colspan="5" style="font-weight:bold;background:#F2C811">Resumo (KPIs)</td></tr>');
  linhas.push('<tr><td style="font-weight:bold">Indicador</td><td style="font-weight:bold">Valor</td></tr>');
  linhas.push('<tr><td>Total (' + escapar(dados.rotuloValor || 'Valor') + ')</td><td>' + numXLS(k.total) + '</td></tr>');
  linhas.push('<tr><td>Média por registro</td><td>' + numXLS(k.media) + '</td></tr>');
  linhas.push('<tr><td>Maior valor</td><td>' + numXLS(k.maior) + '</td></tr>');
  linhas.push('<tr><td>Menor valor</td><td>' + numXLS(k.menor) + '</td></tr>');
  linhas.push('<tr><td>Registros</td><td>' + numXLS(k.registros, 0) + '</td></tr>');
  if (k.variacao !== null && k.variacao !== undefined && isFinite(k.variacao))
    linhas.push('<tr><td>Variação 1º → último mês (%)</td><td>' + numXLS(k.variacao) + '</td></tr>');
  linhas.push('<tr><td></td></tr>');
  linhas.push('<tr><td colspan="5" style="font-weight:bold;background:#F2C811">Por categoria</td></tr>');
  linhas.push('<tr><td style="font-weight:bold">Categoria</td><td style="font-weight:bold">Total</td><td style="font-weight:bold">% do total</td><td style="font-weight:bold">Média</td><td style="font-weight:bold">Registros</td></tr>');
  (dados.porCategoria || []).forEach(c => {
    linhas.push('<tr><td>' + escapar(c.categoria) + '</td><td>' + numXLS(c.total) + '</td><td>' +
      numXLS(c.participacao) + '</td><td>' + numXLS(c.media) + '</td><td>' + numXLS(c.registros, 0) + '</td></tr>');
  });
  linhas.push('<tr><td></td></tr>');
  linhas.push('<tr><td colspan="5" style="font-weight:bold;background:#F2C811">Por período</td></tr>');
  linhas.push('<tr><td style="font-weight:bold">Período</td><td style="font-weight:bold">Total</td></tr>');
  (dados.porPeriodo || []).forEach(p => {
    linhas.push('<tr><td>' + escapar(p.rotulo) + '</td><td>' + numXLS(p.total) + '</td></tr>');
  });
  if (dados.comparativo) {
    const comp = dados.comparativo;
    linhas.push('<tr><td></td></tr>');
    linhas.push('<tr><td colspan="5" style="font-weight:bold;background:#F2C811">Comparativo com o dashboard salvo' +
      (dados.comparativoTitulo ? ' (' + escapar(dados.comparativoTitulo) + ')' : '') + ' — totais gerais, sem filtros</td></tr>');
    linhas.push('<tr><td style="font-weight:bold">Categoria</td><td style="font-weight:bold">Anterior (salvo)</td><td style="font-weight:bold">Atual</td><td style="font-weight:bold">Diferença (R$)</td><td style="font-weight:bold">Diferença (%)</td></tr>');
    comp.categorias.forEach(c => {
      linhas.push('<tr><td>' + escapar(c.categoria) + '</td><td>' + numXLS(c.anterior) + '</td><td>' + numXLS(c.atual) +
        '</td><td>' + numXLS(c.dif) + '</td><td>' + (c.difPct === null ? '' : numXLS(c.difPct)) + '</td></tr>');
    });
    const totalComp = comp.kpis.find(x => x.chave === 'total');
    if (totalComp) {
      linhas.push('<tr><td style="font-weight:bold">TOTAL GERAL</td><td>' + numXLS(totalComp.anterior) + '</td><td>' +
        numXLS(totalComp.atual) + '</td><td>' + numXLS(totalComp.dif) + '</td><td>' +
        (totalComp.difPct === null ? '' : numXLS(totalComp.difPct)) + '</td></tr>');
    }
  }
  linhas.push('</table>');
  return '<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">' +
    '<head><meta charset="UTF-8">' +
    '<!--[if gte mso 9]><xml><x:ExcelWorkbook><x:ExcelWorksheets><x:ExcelWorksheet><x:Name>Relatório</x:Name>' +
    '<x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions></x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook></xml><![endif]-->' +
    '</head><body>' + linhas.join('\n') + '</body></html>';
}

/* ============================================================
   DASHBOARD EM ARQUIVO HTML ÚNICO E EDITÁVEL
   O arquivo baixado traz os dados embutidos e a mesma lógica:
   abre offline em qualquer navegador, com título editável,
   filtros e modo apresentação.
   ============================================================ */

const CSS_EXPORTADO = [
  ':root{--fundo:#0e1116;--cartao:#1a1f27;--cartao2:#222834;--borda:#2e3644;--texto:#f3f4f6;--suave:#9aa4b2;--amarelo:#F2C811;--verde:#59a14f;--vermelho:#e15759}',
  '*{box-sizing:border-box}body{margin:0;font-family:"Segoe UI",system-ui,Arial,sans-serif;background:var(--fundo);color:var(--texto)}',
  'header{padding:14px 22px;background:#0a0c10;border-bottom:3px solid var(--amarelo);display:flex;justify-content:space-between;gap:14px;flex-wrap:wrap;align-items:center}',
  '.logo{font-size:20px}.logo b{color:var(--amarelo)}.priv{color:var(--suave);font-size:13px}',
  'main{max-width:1180px;margin:0 auto;padding:18px 16px 40px}',
  '.cartao{background:var(--cartao);border:1px solid var(--borda);border-radius:10px;padding:18px;margin-bottom:18px}',
  '.cartao h3{margin:0 0 12px;font-size:15px}',
  'label{display:flex;flex-direction:column;gap:6px;font-size:13px;color:var(--suave);flex:1;min-width:160px}',
  'select,input{background:#0d1015;color:var(--texto);border:1px solid var(--borda);border-radius:8px;padding:10px;font-size:15px}',
  '.linha{display:flex;gap:14px;flex-wrap:wrap}.acoes{display:flex;gap:12px;flex-wrap:wrap;margin-top:16px}',
  'button{background:var(--cartao2);color:var(--texto);border:1px solid var(--borda);border-radius:8px;padding:12px 18px;font-size:15px;cursor:pointer}',
  'button.amarelo{background:var(--amarelo);color:#141414;font-weight:700;border-color:var(--amarelo)}',
  'h1{font-size:26px;margin:6px 0 16px}',
  '.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:14px;margin-bottom:18px}',
  '.kpi{background:var(--cartao);border:1px solid var(--borda);border-left:5px solid var(--amarelo);border-radius:10px;padding:16px}',
  '.kpi .rotulo{color:var(--suave);font-size:12px;text-transform:uppercase;letter-spacing:.06em}',
  '.kpi .valor{font-size:26px;font-weight:700;margin-top:6px}.kpi .valor.positivo{color:#7ac74f}.kpi .valor.negativo{color:var(--vermelho)}',
  '.grade{display:grid;grid-template-columns:1fr 1fr;gap:18px}.largo{grid-column:span 2}',
  '@media (max-width:760px){.grade{grid-template-columns:1fr}.largo{grid-column:span 1}}',
  'svg{width:100%;height:auto;display:block}svg text{fill:var(--suave);font-size:11px}',
  '.rosca-wrap{display:flex;gap:16px;align-items:center;flex-wrap:wrap}',
  '.legenda{list-style:none;margin:0;padding:0;font-size:13px}.legenda li{margin:6px 0;display:flex;gap:8px;align-items:center}',
  '.legenda .cor{width:12px;height:12px;border-radius:3px;display:inline-block}',
  '.tabela-wrap{overflow-x:auto}table{width:100%;border-collapse:collapse;font-size:14px}',
  'th,td{padding:9px 10px;border-bottom:1px solid var(--borda);text-align:left}',
  'th{color:var(--suave);text-transform:uppercase;font-size:11px;letter-spacing:.05em}',
  '.sem-dados{color:var(--suave);padding:22px;text-align:center}',
  '#apresentacao{position:fixed;inset:0;background:#05070a;z-index:50;padding:26px 34px;overflow:auto}',
  '.apres-topo{display:flex;justify-content:space-between;align-items:center;gap:14px;flex-wrap:wrap;margin-bottom:22px}',
  '#apres-titulo{font-size:24px;font-weight:700;color:var(--amarelo)}',
  '.slide h2{font-size:30px;margin:8px 0 22px}.kpis-grandes{grid-template-columns:repeat(auto-fit,minmax(230px,1fr))}.kpis-grandes .kpi .valor{font-size:42px}',
  '.slide-duas{display:grid;grid-template-columns:1.2fr 1fr;gap:26px}@media (max-width:820px){.slide-duas{grid-template-columns:1fr}}',
  '@media print{body{background:#fff;color:#111}header,.filtros,#apresentacao{display:none !important}.cartao,.kpi{background:#fff;border-color:#ccc}.kpi .valor,.cartao h3,h1{color:#111}svg text{fill:#444}}'
].join('\n');

/* Lógica da tela do arquivo exportado. É convertida em texto e
   embutida no HTML baixado — por isso só usa as funções puras
   acima e o objeto window.__DADOS__. */
function scriptExportadoUI() {
  var D = window.__DADOS__;
  var $ = function (id) { return document.getElementById(id); };
  var slideAtual = 0;
  function regsFiltrados() {
    var de = $('f-de').value ? parseDataBR($('f-de').value) : null;
    var ate = $('f-ate').value ? parseDataBR($('f-ate').value) : null;
    return filtrarRegistros(D.registros, {
      colCategoria: D.colunas.categoria, categoria: $('f-cat').value,
      colData: D.colunas.data, de: de, ate: ate
    });
  }
  function linhasRanking(porCat, comMedia) {
    return porCat.map(function (c, i) {
      var linha = '<tr><td>' + (i + 1) + '</td><td>' + escapar(c.categoria) + '</td><td>' + formatarMoeda(c.total) +
        '</td><td>' + c.participacao.toFixed(1).replace('.', ',') + '%</td>';
      if (comMedia) linha += '<td>' + formatarMoeda(c.media) + '</td><td>' + c.registros + '</td>';
      return linha + '</tr>';
    }).join('');
  }
  function atualizar() {
    var regs = regsFiltrados();
    var kpi = calcularKPIs(regs, D.colunas.valor, D.colunas.data);
    var porCat = agregarPorCategoria(regs, D.colunas.valor, D.colunas.categoria);
    var porTempo = agregarPorTempo(regs, D.colunas.valor, D.colunas.data);
    var titulo = $('titulo').value.trim() || 'Relatório';
    document.title = titulo;
    $('dash-titulo').textContent = titulo;
    $('apres-titulo').textContent = titulo;
    $('slide1-titulo').textContent = titulo;
    $('kpis').innerHTML = htmlKPIsTexto(kpi, D.colunas.valor);
    $('slide-kpis').innerHTML = htmlKPIsTexto(kpi, D.colunas.valor);
    $('graf-barras').innerHTML = graficoBarrasSVG(porCat.slice(0, 10));
    $('slide-barras').innerHTML = graficoBarrasSVG(porCat.slice(0, 10), 720, 380);
    $('graf-linha').innerHTML = graficoLinhaSVG(porTempo);
    $('slide-linha').innerHTML = graficoLinhaSVG(porTempo, 980, 420);
    $('graf-rosca').innerHTML = graficoRoscaSVG(participacaoTop(porCat, 5));
    $('ranking').querySelector('tbody').innerHTML = linhasRanking(porCat, true) ||
      '<tr><td colspan="6" class="sem-dados">Nenhum registro com os filtros atuais.</td></tr>';
    $('slide-tabela').querySelector('tbody').innerHTML = linhasRanking(porCat, false);
  }
  function mostrarSlide(n) {
    slideAtual = ((n % 3) + 3) % 3;
    var slides = document.querySelectorAll('#apresentacao .slide');
    for (var i = 0; i < slides.length; i++)
      slides[i].hidden = parseInt(slides[i].getAttribute('data-slide'), 10) !== slideAtual;
    $('apres-indicador').textContent = (slideAtual + 1) + ' / 3';
  }
  function sair() {
    $('apresentacao').hidden = true;
    if (document.fullscreenElement) document.exitFullscreen().catch(function () {});
  }
  document.addEventListener('DOMContentLoaded', function () {
    var cats = [];
    if (D.colunas.categoria) {
      D.registros.forEach(function (r) {
        var c = String(r[D.colunas.categoria] || '').trim();
        if (c && cats.indexOf(c) < 0) cats.push(c);
      });
      cats.sort();
    }
    $('f-cat').innerHTML = '<option value="">Todas</option>' + cats.map(function (c) {
      return '<option value="' + escapar(c) + '">' + escapar(c) + '</option>';
    }).join('');
    if (!D.colunas.data) { $('f-de').disabled = true; $('f-ate').disabled = true; }
    ['f-cat', 'f-de', 'f-ate', 'titulo'].forEach(function (id) { $(id).addEventListener('input', atualizar); });
    $('btn-imprimir').addEventListener('click', function () { window.print(); });
    $('btn-apresentar').addEventListener('click', function () {
      $('apresentacao').hidden = false; mostrarSlide(0);
      if (document.documentElement.requestFullscreen) document.documentElement.requestFullscreen().catch(function () {});
    });
    $('apres-sair').addEventListener('click', sair);
    $('apres-ant').addEventListener('click', function () { mostrarSlide(slideAtual - 1); });
    $('apres-prox').addEventListener('click', function () { mostrarSlide(slideAtual + 1); });
    document.addEventListener('keydown', function (e) {
      if ($('apresentacao').hidden) return;
      if (e.key === 'ArrowRight') mostrarSlide(slideAtual + 1);
      else if (e.key === 'ArrowLeft') mostrarSlide(slideAtual - 1);
      else if (e.key === 'Escape') sair();
    });
    atualizar();
  });
}

function gerarHTMLExportavel(dados) {
  const colunas = dados.colunas;
  const regs = dados.registros || [];
  const kpi = calcularKPIs(regs, colunas.valor, colunas.data);
  const porCat = agregarPorCategoria(regs, colunas.valor, colunas.categoria);
  const porTempo = agregarPorTempo(regs, colunas.valor, colunas.data);
  const titulo = dados.titulo || 'Relatório';
  const ranking = porCat.map((c, i) =>
    '<tr><td>' + (i + 1) + '</td><td>' + escapar(c.categoria) + '</td><td>' + formatarMoeda(c.total) +
    '</td><td>' + c.participacao.toFixed(1).replace('.', ',') + '%</td><td>' + formatarMoeda(c.media) +
    '</td><td>' + c.registros + '</td></tr>').join('');
  const rankingSlide = porCat.map((c, i) =>
    '<tr><td>' + (i + 1) + '</td><td>' + escapar(c.categoria) + '</td><td>' + formatarMoeda(c.total) +
    '</td><td>' + c.participacao.toFixed(1).replace('.', ',') + '%</td></tr>').join('');
  const funcoes = [parseNumeroBR, formatarMoeda, formatarNumero, parseDataBR, chaveMes, rotuloMes,
    chaveDia, rotuloDia, escapar, valorDe, calcularKPIs, agregarPorCategoria, agregarPorTempo,
    participacaoTop, filtrarRegistros, htmlKPIsTexto, graficoBarrasSVG, graficoLinhaSVG, graficoRoscaSVG];
  const scriptLogica = 'const CORES = ' + JSON.stringify(CORES) + ';\n' +
    funcoes.map(f => f.toString()).join('\n') + '\n' + scriptExportadoUI.toString() + '\nscriptExportadoUI();';
  const dadosJSON = JSON.stringify({ titulo, colunas, registros: regs }).replace(/</g, '\\u003c');
  return '<!DOCTYPE html>\n<html lang="pt-BR">\n<head>\n<meta charset="UTF-8">\n' +
    '<meta name="viewport" content="width=device-width, initial-scale=1.0">\n<title>' + escapar(titulo) + '</title>\n' +
    '<style>\n' + CSS_EXPORTADO + '\n</style>\n</head>\n<body>\n' +
    '<header><div class="logo">Dashboard<b>Automático</b></div>' +
    '<div class="priv">🔒 Arquivo autossuficiente: funciona offline, os dados estão dentro dele.</div></header>\n<main>\n' +
    '<section class="cartao filtros"><div class="linha">' +
    '<label>Título da apresentação <input type="text" id="titulo" value="' + escapar(titulo) + '"></label>' +
    '<label>Categoria <select id="f-cat"><option value="">Todas</option></select></label>' +
    '<label>De <input type="date" id="f-de"></label><label>Até <input type="date" id="f-ate"></label></div>' +
    '<div class="acoes"><button type="button" id="btn-apresentar" class="amarelo">🖥️ Modo apresentação</button>' +
    '<button type="button" id="btn-imprimir">🖨️ Imprimir / salvar em PDF</button></div></section>\n' +
    '<h1 id="dash-titulo">' + escapar(titulo) + '</h1>\n' +
    '<div class="kpis" id="kpis">' + htmlKPIsTexto(kpi, colunas.valor) + '</div>\n' +
    '<div class="grade">' +
    '<div class="cartao"><h3>Evolução no tempo</h3><div id="graf-linha">' + graficoLinhaSVG(porTempo) + '</div></div>' +
    '<div class="cartao"><h3>Participação das maiores categorias</h3><div id="graf-rosca" class="rosca-wrap">' + graficoRoscaSVG(participacaoTop(porCat, 5)) + '</div></div>' +
    '<div class="cartao largo"><h3>Total por categoria (top 10)</h3><div id="graf-barras">' + graficoBarrasSVG(porCat.slice(0, 10)) + '</div></div>' +
    '<div class="cartao largo"><h3>Ranking completo</h3><div class="tabela-wrap"><table id="ranking"><thead><tr><th>#</th><th>Categoria</th><th>Total</th><th>% do total</th><th>Média</th><th>Registros</th></tr></thead><tbody>' + ranking + '</tbody></table></div></div>' +
    '</div>\n</main>\n' +
    '<div id="apresentacao" hidden><div class="apres-topo"><span id="apres-titulo">' + escapar(titulo) + '</span>' +
    '<span><button type="button" id="apres-ant">◀ Anterior</button> <span id="apres-indicador">1 / 3</span> ' +
    '<button type="button" id="apres-prox">Próximo ▶</button> <button type="button" id="apres-sair">✕ Sair (Esc)</button></span></div>' +
    '<section class="slide" data-slide="0"><h2 id="slide1-titulo">' + escapar(titulo) + '</h2><div class="kpis kpis-grandes" id="slide-kpis">' + htmlKPIsTexto(kpi, colunas.valor) + '</div></section>' +
    '<section class="slide" data-slide="1" hidden><h2>Evolução no tempo</h2><div id="slide-linha">' + graficoLinhaSVG(porTempo, 980, 420) + '</div></section>' +
    '<section class="slide" data-slide="2" hidden><h2>Categorias e ranking</h2><div class="slide-duas"><div id="slide-barras">' + graficoBarrasSVG(porCat.slice(0, 10), 720, 380) + '</div>' +
    '<div class="tabela-wrap"><table id="slide-tabela"><thead><tr><th>#</th><th>Categoria</th><th>Total</th><th>%</th></tr></thead><tbody>' + rankingSlide + '</tbody></table></div></div></section></div>\n' +
    '<script>window.__DADOS__ = ' + dadosJSON + ';</' + 'script>\n' +
    '<script>\n' + scriptLogica + '\n</' + 'script>\n</body>\n</html>';
}

/* ============================================================
   ABAS DE DASHBOARDS (lógica pura — a persistência fica no navegador)
   ============================================================ */

let proximoIdAba = 1;
function criarAba(nome) {
  return {
    id: 'aba-' + (proximoIdAba++) + '-' + Date.now(),
    nome: nome || 'Dashboard',
    titulo: 'Relatório de Vendas',
    cabecalho: [], registros: [],
    colData: '', colValor: '', colCategoria: '',
    filtros: { categoria: '', de: '', ate: '' }
  };
}
function criarEstadoAbas() {
  const a = criarAba('Dashboard 1');
  return { abas: [a], ativaId: a.id };
}
function adicionarAba(estadoAbas, nome) {
  const a = criarAba(nome || ('Dashboard ' + (estadoAbas.abas.length + 1)));
  estadoAbas.abas.push(a);
  estadoAbas.ativaId = a.id;
  return a;
}
function excluirAba(estadoAbas, id) {
  if (estadoAbas.abas.length <= 1) return false; // mantém no mínimo 1 aba
  const idx = estadoAbas.abas.findIndex(a => a.id === id);
  if (idx < 0) return false;
  estadoAbas.abas.splice(idx, 1);
  if (estadoAbas.ativaId === id) estadoAbas.ativaId = estadoAbas.abas[Math.max(0, idx - 1)].id;
  return true;
}
function serializarAbas(estadoAbas) { return JSON.stringify(estadoAbas); }
function desserializarAbas(json) {
  try {
    const obj = typeof json === 'string' ? JSON.parse(json) : json;
    if (!obj || !Array.isArray(obj.abas) || !obj.abas.length) return criarEstadoAbas();
    obj.abas = obj.abas.map(a => {
      const base = criarAba(a.nome || 'Dashboard');
      return Object.assign(base, a, { filtros: Object.assign({ categoria: '', de: '', ate: '' }, a.filtros || {}) });
    });
    if (!obj.abas.some(a => a.id === obj.ativaId)) obj.ativaId = obj.abas[0].id;
    return obj;
  } catch (e) { return criarEstadoAbas(); }
}

/* ============================================================
   PARTE DO NAVEGADOR (ignorada nos testes em Node)
   ============================================================ */
if (typeof document !== 'undefined') {
  const CHAVE_ABAS = 'dashboardAutomatico.abas.v1';
  const CHAVE_SNAPS = 'dashboardAutomatico.snapshots.v1';
  const $ = id => document.getElementById(id);
  let abasState = criarEstadoAbas();
  let snapsState = { lista: [], baseId: null };
  let slideAtual = 0;
  let persistenciaAvisada = false;

  function abaAtual() { return abasState.abas.find(a => a.id === abasState.ativaId) || abasState.abas[0]; }
  function storage() { try { return window.localStorage; } catch (e) { return null; } }

  function persistirAbas() {
    const st = storage(); if (!st) return;
    try { st.setItem(CHAVE_ABAS, serializarAbas(abasState)); }
    catch (e) {
      if (!persistenciaAvisada) {
        persistenciaAvisada = true;
        const a = $('aviso-abas');
        if (a) {
          a.textContent = 'Aviso: os dados de uma das abas são grandes demais para salvar no navegador. Essa aba funciona normalmente agora, mas não ficará guardada quando você fechar a página. As outras abas e os dashboards salvos não são afetados.';
          a.hidden = false;
        }
      }
    }
  }
  function persistirSnaps() {
    const st = storage(); if (!st) return;
    try { st.setItem(CHAVE_SNAPS, JSON.stringify(snapsState)); } catch (e) { /* sem espaço: segue sem salvar */ }
  }
  function carregarPersistido() {
    const st = storage(); if (!st) return;
    try { const j = st.getItem(CHAVE_ABAS); if (j) abasState = desserializarAbas(j); } catch (e) { /* ignora */ }
    try {
      const s = st.getItem(CHAVE_SNAPS);
      if (s) { const o = JSON.parse(s); if (o && Array.isArray(o.lista)) snapsState = { lista: o.lista, baseId: o.baseId || null }; }
    } catch (e) { /* ignora */ }
  }

  function mostrarAviso(msg) {
    const a = $('aviso');
    if (msg) { a.textContent = msg; a.hidden = false; } else a.hidden = true;
  }

  /* ---------- Abas ---------- */

  function sincronizarTelaParaAba() {
    const aba = abaAtual(); if (!aba) return;
    if ($('titulo-relatorio')) aba.titulo = $('titulo-relatorio').value;
    if ($('filtro-categoria')) aba.filtros.categoria = $('filtro-categoria').value;
    if ($('filtro-de')) aba.filtros.de = $('filtro-de').value;
    if ($('filtro-ate')) aba.filtros.ate = $('filtro-ate').value;
  }

  function renderAbasBar() {
    const wrap = $('abas-lista');
    wrap.innerHTML = '';
    abasState.abas.forEach(aba => {
      const div = document.createElement('div');
      div.className = 'aba' + (aba.id === abasState.ativaId ? ' ativa' : '');
      const nome = document.createElement('span');
      nome.className = 'aba-nome';
      nome.textContent = aba.nome;
      nome.title = 'Clique para abrir · duplo clique para renomear';
      nome.addEventListener('click', () => trocarAba(aba.id));
      nome.addEventListener('dblclick', () => renomearAba(aba.id));
      const btnRen = document.createElement('button');
      btnRen.type = 'button'; btnRen.className = 'aba-btn'; btnRen.textContent = '✎'; btnRen.title = 'Renomear aba';
      btnRen.addEventListener('click', ev => { ev.stopPropagation(); renomearAba(aba.id); });
      div.appendChild(nome); div.appendChild(btnRen);
      if (abasState.abas.length > 1) {
        const btnX = document.createElement('button');
        btnX.type = 'button'; btnX.className = 'aba-btn'; btnX.textContent = '✕'; btnX.title = 'Excluir aba';
        btnX.addEventListener('click', ev => { ev.stopPropagation(); excluirAbaUI(aba.id); });
        div.appendChild(btnX);
      }
      wrap.appendChild(div);
    });
  }

  function trocarAba(id) {
    if (id === abasState.ativaId) return;
    sincronizarTelaParaAba();
    abasState.ativaId = id;
    persistirAbas();
    renderizarAba();
  }
  function renomearAba(id) {
    const aba = abasState.abas.find(a => a.id === id); if (!aba) return;
    const novo = window.prompt('Nome da aba:', aba.nome);
    if (novo && novo.trim()) { aba.nome = novo.trim(); persistirAbas(); renderAbasBar(); }
  }
  function excluirAbaUI(id) {
    const aba = abasState.abas.find(a => a.id === id); if (!aba) return;
    if (!window.confirm('Excluir o dashboard "' + aba.nome + '"? Os dados desta aba serão apagados do navegador.')) return;
    if (excluirAba(abasState, id)) { persistirAbas(); renderizarAba(); }
  }
  function novaAba() {
    sincronizarTelaParaAba();
    adicionarAba(abasState);
    persistirAbas();
    renderizarAba();
    $('sec-entrada').scrollIntoView({ behavior: 'smooth' });
  }

  function renderizarAba() {
    renderAbasBar();
    const aba = abaAtual();
    $('titulo-relatorio').value = aba.titulo || '';
    if (aba.registros.length) {
      const analise = analisarColunas(aba.cabecalho, aba.registros);
      montarSecaoColunas(analise.tipos);
      montarFiltros();
      $('sec-colunas').hidden = false;
      $('sec-dashboard').hidden = false;
      atualizarDashboard();
    } else {
      $('sec-colunas').hidden = true;
      $('sec-dashboard').hidden = true;
    }
    atualizarNotaSalvar();
  }

  /* ---------- Entrada de dados ---------- */

  function carregarTextoCSV(texto) {
    const { cabecalho, registros } = parseCSV(texto);
    if (!cabecalho.length || !registros.length) {
      mostrarAviso('Não consegui ler dados dessa planilha. Confira se a primeira linha é o cabeçalho e se há linhas de dados.');
      return;
    }
    const aba = abaAtual();
    aba.cabecalho = cabecalho;
    aba.registros = registros;
    const analise = analisarColunas(cabecalho, registros);
    aba.colData = analise.colData;
    aba.colValor = analise.colValor;
    aba.colCategoria = analise.colCategoria;
    aba.filtros = { categoria: '', de: '', ate: '' };
    montarSecaoColunas(analise.tipos);
    montarFiltros();
    $('sec-colunas').hidden = false;
    $('sec-dashboard').hidden = false;
    mostrarAviso('');
    persistirAbas();
    atualizarDashboard();
    $('sec-colunas').scrollIntoView({ behavior: 'smooth' });
  }

  function montarSecaoColunas(tipos) {
    const aba = abaAtual();
    $('tipos-detectados').innerHTML = aba.cabecalho.map(h =>
      '<span class="tipo-chip">' + escapar(h) + ' → <b>' + ({ data: '📅 data', numero: '🔢 número', categoria: '🏷️ categoria/texto' })[tipos[h]] + '</b></span>').join('');
    const preencher = (sel, valor, permitirVazio) => {
      sel.innerHTML = (permitirVazio ? '<option value="">(nenhuma)</option>' : '') +
        aba.cabecalho.map(h => '<option value="' + escapar(h) + '"' + (h === valor ? ' selected' : '') + '>' + escapar(h) + '</option>').join('');
    };
    preencher($('sel-data'), aba.colData, true);
    preencher($('sel-valor'), aba.colValor, false);
    preencher($('sel-categoria'), aba.colCategoria, true);
    $('sel-data').onchange = e => { aba.colData = e.target.value; montarFiltros(); persistirAbas(); atualizarDashboard(); };
    $('sel-valor').onchange = e => { aba.colValor = e.target.value; persistirAbas(); atualizarDashboard(); };
    $('sel-categoria').onchange = e => { aba.colCategoria = e.target.value; aba.filtros.categoria = ''; montarFiltros(); persistirAbas(); atualizarDashboard(); };
  }

  function montarFiltros() {
    const aba = abaAtual();
    const sel = $('filtro-categoria');
    let opcoes = '<option value="">Todas</option>';
    if (aba.colCategoria) {
      const cats = Array.from(new Set(aba.registros.map(r => String(r[aba.colCategoria]).trim()).filter(Boolean))).sort();
      opcoes += cats.map(c => '<option value="' + escapar(c) + '">' + escapar(c) + '</option>').join('');
    }
    sel.innerHTML = opcoes;
    sel.value = aba.filtros.categoria || '';
    $('filtro-de').value = aba.filtros.de || '';
    $('filtro-ate').value = aba.filtros.ate || '';
    $('titulo-relatorio').value = aba.titulo || '';
    const temData = !!aba.colData;
    $('filtro-de').disabled = !temData;
    $('filtro-ate').disabled = !temData;
  }

  function registrosFiltrados() {
    const aba = abaAtual();
    const de = $('filtro-de').value ? parseDataBR($('filtro-de').value) : null;
    const ate = $('filtro-ate').value ? parseDataBR($('filtro-ate').value) : null;
    return filtrarRegistros(aba.registros, {
      colCategoria: aba.colCategoria, categoria: $('filtro-categoria').value,
      colData: aba.colData, de, ate
    });
  }

  /* ---------- Dashboard + comparativo ---------- */

  function agregadosGerais(aba) {
    return {
      kpi: calcularKPIs(aba.registros, aba.colValor, aba.colData),
      porCategoria: agregarPorCategoria(aba.registros, aba.colValor, aba.colCategoria),
      porPeriodo: agregarPorTempo(aba.registros, aba.colValor, aba.colData)
    };
  }

  function atualizarDashboard() {
    const aba = abaAtual();
    if (!aba.registros.length || !aba.colValor) return;
    const regs = registrosFiltrados();
    const kpi = calcularKPIs(regs, aba.colValor, aba.colData);
    const porCat = agregarPorCategoria(regs, aba.colValor, aba.colCategoria);
    const porTempo = agregarPorTempo(regs, aba.colValor, aba.colData);
    const titulo = $('titulo-relatorio').value.trim() || 'Relatório';
    aba.titulo = $('titulo-relatorio').value;
    $('dash-titulo').textContent = titulo;
    $('titulo-barras').textContent = 'Total por ' + (aba.colCategoria || 'categoria') + ' (top 10)';
    $('titulo-linha').textContent = aba.colData ? 'Evolução no tempo' : 'Evolução no tempo (sem coluna de data)';
    $('kpis').innerHTML = htmlKPIsTexto(kpi, aba.colValor);
    $('graf-barras').innerHTML = graficoBarrasSVG(porCat.slice(0, 10));
    $('graf-linha').innerHTML = graficoLinhaSVG(porTempo);
    $('graf-rosca').innerHTML = graficoRoscaSVG(participacaoTop(porCat, 5));
    document.querySelector('#tabela-ranking tbody').innerHTML = porCat.map((c, i) =>
      '<tr><td>' + (i + 1) + '</td><td>' + escapar(c.categoria) + '</td><td>' + formatarMoeda(c.total) +
      '</td><td>' + c.participacao.toFixed(1).replace('.', ',') + '%</td><td>' + formatarMoeda(c.media) +
      '</td><td>' + c.registros + '</td></tr>').join('') ||
      '<tr><td colspan="6" class="sem-dados">Nenhum registro com os filtros atuais.</td></tr>';
    $('slide1-titulo').textContent = titulo;
    $('apres-titulo').textContent = titulo;
    $('slide-kpis').innerHTML = htmlKPIsTexto(kpi, aba.colValor);
    $('slide-linha').innerHTML = graficoLinhaSVG(porTempo, 980, 420);
    $('slide-barras').innerHTML = graficoBarrasSVG(porCat.slice(0, 10), 720, 380);
    document.querySelector('#slide-tabela tbody').innerHTML = porCat.map((c, i) =>
      '<tr><td>' + (i + 1) + '</td><td>' + escapar(c.categoria) + '</td><td>' + formatarMoeda(c.total) +
      '</td><td>' + c.participacao.toFixed(1).replace('.', ',') + '%</td></tr>').join('');
    renderComparativo(aba);
  }

  function textoDif(c, inteiro) {
    const fmt = inteiro ? (v => String(Math.round(v))) : formatarMoeda;
    const seta = c.dif > 0 ? '▲ ' : (c.dif < 0 ? '▼ ' : '— ');
    const sinal = c.dif > 0 ? '+' : '';
    const pct = c.difPct === null ? '' : ' (' + (c.difPct >= 0 ? '+' : '') + c.difPct.toFixed(1).replace('.', ',') + '%)';
    return seta + sinal + (inteiro ? String(Math.round(c.dif)) : formatarMoeda(c.dif)) + pct;
  }

  function renderComparativo(aba) {
    const sec = $('sec-comparativo');
    const base = snapsState.lista.find(s => s.id === snapsState.baseId);
    if (!base || !aba.registros.length) { sec.hidden = true; return; }
    const comp = compararDashboards(base, agregadosGerais(aba));
    $('comp-base-nome').textContent = 'Base: ' + base.titulo + ' · salvo em ' + new Date(base.salvoEm).toLocaleString('pt-BR');
    $('comp-kpis').innerHTML = comp.kpis.map(c => {
      const inteiro = c.chave === 'registros';
      const fmt = inteiro ? (v => String(Math.round(v))) : formatarMoeda;
      const cls = c.dif > 0 ? 'positivo' : (c.dif < 0 ? 'negativo' : '');
      return '<div class="kpi"><div class="rotulo">' + escapar(c.rotulo) + '</div>' +
        '<div class="comp-valores"><span>Salvo: <b>' + fmt(c.anterior) + '</b></span><span>Atual: <b>' + fmt(c.atual) + '</b></span></div>' +
        '<div class="valor ' + cls + ' comp-dif">' + textoDif(c, inteiro) + '</div></div>';
    }).join('');
    document.querySelector('#tabela-comp tbody').innerHTML = comp.categorias.map(c => {
      const cls = c.dif > 0 ? 'positivo' : (c.dif < 0 ? 'negativo' : '');
      const situacao = c.situacao === 'novo' ? ' <span class="selo selo-novo">nova</span>' :
        (c.situacao === 'sumiu' ? ' <span class="selo selo-sumiu">sumiu</span>' : '');
      return '<tr><td>' + escapar(c.categoria) + situacao + '</td><td>' + formatarMoeda(c.anterior) + '</td><td>' +
        formatarMoeda(c.atual) + '</td><td class="' + cls + '">' + formatarMoeda(c.dif) + '</td><td class="' + cls + '">' +
        (c.difPct === null ? '—' : (c.difPct >= 0 ? '+' : '') + c.difPct.toFixed(1).replace('.', ',') + '%') + '</td></tr>';
    }).join('');
    sec.hidden = false;
  }

  /* ---------- Snapshots salvos ---------- */

  function atualizarNotaSalvar() {
    const nota = $('nota-salvar');
    if (!nota) return;
    nota.textContent = snapsState.lista.length
      ? 'Você já tem ' + snapsState.lista.length + ' dashboard(s) salvo(s) neste navegador. Salve o de hoje também para acompanhar a evolução.'
      : '💡 Ainda não há dashboard salvo: salve este para, no próximo mês, lançar a planilha nova e ver a comparação automática (o que subiu, o que caiu, categoria nova ou que sumiu).';
  }

  function salvarSnapshot() {
    const aba = abaAtual();
    if (!aba.registros.length) return;
    const ag = agregadosGerais(aba);
    const snap = criarSnapshot({
      titulo: ($('titulo-relatorio').value.trim() || aba.titulo || 'Relatório'),
      aba: aba.nome,
      colunas: { data: aba.colData, valor: aba.colValor, categoria: aba.colCategoria },
      kpi: ag.kpi, porCategoria: ag.porCategoria, porPeriodo: ag.porPeriodo
    });
    snapsState.lista.unshift(snap);
    if (!snapsState.baseId) snapsState.baseId = snap.id;
    persistirSnaps();
    renderSalvos();
    atualizarDashboard();
    atualizarNotaSalvar();
    mostrarAviso('');
    $('sec-salvos').scrollIntoView({ behavior: 'smooth' });
  }

  function renderSalvos() {
    const lista = snapsState.lista;
    $('sec-salvos').hidden = !lista.length;
    const sel = $('sel-base');
    sel.innerHTML = '<option value="">(nenhum — sem comparação)</option>' + lista.map(s =>
      '<option value="' + s.id + '"' + (s.id === snapsState.baseId ? ' selected' : '') + '>' +
      escapar(s.titulo) + ' — ' + new Date(s.salvoEm).toLocaleString('pt-BR') + '</option>').join('');
    sel.value = snapsState.baseId || '';
    $('lista-salvos').innerHTML = lista.map(s =>
      '<div class="salvo-item"><div><b>' + escapar(s.titulo) + '</b>' +
      (s.aba ? ' <small>· aba ' + escapar(s.aba) + '</small>' : '') +
      '<br><small>' + new Date(s.salvoEm).toLocaleString('pt-BR') + ' · Total ' + formatarMoeda(s.kpi.total) +
      ' · ' + s.kpi.registros + ' registros</small></div>' +
      '<div class="salvo-acoes">' +
      '<button type="button" class="botao" data-base="' + s.id + '">' + (s.id === snapsState.baseId ? '✓ Base de comparação' : 'Usar como base') + '</button>' +
      '<button type="button" class="botao" data-excluir-snap="' + s.id + '">Excluir</button>' +
      '</div></div>').join('');
    document.querySelectorAll('#lista-salvos [data-base]').forEach(b =>
      b.addEventListener('click', () => { snapsState.baseId = b.getAttribute('data-base'); persistirSnaps(); renderSalvos(); atualizarDashboard(); }));
    document.querySelectorAll('#lista-salvos [data-excluir-snap]').forEach(b =>
      b.addEventListener('click', () => {
        const id = b.getAttribute('data-excluir-snap');
        snapsState.lista = snapsState.lista.filter(s => s.id !== id);
        if (snapsState.baseId === id) snapsState.baseId = snapsState.lista.length ? snapsState.lista[0].id : null;
        persistirSnaps(); renderSalvos(); atualizarDashboard(); atualizarNotaSalvar();
      }));
  }

  /* ---------- Downloads editáveis ---------- */

  function baixarArquivo(nome, conteudo, tipo) {
    const blob = new Blob([conteudo], { type: tipo });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = nome;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 3000);
  }
  function nomeArquivo(titulo, ext) {
    const base = (titulo || 'dashboard').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9]+/g, '-').replace(/^-+|-+$/g, '').toLowerCase() || 'dashboard';
    return base + ext;
  }
  function baixarHTML() {
    const aba = abaAtual();
    if (!aba.registros.length) return;
    const html = gerarHTMLExportavel({
      titulo: $('titulo-relatorio').value.trim() || aba.titulo || 'Relatório',
      colunas: { data: aba.colData, valor: aba.colValor, categoria: aba.colCategoria },
      registros: aba.registros
    });
    baixarArquivo(nomeArquivo(aba.titulo, '.html'), html, 'text/html;charset=utf-8');
  }
  function baixarXLS() {
    const aba = abaAtual();
    if (!aba.registros.length) return;
    const regs = registrosFiltrados();
    const dados = {
      titulo: $('titulo-relatorio').value.trim() || aba.titulo || 'Relatório',
      rotuloValor: aba.colValor,
      kpi: calcularKPIs(regs, aba.colValor, aba.colData),
      porCategoria: agregarPorCategoria(regs, aba.colValor, aba.colCategoria),
      porPeriodo: agregarPorTempo(regs, aba.colValor, aba.colData)
    };
    const base = snapsState.lista.find(s => s.id === snapsState.baseId);
    if (base) {
      dados.comparativo = compararDashboards(base, agregadosGerais(aba));
      dados.comparativoTitulo = base.titulo;
    }
    baixarArquivo(nomeArquivo(aba.titulo, '.xls'), gerarXLS(dados), 'application/vnd.ms-excel;charset=utf-8');
  }

  /* ---------- Apresentação ---------- */

  function mostrarSlide(n) {
    slideAtual = ((n % 3) + 3) % 3;
    document.querySelectorAll('#apresentacao .slide').forEach(s => {
      s.hidden = parseInt(s.getAttribute('data-slide'), 10) !== slideAtual;
    });
    $('apres-indicador').textContent = (slideAtual + 1) + ' / 3';
  }

  document.addEventListener('DOMContentLoaded', () => {
    carregarPersistido();
    renderSalvos();
    renderizarAba();
    $('btn-nova-aba').addEventListener('click', novaAba);
    $('arquivo').addEventListener('change', async e => {
      const arq = e.target.files[0];
      if (!arq) return;
      if (/\.xlsx?$/i.test(arq.name)) {
        try {
          await carregarSheetJS();
          const dados = await arq.arrayBuffer();
          const wb = window.XLSX.read(dados);
          const ws = wb.Sheets[wb.SheetNames[0]];
          const csv = window.XLSX.utils.sheet_to_csv(ws, { FS: ';' });
          carregarTextoCSV(csv);
        } catch (err) {
          mostrarAviso('Não foi possível abrir o .xlsx agora (ele usa uma biblioteca online). Sem problema: no Excel, use "Salvar como → CSV" e envie o CSV — funciona sempre, até sem internet.');
        }
        return;
      }
      const texto = await arq.text();
      carregarTextoCSV(texto);
    });
    $('btn-demo').addEventListener('click', () => carregarTextoCSV(gerarCSVDemo()));
    $('btn-colar').addEventListener('click', () => {
      const t = $('colar-dados').value.trim();
      if (t) carregarTextoCSV(t); else mostrarAviso('Cole os dados da planilha na caixa de texto primeiro.');
    });
    ['filtro-categoria', 'filtro-de', 'filtro-ate', 'titulo-relatorio'].forEach(id =>
      $(id).addEventListener('input', () => { sincronizarTelaParaAba(); persistirAbas(); atualizarDashboard(); }));
    $('btn-imprimir').addEventListener('click', () => window.print());
    $('btn-salvar-dash').addEventListener('click', salvarSnapshot);
    $('btn-baixar-html').addEventListener('click', baixarHTML);
    $('btn-baixar-xls').addEventListener('click', baixarXLS);
    $('sel-base').addEventListener('change', e => {
      snapsState.baseId = e.target.value || null;
      persistirSnaps(); renderSalvos(); atualizarDashboard();
    });
    $('btn-apresentar').addEventListener('click', () => {
      $('apresentacao').hidden = false;
      mostrarSlide(0);
      if (document.documentElement.requestFullscreen) document.documentElement.requestFullscreen().catch(() => {});
    });
    const sairApresentacao = () => {
      $('apresentacao').hidden = true;
      if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
    };
    $('apres-sair').addEventListener('click', sairApresentacao);
    $('apres-ant').addEventListener('click', () => mostrarSlide(slideAtual - 1));
    $('apres-prox').addEventListener('click', () => mostrarSlide(slideAtual + 1));
    document.addEventListener('keydown', e => {
      if ($('apresentacao').hidden) return;
      if (e.key === 'ArrowRight') mostrarSlide(slideAtual + 1);
      else if (e.key === 'ArrowLeft') mostrarSlide(slideAtual - 1);
      else if (e.key === 'Escape') sairApresentacao();
    });
  });

  function carregarSheetJS() {
    return new Promise((resolve, reject) => {
      if (window.XLSX) return resolve();
      const s = document.createElement('script');
      s.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
      s.onload = () => window.XLSX ? resolve() : reject(new Error('SheetJS indisponível'));
      s.onerror = () => reject(new Error('Sem internet para a SheetJS'));
      document.head.appendChild(s);
    });
  }
}

/* Exporta a lógica para os testes em Node */
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    parseNumeroBR, parseDataBR, detectarSeparador, parseCSV, detectarTipoColuna,
    analisarColunas, calcularKPIs, agregarPorCategoria, agregarPorTempo,
    participacaoTop, filtrarRegistros, gerarCSVDemo,
    graficoBarrasSVG, graficoLinhaSVG, graficoRoscaSVG,
    htmlKPIsTexto, criarSnapshot, compararDashboards, gerarXLS, gerarHTMLExportavel,
    criarAba, criarEstadoAbas, adicionarAba, excluirAba, serializarAbas, desserializarAbas,
    escapar, formatarMoeda
  };
}
