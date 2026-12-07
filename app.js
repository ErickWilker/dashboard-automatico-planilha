'use strict';
/* ============================================================
   Dashboard Automático a partir de Planilha
   Núcleo 100% local (CSV) — nenhuma biblioteca externa.
   O .xlsx é bônus: tenta a SheetJS via CDN só quando há arquivo
   .xlsx e internet; se falhar, pede para salvar como CSV.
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

function escapar(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/* ============================================================
   PARTE DO NAVEGADOR (ignorada nos testes em Node)
   ============================================================ */
if (typeof document !== 'undefined') {
  const estado = {
    cabecalho: [], registros: [],
    colData: '', colValor: '', colCategoria: '',
    slideAtual: 0
  };
  const $ = id => document.getElementById(id);

  function mostrarAviso(msg) {
    const a = $('aviso');
    if (msg) { a.textContent = msg; a.hidden = false; } else a.hidden = true;
  }

  function carregarTextoCSV(texto, origem) {
    const { cabecalho, registros } = parseCSV(texto);
    if (!cabecalho.length || !registros.length) {
      mostrarAviso('Não consegui ler dados dessa planilha. Confira se a primeira linha é o cabeçalho e se há linhas de dados.');
      return;
    }
    estado.cabecalho = cabecalho;
    estado.registros = registros;
    const analise = analisarColunas(cabecalho, registros);
    estado.colData = analise.colData;
    estado.colValor = analise.colValor;
    estado.colCategoria = analise.colCategoria;
    montarSecaoColunas(analise.tipos);
    montarFiltros();
    $('sec-colunas').hidden = false;
    $('sec-dashboard').hidden = false;
    mostrarAviso('');
    atualizarDashboard();
    $('sec-colunas').scrollIntoView({ behavior: 'smooth' });
  }

  function montarSecaoColunas(tipos) {
    $('tipos-detectados').innerHTML = estado.cabecalho.map(h =>
      '<span class="tipo-chip">' + escapar(h) + ' → <b>' + ({ data: '📅 data', numero: '🔢 número', categoria: '🏷️ categoria/texto' })[tipos[h]] + '</b></span>').join('');
    const preencher = (sel, valor, permitirVazio) => {
      sel.innerHTML = (permitirVazio ? '<option value="">(nenhuma)</option>' : '') +
        estado.cabecalho.map(h => '<option value="' + escapar(h) + '"' + (h === valor ? ' selected' : '') + '>' + escapar(h) + '</option>').join('');
    };
    preencher($('sel-data'), estado.colData, true);
    preencher($('sel-valor'), estado.colValor, false);
    preencher($('sel-categoria'), estado.colCategoria, true);
    $('sel-data').onchange = e => { estado.colData = e.target.value; montarFiltros(); atualizarDashboard(); };
    $('sel-valor').onchange = e => { estado.colValor = e.target.value; atualizarDashboard(); };
    $('sel-categoria').onchange = e => { estado.colCategoria = e.target.value; montarFiltros(); atualizarDashboard(); };
  }

  function montarFiltros() {
    const sel = $('filtro-categoria');
    const atual = sel.value;
    let opcoes = '<option value="">Todas</option>';
    if (estado.colCategoria) {
      const cats = Array.from(new Set(estado.registros.map(r => String(r[estado.colCategoria]).trim()).filter(Boolean))).sort();
      opcoes += cats.map(c => '<option value="' + escapar(c) + '">' + escapar(c) + '</option>').join('');
    }
    sel.innerHTML = opcoes;
    sel.value = atual;
    const temData = !!estado.colData;
    $('filtro-de').disabled = !temData;
    $('filtro-ate').disabled = !temData;
  }

  function registrosFiltrados() {
    const de = $('filtro-de').value ? parseDataBR($('filtro-de').value) : null;
    const ate = $('filtro-ate').value ? parseDataBR($('filtro-ate').value) : null;
    return filtrarRegistros(estado.registros, {
      colCategoria: estado.colCategoria, categoria: $('filtro-categoria').value,
      colData: estado.colData, de, ate
    });
  }

  function htmlKPIs(kpi, rotuloValor) {
    let html =
      '<div class="kpi"><div class="rotulo">Total (' + escapar(rotuloValor) + ')</div><div class="valor">' + formatarMoeda(kpi.total) + '</div></div>' +
      '<div class="kpi"><div class="rotulo">Média por registro</div><div class="valor">' + formatarMoeda(kpi.media) + '</div></div>' +
      '<div class="kpi"><div class="rotulo">Maior valor</div><div class="valor">' + formatarMoeda(kpi.maior) + '</div></div>' +
      '<div class="kpi"><div class="rotulo">Menor valor</div><div class="valor">' + formatarMoeda(kpi.menor) + '</div></div>' +
      '<div class="kpi"><div class="rotulo">Registros</div><div class="valor">' + kpi.registros + '</div></div>';
    if (kpi.variacao !== null && isFinite(kpi.variacao)) {
      const cls = kpi.variacao >= 0 ? 'positivo' : 'negativo';
      const sinal = kpi.variacao >= 0 ? '▲ +' : '▼ ';
      html += '<div class="kpi"><div class="rotulo">Variação 1º → último mês</div><div class="valor ' + cls + '">' +
        sinal + kpi.variacao.toFixed(1).replace('.', ',') + '%</div></div>';
    }
    return html;
  }

  function atualizarDashboard() {
    if (!estado.registros.length || !estado.colValor) return;
    const regs = registrosFiltrados();
    const kpi = calcularKPIs(regs, estado.colValor, estado.colData);
    const porCat = agregarPorCategoria(regs, estado.colValor, estado.colCategoria);
    const porTempo = agregarPorTempo(regs, estado.colValor, estado.colData);
    const titulo = $('titulo-relatorio').value.trim() || 'Relatório';
    $('dash-titulo').textContent = titulo;
    $('titulo-barras').textContent = 'Total por ' + (estado.colCategoria || 'categoria') + ' (top 10)';
    $('titulo-linha').textContent = estado.colData ? 'Evolução no tempo' : 'Evolução no tempo (sem coluna de data)';
    $('kpis').innerHTML = htmlKPIs(kpi, estado.colValor);
    $('graf-barras').innerHTML = graficoBarrasSVG(porCat.slice(0, 10));
    $('graf-linha').innerHTML = graficoLinhaSVG(porTempo);
    $('graf-rosca').innerHTML = graficoRoscaSVG(participacaoTop(porCat, 5));
    document.querySelector('#tabela-ranking tbody').innerHTML = porCat.map((c, i) =>
      '<tr><td>' + (i + 1) + '</td><td>' + escapar(c.categoria) + '</td><td>' + formatarMoeda(c.total) +
      '</td><td>' + c.participacao.toFixed(1).replace('.', ',') + '%</td><td>' + formatarMoeda(c.media) +
      '</td><td>' + c.registros + '</td></tr>').join('') ||
      '<tr><td colspan="6" class="sem-dados">Nenhum registro com os filtros atuais.</td></tr>';
    // Slides da apresentação
    $('slide1-titulo').textContent = titulo;
    $('apres-titulo').textContent = titulo;
    $('slide-kpis').innerHTML = htmlKPIs(kpi, estado.colValor);
    $('slide-linha').innerHTML = graficoLinhaSVG(porTempo, 980, 420);
    $('slide-barras').innerHTML = graficoBarrasSVG(porCat.slice(0, 10), 720, 380);
    document.querySelector('#slide-tabela tbody').innerHTML = porCat.map((c, i) =>
      '<tr><td>' + (i + 1) + '</td><td>' + escapar(c.categoria) + '</td><td>' + formatarMoeda(c.total) +
      '</td><td>' + c.participacao.toFixed(1).replace('.', ',') + '%</td></tr>').join('');
  }

  function mostrarSlide(n) {
    estado.slideAtual = (n + 3) % 3;
    document.querySelectorAll('#apresentacao .slide').forEach(s => {
      s.hidden = parseInt(s.getAttribute('data-slide'), 10) !== estado.slideAtual;
    });
    $('apres-indicador').textContent = (estado.slideAtual + 1) + ' / 3';
  }

  document.addEventListener('DOMContentLoaded', () => {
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
          carregarTextoCSV(csv, 'xlsx');
        } catch (err) {
          mostrarAviso('Não foi possível abrir o .xlsx agora (ele usa uma biblioteca online). Sem problema: no Excel, use "Salvar como → CSV" e envie o CSV — funciona sempre, até sem internet.');
        }
        return;
      }
      const texto = await arq.text();
      carregarTextoCSV(texto, 'csv');
    });
    $('btn-demo').addEventListener('click', () => carregarTextoCSV(gerarCSVDemo(), 'demo'));
    $('btn-colar').addEventListener('click', () => {
      const t = $('colar-dados').value.trim();
      if (t) carregarTextoCSV(t, 'colar'); else mostrarAviso('Cole os dados da planilha na caixa de texto primeiro.');
    });
    ['filtro-categoria', 'filtro-de', 'filtro-ate', 'titulo-relatorio'].forEach(id =>
      $(id).addEventListener('input', atualizarDashboard));
    $('btn-imprimir').addEventListener('click', () => window.print());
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
    $('apres-ant').addEventListener('click', () => mostrarSlide(estado.slideAtual - 1));
    $('apres-prox').addEventListener('click', () => mostrarSlide(estado.slideAtual + 1));
    document.addEventListener('keydown', e => {
      if ($('apresentacao').hidden) return;
      if (e.key === 'ArrowRight') mostrarSlide(estado.slideAtual + 1);
      else if (e.key === 'ArrowLeft') mostrarSlide(estado.slideAtual - 1);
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
    graficoBarrasSVG, graficoLinhaSVG, graficoRoscaSVG
  };
}
