/**
 * Extração de Informes Contábeis - Localiza
 * Site: https://ri.localiza.com
 * Utiliza Puppeteer para navegar e ExcelJS para gerar o relatório.
 */

const puppeteer = require('puppeteer');
const ExcelJS = require('exceljs');
const path = require('path');

// ─── Configurações ────────────────────────────────────────────────────────────

const BASE_URL = 'https://ri.localiza.com/informacoes-aos-acionistas/central-de-resultados/';
const OUTPUT_FILE = path.join(process.cwd(), 'informes_contabeis_localiza.xlsx');

// Categorias de documentos disponíveis no site
const CATEGORIAS = {
  itr_dfp: 'ITR / DFP',
  webcast: 'Webcast',
  audio: 'Áudio',
  release: 'Divulgação de Resultados',
  transcript: 'Transcrição',
};

// Seletores CSS usados para navegar no site
const SELECTORS = {
  yearSelect: '#fano, select[id*="ano"], select[name*="ano"]',
  categoryTabs: '.mz-tab, [role="tab"], .tab-item, [data-tab], .nav-tabs a, .tab-content .nav a',
  documentTable: 'table.mz-table, table.results-table, .document-list table, table',
  documentLinks: 'a[href*=".pdf"], a[href*="download"], a[href*="filemanager"], a[href*=".zip"]',
  dateCell: 'td:first-child, .data, [class*="date"]',
};

// ─── Utilitários ──────────────────────────────────────────────────────────────

function delay(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function log(msg, level = 'info') {
  const prefix = { info: '  ℹ', ok: '  ✔', warn: '  ⚠', error: '  ✖', section: '\n▶' };
  console.log(`${prefix[level] ?? '  '} ${msg}`);
}

function limparTexto(text) {
  return (text ?? '').replace(/\s+/g, ' ').trim();
}

// ─── Interceptação de API ─────────────────────────────────────────────────────

/**
 * Configura a interceptação de respostas da API do mziq para capturar
 * os dados brutos de documentos antes do renderização no DOM.
 */
function configurarIntercepcaoAPI(page, buffer) {
  page.on('response', async (response) => {
    const url = response.url();
    const isApiCall =
      url.includes('apicatalog.mziq.com') ||
      url.includes('/filemanager') ||
      (url.includes('/api/') && !url.includes('fonts') && !url.includes('analytics'));

    if (!isApiCall) return;

    try {
      const contentType = response.headers()['content-type'] ?? '';
      if (!contentType.includes('application/json')) return;

      const data = await response.json();
      if (data) buffer.push({ url, data, ts: Date.now() });
    } catch {
      // Resposta não-JSON – ignorar
    }
  });
}

/**
 * Tenta extrair documentos a partir das respostas de API interceptadas.
 */
function extrairDeRespostasAPI(respostas, ano) {
  const docs = [];

  for (const { url, data } of respostas) {
    // A API pode retornar arrays diretamente ou objetos com .data/.items/.files
    const lista =
      Array.isArray(data) ? data :
      Array.isArray(data?.data) ? data.data :
      Array.isArray(data?.items) ? data.items :
      Array.isArray(data?.files) ? data.files :
      null;

    if (!lista) continue;

    lista.forEach(item => {
      docs.push({
        ano: ano,
        categoria: limparTexto(item.category ?? item.categoria ?? item.type ?? item.tipo ?? ''),
        titulo: limparTexto(item.title ?? item.titulo ?? item.name ?? item.nome ?? ''),
        data_publicacao: limparTexto(item.date ?? item.data ?? item.publishDate ?? item.publishedAt ?? ''),
        trimestre: limparTexto(item.quarter ?? item.trimestre ?? item.period ?? item.periodo ?? ''),
        empresa: limparTexto(item.company ?? item.empresa ?? item.issuer ?? ''),
        url_download: item.url ?? item.link ?? item.href ?? item.downloadUrl ?? '',
        fonte: 'API',
        api_origem: url,
      });
    });
  }

  return docs;
}

// ─── Extração via DOM ─────────────────────────────────────────────────────────

/**
 * Extrai documentos diretamente do HTML renderizado na página.
 * Estratégia adaptativa: tenta tabelas primeiro, depois links avulsos.
 */
async function extrairDoDOM(page, ano, categoria) {
  return await page.evaluate((seletores, ano, categoria) => {
    const docs = [];

    // ── Estratégia 1: tabelas ──
    const tabelas = document.querySelectorAll('table');

    tabelas.forEach(tabela => {
      const linhas = Array.from(tabela.querySelectorAll('tr'));
      if (linhas.length === 0) return;

      // Cabeçalhos da tabela
      const cabecalhos = Array.from(linhas[0].querySelectorAll('th, td')).map(c =>
        c.textContent.replace(/\s+/g, ' ').trim()
      );

      // Linhas de dados
      linhas.slice(1).forEach(linha => {
        const celulas = Array.from(linha.querySelectorAll('td'));
        if (celulas.length === 0) return;

        const obj = {
          ano,
          categoria,
          titulo: '',
          data_publicacao: '',
          trimestre: '',
          empresa: '',
          url_download: '',
          fonte: 'DOM',
          api_origem: '',
        };

        celulas.forEach((celula, i) => {
          const chave = (cabecalhos[i] ?? `col_${i}`).toLowerCase();
          const texto = celula.textContent.replace(/\s+/g, ' ').trim();
          const link = celula.querySelector('a[href]');

          // Mapeamento flexível de colunas comuns
          if (/data|date/i.test(chave)) obj.data_publicacao = texto;
          else if (/título|title|nome|name|descrição|description|documento/i.test(chave)) obj.titulo = texto;
          else if (/trimestre|quarter|período|period/i.test(chave)) obj.trimestre = texto;
          else if (/empresa|company|emissor/i.test(chave)) obj.empresa = texto;
          else if (!obj.titulo && texto) obj.titulo = texto; // primeira coluna com texto

          if (link?.href) obj.url_download = link.href;
        });

        // Só adiciona se tiver algum link ou título
        if (obj.url_download || obj.titulo) docs.push(obj);
      });
    });

    // ── Estratégia 2: links avulsos (fallback) ──
    if (docs.length === 0) {
      const seletorLinks = 'a[href*=".pdf"], a[href*="download"], a[href*="filemanager"], a[href*=".zip"]';
      document.querySelectorAll(seletorLinks).forEach(link => {
        const pai = link.closest('li, tr, div.item, article, section') ?? link.parentElement;
        const textoPai = pai?.textContent.replace(/\s+/g, ' ').trim() ?? '';

        docs.push({
          ano,
          categoria,
          titulo: link.textContent.replace(/\s+/g, ' ').trim() || link.getAttribute('title') || '',
          data_publicacao: '',
          trimestre: '',
          empresa: '',
          url_download: link.href,
          fonte: 'DOM-fallback',
          api_origem: '',
          contexto: textoPai.substring(0, 200),
        });
      });
    }

    return docs;
  }, SELECTORS, ano, categoria);
}

// ─── Navegação e Extração por Ano ─────────────────────────────────────────────

async function processarAno(page, ano, bufferAPI) {
  log(`Processando ano ${ano}...`, 'section');
  const documentosDoAno = [];
  bufferAPI.length = 0;

  const url = `${BASE_URL}?fano=${ano}`;
  await page.goto(url, { waitUntil: 'networkidle2', timeout: 90000 });
  await delay(3000);

  // ── Dados de API ──
  if (bufferAPI.length > 0) {
    log(`${bufferAPI.length} respostas de API capturadas.`, 'ok');
    const viaAPI = extrairDeRespostasAPI(bufferAPI, ano);
    if (viaAPI.length > 0) {
      log(`${viaAPI.length} documentos extraídos via API.`, 'ok');
      documentosDoAno.push(...viaAPI);
    }
  }

  // ── Abas de categoria ──
  const abas = await page.$$(SELECTORS.categoryTabs);
  log(`${abas.length} aba(s) de categoria encontrada(s).`);

  if (abas.length > 0) {
    for (let i = 0; i < abas.length; i++) {
      bufferAPI.length = 0;

      try {
        // Re-seleciona para evitar handles obsoletos
        const abasAtuais = await page.$$(SELECTORS.categoryTabs);
        if (!abasAtuais[i]) continue;

        const nomeAba = await abasAtuais[i].evaluate(el =>
          el.textContent.replace(/\s+/g, ' ').trim()
        );

        await abasAtuais[i].click();
        await delay(2500);

        log(`Aba "${nomeAba}" processada.`);

        // Tenta API primeiro
        if (bufferAPI.length > 0) {
          const viaAPI = extrairDeRespostasAPI(bufferAPI, ano);
          viaAPI.forEach(d => { d.categoria = d.categoria || nomeAba; });
          documentosDoAno.push(...viaAPI);
        }

        // DOM como complemento/fallback
        const viaDOM = await extrairDoDOM(page, ano, nomeAba);
        if (viaDOM.length > 0) {
          log(`${viaDOM.length} documento(s) via DOM na aba "${nomeAba}".`);
          // Evita duplicatas simples por URL
          const urlsExistentes = new Set(documentosDoAno.map(d => d.url_download));
          viaDOM
            .filter(d => !d.url_download || !urlsExistentes.has(d.url_download))
            .forEach(d => documentosDoAno.push(d));
        }
      } catch (err) {
        log(`Erro na aba ${i}: ${err.message}`, 'warn');
      }
    }
  } else {
    // Sem abas – extrai direto da página
    const viaDOM = await extrairDoDOM(page, ano, 'Geral');
    if (viaDOM.length > 0) {
      log(`${viaDOM.length} documento(s) extraídos via DOM.`, 'ok');
      documentosDoAno.push(...viaDOM);
    }
  }

  log(`Total ano ${ano}: ${documentosDoAno.length} documento(s).`, 'ok');
  return documentosDoAno;
}

// ─── Geração do Excel ─────────────────────────────────────────────────────────

const COR_HEADER_BG = 'FF1B3A5C';   // azul escuro Localiza
const COR_HEADER_FG = 'FFFFFFFF';   // branco
const COR_LINHA_PAR = 'FFF0F4F8';   // cinza claro alternado

async function salvarExcel(documentos, filePath) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Localiza Extractor';
  workbook.created = new Date();

  // ── Colunas da planilha ──
  const colunas = [
    { header: 'Ano',               key: 'ano',             width: 8  },
    { header: 'Categoria',         key: 'categoria',        width: 28 },
    { header: 'Título / Documento',key: 'titulo',           width: 55 },
    { header: 'Data Publicação',   key: 'data_publicacao',  width: 18 },
    { header: 'Trimestre / Período', key: 'trimestre',      width: 20 },
    { header: 'Empresa',           key: 'empresa',          width: 30 },
    { header: 'URL Download',      key: 'url_download',     width: 70 },
    { header: 'Fonte Extração',    key: 'fonte',            width: 14 },
  ];

  // ── Aba principal: todos os documentos ──
  const sheetTodos = workbook.addWorksheet('Todos os Documentos', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  sheetTodos.columns = colunas;
  aplicarEstiloHeader(sheetTodos);

  documentos.forEach((doc, idx) => {
    const row = sheetTodos.addRow(colunas.map(c => doc[c.key] ?? ''));
    if (idx % 2 === 1) {
      row.eachCell(cell => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COR_LINHA_PAR } };
      });
    }
    // Link clicável para a URL
    const urlCell = row.getCell('url_download');
    if (doc.url_download) {
      urlCell.value = { text: 'Abrir documento', hyperlink: doc.url_download };
      urlCell.font = { color: { argb: 'FF0563C1' }, underline: true };
    }
  });

  sheetTodos.autoFilter = { from: 'A1', to: `${String.fromCharCode(64 + colunas.length)}1` };

  // ── Abas por categoria ──
  const categorias = [...new Set(documentos.map(d => d.categoria || 'Sem Categoria'))];
  for (const cat of categorias) {
    const nomePlanilha = cat.replace(/[\\/*?[\]:]/g, '_').substring(0, 31);
    const sheet = workbook.addWorksheet(nomePlanilha, {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    sheet.columns = colunas;
    aplicarEstiloHeader(sheet);

    const docsCat = documentos.filter(d => (d.categoria || 'Sem Categoria') === cat);
    docsCat.forEach((doc, idx) => {
      const row = sheet.addRow(colunas.map(c => doc[c.key] ?? ''));
      if (idx % 2 === 1) {
        row.eachCell(cell => {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COR_LINHA_PAR } };
        });
      }
      const urlCell = row.getCell('url_download');
      if (doc.url_download) {
        urlCell.value = { text: 'Abrir documento', hyperlink: doc.url_download };
        urlCell.font = { color: { argb: 'FF0563C1' }, underline: true };
      }
    });

    sheet.autoFilter = { from: 'A1', to: `${String.fromCharCode(64 + colunas.length)}1` };
  }

  // ── Aba de resumo ──
  const sheetResumo = workbook.addWorksheet('Resumo');
  sheetResumo.columns = [
    { header: 'Categoria',          key: 'cat',   width: 35 },
    { header: 'Total de Documentos', key: 'total', width: 22 },
  ];
  aplicarEstiloHeader(sheetResumo);

  for (const cat of categorias) {
    const total = documentos.filter(d => (d.categoria || 'Sem Categoria') === cat).length;
    sheetResumo.addRow({ cat, total });
  }
  sheetResumo.addRow({});
  const rowTotal = sheetResumo.addRow({ cat: 'TOTAL GERAL', total: documentos.length });
  rowTotal.font = { bold: true };

  await workbook.xlsx.writeFile(filePath);
}

function aplicarEstiloHeader(sheet) {
  const headerRow = sheet.getRow(1);
  headerRow.eachCell(cell => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COR_HEADER_BG } };
    cell.font = { bold: true, color: { argb: COR_HEADER_FG } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = {
      bottom: { style: 'medium', color: { argb: 'FFAAAAAA' } },
    };
  });
  headerRow.height = 22;
}

// ─── Main ─────────────────────────────────────────────────────────────────────

async function main() {
  console.log('═══════════════════════════════════════════════════════');
  console.log('  Extração de Informes Contábeis – Localiza RI');
  console.log('═══════════════════════════════════════════════════════');

  const browser = await puppeteer.launch({
    headless: true,
    args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage'],
  });

  const bufferAPI = [];
  let todosOsDocumentos = [];

  try {
    const page = await browser.newPage();
    await page.setViewport({ width: 1440, height: 900 });
    await page.setUserAgent(
      'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
    );

    // Configura interceptação de chamadas de API
    configurarIntercepcaoAPI(page, bufferAPI);

    // ── Carrega a página inicial para obter lista de anos ──
    log('Carregando página inicial...', 'section');
    await page.goto(BASE_URL, { waitUntil: 'networkidle2', timeout: 90000 });
    await delay(3000);

    const anos = await page.evaluate((seletor) => {
      const sel = document.querySelector(seletor);
      if (!sel) return [];
      return Array.from(sel.options)
        .map(o => o.value.trim())
        .filter(v => /^\d{4}$/.test(v))
        .sort((a, b) => b - a); // mais recente primeiro
    }, SELECTORS.yearSelect);

    const anosParaProcessar = anos.length > 0
      ? anos
      : ['2025', '2024', '2023', '2022', '2021', '2020', '2019', '2018', '2017', '2016'];

    log(`Anos identificados: ${anosParaProcessar.join(', ')}`, 'ok');

    // ── Processa cada ano ──
    for (const ano of anosParaProcessar) {
      try {
        const docs = await processarAno(page, ano, bufferAPI);
        todosOsDocumentos.push(...docs);
      } catch (err) {
        log(`Falha ao processar ano ${ano}: ${err.message}`, 'error');
      }
    }

    // ── Deduplicação por URL+título ──
    const vistos = new Set();
    todosOsDocumentos = todosOsDocumentos.filter(doc => {
      const chave = `${doc.url_download}|${doc.titulo}|${doc.ano}`;
      if (vistos.has(chave)) return false;
      vistos.add(chave);
      return true;
    });

    console.log('\n═══════════════════════════════════════════════════════');
    log(`Total de documentos únicos extraídos: ${todosOsDocumentos.length}`, 'ok');

    if (todosOsDocumentos.length === 0) {
      log('Nenhum documento encontrado. Verifique o arquivo debug_screenshot.png.', 'warn');
      await page.screenshot({ path: 'debug_screenshot.png', fullPage: true });
      log('Screenshot salva: debug_screenshot.png', 'warn');
    }

    // ── Salva Excel ──
    log('Gerando arquivo Excel...', 'section');
    await salvarExcel(todosOsDocumentos, OUTPUT_FILE);
    log(`Arquivo salvo: ${OUTPUT_FILE}`, 'ok');
    console.log('═══════════════════════════════════════════════════════\n');

  } finally {
    await browser.close();
  }
}

main().catch(err => {
  console.error('\n✖ Erro fatal:', err.message);
  process.exit(1);
});
