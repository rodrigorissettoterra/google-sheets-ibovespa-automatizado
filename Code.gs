/**
 * Atualizador IBOVESPA + B3 Proventos
 *
 * Aba: IBOVESPA
 *
 * Colunas:
 * A: Código
 * B: Ação
 * C: Tipo
 * D: Cotação              <- O SCRIPT NÃO MEXE NESTA COLUNA
 * E: DY
 * F: Data Último Pag
 *
 * Importante:
 * - A coluna D deve ficar preparada manualmente na planilha.
 * - O script não limpa, não copia fórmula e não sobrescreve a coluna D.
 * - O DY é calculado como:
 *   soma dos proventos pagos nos últimos 12 meses / cotação atual.
 */

const CONFIG_IBOVESPA = {
  nomeAba: 'IBOVESPA',
  primeiraLinhaDados: 2,

  colunas: {
    codigo: 1,
    acao: 2,
    tipo: 3,
    cotacao: 4,
    dy: 5,
    dataUltimoPagamento: 6
  },

  b3: {
    indice: 'IBOV',
    segmento: '1',
    idioma: 'pt-br',
    tamanhoPaginaCarteira: 120,
    tamanhoPaginaProventos: 120,
    maxPaginasProventos: 2,
    pausaEntreRequisicoesMs: 300,

    urlCarteiraIbovespa: 'https://sistemaswebb3-listados.b3.com.br/indexProxy/indexCall/GetPortfolioDay',
    urlEmpresasListadas: 'https://sistemaswebb3-listados.b3.com.br/listedCompaniesProxy/CompanyCall/GetInitialCompanies',
    urlProventosDinheiro: 'https://sistemaswebb3-listados.b3.com.br/listedCompaniesProxy/CompanyCall/GetListedCashDividends'
  },

  yahoo: {
    usarFallbackCotacao: true,
    pausaEntreRequisicoesMs: 150
  },

  considerarPagamentosFuturos: false
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('IBOVESPA')
    .addItem('Atualizar carteira, DY e proventos', 'atualizarCarteiraIbovespaCompleta')
    .addItem('Testar B3 proventos com ABEV3', 'testarB3ProventosABEV3')
    .addItem('Diagnosticar proventos ABEV3', 'diagnosticarProventosABEV3')
    .addItem('Criar atualização diária', 'criarGatilhoDiarioIbovespa')
    .addItem('Remover atualização diária', 'removerGatilhoDiarioIbovespa')
    .addToUi();
}

function atualizarCarteiraIbovespaCompleta() {
  const lock = LockService.getScriptLock();
  let lockAtivo = false;

  try {
    lock.waitLock(30000);
    lockAtivo = true;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(CONFIG_IBOVESPA.nomeAba);

    if (!sheet) {
      sheet = ss.insertSheet(CONFIG_IBOVESPA.nomeAba);
    }

    ss.toast('Buscando carteira atual do IBOVESPA na B3...', 'IBOVESPA', 5);

    const carteira = buscarCarteiraIbovespaB3();

    if (!carteira || carteira.length === 0) {
      throw new Error('A carteira do IBOVESPA retornou vazia.');
    }

    prepararEstruturaDaAbaSemMexerNaCotacao(sheet);

    ss.toast(`Carteira encontrada: ${carteira.length} papéis. Limpando apenas A:C e E:F...`, 'IBOVESPA', 5);

    limparSomenteColunasPermitidas(sheet);

    ss.toast('Preenchendo Código, Ação e Tipo...', 'IBOVESPA', 5);

    preencherCarteiraNaPlanilha(sheet, carteira);

    SpreadsheetApp.flush();
    Utilities.sleep(3000);

    const cotacoesPlanilha = lerCotacoesAtuaisDaPlanilha(sheet, carteira);

    const resultadosDY = [];
    const resultadosData = [];

    let processados = 0;
    let comProventos = 0;
    let comDY = 0;
    let comData = 0;
    let erros = 0;

    for (let i = 0; i < carteira.length; i++) {
      const ativo = carteira[i];
      const codigo = ativo.codigo;

      ss.toast(`Buscando proventos ${codigo} (${i + 1}/${carteira.length})...`, 'IBOVESPA', 5);

      let dy = '';
      let dataUltimoPagamento = '';

      try {
        let cotacao = cotacoesPlanilha[codigo] || null;

        if (!cotacao && CONFIG_IBOVESPA.yahoo.usarFallbackCotacao) {
          cotacao = buscarCotacaoYahoo(codigo);
          Utilities.sleep(CONFIG_IBOVESPA.yahoo.pausaEntreRequisicoesMs);
        }

        const proventos = buscarProventosB3PorCodigo(codigo);

        if (proventos.length > 0) {
          comProventos++;
        }

        const dataEncontrada = extrairUltimaDataPagamentoDosProventos(proventos);

        if (dataEncontrada) {
          dataUltimoPagamento = dataEncontrada;
          comData++;
        }

        const dyCalculado = calcularDY12Meses(proventos, cotacao);

        if (dyCalculado !== null) {
          dy = dyCalculado;
          comDY++;
        }

        processados++;

        Utilities.sleep(CONFIG_IBOVESPA.b3.pausaEntreRequisicoesMs);

      } catch (erroPapel) {
        erros++;
        console.log(`Erro ao atualizar ${codigo}: ${erroPapel}`);
      }

      resultadosDY.push([dy]);
      resultadosData.push([dataUltimoPagamento]);
    }

    const primeiraLinha = CONFIG_IBOVESPA.primeiraLinhaDados;
    const quantidadeLinhas = carteira.length;

    sheet
      .getRange(primeiraLinha, CONFIG_IBOVESPA.colunas.dy, quantidadeLinhas, 1)
      .setValues(resultadosDY)
      .setNumberFormat('0.00%');

    sheet
      .getRange(primeiraLinha, CONFIG_IBOVESPA.colunas.dataUltimoPagamento, quantidadeLinhas, 1)
      .setValues(resultadosData)
      .setNumberFormat('dd/MM/yyyy');

    ajustarFormatacaoFinalSemMexerNaCotacao(sheet, carteira.length);
    limparLinhasExcedentesSomenteColunasPermitidas(sheet, carteira.length);

    ss.toast(
      `Concluído. Papéis: ${carteira.length}. Proventos: ${comProventos}. DY: ${comDY}. Datas: ${comData}. Erros: ${erros}.`,
      'IBOVESPA',
      10
    );

  } catch (erroGeral) {
    SpreadsheetApp.getUi().alert(`Erro geral:

${erroGeral}`);
    console.log(erroGeral);

  } finally {
    if (lockAtivo) {
      lock.releaseLock();
    }
  }
}

function prepararEstruturaDaAbaSemMexerNaCotacao(sheet) {
  if (sheet.getMaxColumns() < 6) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 6 - sheet.getMaxColumns());
  }

  sheet.getRange(1, 1, 1, 3).setValues([
    ['Código', 'Ação', 'Tipo']
  ]);

  sheet.getRange(1, 5, 1, 2).setValues([
    ['DY', 'Data Último Pag']
  ]);

  sheet.setFrozenRows(1);

  sheet.getRange(1, 1, 1, 3)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  sheet.getRange(1, 5, 1, 2)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
}

function limparSomenteColunasPermitidas(sheet) {
  const ultimaLinha = Math.max(sheet.getLastRow(), CONFIG_IBOVESPA.primeiraLinhaDados);

  if (ultimaLinha < CONFIG_IBOVESPA.primeiraLinhaDados) {
    return;
  }

  const primeiraLinha = CONFIG_IBOVESPA.primeiraLinhaDados;
  const quantidadeLinhas = ultimaLinha - primeiraLinha + 1;

  sheet.getRange(primeiraLinha, 1, quantidadeLinhas, 3).clearContent();
  sheet.getRange(primeiraLinha, 5, quantidadeLinhas, 2).clearContent();
}

function preencherCarteiraNaPlanilha(sheet, carteira) {
  const primeiraLinha = CONFIG_IBOVESPA.primeiraLinhaDados;
  const quantidadeLinhas = carteira.length;

  const dadosBase = carteira.map(ativo => [
    ativo.codigo,
    ativo.acao,
    ativo.tipo
  ]);

  sheet
    .getRange(primeiraLinha, 1, quantidadeLinhas, 3)
    .setValues(dadosBase);
}

function buscarCarteiraIbovespaB3() {
  let paginaAtual = 1;
  let totalPaginas = 1;

  const ativos = [];

  do {
    const payload = {
      language: CONFIG_IBOVESPA.b3.idioma,
      pageNumber: paginaAtual,
      pageSize: CONFIG_IBOVESPA.b3.tamanhoPaginaCarteira,
      index: CONFIG_IBOVESPA.b3.indice,
      segment: CONFIG_IBOVESPA.b3.segmento
    };

    const url = montarUrlB3(CONFIG_IBOVESPA.b3.urlCarteiraIbovespa, payload);
    const json = requisitarJson(url);

    if (!json.results || !Array.isArray(json.results)) {
      throw new Error('Resposta da B3 não contém a lista de ativos esperada.');
    }

    for (const item of json.results) {
      const codigo = String(item.cod || '').trim().toUpperCase();
      const acao = String(item.asset || '').trim();
      const tipo = String(item.type || '').trim();

      if (!codigo) {
        continue;
      }

      if (!codigo.match(/^[A-Z]{4}[0-9]{1,2}$/)) {
        continue;
      }

      ativos.push({
        codigo: codigo,
        acao: acao,
        tipo: tipo
      });
    }

    if (json.page && json.page.totalPages) {
      totalPaginas = Number(json.page.totalPages);
    } else {
      totalPaginas = 1;
    }

    paginaAtual++;

  } while (paginaAtual <= totalPaginas);

  return removerDuplicadosPorCodigo(ativos);
}

function removerDuplicadosPorCodigo(ativos) {
  const mapa = {};
  const resultado = [];

  for (const ativo of ativos) {
    if (mapa[ativo.codigo]) {
      continue;
    }

    mapa[ativo.codigo] = true;
    resultado.push(ativo);
  }

  return resultado;
}

function lerCotacoesAtuaisDaPlanilha(sheet, carteira) {
  const mapa = {};

  if (!carteira || carteira.length === 0) {
    return mapa;
  }

  const primeiraLinha = CONFIG_IBOVESPA.primeiraLinhaDados;
  const quantidadeLinhas = carteira.length;

  const valores = sheet
    .getRange(primeiraLinha, CONFIG_IBOVESPA.colunas.cotacao, quantidadeLinhas, 1)
    .getValues();

  for (let i = 0; i < carteira.length; i++) {
    const codigo = carteira[i].codigo;
    const cotacao = converterNumeroGenerico(valores[i][0]);

    if (cotacao !== null && cotacao > 0) {
      mapa[codigo] = cotacao;
    }
  }

  return mapa;
}

function buscarProventosB3PorCodigo(codigo) {
  const tradingName = buscarTradingNameB3(codigo);
  const resultados = [];

  for (let pagina = 1; pagina <= CONFIG_IBOVESPA.b3.maxPaginasProventos; pagina++) {
    const payload = {
      language: CONFIG_IBOVESPA.b3.idioma,
      pageNumber: pagina,
      pageSize: CONFIG_IBOVESPA.b3.tamanhoPaginaProventos,
      tradingName: tradingName
    };

    const url = montarUrlB3(CONFIG_IBOVESPA.b3.urlProventosDinheiro, payload);
    const json = requisitarJson(url);
    const paginaResultados = extrairArrayResultados(json);

    if (!paginaResultados || paginaResultados.length === 0) {
      break;
    }

    for (const item of paginaResultados) {
      resultados.push(item);
    }

    if (paginaResultados.length < CONFIG_IBOVESPA.b3.tamanhoPaginaProventos) {
      break;
    }

    Utilities.sleep(CONFIG_IBOVESPA.b3.pausaEntreRequisicoesMs);
  }

  return resultados;
}

function buscarTradingNameB3(codigo) {
  const codigoEmpresa = extrairCodigoEmpresa(codigo);
  const cache = carregarCacheTradingNames();

  if (cache[codigoEmpresa]) {
    return cache[codigoEmpresa];
  }

  const tentativas = [codigoEmpresa, codigo];

  for (const termoBusca of tentativas) {
    const payload = {
      language: CONFIG_IBOVESPA.b3.idioma,
      pageNumber: 1,
      pageSize: 20,
      company: termoBusca
    };

    const url = montarUrlB3(CONFIG_IBOVESPA.b3.urlEmpresasListadas, payload);
    const json = requisitarJson(url);
    const resultados = extrairArrayResultados(json);

    if (!resultados || resultados.length === 0) {
      continue;
    }

    let candidato = null;

    for (const item of resultados) {
      const issuingCompany = String(
        item.issuingCompany ||
        item.code ||
        item.company ||
        ''
      ).trim().toUpperCase();

      const tradingName = String(item.tradingName || '').trim();

      if (!tradingName) {
        continue;
      }

      if (
        issuingCompany === codigoEmpresa ||
        issuingCompany === codigo
      ) {
        candidato = tradingName;
        break;
      }

      if (!candidato) {
        candidato = tradingName;
      }
    }

    if (candidato) {
      const tradingNameLimpo = limparTradingName(candidato);
      cache[codigoEmpresa] = tradingNameLimpo;
      salvarCacheTradingNames(cache);
      return tradingNameLimpo;
    }
  }

  throw new Error(`TradingName não encontrado na B3 para ${codigo}.`);
}

function carregarCacheTradingNames() {
  const texto = PropertiesService
    .getScriptProperties()
    .getProperty('B3_TRADING_NAMES_JSON');

  if (!texto) {
    return {};
  }

  try {
    return JSON.parse(texto);
  } catch (erro) {
    return {};
  }
}

function salvarCacheTradingNames(cache) {
  PropertiesService
    .getScriptProperties()
    .setProperty('B3_TRADING_NAMES_JSON', JSON.stringify(cache));
}

function limparTradingName(texto) {
  return String(texto)
    .replace(/[\/.]/g, '')
    .replace(/\s+/g, '')
    .trim()
    .toUpperCase();
}

function extrairCodigoEmpresa(codigo) {
  return String(codigo || '')
    .trim()
    .toUpperCase()
    .replace(/[0-9]+$/g, '');
}

function extrairArrayResultados(json) {
  if (!json) {
    return [];
  }

  if (Array.isArray(json.results)) {
    return json.results;
  }

  if (Array.isArray(json.Results)) {
    return json.Results;
  }

  if (Array.isArray(json.data)) {
    return json.data;
  }

  return [];
}

function extrairUltimaDataPagamentoDosProventos(proventos) {
  const datas = [];

  for (const provento of proventos) {
    const data = extrairDataPagamentoProvento(provento);

    if (data && dataEhPermitida(data)) {
      datas.push(data);
    }
  }

  if (datas.length === 0) {
    return null;
  }

  datas.sort((a, b) => b.getTime() - a.getTime());

  return datas[0];
}

function calcularDY12Meses(proventos, cotacao) {
  const preco = converterNumeroGenerico(cotacao);

  if (preco === null || preco <= 0) {
    return null;
  }

  const hoje = new Date();
  hoje.setHours(23, 59, 59, 999);

  const inicio = new Date(hoje);
  inicio.setFullYear(inicio.getFullYear() - 1);

  let somaProventos = 0;

  for (const provento of proventos) {
    const data = extrairDataPagamentoProvento(provento);
    const valor = extrairValorProvento(provento);

    if (!data || valor === null) {
      continue;
    }

    if (!dataEhPermitida(data)) {
      continue;
    }

    if (data.getTime() < inicio.getTime()) {
      continue;
    }

    somaProventos += valor;
  }

  if (somaProventos <= 0) {
    return null;
  }

  return somaProventos / preco;
}

function extrairDataPagamentoProvento(provento) {
  const pares = coletarParesPrimitivos(provento);

  const preferenciais = pares.filter(par => {
    const chave = normalizarChave(par.chave);
    return (
      chave.includes('pagamento') ||
      chave.includes('payment') ||
      chave.includes('pay date') ||
      chave.includes('data pag') ||
      chave.includes('dt pag')
    );
  });

  for (const par of preferenciais) {
    const data = converterDataFlexivel(par.valor);

    if (data) {
      return data;
    }
  }

  const secundarias = pares.filter(par => {
    const chave = normalizarChave(par.chave);

    if (!(chave.includes('data') || chave.includes('date'))) {
      return false;
    }

    if (
      chave.includes('aprov') ||
      chave.includes('approv') ||
      chave.includes('ex') ||
      chave.includes('prior') ||
      chave.includes('com')
    ) {
      return false;
    }

    return true;
  });

  for (const par of secundarias) {
    const data = converterDataFlexivel(par.valor);

    if (data) {
      return data;
    }
  }

  const todasAsDatas = [];

  for (const par of pares) {
    const data = converterDataFlexivel(par.valor);

    if (data) {
      todasAsDatas.push(data);
    }
  }

  if (todasAsDatas.length === 0) {
    return null;
  }

  todasAsDatas.sort((a, b) => b.getTime() - a.getTime());

  return todasAsDatas[0];
}

function extrairValorProvento(provento) {
  const pares = coletarParesPrimitivos(provento);

  const candidatos = pares.filter(par => {
    const chave = normalizarChave(par.chave);

    if (
      chave.includes('data') ||
      chave.includes('date') ||
      chave.includes('isin') ||
      chave.includes('codigo') ||
      chave.includes('code') ||
      chave.includes('tipo') ||
      chave.includes('type') ||
      chave.includes('classe') ||
      chave.includes('class') ||
      chave.includes('percent') ||
      chave.includes('porcent') ||
      chave.includes('factor') ||
      chave.includes('fator') ||
      chave.includes('split')
    ) {
      return false;
    }

    return (
      chave.includes('rate') ||
      chave.includes('valor') ||
      chave.includes('value') ||
      chave.includes('amount') ||
      chave.includes('cash') ||
      chave.includes('dividend') ||
      chave.includes('provento') ||
      chave.includes('rendimento')
    );
  });

  for (const par of candidatos) {
    const valor = converterNumeroGenerico(par.valor);

    if (valor !== null && valor > 0 && valor < 1000) {
      return valor;
    }
  }

  return null;
}

function coletarParesPrimitivos(objeto, caminho = '') {
  const pares = [];

  if (objeto === null || objeto === undefined) {
    return pares;
  }

  if (typeof objeto !== 'object' || objeto instanceof Date) {
    pares.push({
      chave: caminho,
      valor: objeto
    });
    return pares;
  }

  if (Array.isArray(objeto)) {
    for (let i = 0; i < objeto.length; i++) {
      const novoCaminho = caminho ? `${caminho}[${i}]` : `[${i}]`;
      pares.push(...coletarParesPrimitivos(objeto[i], novoCaminho));
    }

    return pares;
  }

  for (const chave in objeto) {
    if (!Object.prototype.hasOwnProperty.call(objeto, chave)) {
      continue;
    }

    const valor = objeto[chave];
    const novoCaminho = caminho ? `${caminho}.${chave}` : chave;

    if (
      valor === null ||
      valor === undefined ||
      typeof valor !== 'object' ||
      valor instanceof Date
    ) {
      pares.push({
        chave: novoCaminho,
        valor: valor
      });
    } else {
      pares.push(...coletarParesPrimitivos(valor, novoCaminho));
    }
  }

  return pares;
}

function dataEhPermitida(data) {
  if (CONFIG_IBOVESPA.considerarPagamentosFuturos) {
    return true;
  }

  const hoje = new Date();
  hoje.setHours(23, 59, 59, 999);

  return data.getTime() <= hoje.getTime();
}

function buscarCotacaoYahoo(codigo) {
  const ticker = `${codigo}.SA`;
  const url = `https://query1.finance.yahoo.com/v8/finance/chart/${encodeURIComponent(ticker)}?range=5d&interval=1d`;

  try {
    const json = requisitarJson(url);

    if (
      !json.chart ||
      !json.chart.result ||
      !json.chart.result[0] ||
      !json.chart.result[0].meta
    ) {
      return null;
    }

    const preco = converterNumeroGenerico(json.chart.result[0].meta.regularMarketPrice);

    return preco !== null && preco > 0 ? preco : null;

  } catch (erro) {
    console.log(`Yahoo fallback falhou para ${codigo}: ${erro}`);
    return null;
  }
}

function montarUrlB3(urlBase, payload) {
  const texto = JSON.stringify(payload);
  const base64 = Utilities.base64Encode(texto);
  return `${urlBase}/${encodeURIComponent(base64)}`;
}

function requisitarJson(url) {
  const resposta = UrlFetchApp.fetch(url, {
    method: 'get',
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'Accept': 'application/json,text/plain,*/*',
      'User-Agent': 'Mozilla/5.0',
      'Cache-Control': 'no-cache',
      'Pragma': 'no-cache'
    }
  });

  const status = resposta.getResponseCode();
  const texto = resposta.getContentText('UTF-8');

  if (status < 200 || status >= 300) {
    throw new Error(`Falha ao acessar ${url}. Status HTTP: ${status}. Resposta: ${texto}`);
  }

  try {
    return JSON.parse(texto);
  } catch (erro) {
    throw new Error(`Resposta não é JSON válido. URL: ${url}. Resposta: ${texto}`);
  }
}

function converterDataFlexivel(valor) {
  if (!valor) {
    return null;
  }

  if (valor instanceof Date) {
    return valor;
  }

  if (typeof valor === 'number') {
    if (valor > 1000000000000) {
      const dataMs = new Date(valor);

      if (!isNaN(dataMs.getTime())) {
        return dataMs;
      }
    }

    if (valor > 1000000000 && valor < 9999999999) {
      const dataSegundos = new Date(valor * 1000);

      if (!isNaN(dataSegundos.getTime())) {
        return dataSegundos;
      }
    }
  }

  const texto = String(valor).trim();

  let match = texto.match(/^(\d{2})\/(\d{2})\/(\d{4})/);

  if (match) {
    const dia = Number(match[1]);
    const mes = Number(match[2]) - 1;
    const ano = Number(match[3]);

    const data = new Date(ano, mes, dia);

    if (
      data.getFullYear() === ano &&
      data.getMonth() === mes &&
      data.getDate() === dia
    ) {
      return data;
    }
  }

  match = texto.match(/^(\d{4})-(\d{2})-(\d{2})/);

  if (match) {
    const ano = Number(match[1]);
    const mes = Number(match[2]) - 1;
    const dia = Number(match[3]);

    const data = new Date(ano, mes, dia);

    if (
      data.getFullYear() === ano &&
      data.getMonth() === mes &&
      data.getDate() === dia
    ) {
      return data;
    }
  }

  match = texto.match(/^(\d{4})(\d{2})(\d{2})$/);

  if (match) {
    const ano = Number(match[1]);
    const mes = Number(match[2]) - 1;
    const dia = Number(match[3]);

    const data = new Date(ano, mes, dia);

    if (
      data.getFullYear() === ano &&
      data.getMonth() === mes &&
      data.getDate() === dia
    ) {
      return data;
    }
  }

  return null;
}

function converterNumeroGenerico(valor) {
  if (valor === null || valor === undefined || valor === '') {
    return null;
  }

  if (valor instanceof Date) {
    return null;
  }

  if (typeof valor === 'number') {
    return isNaN(valor) ? null : valor;
  }

  let texto = String(valor).trim();

  if (texto.match(/\d{1,2}\/\d{1,2}\/\d{4}/)) {
    return null;
  }

  texto = texto
    .replace('R$', '')
    .replace('%', '')
    .replace(/\s+/g, '')
    .trim();

  if (!texto || texto === '-' || texto.toUpperCase() === 'N/A') {
    return null;
  }

  texto = texto.replace(/[^\d,.-]/g, '');

  if (!texto) {
    return null;
  }

  if (texto.includes(',') && texto.includes('.')) {
    texto = texto.replace(/\./g, '').replace(',', '.');
  } else if (texto.includes(',')) {
    texto = texto.replace(',', '.');
  }

  const numero = Number(texto);

  if (isNaN(numero)) {
    return null;
  }

  return numero;
}

function normalizarTexto(texto) {
  return String(texto || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .trim();
}

function normalizarChave(texto) {
  return normalizarTexto(texto)
    .replace(/[^a-z0-9.% ]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function ajustarFormatacaoFinalSemMexerNaCotacao(sheet, quantidadeLinhas) {
  if (quantidadeLinhas <= 0) {
    return;
  }

  const primeiraLinha = CONFIG_IBOVESPA.primeiraLinhaDados;

  sheet.getRange(primeiraLinha, 1, quantidadeLinhas, 1).setNumberFormat('@');
  sheet.getRange(primeiraLinha, 5, quantidadeLinhas, 1).setNumberFormat('0.00%');
  sheet.getRange(primeiraLinha, 6, quantidadeLinhas, 1).setNumberFormat('dd/MM/yyyy');

  sheet.autoResizeColumns(1, 3);
  sheet.autoResizeColumns(5, 2);
}

function limparLinhasExcedentesSomenteColunasPermitidas(sheet, quantidadeLinhasCarteira) {
  const primeiraLinhaExcedente = CONFIG_IBOVESPA.primeiraLinhaDados + quantidadeLinhasCarteira;
  const ultimaLinha = sheet.getLastRow();

  if (ultimaLinha >= primeiraLinhaExcedente) {
    const quantidade = ultimaLinha - primeiraLinhaExcedente + 1;

    sheet.getRange(primeiraLinhaExcedente, 1, quantidade, 3).clearContent();
    sheet.getRange(primeiraLinhaExcedente, 5, quantidade, 2).clearContent();
  }
}

function testarB3ProventosABEV3() {
  const ui = SpreadsheetApp.getUi();

  try {
    const codigo = 'ABEV3';
    const tradingName = buscarTradingNameB3(codigo);
    const proventos = buscarProventosB3PorCodigo(codigo);
    const cotacaoYahoo = buscarCotacaoYahoo(codigo);
    const data = extrairUltimaDataPagamentoDosProventos(proventos);
    const dy = calcularDY12Meses(proventos, cotacaoYahoo);

    const dataTexto = data instanceof Date
      ? Utilities.formatDate(data, Session.getScriptTimeZone(), 'dd/MM/yyyy')
      : 'não encontrada';

    const dyTexto = dy !== null
      ? Utilities.formatString('%.2f%%', dy * 100)
      : 'não calculado';

    const cotacaoTexto = cotacaoYahoo !== null
      ? Utilities.formatString('R$ %.2f', cotacaoYahoo)
      : 'não encontrada';

    ui.alert(
      `Teste B3 Proventos - ${codigo}

` +
      `TradingName B3: ${tradingName}
` +
      `Registros de proventos encontrados: ${proventos.length}
` +
      `Cotação fallback Yahoo: ${cotacaoTexto}
` +
      `DY calculado: ${dyTexto}
` +
      `Data Último Pag: ${dataTexto}

` +
      `Veja também os detalhes em Extensões > Apps Script > Execuções/Registros.`
    );

    console.log(`Teste ${codigo}`);
    console.log(`TradingName: ${tradingName}`);
    console.log(`Cotação Yahoo: ${cotacaoYahoo}`);
    console.log(`DY: ${dy}`);
    console.log(`Data: ${dataTexto}`);
    console.log('Primeiros registros brutos da B3:');
    console.log(JSON.stringify(proventos.slice(0, 5), null, 2));

  } catch (erro) {
    ui.alert(`Erro no teste com ABEV3:

${erro}`);
    console.log(erro);
  }
}

function diagnosticarProventosABEV3() {
  const ui = SpreadsheetApp.getUi();

  try {
    const codigo = 'ABEV3';
    const tradingName = buscarTradingNameB3(codigo);
    const proventos = buscarProventosB3PorCodigo(codigo);

    if (!proventos || proventos.length === 0) {
      ui.alert(`Nenhum provento encontrado para ${codigo}.`);
      return;
    }

    const primeiro = proventos[0];
    const pares = coletarParesPrimitivos(primeiro);

    console.log(`Diagnóstico ${codigo}`);
    console.log(`TradingName: ${tradingName}`);
    console.log(`Total de registros: ${proventos.length}`);
    console.log('Primeiro registro completo:');
    console.log(JSON.stringify(primeiro, null, 2));
    console.log('Campos primitivos detectados no primeiro registro:');
    console.log(JSON.stringify(pares, null, 2));

    ui.alert(
      `Diagnóstico concluído para ${codigo}.

` +
      `TradingName: ${tradingName}
` +
      `Registros encontrados: ${proventos.length}

` +
      `Agora abra:
Extensões > Apps Script > Execuções/Registros

` +
      `Lá estarão os campos brutos retornados pela B3.`
    );

  } catch (erro) {
    ui.alert(`Erro no diagnóstico:

${erro}`);
    console.log(erro);
  }
}

function criarGatilhoDiarioIbovespa() {
  removerGatilhoDiarioIbovespa(false);

  ScriptApp.newTrigger('atualizarCarteiraIbovespaCompleta')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();

  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Gatilho diário criado. A atualização será executada uma vez por dia, por volta das 8h.',
    'IBOVESPA',
    8
  );
}

function removerGatilhoDiarioIbovespa(exibirMensagem = true) {
  const gatilhos = ScriptApp.getProjectTriggers();

  for (const gatilho of gatilhos) {
    if (gatilho.getHandlerFunction() === 'atualizarCarteiraIbovespaCompleta') {
      ScriptApp.deleteTrigger(gatilho);
    }
  }

  if (exibirMensagem) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'Gatilho diário removido.',
      'IBOVESPA',
      8
    );
  }
}
