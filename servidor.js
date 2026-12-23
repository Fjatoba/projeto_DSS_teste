// Servidor simulado: os mesmos arquivos .gs da ferramenta, sobre uma planilha que só existe na memória desta página.
function sha256(s) {
  var b = typeof s === 'string' ? Array.from(new TextEncoder().encode(s)) : s.map(function (x) { return (x + 256) % 256; }), K = [], H = [], n = 2, r = function (x, k) { return x >>> k | x << 32 - k; };
  while (K.length < 64) { var p = true; for (var f = 2; f * f <= n; f++) if (n % f === 0) { p = false; break; } if (p) { if (H.length < 8) H.push(Math.pow(n, 1 / 2) % 1 * 4294967296 | 0); K.push(Math.pow(n, 1 / 3) % 1 * 4294967296 | 0); } n++; }
  var L = b.length, N = (L + 72 >> 6) * 64, m = new Uint8Array(N); m.set(b); m[L] = 128; var v = new DataView(m.buffer); v.setUint32(N - 8, Math.floor(L / 536870912)); v.setUint32(N - 4, L << 3 >>> 0);
  for (var o = 0; o < N; o += 64) { var w = [], h = H.slice(), i; for (i = 0; i < 64; i++) { if (i < 16) w[i] = v.getInt32(o + i * 4); else { var x = w[i - 15], y = w[i - 2]; w[i] = w[i - 16] + (r(x, 7) ^ r(x, 18) ^ x >>> 3) + w[i - 7] + (r(y, 17) ^ r(y, 19) ^ y >>> 10) | 0; }
    var t1 = h[7] + (r(h[4], 6) ^ r(h[4], 11) ^ r(h[4], 25)) + (h[4] & h[5] ^ ~h[4] & h[6]) + K[i] + w[i] | 0, t2 = (r(h[0], 2) ^ r(h[0], 13) ^ r(h[0], 22)) + (h[0] & h[1] ^ h[0] & h[2] ^ h[1] & h[2]) | 0; h = [t1 + t2 | 0, h[0], h[1], h[2], h[3] + t1 | 0, h[4], h[5], h[6]]; }
    H = H.map(function (x, i) { return x + h[i] | 0; }); }
  var out = []; H.forEach(function (x) { for (var k = 24; k >= 0; k -= 8) { var y = x >>> k & 255; out.push(y > 127 ? y - 256 : y); } }); return out;
}

// ===== Ambiente simulado do Google (só para a versão de teste) =====
(function () {
  function Faixa(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  Faixa.prototype.getValues = function () { var o = []; for (var i = 0; i < this.nr; i++) { var l = []; for (var j = 0; j < this.nc; j++) { var v = (this.sh.d[this.r - 1 + i] || [])[this.c - 1 + j]; l.push(v === undefined ? '' : v); } o.push(l); } return o; };
  Faixa.prototype.setValues = function (v) { var s = this; v.forEach(function (l, i) { l.forEach(function (x, j) { var R = s.r - 1 + i; while (s.sh.d.length <= R) s.sh.d.push([]); s.sh.d[R][s.c - 1 + j] = x; }); }); return this; };
  ['setNumberFormat', 'setNumberFormats', 'setDataValidation', 'setFontWeight'].forEach(function (m) { Faixa.prototype[m] = function () { return this; }; });
  function Aba(nome, d) { this.nome = nome; this.d = d || []; }
  Aba.prototype.getLastRow = function () { for (var i = this.d.length - 1; i >= 0; i--) if ((this.d[i] || []).some(function (v) { return v !== '' && v != null; })) return i + 1; return 0; };
  Aba.prototype.getLastColumn = function () { var m = 0; this.d.forEach(function (l) { for (var j = l.length - 1; j >= 0; j--) if (l[j] !== '' && l[j] != null) { m = Math.max(m, j + 1); break; } }); return m; };
  Aba.prototype.getMaxRows = function () { return 5000; }; Aba.prototype.getMaxColumns = function () { return 100; };
  Aba.prototype.getRange = function (r, c, nr, nc) { if (typeof r === 'string') return new Faixa(this, 2, 1, 1, 1); return new Faixa(this, r, c, nr || 1, nc || 1); };
  Aba.prototype.getDataRange = function () { return new Faixa(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); };
  Aba.prototype.setFrozenRows = function () {};
  Aba.prototype.deleteRows = function (i, n) { this.d.splice(i - 1, n); };
  var inicial = window.__SEMENTE.abas;
  var ss = { abas: {}, getSheetByName: function (n) { return this.abas[n] || null; }, insertSheet: function (n) { return this.abas[n] = new Aba(n); },
    getId: function () { return 'planilha-teste'; }, getUrl: function () { return '#'; } };
  Object.keys(inicial).forEach(function (n) { ss.abas[n] = new Aba(n, inicial[n]); });
  window.__planilha = ss;
  window.__arquivos = [];
  var props = window.__SEMENTE.props;
  function Pasta(nome) { var p = this; this.nome = nome; this.filhas = [];
    this.getId = function () { return 'pasta-' + nome; }; this.getUrl = function () { return '#'; };
    this.createFolder = function (n) { var f = new Pasta(n); p.filhas.push(f); pastas['pasta-' + n] = f; return f; };
    this.getFoldersByName = function (n) { var l = p.filhas.filter(function (f) { return f.nome === n; }), i = 0; return { hasNext: function () { return i < l.length; }, next: function () { return l[i++]; } }; };
    this.createFile = function (b) { var f = { nome: b.nome, pasta: nome, kb: Math.round(b.bytes.length / 1024), id: 'arq' + window.__arquivos.length };
      f.getUrl = function () { return 'https://drive.google.com/file/d/' + f.id + '-ficticio/view'; }; f.setTrashed = function () { f.lixeira = true; }; window.__arquivos.push(f); return f; }; }
  var pastas = {}; var raiz = new Pasta('Meu Drive');
  window.SpreadsheetApp = { getActiveSpreadsheet: function () { return ss; }, openById: function () { return ss; }, flush: function () {},
    getUi: function () { throw new Error('sem UI'); },
    newDataValidation: function () { var b = { requireValueInRange: function () { return b; }, setAllowInvalid: function () { return b; }, build: function () { return {}; } }; return b; } };
  window.DriveApp = { getFileById: function () { return { getParents: function () { var u = false; return { hasNext: function () { return !u; }, next: function () { u = true; return raiz; } }; } }; },
    getRootFolder: function () { return raiz; }, getFolderById: function (id) { if (!pastas[id]) throw new Error('pasta'); return pastas[id]; } };
  window.PropertiesService = { getScriptProperties: function () { return { getProperty: function (k) { return props[k] || null; }, setProperty: function (k, v) { props[k] = String(v); }, deleteProperty: function (k) { delete props[k]; } }; } };
  window.LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  window.Logger = { log: function () {} };
  window.Utilities = {
    formatDate: function (d, tz, f) { var p = function (n) { return String(n).padStart(2, '0'); }; if (f === 'yyyy') return String(d.getFullYear()); var s = d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()); return f === 'yyyy-MM-dd' ? s : s + ' ' + p(d.getHours()) + ':' + p(d.getMinutes()); },
    computeDigest: function (a, s) { return sha256(s); }, base64Encode: function () { return ""; },
    DigestAlgorithm: { SHA_256: 1 }, getUuid: function () { return String(Math.random()); },
    base64Decode: function (s) { var b = atob(s), a = new Array(b.length); for (var i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return a; },
    newBlob: function (bytes, tipo, nome) { return { bytes: bytes, tipo: tipo, nome: nome }; } };
  // Na versão de teste não há internet: a Crossref é simulada com um DOI de exemplo (dados fictícios)
  window.UrlFetchApp = { fetch: function (url) {
    var achou = /10\.0000%2Fexemplo\.2021$/i.test(url);
    return { getResponseCode: function () { return achou ? 200 : 404; }, getContentText: function () { return achou ? JSON.stringify({ message: {
      type: 'journal-article', title: ['Violência sexual contra adolescentes no Agreste pernambucano'], subtitle: ['notificações e rede de proteção (exemplo fictício)'],
      author: [{ family: 'Exemplo', given: 'Maria' }, { family: 'Teste', given: 'José' }], issued: { 'date-parts': [[2021]] },
      'container-title': ['Revista Fictícia de Serviço Social'], volume: '12', issue: '3', page: '45-60', language: 'pt', URL: 'https://doi.org/10.0000/exemplo.2021' } }) : '{}'; } };
  } };
  window.ScriptApp = { getService: function () { return { getUrl: function () { return 'https://endereco-do-repositorio.exemplo'; } }; } };
  window.HtmlService = {};
})();

/**
 * ESQUEMA DO REPOSITÓRIO
 * ----------------------
 * Descreve cada aba da planilha e cada campo do formulário.
 * O texto em "h" (cabeçalho) precisa ser IGUAL ao da linha 1 da aba.
 * O script localiza as colunas pelo cabeçalho, então a ordem das colunas
 * na planilha pode mudar sem quebrar nada.
 *
 * Tipos de campo (t):
 *   auto      preenchido pelo script (não aparece no formulário)
 *   texto     linha de texto
 *   longo     caixa de texto com várias linhas
 *   lista     lista suspensa com valores da aba Listas (l = nome da coluna em Listas)
 *   data      data AAAA-MM-DD
 *   dataouano AAAA ou AAAA-MM-DD
 *   ano       AAAA
 *   periodo   AAAA–AAAA
 *   numero    número
 *   url       endereço web
 *   busca     lista com os ID_busca já registrados na aba Buscas
 *   arquivo   envio do arquivo (PDF etc.) para o Drive; grava o link
 *
 * r: true = obrigatório. max: limite (palavras em "longo", itens em "palavras").
 * se: {campo, valor} = só obrigatório/visível quando outro campo tem esse valor.
 */

var ABAS = {
  DOC: 'Documentos',
  BIB: 'Bibliografia',
  TRE: 'Trechos',
  IND: 'Indicadores',
  BUS: 'Buscas',
  LIS: 'Listas',
  REG: 'Registros',
  PAR: 'Pareceres',
  TEM: 'Temas',
  PRO: 'Protocolo',
  EQU: 'Equipe'
};

var PREFIXOS = {
  Documentos: { prefixo: 'DOC-', digitos: 4 },
  Bibliografia: { prefixo: 'BIB-', digitos: 4 },
  Trechos: { prefixo: 'TR-', digitos: 4 },
  Indicadores: { prefixo: 'IND-', digitos: 4 },
  Buscas: { prefixo: 'BUS-', digitos: 3 },
  Registros: { prefixo: 'REG-', digitos: 5 },
  Pareceres: { prefixo: 'PAR-', digitos: 5 }
};

// Grupos servem só para organizar o formulário em seções.
var ESQUEMA = {
  Documentos: [
    { k: 'id', h: 'ID_fonte*', t: 'auto' },
    { k: 'coletor', h: 'Coletor*', t: 'lista', l: 'Coletor', r: true, g: 'Registro' },
    { k: 'dataRegistro', h: 'Data do registro*', t: 'auto' },
    { k: 'status', h: 'Status*', t: 'lista', l: 'Status', r: true, g: 'Registro', padrao: 'Concluído',
      ajuda: 'Use "Em preenchimento" se ainda faltar algo. "Revisado" e "Pendente de correção" são da revisão.' },
    { k: 'revisor', h: 'Revisor', t: 'auto' },
    { k: 'notaRevisao', h: 'Nota da revisão', t: 'auto' },
    { k: 'tipo', h: 'Tipo de documento*', t: 'lista', l: 'TipoDoc', r: true, g: 'Identificação' },
    { k: 'tipoEsp', h: 'Tipo: especificar', t: 'texto', g: 'Identificação', se: { campo: 'tipo', valor: 'Outro (especificar)' } },
    { k: 'formato', h: 'Formato/suporte*', t: 'lista', l: 'Formato', r: true, g: 'Identificação' },
    { k: 'titulo', h: 'Título*', t: 'texto', r: true, g: 'Identificação' },
    { k: 'autoria', h: 'Autoria / órgão emissor* (sigla)', t: 'texto', r: true, g: 'Identificação', ajuda: 'Ex.: Secretaria de Saúde de Pernambuco (SES-PE)' },
    { k: 'esfera', h: 'Esfera emissora*', t: 'lista', l: 'Esfera', r: true, g: 'Identificação' },
    { k: 'numAto', h: 'Nº do ato', t: 'texto', g: 'Identificação', ajuda: 'Ex.: Lei nº 13.431/2017' },
    { k: 'dataDoc', h: 'Data do documento* (AAAA-MM-DD ou AAAA)', t: 'dataouano', r: true, g: 'Identificação' },
    { k: 'periodo', h: 'Período de referência (AAAA–AAAA)', t: 'periodo', g: 'Identificação' },
    { k: 'vigencia', h: 'Vigência', t: 'lista', l: 'Vigencia', g: 'Identificação' },
    { k: 'localAcesso', h: 'Local de acesso*', t: 'texto', r: true, g: 'Acesso e arquivo', ajuda: 'Site, acervo, instituição onde o documento foi obtido.' },
    { k: 'url', h: 'URL', t: 'url', g: 'Acesso e arquivo' },
    { k: 'dataAcesso', h: 'Data de acesso*', t: 'data', r: true, g: 'Acesso e arquivo' },
    { k: 'arquivo', h: 'Arquivo no repositório (link)', t: 'arquivo', g: 'Acesso e arquivo' },
    { k: 'abnt', h: 'Referência ABNT*', t: 'longo', r: true, g: 'Acesso e arquivo' },
    { k: 'abrangencia', h: 'Abrangência territorial*', t: 'lista', l: 'Abrangencia', r: true, g: 'Território' },
    { k: 'municipios', h: 'Município(s) (nome; código IBGE)', t: 'texto', g: 'Território', ajuda: 'Ex.: Recife; 2611606. Separe municípios com " | ".' },
    { k: 'eixo1', h: 'Eixo/objetivo* 1', t: 'lista', l: 'Eixo', r: true, g: 'Classificação' },
    { k: 'eixo2', h: 'Eixo 2', t: 'lista', l: 'Eixo', g: 'Classificação' },
    { k: 'eixo3', h: 'Eixo 3', t: 'lista', l: 'Eixo', g: 'Classificação' },
    { k: 'forma1', h: 'Forma de violência 1', t: 'lista', l: 'FormaViolencia', g: 'Classificação' },
    { k: 'forma2', h: 'Forma de violência 2', t: 'lista', l: 'FormaViolencia', g: 'Classificação' },
    { k: 'palavras', h: 'Palavras-chave* (até 5, separar por ;)', t: 'palavras', r: true, max: 5, g: 'Classificação' },
    { k: 'termoLivre', h: 'Termo livre', t: 'texto', g: 'Classificação', ajuda: 'Termo que não está nas listas. A coordenação decide se entra no vocabulário.' },
    { k: 'resumo', h: 'Resumo* (até 150 palavras)', t: 'longo', r: true, max: 150, g: 'Análise' },
    { k: 'quanti', h: 'Contém dados quantitativos?*', t: 'lista', l: 'SimNao', r: true, g: 'Análise', ajuda: 'Se sim, registre os números na seção Indicadores abaixo.' },
    { k: 'relevancia', h: 'Relevância*', t: 'lista', l: 'Relevancia', r: true, g: 'Análise' },
    { k: 'achados', h: 'Achados em relação aos objetivos*', t: 'longo', r: true, g: 'Análise' },
    { k: 'obs', h: 'Observações / dúvidas', t: 'longo', g: 'Análise' }
  ],

  Bibliografia: [
    { k: 'id', h: 'ID_fonte*', t: 'auto' },
    { k: 'coletor', h: 'Coletor*', t: 'lista', l: 'Coletor', r: true, g: 'Registro' },
    { k: 'dataRegistro', h: 'Data do registro*', t: 'auto' },
    { k: 'status', h: 'Status*', t: 'lista', l: 'Status', r: true, g: 'Registro', padrao: 'Concluído',
      ajuda: 'Use "Em preenchimento" se ainda faltar algo. "Revisado" e "Pendente de correção" são da revisão.' },
    { k: 'revisor', h: 'Revisor', t: 'auto' },
    { k: 'notaRevisao', h: 'Nota da revisão', t: 'auto' },
    { k: 'tipo', h: 'Tipo de referência*', t: 'lista', l: 'TipoRef', r: true, g: 'Identificação' },
    { k: 'autoria', h: 'Autoria* (SOBRENOME, Nome; ...)', t: 'texto', r: true, g: 'Identificação' },
    { k: 'titulo', h: 'Título*', t: 'texto', r: true, g: 'Identificação' },
    { k: 'ano', h: 'Ano*', t: 'ano', r: true, g: 'Identificação' },
    { k: 'veiculo', h: 'Veículo* (periódico, editora, programa)', t: 'texto', r: true, g: 'Identificação' },
    { k: 'doi', h: 'DOI / identificador', t: 'texto', g: 'Identificação' },
    { k: 'idioma', h: 'Idioma*', t: 'lista', l: 'Idioma', r: true, g: 'Identificação' },
    { k: 'area', h: 'Área do conhecimento', t: 'texto', g: 'Identificação' },
    { k: 'idBusca', h: 'ID_busca*', t: 'busca', r: true, g: 'Origem e acesso', ajuda: 'A busca precisa estar registrada antes (aba "Registrar busca").' },
    { k: 'base', h: 'Base de dados*', t: 'lista', l: 'Base', r: true, g: 'Origem e acesso' },
    { k: 'url', h: 'URL', t: 'url', g: 'Origem e acesso' },
    { k: 'dataAcesso', h: 'Data de acesso*', t: 'data', r: true, g: 'Origem e acesso' },
    { k: 'acesso', h: 'Acesso', t: 'lista', l: 'Acesso', g: 'Origem e acesso' },
    { k: 'arquivo', h: 'Arquivo / ID Zotero', t: 'arquivo', zotero: true, g: 'Origem e acesso' },
    { k: 'abnt', h: 'Referência ABNT*', t: 'longo', r: true, g: 'Origem e acesso' },
    { k: 'abrangencia', h: 'Abrangência do estudo*', t: 'lista', l: 'Abrangencia', r: true, g: 'Estudo' },
    { k: 'localEstudo', h: 'Local do estudo', t: 'texto', g: 'Estudo' },
    { k: 'tipoEstudo', h: 'Tipo de estudo*', t: 'lista', l: 'TipoEstudo', r: true, g: 'Estudo' },
    { k: 'populacao', h: 'População/sujeitos', t: 'texto', g: 'Estudo' },
    { k: 'amostra', h: 'Amostra (n)', t: 'numero', g: 'Estudo' },
    { k: 'periodo', h: 'Período dos dados (AAAA–AAAA)', t: 'periodo', g: 'Estudo' },
    { k: 'palavrasAutor', h: 'Palavras-chave do autor', t: 'texto', g: 'Estudo' },
    { k: 'eixo1', h: 'Eixo/objetivo* 1', t: 'lista', l: 'Eixo', r: true, g: 'Classificação' },
    { k: 'eixo2', h: 'Eixo 2', t: 'lista', l: 'Eixo', g: 'Classificação' },
    { k: 'eixo3', h: 'Eixo 3', t: 'lista', l: 'Eixo', g: 'Classificação' },
    { k: 'forma1', h: 'Forma de violência 1', t: 'lista', l: 'FormaViolencia', g: 'Classificação' },
    { k: 'forma2', h: 'Forma de violência 2', t: 'lista', l: 'FormaViolencia', g: 'Classificação' },
    { k: 'palavras', h: 'Palavras-chave* (até 5, separar por ;)', t: 'palavras', r: true, max: 5, g: 'Classificação' },
    { k: 'termoLivre', h: 'Termo livre', t: 'texto', g: 'Classificação' },
    { k: 'resumo', h: 'Resumo* (até 150 palavras)', t: 'longo', r: true, max: 150, g: 'Análise' },
    { k: 'quanti', h: 'Contém dados quantitativos?*', t: 'lista', l: 'SimNao', r: true, g: 'Análise', ajuda: 'Se sim, registre os números na seção Indicadores abaixo.' },
    { k: 'relevancia', h: 'Relevância*', t: 'lista', l: 'Relevancia', r: true, g: 'Análise' },
    { k: 'achados', h: 'Achados em relação aos objetivos*', t: 'longo', r: true, g: 'Análise' },
    { k: 'obs', h: 'Observações / dúvidas', t: 'longo', g: 'Análise' }
  ],

  Trechos: [
    { k: 'id', h: 'ID_trecho', t: 'auto' },
    { k: 'idFonte', h: 'ID_fonte*', t: 'auto' },
    { k: 'trecho', h: 'Trecho literal*', t: 'longo', r: true, ajuda: 'Copie exatamente como está na fonte. Sem nomes ou dados que identifiquem pessoas.' },
    { k: 'localizacao', h: 'Localização* (p. / art.)', t: 'texto', r: true },
    { k: 'citacao', h: 'Citação abreviada* (AUTOR, ano, p.)', t: 'texto', r: true },
    { k: 'eixo', h: 'Eixo/objetivo*', t: 'lista', l: 'Eixo', r: true },
    { k: 'categoria', h: 'Categoria analítica', t: 'texto' },
    { k: 'anonimizado', h: 'Trecho anonimizado?*', t: 'lista', l: 'SimNao', r: true },
    { k: 'tipoInfoAutoria', h: 'Tipo de informação sobre autoria (obj. c)', t: 'lista', l: 'TipoInfoAutoria' },
    { k: 'quemFormula', h: 'Quem formula a informação (obj. c)', t: 'lista', l: 'QuemFormula' },
    { k: 'comentario', h: 'Comentário do coletor', t: 'longo', ajuda: 'Sua interpretação fica aqui, separada do trecho.' },
    { k: 'coletor', h: 'Coletor*', t: 'auto' }
  ],

  Indicadores: [
    { k: 'id', h: 'ID_indicador', t: 'auto' },
    { k: 'idFonte', h: 'ID_fonte*', t: 'auto' },
    { k: 'indicador', h: 'Indicador*', t: 'texto', r: true, ajuda: 'Ex.: Notificações de violência sexual, 0 a 17 anos' },
    { k: 'valor', h: 'Valor*', t: 'numero', r: true },
    { k: 'unidade', h: 'Unidade*', t: 'lista', l: 'Unidade', r: true },
    { k: 'ano', h: 'Ano de referência*', t: 'ano', r: true },
    { k: 'territorio', h: 'Território* (PE ou município)', t: 'texto', r: true },
    { k: 'ibge', h: 'Código IBGE', t: 'texto' },
    { k: 'recorte', h: 'Recorte*', t: 'lista', l: 'Recorte', r: true },
    { k: 'catRecorte', h: 'Categoria do recorte (ex.: feminino, 10–14 anos)', t: 'texto' },
    { k: 'origem', h: 'Página/tabela de origem*', t: 'texto', r: true },
    { k: 'obs', h: 'Observação', t: 'texto' },
    { k: 'coletor', h: 'Coletor*', t: 'auto' }
  ],

  Buscas: [
    { k: 'id', h: 'ID_busca', t: 'auto' },
    { k: 'base', h: 'Base*', t: 'lista', l: 'Base', r: true },
    { k: 'dataBusca', h: 'Data da busca*', t: 'data', r: true },
    { k: 'coletor', h: 'Coletor*', t: 'lista', l: 'Coletor', r: true },
    { k: 'string', h: 'String exata*', t: 'longo', r: true, ajuda: 'Copie a expressão de busca exatamente como foi digitada na base.' },
    { k: 'filtros', h: 'Filtros aplicados', t: 'texto' },
    { k: 'nResultados', h: 'Nº resultados*', t: 'numero', r: true },
    { k: 'nTriagem', h: 'Nº após triagem título/resumo', t: 'numero' },
    { k: 'nIncluidos', h: 'Nº incluídos', t: 'numero' },
    { k: 'obs', h: 'Observações', t: 'longo' }
  ],

  // Trabalhos trazidos pelo coletor em Python. As colunas até "Data da carga" são escritas por ele;
  // as demais, pela tela de triagem. Se mudar um cabeçalho aqui, mude também em coletor.py.
  Registros: [
    { k: 'id', h: 'ID_registro', t: 'auto' },
    { k: 'titulo', h: 'Título', t: 'auto' },
    { k: 'autoria', h: 'Autoria', t: 'auto' },
    { k: 'ano', h: 'Ano', t: 'auto' },
    { k: 'tipo', h: 'Tipo de referência', t: 'auto' },
    { k: 'veiculo', h: 'Veículo', t: 'auto' },
    { k: 'idioma', h: 'Idioma', t: 'auto' },
    { k: 'doi', h: 'DOI', t: 'auto' },
    { k: 'url', h: 'URL', t: 'auto' },
    { k: 'resumo', h: 'Resumo da base', t: 'auto' },
    { k: 'palavras', h: 'Palavras-chave da base', t: 'auto' },
    { k: 'bases', h: 'Bases', t: 'auto' },
    { k: 'idBusca', h: 'ID_busca', t: 'auto' },
    { k: 'nivel', h: 'Nível', t: 'auto' },
    { k: 'citaPE', h: 'Cita Pernambuco', t: 'auto' },
    { k: 'grupo', h: 'Mesma pesquisa', t: 'auto' },
    { k: 'dataCarga', h: 'Data da carga', t: 'auto' },
    { k: 'treino', h: 'Treino', t: 'auto' },
    { k: 'situacao', h: 'Situação', t: 'auto' },
    { k: 'temaFinal', h: 'Tema validado', t: 'auto' },
    { k: 'decisaoFinal', h: 'Decisão da coordenação', t: 'auto' },
    { k: 'motivoFinal', h: 'Motivo da coordenação', t: 'auto' },
    { k: 'notaFinal', h: 'Nota da coordenação', t: 'auto' },
    { k: 'decididoPor', h: 'Decidido por', t: 'auto' },
    { k: 'dataDecisao', h: 'Data da decisão', t: 'auto' },
    { k: 'idFonte', h: 'Ficha (ID_fonte)', t: 'auto' },
    // Só nos arquivos enviados pela equipe (Envio.gs)
    { k: 'categoria', h: 'Categoria', t: 'auto' },
    { k: 'arquivo', h: 'Arquivo (link)', t: 'auto' },
    { k: 'enviadoPor', h: 'Enviado por', t: 'auto' },
    { k: 'municipios', h: 'Municípios informados', t: 'auto' },
    { k: 'hash', h: 'Marca do arquivo', t: 'auto' }
  ],

  // Uma linha por avaliação. A sugestão da ferramenta e a escolha humana ficam em colunas separadas.
  Pareceres: [
    { k: 'id', h: 'ID_parecer', t: 'auto' },
    { k: 'idRegistro', h: 'ID_registro', t: 'auto' },
    { k: 'etapa', h: 'Etapa', t: 'auto' },
    { k: 'avaliador', h: 'Avaliador', t: 'auto' },
    { k: 'decisao', h: 'Decisão', t: 'auto' },
    { k: 'motivo', h: 'Motivo da exclusão', t: 'auto' },
    { k: 'temaSugerido', h: 'Tema sugerido pela ferramenta', t: 'auto' },
    { k: 'tema', h: 'Tema escolhido', t: 'auto' },
    { k: 'nota', h: 'Nota', t: 'auto' },
    { k: 'data', h: 'Data', t: 'auto' }
  ],

  // Quem pode entrar (Acesso.gs). A chave não fica aqui, só a marca que serve para conferi-la.
  Equipe: [
    { k: 'codigo', h: 'Código', t: 'auto' },
    { k: 'nome', h: 'Nome', t: 'auto' },
    { k: 'papel', h: 'Papel', t: 'auto' },
    { k: 'ativo', h: 'Ativo', t: 'auto' },
    { k: 'criado', h: 'Criado em', t: 'auto' },
    { k: 'marca', h: 'Marca da chave', t: 'auto' }
  ]
};

// Usado só se a aba Listas não existir (planilha criada do zero).
var LISTAS_PADRAO = {
  Coletor: ['C01', 'C02', 'C03', 'C04', 'C05', 'C06'],
  Status: ['Em preenchimento', 'Concluído', 'Revisado', 'Pendente de correção'],
  TipoDoc: ['Legislação', 'Decreto', 'Portaria', 'Resolução', 'Plano/Política', 'Relatório técnico ou de gestão', 'Boletim epidemiológico', 'Nota técnica', 'Ata de reunião', 'Correspondência/ofício', 'Caderneta/diário', 'Registro de atendimento (anonimizado)', 'Material de campanha', 'Fotografia/imagem', 'Outro (especificar)'],
  TipoRef: ['Artigo', 'Tese', 'Dissertação', 'TCC/monografia', 'Livro', 'Capítulo de livro', 'Trabalho em anais', 'Relatório de pesquisa', 'Outro (especificar)'],
  Formato: ['Digital nativo', 'Digitalizado', 'Físico (acervo)', 'Imagem', 'Áudio/vídeo'],
  Esfera: ['Federal', 'Estadual (PE)', 'Municipal', 'Sistema de Justiça', 'Sociedade civil/ONG', 'Organismo internacional', 'Universidade/pesquisa'],
  Abrangencia: ['Internacional', 'Nacional', 'Regional (Nordeste)', 'Estadual (PE)', 'Região de Desenvolvimento de PE', 'Municipal'],
  Eixo: ['a) Expressões da violência', 'b) Perfil das vítimas', 'c) Motivações dos agressores', 'd) Enfrentamento e políticas'],
  FormaViolencia: ['Abuso sexual intrafamiliar', 'Abuso sexual extrafamiliar', 'Exploração sexual', 'Tráfico para fins sexuais', 'Violência sexual on-line', 'Assédio/importunação', 'Não especificada'],
  Vigencia: ['Vigente', 'Revogada', 'Alterada', 'Não se aplica'],
  Relevancia: ['Alta', 'Média', 'Baixa'],
  SimNao: ['Sim', 'Não'],
  Base: ['SciELO', 'BVS/LILACS', 'BDTD', 'Repositório UFPE', 'Portal CAPES', 'Scopus', 'Web of Science', 'Google Acadêmico', 'OpenAlex', 'PubMed', 'Outra'],
  Acesso: ['Aberto', 'Restrito (via CAPES)', 'Sem texto completo'],
  Idioma: ['Português', 'Espanhol', 'Inglês'],
  TipoEstudo: ['Empírico qualitativo', 'Empírico quantitativo', 'Misto', 'Revisão de literatura', 'Teórico/ensaio', 'Documental'],
  Unidade: ['Casos', '%', 'Taxa por 100 mil', 'Outra'],
  TipoInfoAutoria: ['Perfil sociodemográfico', 'Vínculo com a vítima', 'Contexto/circunstância', 'Fator associado ou de risco', 'Justificativa do autor (registrada na fonte)', 'Interpretação profissional/institucional', 'Modelo teórico explicativo'],
  QuemFormula: ['Próprio autor', 'Vítima ou família', 'Profissional da rede', 'Sistema de Justiça', 'Pesquisador', 'Documento normativo'],
  Recorte: ['Total', 'Perfil do autor', 'Sexo', 'Faixa etária', 'Raça/cor', 'Vínculo com agressor', 'Local de ocorrência', 'Forma de violência', 'Município'],
  MotivoExclusao: ['Não trata de violência sexual', 'Não trata de crianças ou adolescentes', 'Só menciona o tema, sem estudá-lo', 'Fora do território definido', 'Fora do período definido', 'Não é trabalho acadêmico', 'Repetido', 'Outro (explicar na nota)']
};

// Grandes temas sugeridos na triagem. Usado para criar a aba Temas, que a equipe edita.
// Termos separados por ";". O asterisco vale por qualquer final: escol* encontra escola e escolar.
var TEMAS_PADRAO = [
  ['Abuso sexual intrafamiliar', 'a', 'intrafamiliar*; incest*; padrasto*; violência doméstica; familiar*; mãe*; paternidade; segredo'],
  ['Exploração sexual e tráfico', 'a', 'exploração sexual; tráfico; prostituição; turismo sexual; rodovia*; comercial'],
  ['Violência sexual on-line', 'a', 'internet; on-line; online; virtua*; cibernétic*; pornografia; redes sociais; sexting; aliciamento'],
  ['Perfil das vítimas e epidemiologia', 'b', 'epidemiol*; prevalência; incidência; notificaç*; SINAN; perfil; fatores associados; estudo transversal; distribuição espacial'],
  ['Autoria da violência', 'c', 'agressor*; autor da violência; autores de violência; abusador*; pedofil*; pedófilo*; ofensor*; homens autores'],
  ['Rede de proteção e políticas públicas', 'd', 'rede de proteção; conselho tutelar; conselheiros tutelares; CREAS; política* pública*; assistência social; serviço social; programa sentinela; garantia de direitos; enfrentamento'],
  ['Justiça, escuta e responsabilização', 'd', 'judici*; juríd*; escuta especial*; escuta protegida; depoimento*; perícia*; forense; processo penal; delegacia*; estupro de vulnerável; ministério público'],
  ['Saúde e cuidado às vítimas', 'd', 'saúde; atendimento; psicológic*; psicoterap*; enfermagem; hospital*; trauma*; atenção primária; aborto'],
  ['Escola e prevenção', 'd', 'escola*; professor*; educação sexual; prevenção; educador*; ensino; educação infantil']
];

// Parâmetros da busca. Usado para criar a aba Protocolo, lida pelo coletor em Python.
var PROTOCOLO_PADRAO = [
  ['Situação do protocolo', 'Piloto', 'Escreva Aprovado só quando a coordenação fechar os termos, o período e os critérios. O coletor registra isso em cada busca.'],
  ['Termos do tema', 'violência sexual; abuso sexual; exploração sexual; estupro de vulnerável', 'Separe por ponto e vírgula. O trabalho precisa ter ao menos um.'],
  ['Termos do público', 'criança; crianças; adolescente; adolescentes; infantil; infantojuvenil', 'Separe por ponto e vírgula. O trabalho precisa ter ao menos um.'],
  ['Termos do território', 'Pernambuco; Recife; pernambucano', 'Usados só no nível Pernambuco.'],
  ['Ano inicial', '', 'Quatro dígitos. Em branco: sem limite.'],
  ['Ano final', '', 'Quatro dígitos. Em branco: sem limite.'],
  ['Termos do PubMed', '("child abuse, sexual"[mh] OR ((child*[tiab] OR adolescen*[tiab]) AND ("sexual abuse"[tiab] OR "sexual violence"[tiab] OR "sexual exploitation"[tiab])))', 'Em inglês, na sintaxe do PubMed.'],
  ['Amostra nacional', '100', 'Quantos trabalhos do nível Brasil vão para a conferência humana.'],
  ['Código de quem faz a busca', 'C01', 'Precisa existir na coluna Coletor da aba Listas.']
];

/**
 * REPOSITÓRIO DA PESQUISA: formulário de coleta + painel
 * Departamento de Serviço Social / UFPE
 *
 * Funções que você roda à mão (menu "Repositório" na planilha ou no editor):
 *   configurar()         prepara a planilha, cria a pasta do Drive e a chave de acesso
 *   mostrarLinks()       mostra os links do formulário, do painel e a chave
 *   gerarNovaChave()     troca a chave dos bolsistas (use se ela vazar)
 *   gerarNovaChaveCoordenacao()  troca a chave da coordenação
 *
 * Duas chaves:
 *   chave dos bolsistas     envia, avalia e preenche fichas
 *   chave da coordenação    faz tudo isso, decide, revisa, vê as análises e cria acessos
 * Além delas, cada pessoa pode ter a própria chave (Acesso.gs).
 *
 * Funções chamadas pelas páginas (google.script.run):
 *   getDadosFormulario, salvarFonte, salvarComplementos, salvarBusca, buscarDoi,
 *   getFicha, atualizarFonte, getDadosPainel, revisarFonte
 *   (as da entrada ficam em Acesso.gs; envio, em Envio.gs; triagem, em Triagem.gs; análises, em AnaliseDados.gs)
 */

var FUSO = 'America/Recife';
var LIMITE_ARQUIVO_MB = 20;

// ---------------------------------------------------------------- menu

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Repositório')
    .addItem('Configurar (primeira vez ou após mudar abas)', 'configurar')
    .addItem('Mostrar links e chave de acesso', 'mostrarLinks')
    .addSeparator()
    .addItem('Gerar nova chave dos bolsistas', 'gerarNovaChave')
    .addItem('Gerar nova chave da coordenação', 'gerarNovaChaveCoordenacao')
    .addToUi();
}

function avisar_(titulo, msg) {
  Logger.log(titulo + '\n' + msg);
  try {
    var ui = SpreadsheetApp.getUi();
    ui.alert(titulo, msg, ui.ButtonSet.OK);
  } catch (e) {
    // Rodando pelo editor: a mensagem fica no registro de execução.
  }
}

function props_() {
  return PropertiesService.getScriptProperties();
}

// ---------------------------------------------------------------- configuração

function configurar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Abra o editor a partir da planilha (Extensões > Apps Script).');
  var p = props_();
  p.setProperty('PLANILHA_ID', ss.getId());

  var relatorio = [];

  // 1. Aba Listas
  var lis = ss.getSheetByName(ABAS.LIS);
  if (!lis) {
    lis = ss.insertSheet(ABAS.LIS);
    var nomes = Object.keys(LISTAS_PADRAO);
    var maxLin = 0;
    nomes.forEach(function (n) { maxLin = Math.max(maxLin, LISTAS_PADRAO[n].length); });
    var grade = [nomes];
    for (var i = 0; i < maxLin; i++) {
      grade.push(nomes.map(function (n) { return LISTAS_PADRAO[n][i] || ''; }));
    }
    garantirTamanho_(lis, grade.length, nomes.length);
    lis.getRange(1, 1, grade.length, nomes.length).setValues(grade);
    lis.setFrozenRows(1);
    relatorio.push('Aba Listas criada com o vocabulário padrão.');
  }
  var colunasListas = lis.getRange(1, 1, 1, lis.getLastColumn()).getValues()[0]
    .map(function (v) { return String(v).trim(); });

  // 2. Abas de dados: cria se faltar, acrescenta cabeçalhos que faltarem
  Object.keys(ESQUEMA).forEach(function (nomeAba) {
    var sh = ss.getSheetByName(nomeAba);
    var cabecalhos = ESQUEMA[nomeAba].map(function (c) { return c.h; });
    if (!sh) {
      sh = ss.insertSheet(nomeAba);
      garantirTamanho_(sh, 1, cabecalhos.length);
      sh.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos]).setFontWeight('bold');
      sh.setFrozenRows(1);
      relatorio.push('Aba ' + nomeAba + ' criada.');
    } else {
      var existentes = lerCabecalho_(sh);
      var faltando = cabecalhos.filter(function (h) { return existentes.indexOf(h) === -1; });
      if (faltando.length) {
        garantirTamanho_(sh, 1, existentes.length + faltando.length);
        sh.getRange(1, existentes.length + 1, 1, faltando.length).setValues([faltando]).setFontWeight('bold');
        relatorio.push('Aba ' + nomeAba + ': colunas acrescentadas no fim: ' + faltando.join(', '));
      }
    }
    var mapa = mapaColunas_(sh);

    // Listas suspensas (pegam a coluna inteira da aba Listas, então termos novos entram sozinhos)
    ESQUEMA[nomeAba].forEach(function (c) {
      var col = mapa[c.h];
      var maxLinhas = Math.max(sh.getMaxRows() - 1, 1);
      var alvo = sh.getRange(2, col, maxLinhas, 1);
      if (c.t === 'lista') {
        var idx = colunasListas.indexOf(c.l);
        if (idx === -1) {
          relatorio.push('ATENÇÃO: lista "' + c.l + '" não existe na aba Listas (campo ' + c.h + ').');
          return;
        }
        var letra = colunaParaLetra_(idx + 1);
        var regra = SpreadsheetApp.newDataValidation()
          .requireValueInRange(lis.getRange(letra + '2:' + letra), true)
          .setAllowInvalid(false).build();
        alvo.setDataValidation(regra);
      }
      // Campos de data/ano como texto puro, para o Sheets não converter "2020" ou "2020-05-01"
      if (['data', 'dataouano', 'ano', 'periodo', 'auto'].indexOf(c.t) !== -1) {
        alvo.setNumberFormat('@');
      }
    });
  });

  prepararTriagem_(ss, relatorio);

  // 3. Pasta do Drive
  var pastaId = p.getProperty('PASTA_ID');
  var pasta = null;
  if (pastaId) {
    try { pasta = DriveApp.getFolderById(pastaId); } catch (e) { pasta = null; }
  }
  if (!pasta) {
    var arquivoPlanilha = DriveApp.getFileById(ss.getId());
    var pais = arquivoPlanilha.getParents();
    var pai = pais.hasNext() ? pais.next() : DriveApp.getRootFolder();
    pasta = pai.createFolder('Repositório - arquivos das fontes');
    pasta.createFolder(ABAS.DOC);
    pasta.createFolder(ABAS.BIB);
    p.setProperty('PASTA_ID', pasta.getId());
    relatorio.push('Pasta criada no Drive: ' + pasta.getUrl());
  }

  // 4. Chave de acesso
  if (!p.getProperty('CHAVE_ACESSO')) {
    p.setProperty('CHAVE_ACESSO', novaChave_());
    relatorio.push('Chave dos bolsistas criada.');
  }
  if (!p.getProperty('CHAVE_COORD')) {
    p.setProperty('CHAVE_COORD', novaChave_());
    relatorio.push('Chave da coordenação criada.');
  }

  relatorio.push('', 'Configuração concluída.', 'Próximo passo: Implantar > Nova implantação > App da Web (veja o guia).');
  avisar_('Repositório configurado', relatorio.join('\n'));
}

function mostrarLinks() {
  var p = props_();
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
  var pasta = p.getProperty('PASTA_ID');
  var msg = [];
  if (url) {
    msg.push('Página inicial: ' + url);
    msg.push('Cada pessoa entra com a própria chave. Para criar uma, entre como coordenação e abra "Pessoas e acessos".');
  } else {
    msg.push('O app ainda não foi implantado (Implantar > Nova implantação).');
  }
  msg.push('Chave geral dos bolsistas: ' + (p.getProperty('CHAVE_ACESSO') || '(rode Configurar)'));
  msg.push('Chave geral da coordenação (não repasse aos bolsistas): ' + (p.getProperty('CHAVE_COORD') || '(rode Configurar)'));
  if (pasta) msg.push('Pasta dos arquivos: https://drive.google.com/drive/folders/' + pasta);
  avisar_('Links do repositório', msg.join('\n'));
}

function gerarNovaChave() {
  props_().setProperty('CHAVE_ACESSO', novaChave_());
  mostrarLinks();
}

function gerarNovaChaveCoordenacao() {
  props_().setProperty('CHAVE_COORD', novaChave_());
  mostrarLinks();
}

function novaChave_() {
  // 3 blocos de 4 caracteres sem letras ambíguas, ex.: K7QF-3MZP-R9TA
  var alfabeto = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
  var s = '';
  for (var i = 0; i < 12; i++) {
    s += alfabeto.charAt((bytes[i] + 256) % alfabeto.length);
    if (i === 3 || i === 7) s += '-';
  }
  return s;
}

// ---------------------------------------------------------------- web app

function doGet(e) {
  var p = (e && e.parameter && e.parameter.p) || '';
  if (!p && e && e.parameter && e.parameter.reg) p = 'fichas';
  var paginas = { painel: 'Painel', triagem: 'Triagem', analises: 'Analises', fichas: 'Formulario', enviar: 'Enviar', buscar: 'Buscar' };
  var pagina = paginas[p] || 'Inicio';
  var titulos = { Inicio: 'Repositório da pesquisa', Painel: 'Quadro geral do repositório', Triagem: 'Triagem dos trabalhos', Analises: 'Análises da bibliografia', Formulario: 'Fichas do repositório', Enviar: 'Enviar documentos', Buscar: 'Buscar nas bases' };
  var t = HtmlService.createTemplateFromFile(pagina);
  return t.evaluate()
    .setTitle(titulos[pagina])
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(nome) {
  return HtmlService.createHtmlOutputFromFile(nome).getContent();
}

/** Confere a chave e devolve o papel: 'coordenacao' ou 'bolsista'. A conferência está em Acesso.gs. */
function verificarChave_(chave) {
  return quem_(chave).papel;
}

function exigirCoordenacao_(chave) {
  if (verificarChave_(chave) !== 'coordenacao') throw new Error('Isto é só para a coordenação.');
}

var STATUS_EDITAVEIS = ['Em preenchimento', 'Pendente de correção'];

function planilha_() {
  var id = props_().getProperty('PLANILHA_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

// ---------------------------------------------------------------- leitura

/** Aumenta a aba se faltarem linhas ou colunas (o Sheets recusa gravar fora da grade). */
function garantirTamanho_(sh, linhas, colunas) {
  if (linhas > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), linhas - sh.getMaxRows());
  if (colunas > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), colunas - sh.getMaxColumns());
}

function lerCabecalho_(sh) {
  var n = sh.getLastColumn();
  if (n === 0) return [];
  return sh.getRange(1, 1, 1, n).getValues()[0].map(function (v) { return String(v).trim(); });
}

function mapaColunas_(sh) {
  var mapa = {};
  lerCabecalho_(sh).forEach(function (h, i) { if (h) mapa[h] = i + 1; });
  return mapa;
}

function lerListas_(ss) {
  var sh = ss.getSheetByName(ABAS.LIS);
  if (!sh) return LISTAS_PADRAO;
  var dados = sh.getDataRange().getValues();
  var listas = {};
  var cab = dados[0];
  for (var c = 0; c < cab.length; c++) {
    var nome = String(cab[c]).trim();
    if (!nome) continue;
    listas[nome] = [];
    for (var r = 1; r < dados.length; r++) {
      var v = String(dados[r][c]).trim();
      if (v) listas[nome].push(v);
    }
  }
  return listas;
}

function celulaParaTexto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, FUSO, 'yyyy-MM-dd');
  if (v === null || v === undefined) return '';
  return v;
}

/** Lê uma aba e devolve objetos com as chaves (k) do ESQUEMA. */
function lerRegistros_(ss, nomeAba) {
  var sh = ss.getSheetByName(nomeAba);
  if (!sh || sh.getLastRow() < 2) return [];
  var dados = sh.getDataRange().getValues();
  var cab = dados[0].map(function (v) { return String(v).trim(); });
  var chavePorColuna = cab.map(function (h) {
    var campo = ESQUEMA[nomeAba].filter(function (c) { return c.h === h; })[0];
    return campo ? campo.k : null;
  });
  var saida = [];
  for (var r = 1; r < dados.length; r++) {
    var linha = dados[r];
    var obj = {};
    var vazio = true;
    for (var c = 0; c < linha.length; c++) {
      if (!chavePorColuna[c]) continue;
      var v = celulaParaTexto_(linha[c]);
      if (v !== '') vazio = false;
      obj[chavePorColuna[c]] = v;
    }
    if (!vazio) saida.push(obj);
  }
  return saida;
}

function campoPublico_(c) {
  // O que o navegador precisa saber de cada campo
  return { k: c.k, h: c.h, rotulo: rotulo_(c.h), t: c.t, l: c.l || null, r: !!c.r, max: c.max || null,
    g: c.g || null, ajuda: c.ajuda || null, se: c.se || null, padrao: c.padrao || null, zotero: !!c.zotero };
}

function rotulo_(h) {
  return String(h).replace(/\*/g, '').replace(/\s+/g, ' ').trim();
}

function getDadosFormulario(chave) {
  var eu = quem_(chave), papel = eu.papel;
  var ss = planilha_();
  var esquema = {};
  Object.keys(ESQUEMA).forEach(function (aba) {
    esquema[aba] = ESQUEMA[aba].filter(function (c) { return c.t !== 'auto'; }).map(campoPublico_);
  });
  var buscas = lerRegistros_(ss, ABAS.BUS).map(function (b) {
    return { id: b.id, base: b.base, data: b.dataBusca, coletor: b.coletor, string: String(b.string),
      rotulo: b.id + ' · ' + b.base + ' · ' + b.dataBusca + ' · ' + String(b.string).slice(0, 60) };
  });
  // Usado para escolher a fonte, montar a citação e avisar sobre fonte já registrada
  var docs = lerRegistros_(ss, ABAS.DOC), bibs = lerRegistros_(ss, ABAS.BIB);
  var fontes = docs.map(function (f) {
    return { id: f.id, origem: 'Documento', titulo: String(f.titulo), autoria: String(f.autoria), ano: String(f.dataDoc).slice(0, 4), doi: '', coletor: f.coletor,
      status: f.status, notaRevisao: String(f.notaRevisao || '') };
  }).concat(bibs.map(function (f) {
    return { id: f.id, origem: 'Bibliografia', titulo: String(f.titulo), autoria: String(f.autoria), ano: String(f.ano), doi: String(f.doi || ''), coletor: f.coletor,
      status: f.status, notaRevisao: String(f.notaRevisao || '') };
  }));
  fontes.forEach(function (f) { f.rotulo = f.id + ' · ' + f.titulo.slice(0, 90); });
  var urlApp = '';
  try { urlApp = ScriptApp.getService().getUrl() || ''; } catch (e) { urlApp = ''; }
  var shReg = ss.getSheetByName(ABAS.REG);
  return { urlApp: urlApp, nRegistros: shReg ? Math.max(shReg.getLastRow() - 1, 0) : 0, esquema: esquema, listas: lerListas_(ss), buscas: buscas, fontes: fontes, limiteMB: LIMITE_ARQUIVO_MB,
    palavrasFrequentes: palavrasFrequentes_(docs.concat(bibs), 30), papel: papel, eu: eu, statusEditaveis: STATUS_EDITAVEIS };
}

/** As palavras-chave mais usadas no repositório, para sugerir no formulário (mantém o vocabulário coerente). */
function palavrasFrequentes_(fontes, limite) {
  var cont = {}, grafia = {};
  fontes.forEach(function (f) {
    String(f.palavras || '').split(';').forEach(function (p) {
      p = p.trim(); if (!p) return;
      var k = p.toLowerCase();
      cont[k] = (cont[k] || 0) + 1;
      if (!grafia[k]) grafia[k] = p;
    });
  });
  return Object.keys(cont).sort(function (a, b) { return cont[b] - cont[a] || (a < b ? -1 : 1); })
    .slice(0, limite).map(function (k) { return { p: grafia[k], n: cont[k] }; });
}

/** Devolve uma ficha em andamento ou devolvida para correção, para o bolsista terminar ou corrigir. */
function getFicha(chave, id) {
  verificarChave_(chave);
  var ss = planilha_();
  id = String(id || '').trim();
  var aba = id.indexOf('DOC-') === 0 ? ABAS.DOC : id.indexOf('BIB-') === 0 ? ABAS.BIB : null;
  if (!aba) throw new Error('Código de ficha inválido: ' + id);
  var reg = lerRegistros_(ss, aba).filter(function (r) { return String(r.id) === id; })[0];
  if (!reg) throw new Error('Ficha ' + id + ' não encontrada.');
  if (STATUS_EDITAVEIS.indexOf(String(reg.status)) === -1) throw new Error('A ficha ' + id + ' está como "' + reg.status + '" e não pode mais ser alterada pelo formulário. Fale com a coordenação.');
  var nT = lerRegistros_(ss, ABAS.TRE).filter(function (t) { return String(t.idFonte) === id; }).length;
  var nI = lerRegistros_(ss, ABAS.IND).filter(function (t) { return String(t.idFonte) === id; }).length;
  return { aba: aba, campos: reg, nTrechos: nT, nIndicadores: nI };
}

// ---------------------------------------------------------------- validação

function contarPalavras_(s) {
  var t = String(s || '').trim();
  return t ? t.split(/\s+/).length : 0;
}

function dataValida_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (!m) return false;
  var d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  return d.getUTCFullYear() === +m[1] && d.getUTCMonth() === +m[2] - 1 && d.getUTCDate() === +m[3];
}

/**
 * Confere e normaliza os valores de um registro.
 * Devolve {valores: {k: valor normalizado}, erros: [texto]}.
 */
function validarRegistro_(nomeAba, entrada, listas, extras, prefixoErro) {
  var erros = [];
  var valores = {};
  var pre = prefixoErro ? prefixoErro + ': ' : '';
  entrada = entrada || {};
  ESQUEMA[nomeAba].forEach(function (c) {
    if (c.t === 'auto' || c.t === 'arquivo') return;
    var bruto = entrada[c.k];
    var v = (bruto === null || bruto === undefined) ? '' : String(bruto).trim();
    var nome = rotulo_(c.h);
    var ativo = !c.se || String(entrada[c.se.campo] || '') === c.se.valor;
    if (!ativo) { valores[c.k] = ''; return; }
    var obrigatorio = c.r || !!c.se;
    if (!v) {
      if (obrigatorio) erros.push(pre + '"' + nome + '" é obrigatório.');
      valores[c.k] = '';
      return;
    }
    switch (c.t) {
      case 'lista':
        if ((listas[c.l] || []).indexOf(v) === -1) erros.push(pre + '"' + nome + '": valor fora da lista ("' + v + '").');
        break;
      case 'busca':
        if ((extras.idsBusca || []).indexOf(v) === -1) erros.push(pre + '"' + nome + '": busca ' + v + ' não encontrada na aba Buscas.');
        break;
      case 'data':
        if (!dataValida_(v)) erros.push(pre + '"' + nome + '": use AAAA-MM-DD.');
        else if (v > amanha_()) erros.push(pre + '"' + nome + '": a data está no futuro.');
        break;
      case 'dataouano':
        if (!/^\d{4}$/.test(v) && !dataValida_(v)) erros.push(pre + '"' + nome + '": use AAAA ou AAAA-MM-DD.');
        else if (!anoPlausivel_(v.slice(0, 4))) erros.push(pre + '"' + nome + '": ano ' + v.slice(0, 4) + ' fora do esperado.');
        break;
      case 'ano':
        if (!/^\d{4}$/.test(v)) erros.push(pre + '"' + nome + '": use 4 dígitos (AAAA).');
        else if (!anoPlausivel_(v)) erros.push(pre + '"' + nome + '": ano ' + v + ' fora do esperado.');
        break;
      case 'periodo':
        var m = /^(\d{4})\s*[-–—]\s*(\d{4})$/.exec(v);
        if (!m) erros.push(pre + '"' + nome + '": use AAAA–AAAA.');
        else if (+m[1] > +m[2]) erros.push(pre + '"' + nome + '": o ano inicial é maior que o final.');
        else v = m[1] + '–' + m[2];
        break;
      case 'numero':
        var limpo = v.replace(/\s/g, '');
        // Formato brasileiro: ponto separa milhar, vírgula separa decimal (1.234,5).
        // Sem vírgula, "1.234" e "12.500" são milhares; "12.5" (1 ou 2 casas) é decimal.
        if (limpo.indexOf(',') !== -1) limpo = limpo.replace(/\./g, '').replace(',', '.');
        else if (/^-?[1-9]\d{0,2}(\.\d{3})+$/.test(limpo)) limpo = limpo.replace(/\./g, '');
        var num = Number(limpo);
        if (!isFinite(num)) erros.push(pre + '"' + nome + '": precisa ser um número.');
        else v = num;
        break;
      case 'url':
        if (!/^https?:\/\/\S+$/i.test(v)) erros.push(pre + '"' + nome + '": o endereço deve começar com http:// ou https://');
        break;
      case 'palavras':
        var itens = v.split(';').map(function (x) { return x.trim(); }).filter(String);
        if (c.max && itens.length > c.max) erros.push(pre + '"' + nome + '": no máximo ' + c.max + ' (há ' + itens.length + ').');
        v = itens.join('; ');
        break;
      case 'longo':
        if (c.max && contarPalavras_(v) > c.max) erros.push(pre + '"' + nome + '": no máximo ' + c.max + ' palavras (há ' + contarPalavras_(v) + ').');
        break;
    }
    valores[c.k] = v;
  });
  return { valores: valores, erros: erros };
}

function anoPlausivel_(a) {
  var atual = Number(Utilities.formatDate(new Date(), FUSO, 'yyyy'));
  return Number(a) >= 1800 && Number(a) <= atual + 1;
}

function amanha_() {
  return Utilities.formatDate(new Date(Date.now() + 86400000), FUSO, 'yyyy-MM-dd');
}

function registroVazio_(obj) {
  return !Object.keys(obj || {}).some(function (k) { return String(obj[k] || '').trim() !== ''; });
}

// ---------------------------------------------------------------- gravação

function proximoId_(sh, nomeAba, jaUsados) {
  var cfg = PREFIXOS[nomeAba];
  var colId = mapaColunas_(sh)[ESQUEMA[nomeAba][0].h];
  var maior = 0;
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, colId, sh.getLastRow() - 1, 1).getValues().forEach(function (l) {
      var s = String(l[0]);
      if (s.indexOf(cfg.prefixo) === 0) {
        var n = parseInt(s.slice(cfg.prefixo.length), 10);
        if (n > maior) maior = n;
      }
    });
  }
  // Também respeita o maior ID já emitido, para nunca reutilizar um ID de linha apagada
  maior = Math.max(maior, jaUsados || 0, Number(props_().getProperty('ULTIMO_' + nomeAba) || 0));
  var prox = maior + 1;
  var num = String(prox);
  while (num.length < cfg.digitos) num = '0' + num;
  return { id: cfg.prefixo + num, n: prox };
}

/** Guarda o maior número de ID emitido em cada aba (chamado depois que tudo deu certo). */
function marcarUsados_(nomeAba, ids) {
  var cfg = PREFIXOS[nomeAba];
  var maior = Number(props_().getProperty('ULTIMO_' + nomeAba) || 0);
  (ids || []).forEach(function (id) {
    var n = parseInt(String(id).slice(cfg.prefixo.length), 10);
    if (n > maior) maior = n;
  });
  props_().setProperty('ULTIMO_' + nomeAba, String(maior));
}

/** Grava várias linhas de uma vez no fim da aba, na posição de cada cabeçalho. */
function gravarLinhas_(sh, nomeAba, registros, desfazer) {
  if (!registros.length) return null;
  var mapa = mapaColunas_(sh);
  var ncol = sh.getLastColumn();
  var linhas = registros.map(function (reg) {
    var linha = [];
    for (var i = 0; i < ncol; i++) linha.push('');
    ESQUEMA[nomeAba].forEach(function (c) {
      var col = mapa[c.h];
      if (!col) throw new Error('A aba ' + nomeAba + ' não tem a coluna "' + c.h + '". Rode Repositório > Configurar.');
      var v = reg[c.k];
      linha[col - 1] = (v === undefined || v === null) ? '' : v;
    });
    return linha;
  });
  var inicio = sh.getLastRow() + 1;
  garantirTamanho_(sh, inicio + linhas.length - 1, ncol);
  var faixa = sh.getRange(inicio, 1, linhas.length, ncol);
  // Texto puro em tudo que não é número, para o Sheets não converter datas e anos
  var formatos = linhas.map(function (l) { return l.map(function (v) { return typeof v === 'number' ? (v % 1 === 0 ? '0' : '0.0#####') : '@'; }); });
  faixa.setNumberFormats(formatos);
  var gravado = { sh: sh, inicio: inicio, n: linhas.length };
  if (desfazer) desfazer.push(gravado);
  faixa.setValues(linhas);
  return gravado;
}

/** Apaga as linhas gravadas numa operação que falhou no meio (da última para a primeira). */
function desfazerGravacoes_(desfazer) {
  for (var i = desfazer.length - 1; i >= 0; i--) {
    try {
      if (desfazer[i].regravar) desfazer[i].faixa.setValues([desfazer[i].antigos]);
      else desfazer[i].sh.deleteRows(desfazer[i].inicio, desfazer[i].n);
    } catch (e) { Logger.log('Não consegui desfazer: ' + e); }
  }
}

function hoje_() {
  return Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd');
}

function nomeArquivoSeguro_(s) {
  return String(s).replace(/[\\\/:*?"<>|\n\r\t]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 90);
}

function salvarArquivo_(nomeAba, id, titulo, arquivo) {
  var pastaId = props_().getProperty('PASTA_ID');
  if (!pastaId) throw new Error('Pasta do Drive não configurada. Rode Repositório > Configurar.');
  var raiz = DriveApp.getFolderById(pastaId);
  var subs = raiz.getFoldersByName(nomeAba);
  var pasta = subs.hasNext() ? subs.next() : raiz.createFolder(nomeAba);
  var ext = '';
  var m = /(\.[A-Za-z0-9]{1,5})$/.exec(arquivo.nome || '');
  if (m) ext = m[1].toLowerCase();
  var blob = Utilities.newBlob(Utilities.base64Decode(arquivo.base64), arquivo.tipo || 'application/octet-stream',
    id + ' - ' + nomeArquivoSeguro_(titulo) + ext);
  return pasta.createFile(blob);
}

function validarComplementos_(ss, listas, trechos, indicadores) {
  var erros = [];
  var tre = [], ind = [];
  (trechos || []).forEach(function (t, i) {
    if (registroVazio_(t)) return;
    var r = validarRegistro_(ABAS.TRE, t, listas, {}, 'Trecho ' + (i + 1));
    erros = erros.concat(r.erros);
    tre.push(r.valores);
  });
  (indicadores || []).forEach(function (t, i) {
    if (registroVazio_(t)) return;
    var r = validarRegistro_(ABAS.IND, t, listas, {}, 'Indicador ' + (i + 1));
    erros = erros.concat(r.erros);
    ind.push(r.valores);
  });
  return { trechos: tre, indicadores: ind, erros: erros };
}

function gravarComplementos_(ss, idFonte, coletor, trechos, indicadores, desfazer) {
  var idsT = [], idsI = [];
  if (trechos.length) {
    var shT = ss.getSheetByName(ABAS.TRE);
    var ult = 0;
    trechos.forEach(function (t) {
      var prox = proximoId_(shT, ABAS.TRE, ult);
      ult = prox.n;
      t.id = prox.id; t.idFonte = idFonte; t.coletor = coletor;
      idsT.push(prox.id);
    });
    gravarLinhas_(shT, ABAS.TRE, trechos, desfazer);
  }
  if (indicadores.length) {
    var shI = ss.getSheetByName(ABAS.IND);
    var ultI = 0;
    indicadores.forEach(function (t) {
      var prox = proximoId_(shI, ABAS.IND, ultI);
      ultI = prox.n;
      t.id = prox.id; t.idFonte = idFonte; t.coletor = coletor;
      idsI.push(prox.id);
    });
    gravarLinhas_(shI, ABAS.IND, indicadores, desfazer);
  }
  return { trechos: idsT, indicadores: idsI };
}

function exigirSigilo_(payload) {
  if (!payload || payload.confirmaSigilo !== true) {
    throw new Error('Confirme que nenhum campo identifica vítima, familiar ou suposto agressor.');
  }
}

function erroValidacao_(erros) {
  return new Error('Corrija antes de enviar:\n• ' + erros.join('\n• '));
}

/** Confere tudo o que chega numa ficha (nova ou corrigida). Lança erro com a lista do que falta. */
function prepararFonte_(ss, payload) {
  var aba = payload.aba;
  if (aba !== ABAS.DOC && aba !== ABAS.BIB) throw new Error('Tipo de fonte inválido.');
  var listas = lerListas_(ss);
  var idsBusca = lerRegistros_(ss, ABAS.BUS).map(function (b) { return String(b.id); });
  var principal = validarRegistro_(aba, payload.campos, listas, { idsBusca: idsBusca });
  var comp = validarComplementos_(ss, listas, payload.trechos, payload.indicadores);
  var erros = principal.erros.concat(comp.erros);
  var arquivo = payload.arquivo;
  var linkManual = String(payload.linkArquivo || '').trim();
  if (arquivo && arquivo.base64) {
    var mb = arquivo.base64.length * 0.75 / 1048576;
    if (mb > LIMITE_ARQUIVO_MB) erros.push('Arquivo maior que ' + LIMITE_ARQUIVO_MB + ' MB. Suba na pasta do Drive à mão e cole o link.');
  }
  if (linkManual && !/^https?:\/\/\S+$/i.test(linkManual)) erros.push('O link do arquivo deve começar com https://');
  if (erros.length) throw erroValidacao_(erros);
  return { aba: aba, reg: principal.valores, comp: comp, arquivo: arquivo, linkManual: linkManual };
}

/** Salva o arquivo enviado (se houver) e monta a célula de arquivo. Devolve {link, criado}. */
function celulaArquivo_(prep, payload) {
  var link = prep.linkManual, criado = null;
  if (prep.arquivo && prep.arquivo.base64) {
    criado = salvarArquivo_(prep.aba, prep.reg.id, prep.reg.titulo, prep.arquivo);
    link = criado.getUrl();
  }
  var zotero = String(payload.zotero || '').trim();
  prep.reg.arquivo = (prep.aba === ABAS.BIB && zotero) ? (link ? link + ' ; Zotero: ' + zotero : 'Zotero: ' + zotero) : link;
  return { link: link, criado: criado };
}

/**
 * Grava uma fonte nova (Documentos ou Bibliografia), o arquivo no Drive,
 * e os trechos e indicadores ligados a ela.
 */
function salvarFonte(chave, payload) {
  var eu = quem_(chave);
  exigirSigilo_(payload);
  var ss = planilha_();
  if (eu.codigo && payload.campos) payload.campos.coletor = eu.codigo;
  var prep = prepararFonte_(ss, payload);
  var aba = prep.aba, reg = prep.reg;

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var arq = { criado: null };
  var desfazer = [];
  try {
    var sh = ss.getSheetByName(aba);
    reg.id = proximoId_(sh, aba).id;
    reg.dataRegistro = hoje_();
    reg.revisor = '';
    reg.notaRevisao = '';
    arq = celulaArquivo_(prep, payload);
    gravarLinhas_(sh, aba, [reg], desfazer);
    var ids = gravarComplementos_(ss, reg.id, reg.coletor, prep.comp.trechos, prep.comp.indicadores, desfazer);
    if (payload.idRegistro) ligarFicha_(ss, String(payload.idRegistro), reg.id, desfazer);
    SpreadsheetApp.flush();
    marcarUsados_(aba, [reg.id]);
    marcarUsados_(ABAS.TRE, ids.trechos);
    marcarUsados_(ABAS.IND, ids.indicadores);
    return { id: reg.id, link: arq.link, trechos: ids.trechos, indicadores: ids.indicadores };
  } catch (e) {
    desfazerGravacoes_(desfazer);
    if (arq.criado) { try { arq.criado.setTrashed(true); } catch (e2) {} }
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/** Linha (1-based) da ficha com esse ID, ou 0. */
function localizarLinha_(sh, nomeAba, id) {
  var col = mapaColunas_(sh)[ESQUEMA[nomeAba][0].h];
  if (!col || sh.getLastRow() < 2) return 0;
  var vals = sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === id) return i + 2;
  return 0;
}

/** Reescreve uma linha existente; guarda os valores antigos para desfazer se algo falhar depois. */
function regravarLinha_(sh, nomeAba, linha, reg, desfazer) {
  var mapa = mapaColunas_(sh);
  var ncol = sh.getLastColumn();
  var faixa = sh.getRange(linha, 1, 1, ncol);
  var antigos = faixa.getValues()[0];
  var nova = antigos.slice();
  ESQUEMA[nomeAba].forEach(function (c) {
    if (!(c.k in reg)) return;
    var col = mapa[c.h];
    if (!col) throw new Error('A aba ' + nomeAba + ' não tem a coluna "' + c.h + '". Rode Repositório > Configurar.');
    nova[col - 1] = (reg[c.k] === undefined || reg[c.k] === null) ? '' : reg[c.k];
  });
  faixa.setNumberFormats([nova.map(function (v) { return typeof v === 'number' ? (v % 1 === 0 ? '0' : '0.0#####') : '@'; })]);
  faixa.setValues([nova]);
  if (desfazer) desfazer.push({ regravar: true, faixa: faixa, antigos: antigos });
}

/**
 * Corrige ou completa uma ficha que está "Em preenchimento" ou "Pendente de correção".
 * Mantém o ID, a data do registro e o coletor original; citações e números novos são somados.
 */
function atualizarFonte(chave, payload) {
  verificarChave_(chave);
  exigirSigilo_(payload);
  var ss = planilha_();
  var id = String(payload.id || '').trim();
  var prep = prepararFonte_(ss, payload);
  var aba = prep.aba, reg = prep.reg;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var arq = { criado: null };
  var desfazer = [];
  try {
    var sh = ss.getSheetByName(aba);
    var atual = lerRegistros_(ss, aba).filter(function (r) { return String(r.id) === id; })[0];
    var linha = localizarLinha_(sh, aba, id);
    if (!atual || !linha) throw new Error('Ficha ' + id + ' não encontrada em ' + aba + '.');
    if (STATUS_EDITAVEIS.indexOf(String(atual.status)) === -1) throw new Error('A ficha ' + id + ' já está como "' + atual.status + '" e não pode ser alterada pelo formulário.');
    reg.id = id;
    reg.coletor = atual.coletor;
    arq = celulaArquivo_(prep, payload);
    regravarLinha_(sh, aba, linha, reg, desfazer);
    var ids = gravarComplementos_(ss, id, atual.coletor, prep.comp.trechos, prep.comp.indicadores, desfazer);
    SpreadsheetApp.flush();
    marcarUsados_(ABAS.TRE, ids.trechos);
    marcarUsados_(ABAS.IND, ids.indicadores);
    return { id: id, link: arq.link, trechos: ids.trechos, indicadores: ids.indicadores, atualizada: true };
  } catch (e) {
    desfazerGravacoes_(desfazer);
    if (arq.criado) { try { arq.criado.setTrashed(true); } catch (e2) {} }
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Revisão pela coordenação (só com a chave da coordenação):
 * marca a ficha como "Revisado" ou "Pendente de correção" e guarda quem revisou e a nota.
 */
function revisarFonte(chave, payload) {
  exigirCoordenacao_(chave);
  var ss = planilha_();
  var id = String(payload.id || '').trim();
  var status = String(payload.status || '');
  var nota = String(payload.nota || '').trim();
  var revisor = quem_(chave).nome || String(payload.revisor || '').trim();
  var erros = [];
  if (['Revisado', 'Pendente de correção'].indexOf(status) === -1) erros.push('Escolha "Revisado" ou "Pendente de correção".');
  if (!revisor) erros.push('Diga quem revisou.');
  if (status === 'Pendente de correção' && !nota) erros.push('Escreva o que o bolsista precisa corrigir.');
  if (erros.length) throw erroValidacao_(erros);
  var aba = id.indexOf('DOC-') === 0 ? ABAS.DOC : id.indexOf('BIB-') === 0 ? ABAS.BIB : null;
  if (!aba) throw new Error('Código de ficha inválido: ' + id);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = ss.getSheetByName(aba);
    var linha = localizarLinha_(sh, aba, id);
    if (!linha) throw new Error('Ficha ' + id + ' não encontrada.');
    regravarLinha_(sh, aba, linha, { status: status, revisor: revisor, notaRevisao: nota });
    SpreadsheetApp.flush();
    return { id: id, status: status, revisor: revisor, notaRevisao: nota };
  } finally {
    lock.releaseLock();
  }
}

/** Busca os dados de uma obra pelo DOI na Crossref (serviço público e gratuito). */
function buscarDoi(chave, doi) {
  verificarChave_(chave);
  doi = String(doi || '').trim().replace(/^https?:\/\/(dx\.)?doi\.org\//i, '').replace(/^doi:\s*/i, '');
  if (!/^10\.\d{4,9}\/\S+$/.test(doi)) throw new Error('Isso não parece um DOI. Ele começa com 10. e tem uma barra, como 10.1590/1982-0259.2021.e75432');
  var r = UrlFetchApp.fetch('https://api.crossref.org/works/' + encodeURIComponent(doi), { muteHttpExceptions: true, headers: { Accept: 'application/json' } });
  if (r.getResponseCode() === 404) throw new Error('DOI não encontrado na Crossref. Confira o código ou preencha à mão.');
  if (r.getResponseCode() !== 200) throw new Error('A Crossref não respondeu agora (código ' + r.getResponseCode() + '). Tente de novo ou preencha à mão.');
  return obraDaCrossref_(JSON.parse(r.getContentText()).message, doi);
}

function obraDaCrossref_(m, doi) {
  var primeiro = function (a) { return (a && a.length) ? String(a[0]) : ''; };
  var limpar = function (t) { return String(t || '').replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim(); };
  var titulo = limpar(primeiro(m.title));
  var sub = limpar(primeiro(m.subtitle));
  if (sub && titulo.toLowerCase().indexOf(sub.toLowerCase()) === -1) titulo += ': ' + sub;
  var autoria = (m.author || []).map(function (a) {
    if (a.family) return String(a.family).toUpperCase() + (a.given ? ', ' + a.given : '');
    return String(a.name || '').toUpperCase();
  }).filter(String).join('; ');
  var partes = (m.issued && m.issued['date-parts'] && m.issued['date-parts'][0]) || (m.published && m.published['date-parts'] && m.published['date-parts'][0]) || [];
  var tipo = { 'journal-article': 'Artigo', 'book': 'Livro', 'monograph': 'Livro', 'edited-book': 'Livro', 'book-chapter': 'Capítulo de livro', 'proceedings-article': 'Trabalho em anais', 'report': 'Relatório de pesquisa' }[m.type] || '';
  var idioma = { pt: 'Português', es: 'Espanhol', en: 'Inglês' }[String(m.language || '').slice(0, 2)] || '';
  var veiculo = limpar(primeiro(m['container-title'])) || limpar(m.publisher);
  if (tipo === 'Livro') veiculo = limpar(m.publisher);
  return { doi: doi, titulo: titulo, autoria: autoria, ano: partes[0] ? String(partes[0]) : '', veiculo: veiculo, tipo: tipo, idioma: idioma,
    volume: String(m.volume || ''), numero: String(m.issue || ''), paginas: String(m.page || ''), url: m.URL || ('https://doi.org/' + doi) };
}

/** Acrescenta trechos e indicadores a uma fonte que já está na planilha. */
function salvarComplementos(chave, payload) {
  verificarChave_(chave);
  exigirSigilo_(payload);
  var ss = planilha_();
  var listas = lerListas_(ss);
  var idFonte = String(payload.idFonte || '').trim();
  payload.coletor = quem_(chave).codigo || payload.coletor;
  var existe = lerRegistros_(ss, ABAS.DOC).concat(lerRegistros_(ss, ABAS.BIB))
    .some(function (f) { return String(f.id) === idFonte; });
  var erros = [];
  if (!existe) erros.push('Fonte ' + (idFonte || '(vazia)') + ' não encontrada.');
  if ((listas.Coletor || []).indexOf(String(payload.coletor || '')) === -1) erros.push('Escolha o coletor.');
  var comp = validarComplementos_(ss, listas, payload.trechos, payload.indicadores);
  erros = erros.concat(comp.erros);
  if (!erros.length && !comp.trechos.length && !comp.indicadores.length) erros.push('Preencha ao menos um trecho ou indicador.');
  if (erros.length) throw erroValidacao_(erros);

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var desfazer = [];
  try {
    var ids = gravarComplementos_(ss, idFonte, payload.coletor, comp.trechos, comp.indicadores, desfazer);
    SpreadsheetApp.flush();
    marcarUsados_(ABAS.TRE, ids.trechos);
    marcarUsados_(ABAS.IND, ids.indicadores);
    return { id: idFonte, trechos: ids.trechos, indicadores: ids.indicadores };
  } catch (e) {
    desfazerGravacoes_(desfazer);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function salvarBusca(chave, payload) {
  var eu = quem_(chave);
  var ss = planilha_();
  if (eu.codigo && payload.campos) payload.campos.coletor = eu.codigo;
  var r = validarRegistro_(ABAS.BUS, payload.campos, lerListas_(ss), {});
  if (r.erros.length) throw erroValidacao_(r.erros);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = ss.getSheetByName(ABAS.BUS);
    r.valores.id = proximoId_(sh, ABAS.BUS).id;
    gravarLinhas_(sh, ABAS.BUS, [r.valores]);
    SpreadsheetApp.flush();
    marcarUsados_(ABAS.BUS, [r.valores.id]);
    return { id: r.valores.id };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- painel

function getDadosPainel(chave) {
  var eu = quem_(chave), papel = eu.papel;
  var ss = planilha_();
  var docs = lerRegistros_(ss, ABAS.DOC).map(function (d) {
    d.origem = 'Documento';
    d.ano = String(d.dataDoc || '').slice(0, 4);
    return d;
  });
  var bibs = lerRegistros_(ss, ABAS.BIB).map(function (b) {
    b.origem = 'Bibliografia';
    b.ano = String(b.ano || '').slice(0, 4);
    return b;
  });
  var urlApp = '';
  try { urlApp = ScriptApp.getService().getUrl() || ''; } catch (e) { urlApp = ''; }
  return {
    urlApp: urlApp,
    geradoEm: Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd HH:mm'),
    fontes: docs.concat(bibs),
    trechos: lerRegistros_(ss, ABAS.TRE),
    indicadores: lerRegistros_(ss, ABAS.IND),
    buscas: lerRegistros_(ss, ABAS.BUS),
    trabalhos: trabalhosDoQuadro_(ss, papel),
    listas: lerListas_(ss),
    planilhaUrl: ss.getUrl(),
    papel: papel, eu: eu
  };
}

// ---------------------------------------------------------------- utilidades

function colunaParaLetra_(n) {
  var s = '';
  while (n > 0) {
    var m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/**
 * TRIAGEM
 * -------
 * O coletor em Python escreve na aba Registros. Aqui os bolsistas avaliam cada trabalho
 * por título e resumo, sem ver a resposta do outro, e a coordenação resolve as divergências.
 *
 * Situação de um registro (sempre calculada a partir dos pareceres):
 *   Em treino     todos avaliam; não vale decisão até a coordenação encerrar o treino
 *   Aguardando    menos de dois pareceres
 *   Incluído      os dois incluíram, ou a coordenação incluiu
 *   Excluído      os dois excluíram, ou a coordenação excluiu
 *   Divergência   respostas diferentes, dúvida, ou pedido de retirada após ler o texto
 *   Com ficha     já virou ficha no repositório
 */

var ETAPA_TITULO = 'Título e resumo';
var ETAPA_TEXTO = 'Texto completo';
var DECISOES = ['Incluir', 'Excluir', 'Dúvida'];
var NIVEL_PE = 'Pernambuco';

// ---------------------------------------------------------------- preparação (chamada por configurar)

function prepararTriagem_(ss, relatorio) {
  var criar = function (nome, cab, linhas) {
    if (ss.getSheetByName(nome)) return;
    var sh = ss.insertSheet(nome);
    var grade = [cab].concat(linhas);
    garantirTamanho_(sh, grade.length, cab.length);
    var faixa = sh.getRange(1, 1, grade.length, cab.length);
    faixa.setNumberFormat('@');
    faixa.setValues(grade);
    sh.getRange(1, 1, 1, cab.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    relatorio.push('Aba ' + nome + ' criada.');
  };
  criar(ABAS.TEM, ['Tema', 'Objetivo (a, b, c ou d)', 'Termos'], TEMAS_PADRAO);
  criar(ABAS.PRO, ['Parâmetro', 'Valor', 'Como preencher'], PROTOCOLO_PADRAO);

  // Planilhas criadas antes da triagem: acrescenta a lista de motivos e as bases novas
  var lis = ss.getSheetByName(ABAS.LIS);
  var cab = lerCabecalho_(lis);
  if (cab.indexOf('MotivoExclusao') === -1) {
    var m = ['MotivoExclusao'].concat(LISTAS_PADRAO.MotivoExclusao);
    garantirTamanho_(lis, m.length, cab.length + 1);
    lis.getRange(1, cab.length + 1, m.length, 1).setValues(m.map(function (x) { return [x]; }));
    relatorio.push('Aba Listas: motivos de exclusão incluídos.');
  }
  var bases = lerListas_(ss).Base || [];
  var novas = ['OpenAlex', 'PubMed'].filter(function (b) { return bases.indexOf(b) === -1; });
  if (novas.length && cab.indexOf('Base') !== -1) {
    garantirTamanho_(lis, bases.length + 1 + novas.length, 1);
    lis.getRange(bases.length + 2, cab.indexOf('Base') + 1, novas.length, 1).setValues(novas.map(function (x) { return [x]; }));
    relatorio.push('Aba Listas: bases incluídas: ' + novas.join(', ') + '.');
  }
}

// ---------------------------------------------------------------- sugestão de tema

function normalizar_(s) {
  return ' ' + String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim() + ' ';
}

function lerTemas_(ss) {
  var sh = ss.getSheetByName(ABAS.TEM);
  var linhas = sh ? sh.getDataRange().getValues().slice(1) : TEMAS_PADRAO;
  var eixos = lerListas_(ss).Eixo || [];
  return linhas.filter(function (l) { return String(l[0]).trim(); }).map(function (l) {
    var letra = String(l[1]).trim().charAt(0).toLowerCase();
    return { tema: String(l[0]).trim(),
      eixo: eixos.filter(function (e) { return e.charAt(0) === letra; })[0] || '',
      termos: String(l[2]).split(';').map(function (t) { return t.trim(); }).filter(String) };
  });
}

/**
 * Conta os termos de cada tema no título (peso 3), nas palavras-chave (2) e no resumo (1).
 * Cada termo conta uma vez por campo. Com menos de 2 pontos, não sugere nada.
 */
function sugerirTema_(reg, temas) {
  var campos = [[normalizar_(reg.titulo), 3], [normalizar_(reg.palavras), 2], [normalizar_(reg.resumo), 1]];
  var melhor = null;
  temas.forEach(function (t) {
    var pontos = 0, achados = [];
    t.termos.forEach(function (termo) {
      var re = new RegExp(' ' + termo.split(/\s+/).map(function (p) {
        return normalizar_(p.replace(/\*/g, '')).trim() + (/\*$/.test(p) ? '[a-z0-9]*' : '');
      }).join(' ') + ' ');
      var antes = pontos;
      campos.forEach(function (c) { if (re.test(c[0])) pontos += c[1]; });
      if (pontos > antes) achados.push(termo);
    });
    if (pontos >= 2 && (!melhor || pontos > melhor.pontos)) melhor = { tema: t.tema, termos: achados, pontos: pontos };
  });
  return melhor;
}

// ---------------------------------------------------------------- situação

function treinoAberto_() { return props_().getProperty('TREINO_ABERTO') === 'sim'; }

function agruparPareceres_(pareceres) {
  var g = {};
  pareceres.forEach(function (p) { (g[p.idRegistro] = g[p.idRegistro] || []).push(p); });
  return g;
}

function situacao_(reg, pars, treino) {
  if (reg.idFonte) return 'Com ficha';
  if (reg.decisaoFinal === 'Incluir') return 'Incluído';
  if (reg.decisaoFinal === 'Excluir') return 'Excluído';
  if (reg.categoria === 'Documento') return 'Divergência'; // enviado com dúvida: a coordenação decide
  pars = pars || [];
  if (pars.some(function (p) { return p.etapa === ETAPA_TEXTO; })) return 'Divergência';
  if (treino && reg.treino === 'Sim') return 'Em treino';
  if (pars.length < 2) return 'Aguardando';
  var iguais = pars.every(function (p) { return p.decisao === pars[0].decisao; });
  if (iguais && pars[0].decisao === 'Incluir') return 'Incluído';
  if (iguais && pars[0].decisao === 'Excluir') return 'Excluído';
  return 'Divergência';
}

/** Tema já definido, ou o tema em que todos os pareceres de inclusão coincidem. Vazio quando há conflito. */
function temaDe_(reg, pars) {
  if (reg.temaFinal) return reg.temaFinal;
  var t = (pars || []).filter(function (p) { return p.decisao === 'Incluir' && p.tema; }).map(function (p) { return p.tema; });
  return t.length && t.every(function (x) { return x === t[0]; }) ? t[0] : '';
}

function lerTriagem_(ss) {
  var regs = lerRegistros_(ss, ABAS.REG);
  var pars = lerRegistros_(ss, ABAS.PAR);
  var grupos = agruparPareceres_(pars), treino = treinoAberto_();
  regs.forEach(function (r) { r.pars = grupos[r.id] || []; r.situacao = situacao_(r, r.pars, treino); });
  return { regs: regs, pars: pars, treino: treino };
}

/**
 * Trabalhos da busca para o quadro geral. O bolsista vê só o que já foi decidido: nem tema sugerido,
 * nem sinal de divergência, para não influenciar quem ainda vai avaliar.
 */
function trabalhosDoQuadro_(ss, papel) {
  if (!ss.getSheetByName(ABAS.REG)) return [];
  var coord = papel === 'coordenacao', temas = coord ? lerTemas_(ss) : [];
  return lerTriagem_(ss).regs.filter(function (r) { return r.nivel === NIVEL_PE || r.idFonte; }).map(function (r) {
    var aceito = r.situacao === 'Incluído' || r.situacao === 'Com ficha', tema = aceito ? temaDe_(r, r.pars) : '', sug = coord && !tema && r.situacao !== 'Excluído' ? sugerirTema_(r, temas) : null;
    return {
      id: r.id, titulo: String(r.titulo || ''), autoria: String(r.autoria || ''), ano: String(r.ano || '').slice(0, 4), tipo: String(r.tipo || ''), veiculo: String(r.veiculo || ''),
      doi: String(r.doi || ''), url: String(r.url || ''), resumo: String(r.resumo || ''), palavras: String(r.palavras || ''), bases: String(r.bases || ''), citaPE: String(r.citaPE || ''), documento: r.categoria === 'Documento', municipios: String(r.municipios || ''), temArquivo: !!r.arquivo, enviadoPor: String(r.enviadoPor || ''),
      situacao: coord || aceito || r.situacao === 'Excluído' ? r.situacao : 'Em triagem', tema: tema, temaSugerido: sug ? sug.tema : '', idFonte: String(r.idFonte || '')
    };
  });
}

function atualizarSituacao_(ss, reg, desfazer) {
  var sh = ss.getSheetByName(ABAS.REG);
  var linha = localizarLinha_(sh, ABAS.REG, reg.id);
  if (!linha) throw new Error('Registro ' + reg.id + ' não encontrado.');
  var mudar = {};
  ['treino', 'situacao', 'temaFinal', 'decisaoFinal', 'motivoFinal', 'notaFinal', 'decididoPor', 'dataDecisao', 'idFonte'].forEach(function (k) { mudar[k] = reg[k] || ''; });
  mudar.temaFinal = ['Incluído', 'Com ficha'].indexOf(reg.situacao) !== -1 ? temaDe_(reg, reg.pars) : reg.temaFinal || '';
  regravarLinha_(sh, ABAS.REG, linha, mudar, desfazer);
}

function comTrava_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var desfazer = [];
  try {
    var r = fn(desfazer);
    SpreadsheetApp.flush();
    return r;
  } catch (e) {
    desfazerGravacoes_(desfazer);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- bolsista

function exigirAvaliador_(ss, codigo) {
  codigo = String(codigo || '').trim();
  if ((lerListas_(ss).Coletor || []).indexOf(codigo) === -1) throw new Error('Escolha o seu código antes de avaliar.');
  return codigo;
}

/** Número estável entre 0 e 1 para dar a cada bolsista uma ordem própria e evitar que dois abram o mesmo trabalho juntos. */
function ordem_(txt) {
  var h = 7;
  for (var i = 0; i < txt.length; i++) h = (h * 31 + txt.charCodeAt(i)) % 1000003;
  return (h * 7919 % 1000003) / 1000003;
}

function meuParecer_(reg, avaliador) {
  return reg.pars.filter(function (p) { return p.avaliador === avaliador && p.etapa === ETAPA_TITULO; })[0] || null;
}

function filaDe_(t, avaliador) {
  return t.regs.filter(function (r) {
    if (meuParecer_(r, avaliador)) return false;
    return t.treino ? r.situacao === 'Em treino' : r.situacao === 'Aguardando';
  }).sort(function (a, b) {
    return (b.nivel === NIVEL_PE) - (a.nivel === NIVEL_PE) ||
      (t.treino ? 0 : b.pars.length - a.pars.length) ||
      ordem_(a.id + avaliador) - ordem_(b.id + avaliador);
  });
}

function registroPublico_(r, temas) {
  return { id: r.id, titulo: String(r.titulo), autoria: String(r.autoria || ''), ano: String(r.ano || ''), tipo: r.tipo, veiculo: String(r.veiculo || ''),
    url: /^https?:\/\//i.test(r.url) ? r.url : '', resumo: String(r.resumo || ''), palavras: String(r.palavras || ''), nivel: r.nivel, grupo: r.grupo || '', documento: r.categoria === 'Documento', temArquivo: !!r.arquivo,
    sugestao: sugerirTema_(r, temas) };
}

function estadoDoAvaliador_(ss, avaliador) {
  var t = lerTriagem_(ss), temas = lerTemas_(ss);
  var fila = filaDe_(t, avaliador);
  var meus = t.regs.filter(function (r) { return meuParecer_(r, avaliador); });
  return {
    treino: t.treino, avaliados: meus.length, faltam: fila.length, total: t.regs.length,
    proximo: fila.length ? registroPublico_(fila[0], temas) : null,
    ultimos: meus.map(function (r) { var p = meuParecer_(r, avaliador); return { p: p, r: r }; })
      .sort(function (a, b) { return a.p.id < b.p.id ? 1 : -1; }).slice(0, 8)
      .map(function (x) { return { id: x.r.id, titulo: String(x.r.titulo), decisao: x.p.decisao, podeMudar: !x.r.decisaoFinal && !x.r.idFonte }; }),
    fichas: t.regs.filter(function (r) { return r.situacao === 'Incluído' && r.nivel === NIVEL_PE; })
      .map(function (r) { return { id: r.id, titulo: String(r.titulo), autoria: String(r.autoria || ''), ano: String(r.ano || ''), tipo: r.tipo, tema: temaDe_(r, r.pars), url: /^https?:\/\//i.test(r.url) ? r.url : '', temArquivo: !!r.arquivo }; })
  };
}

function getTriagem(chave, avaliador) {
  var eu = quem_(chave), papel = eu.papel;
  avaliador = eu.codigo || avaliador;
  var ss = planilha_();
  var listas = lerListas_(ss);
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
  var ok = (listas.Coletor || []).indexOf(String(avaliador || '')) !== -1;
  return { papel: papel, eu: eu, avaliadores: listas.Coletor || [], motivos: listas.MotivoExclusao || LISTAS_PADRAO.MotivoExclusao,
    temas: lerTemas_(ss).map(function (t) { return { tema: t.tema, eixo: t.eixo }; }), urlApp: url,
    estado: ok ? estadoDoAvaliador_(ss, String(avaliador)) : null };
}

/** Reabre um trabalho já avaliado pelo próprio bolsista, para ele mudar a resposta. */
function getRegistroTriagem(chave, avaliador, id) {
  verificarChave_(chave);
  var ss = planilha_();
  avaliador = codigoDe_(ss, chave, avaliador);
  var r = lerTriagem_(ss).regs.filter(function (x) { return x.id === id; })[0];
  if (!r || !meuParecer_(r, avaliador)) throw new Error('Você ainda não avaliou ' + id + '.');
  return registroPublico_(r, lerTemas_(ss));
}

function salvarParecer(chave, d) {
  verificarChave_(chave);
  var ss = planilha_();
  var avaliador = codigoDe_(ss, chave, d.avaliador);
  var temas = lerTemas_(ss);
  var nota = String(d.nota || '').trim();
  var erros = [];
  if (DECISOES.indexOf(d.decisao) === -1) erros.push('Escolha incluir, excluir ou dúvida.');
  if (d.decisao === 'Excluir') {
    if ((lerListas_(ss).MotivoExclusao || []).indexOf(d.motivo) === -1) erros.push('Escolha o motivo da exclusão.');
    if (/^Outro/.test(d.motivo || '') && !nota) erros.push('Explique o motivo na nota.');
  }
  if (d.decisao === 'Incluir' && !temas.some(function (t) { return t.tema === d.tema; }) && d.tema !== 'Outro tema') erros.push('Escolha o tema.');
  if (d.decisao === 'Incluir' && d.tema === 'Outro tema' && !nota) erros.push('Escreva na nota qual seria o tema.');
  if (d.decisao === 'Dúvida' && !nota) erros.push('Escreva qual é a dúvida.');
  if (erros.length) throw erroValidacao_(erros);

  var completo = false;
  comTrava_(function (desfazer) {
    var t = lerTriagem_(ss);
    var r = t.regs.filter(function (x) { return x.id === d.id; })[0];
    if (!r) throw new Error('Registro ' + d.id + ' não encontrado.');
    var meu = meuParecer_(r, avaliador);
    if (r.idFonte || r.decisaoFinal) {
      if (meu) throw new Error('A coordenação já decidiu sobre este trabalho ou ele já tem ficha. Fale com ela para mudar.');
      completo = true; return;
    }
    // Outra dupla terminou enquanto este bolsista lia: não grava um terceiro parecer
    if (!meu && r.situacao !== 'Em treino' && r.situacao !== 'Aguardando') { completo = true; return; }
    if (d.decisao === 'Excluir' && !String(r.resumo || '').trim() && d.leuOriginal !== true) {
      throw new Error('Este trabalho não tem resumo na base. Abra o original antes de excluir, ou marque dúvida.');
    }
    var sug = sugerirTema_(r, temas);
    var p = { idRegistro: r.id, etapa: ETAPA_TITULO, avaliador: avaliador, decisao: d.decisao, motivo: d.decisao === 'Excluir' ? d.motivo : '',
      temaSugerido: sug ? sug.tema : '', tema: d.decisao === 'Incluir' ? d.tema : '', nota: nota, data: hoje_() };
    var sh = ss.getSheetByName(ABAS.PAR);
    if (meu) {
      p.id = meu.id;
      regravarLinha_(sh, ABAS.PAR, localizarLinha_(sh, ABAS.PAR, meu.id), p, desfazer);
      r.pars = r.pars.map(function (x) { return x.id === meu.id ? p : x; });
    } else {
      p.id = proximoId_(sh, ABAS.PAR).id;
      gravarLinhas_(sh, ABAS.PAR, [p], desfazer);
      r.pars = r.pars.concat([p]);
    }
    r.temaFinal = '';
    r.situacao = situacao_(r, r.pars, t.treino);
    atualizarSituacao_(ss, r, desfazer);
    marcarUsados_(ABAS.PAR, [p.id]);
  });
  return { jaCompleto: completo, estado: estadoDoAvaliador_(ss, avaliador) };
}

/** Quem foi preencher a ficha leu o texto e viu que ele não serve: vai para a coordenação confirmar. */
function retirarAposLeitura(chave, d) {
  verificarChave_(chave);
  var ss = planilha_();
  var avaliador = codigoDe_(ss, chave, d.avaliador);
  var nota = String(d.nota || '').trim();
  if ((lerListas_(ss).MotivoExclusao || []).indexOf(d.motivo) === -1) throw new Error('Escolha o motivo.');
  if (!nota) throw new Error('Escreva em uma frase o que o texto mostrou.');
  comTrava_(function (desfazer) {
    var t = lerTriagem_(ss);
    var r = t.regs.filter(function (x) { return x.id === d.id; })[0];
    if (!r || r.situacao !== 'Incluído') throw new Error('Este trabalho não está mais na lista de fichas a preencher.');
    var sh = ss.getSheetByName(ABAS.PAR);
    var p = { id: proximoId_(sh, ABAS.PAR).id, idRegistro: r.id, etapa: ETAPA_TEXTO, avaliador: avaliador, decisao: 'Excluir', motivo: d.motivo,
      temaSugerido: '', tema: '', nota: nota, data: hoje_() };
    gravarLinhas_(sh, ABAS.PAR, [p], desfazer);
    r.pars = r.pars.concat([p]);
    r.decisaoFinal = r.motivoFinal = r.notaFinal = r.decididoPor = r.dataDecisao = '';
    r.situacao = situacao_(r, r.pars, t.treino);
    atualizarSituacao_(ss, r, desfazer);
    marcarUsados_(ABAS.PAR, [p.id]);
  });
  return { estado: estadoDoAvaliador_(ss, avaliador) };
}

// ---------------------------------------------------------------- ficha a partir do registro

/** Campos que a ficha de bibliografia já pode abrir preenchidos. */
function getRegistroParaFicha(chave, id) {
  verificarChave_(chave);
  var ss = planilha_();
  var t = lerTriagem_(ss);
  var r = t.regs.filter(function (x) { return x.id === id; })[0];
  if (!r) throw new Error('Registro ' + id + ' não encontrado.');
  if (r.idFonte) throw new Error('Este trabalho já tem ficha: ' + r.idFonte + '.');
  if (r.situacao !== 'Incluído') throw new Error('Este trabalho ainda não foi incluído na triagem.');
  var listas = lerListas_(ss);
  var naLista = function (l, v) { return (listas[l] || []).indexOf(String(v)) !== -1 ? String(v) : ''; };
  var idBusca = String(r.idBusca || '').split(';')[0].trim();
  var busca = lerRegistros_(ss, ABAS.BUS).filter(function (b) { return String(b.id) === idBusca; })[0];
  var tema = temaDe_(r, r.pars);
  var eixo = lerTemas_(ss).filter(function (x) { return x.tema === tema; })[0];
  var comum = { id: r.id, tema: tema, resumoBase: String(r.resumo || ''), arquivo: String(r.arquivo || '') };
  if (r.categoria === 'Documento') {
    comum.fonte = 'doc';
    comum.campos = { titulo: String(r.titulo), autoria: String(r.autoria || ''), dataDoc: String(r.ano || ''), tipo: naLista('TipoDoc', r.tipo), url: /^https?:\/\//i.test(r.url) ? String(r.url) : '',
      abrangencia: r.municipios ? naLista('Abrangencia', 'Municipal') : '', municipios: String(r.municipios || ''), eixo1: eixo ? eixo.eixo : '' };
    return comum;
  }
  comum.fonte = 'bib';
  comum.campos = {
    titulo: String(r.titulo), autoria: String(r.autoria || ''), ano: String(r.ano || ''), veiculo: String(r.veiculo || ''), doi: String(r.doi || ''),
    tipo: naLista('TipoRef', r.tipo), idioma: naLista('Idioma', r.idioma), url: /^https?:\/\//i.test(r.url) ? String(r.url) : '',
    idBusca: busca ? idBusca : '', base: busca ? naLista('Base', busca.base) : '', palavrasAutor: String(r.palavras || ''), eixo1: eixo ? eixo.eixo : '' };
  return comum;
}

/** Chamada por salvarFonte, dentro da mesma trava: liga a ficha nova ao registro da triagem. */
function ligarFicha_(ss, idRegistro, idFonte, desfazer) {
  var r = lerTriagem_(ss).regs.filter(function (x) { return x.id === idRegistro; })[0];
  if (!r) throw new Error('Registro ' + idRegistro + ' não encontrado na triagem.');
  if (r.idFonte) throw new Error('Este trabalho já tem ficha: ' + r.idFonte + '.');
  if (r.situacao !== 'Incluído') throw new Error('Este trabalho não está mais incluído na triagem. Fale com a coordenação.');
  r.idFonte = idFonte;
  r.situacao = 'Com ficha';
  atualizarSituacao_(ss, r, desfazer);
}

// ---------------------------------------------------------------- coordenação

/**
 * Alfa de Krippendorff (nominal): concordância descontado o acaso. Aceita número variável de avaliadores.
 * 1 = concordância total; 0 = o que o acaso produziria. Devolve null se não der para calcular.
 */
function alfa_(unidades) {
  var o = {}, n = {}, total = 0;
  unidades.forEach(function (v) {
    if (v.length < 2) return;
    v.forEach(function (a, i) {
      n[a] = (n[a] || 0) + 1; total++;
      v.forEach(function (b, j) { if (i !== j && a !== b) o.dif = (o.dif || 0) + 1 / (v.length - 1); });
    });
  });
  var esperado = 0, cats = Object.keys(n);
  cats.forEach(function (a) { cats.forEach(function (b) { if (a !== b) esperado += n[a] * n[b]; }); });
  if (!esperado || total < 2) return null;
  return 1 - (total - 1) * (o.dif || 0) / esperado;
}

/** Intervalo de 95% (Wilson) para uma proporção. */
function wilson_(x, n) {
  if (!n) return null;
  var z = 1.96, p = x / n, d = 1 + z * z / n, c = p + z * z / (2 * n), m = z * Math.sqrt(p * (1 - p) / n + z * z / (4 * n * n));
  return { p: p, de: Math.max(0, (c - m) / d), ate: Math.min(1, (c + m) / d), x: x, n: n };
}

function getCoordenacao(chave) {
  exigirCoordenacao_(chave);
  var ss = planilha_();
  var t = lerTriagem_(ss), temas = lerTemas_(ss);
  var contar = function (lista, f) { var c = {}; lista.forEach(function (x) { var k = f(x); if (k) c[k] = (c[k] || 0) + 1; }); return c; };
  var detalhe = function (r) {
    var o = registroPublico_(r, temas);
    o.enviadoPor = String(r.enviadoPor || ''); o.notaEnvio = r.categoria === 'Documento' && !r.decisaoFinal ? String(r.notaFinal || '') : '';
    o.pareceres = r.pars.map(function (p) { return { avaliador: p.avaliador, etapa: p.etapa, decisao: p.decisao, motivo: p.motivo, tema: p.tema, nota: String(p.nota || '') }; });
    return o;
  };
  var unidades = t.regs.map(function (r) { return r.pars.filter(function (p) { return p.etapa === ETAPA_TITULO; }).map(function (p) { return p.decisao; }); }).filter(function (v) { return v.length >= 2; });
  var iguais = unidades.filter(function (v) { return v.every(function (x) { return x === v[0]; }); }).length;
  var comSug = t.pars.filter(function (p) { return p.decisao === 'Incluir' && p.temaSugerido; });
  var motivos = [];
  t.regs.filter(function (r) { return r.situacao === 'Excluído'; }).forEach(function (r) {
    motivos.push(r.motivoFinal || (r.pars[0] || {}).motivo || 'Sem motivo');
  });
  var amostra = t.regs.filter(function (r) { return r.nivel !== NIVEL_PE; });
  var dec = amostra.filter(function (r) { return ['Incluído', 'Excluído'].indexOf(r.situacao) !== -1; });
  return {
    treino: t.treino, total: t.regs.length,
    porNivel: [NIVEL_PE].concat(Object.keys(contar(amostra, function (r) { return r.nivel; }))).map(function (nv) {
      var l = t.regs.filter(function (r) { return r.nivel === nv; });
      return { nivel: nv, total: l.length, situacoes: contar(l, function (r) { return r.situacao; }) };
    }),
    porAvaliador: contar(t.pars, function (p) { return p.etapa === ETAPA_TITULO ? p.avaliador : null; }),
    concordancia: { duplas: unidades.length, iguais: iguais, alfa: alfa_(unidades) },
    temas: { sugeridos: comSug.length, aceitos: comSug.filter(function (p) { return p.tema === p.temaSugerido; }).length },
    motivos: contar(motivos, function (m) { return m; }),
    amostra: wilson_(dec.filter(function (r) { return r.situacao === 'Incluído'; }).length, dec.length),
    podeTreinar: t.regs.filter(function (r) { return r.nivel === NIVEL_PE && !r.pars.length && !r.decisaoFinal && r.categoria !== 'Documento'; }).length,
    divergencias: t.regs.filter(function (r) { return r.situacao === 'Divergência'; }).map(detalhe),
    temasADefinir: t.regs.filter(function (r) { return r.situacao === 'Incluído' && r.nivel === NIVEL_PE && (!temaDe_(r, r.pars) || temaDe_(r, r.pars) === 'Outro tema'); }).map(detalhe),
    emTreino: t.regs.filter(function (r) { return r.situacao === 'Em treino' && r.pars.length > 1 && !r.pars.every(function (p) { return p.decisao === r.pars[0].decisao; }); }).map(detalhe)
  };
}

function decidirRegistro(chave, d) {
  exigirCoordenacao_(chave);
  var ss = planilha_();
  var quem = quem_(chave).nome || String(d.quem || '').trim(), nota = String(d.nota || '').trim();
  var erros = [];
  if (['Incluir', 'Excluir'].indexOf(d.decisao) === -1) erros.push('Escolha incluir ou excluir.');
  if (!quem) erros.push('Diga quem está decidindo.');
  if (d.decisao === 'Excluir' && (lerListas_(ss).MotivoExclusao || []).indexOf(d.motivo) === -1) erros.push('Escolha o motivo da exclusão.');
  if (d.decisao === 'Incluir' && !lerTemas_(ss).some(function (t) { return t.tema === d.tema; })) erros.push('Escolha o tema.');
  if (erros.length) throw erroValidacao_(erros);
  comTrava_(function (desfazer) {
    var t = lerTriagem_(ss);
    var r = t.regs.filter(function (x) { return x.id === d.id; })[0];
    if (!r) throw new Error('Registro ' + d.id + ' não encontrado.');
    if (r.idFonte) throw new Error('Este trabalho já tem ficha (' + r.idFonte + '). Trate a ficha no painel.');
    r.decisaoFinal = d.decisao; r.motivoFinal = d.decisao === 'Excluir' ? d.motivo : ''; r.temaFinal = d.decisao === 'Incluir' ? d.tema : '';
    r.notaFinal = nota; r.decididoPor = quem; r.dataDecisao = hoje_();
    r.situacao = situacao_(r, r.pars, t.treino);
    atualizarSituacao_(ss, r, desfazer);
  });
  return getCoordenacao(chave);
}

/** Separa n trabalhos de Pernambuco ainda sem parecer para todos avaliarem. */
function iniciarTreino(chave, n) {
  exigirCoordenacao_(chave);
  n = Number(n);
  if (!(n >= 5 && n <= 100) || n % 1) throw new Error('Escolha entre 5 e 100 trabalhos.');
  var ss = planilha_();
  comTrava_(function (desfazer) {
    if (treinoAberto_()) throw new Error('Já há um treino aberto.');
    var livres = lerTriagem_(ss).regs.filter(function (r) { return r.nivel === NIVEL_PE && !r.pars.length && !r.decisaoFinal && r.categoria !== 'Documento'; })
      .sort(function (a, b) { return ordem_(a.id + 'treino') - ordem_(b.id + 'treino'); }).slice(0, n);
    if (livres.length < n) throw new Error('Só há ' + livres.length + ' trabalhos de Pernambuco sem avaliação.');
    livres.forEach(function (r) { r.treino = 'Sim'; r.situacao = 'Em treino'; atualizarSituacao_(ss, r, desfazer); });
    props_().setProperty('TREINO_ABERTO', 'sim');
  });
  return getCoordenacao(chave);
}

/** Encerra o treino: os pareceres passam a valer e o que divergiu vai para o desempate. */
function encerrarTreino(chave) {
  exigirCoordenacao_(chave);
  var ss = planilha_();
  comTrava_(function (desfazer) {
    if (!treinoAberto_()) throw new Error('Não há treino aberto.');
    lerTriagem_(ss).regs.forEach(function (r) {
      if (r.situacao !== 'Em treino') return;
      r.situacao = situacao_(r, r.pars, false);
      atualizarSituacao_(ss, r, desfazer);
    });
    props_().setProperty('TREINO_ABERTO', 'nao');
  });
  return getCoordenacao(chave);
}

/**
 * ANÁLISES DA BIBLIOGRAFIA
 * ------------------------
 * Entrega à página Analises.html os trabalhos da aba Registros, com a situação da triagem e o tema.
 * Nada é gravado: as contas são refeitas no navegador toda vez que a página abre.
 *
 * Só a coordenação entra. As listas mostram o tema sugerido, e o bolsista não deve
 * ver a sugestão antes de decidir se o trabalho entra.
 */

function getDadosAnalise(chave) {
  var eu = quem_(chave);
  if (eu.papel !== 'coordenacao') throw new Error('SO_COORDENACAO');
  var ss = planilha_();
  var t = lerTriagem_(ss), temas = lerTemas_(ss);
  t.regs = t.regs.filter(function (r) { return r.categoria !== 'Documento'; }); // bibliometria é só de textos acadêmicos
  var locais = {};
  lerRegistros_(ss, ABAS.BIB).forEach(function (b) { locais[b.id] = String(b.localEstudo || ''); });
  var protocolo = {};
  var shPro = ss.getSheetByName(ABAS.PRO);
  (shPro ? shPro.getDataRange().getValues().slice(1) : PROTOCOLO_PADRAO).forEach(function (l) { protocolo[String(l[0]).trim()] = String(l[1]).trim(); });
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }

  return {
    geradoEm: Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd HH:mm'),
    urlApp: url, eu: eu,
    piloto: protocolo['Situação do protocolo'] !== 'Aprovado',
    termosBusca: ['Termos do tema', 'Termos do público', 'Termos do território'].map(function (k) { return protocolo[k] || ''; }).join(';')
      .split(';').map(function (x) { return x.trim(); }).filter(String),
    temas: temas,
    foraDoNivel: t.regs.filter(function (r) { return r.nivel !== NIVEL_PE; }).length,
    trabalhos: t.regs.filter(function (r) { return r.nivel === NIVEL_PE; }).map(function (r) {
      var incluido = r.situacao === 'Incluído' || r.situacao === 'Com ficha';
      var validado = incluido ? temaDe_(r, r.pars) : '';
      var sug = validado ? null : sugerirTema_(r, temas);
      return {
        id: r.id, titulo: String(r.titulo || ''), autoria: String(r.autoria || ''), ano: String(r.ano || '').slice(0, 4), tipo: String(r.tipo || ''),
        veiculo: String(r.veiculo || ''), url: /^https?:\/\//i.test(r.url) ? String(r.url) : '', resumo: String(r.resumo || ''), bases: String(r.bases || ''),
        citaPE: r.citaPE === 'Sim', grupo: String(r.grupo || ''), situacao: r.situacao, incluido: incluido,
        tema: validado || (sug ? sug.tema : ''), temaValidado: !!validado, localFicha: r.idFonte ? locais[r.idFonte] || '' : ''
      };
    })
  };
}

/**
 * PESSOAS E ACESSO
 * ----------------
 * Cada pessoa entra com a própria chave. A chave diz quem ela é e o que pode fazer:
 *   coordenação   decide, revisa, vê as análises e cria acessos
 *   bolsista      envia documentos, avalia e preenche fichas
 *
 * A aba Equipe guarda nome, papel e código. A chave em si não fica escrita em lugar nenhum:
 * a planilha guarda só uma marca (SHA-256), que serve para conferir e não para descobrir a chave.
 * As duas chaves antigas (uma dos bolsistas, uma da coordenação) continuam valendo. A da coordenação
 * é a que abre o repositório pela primeira vez e permite criar as pessoas.
 */

var PAPEIS = { coordenacao: 'Coordenação', bolsista: 'Bolsista' };

function marcaDaChave_(chave) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'repositorio:' + chave)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

/** Confere a chave e devolve {papel, codigo, nome}. Nas duas chaves antigas, código e nome vêm vazios. */
function quem_(chave) {
  var p = props_(), bolsista = p.getProperty('CHAVE_ACESSO'), coord = p.getProperty('CHAVE_COORD');
  if (!bolsista && !coord) throw new Error('O repositório ainda não foi configurado. Peça à coordenação para rodar "Configurar".');
  var c = String(chave || '').trim().toUpperCase();
  if (!c) throw new Error('CHAVE_INVALIDA');
  if (coord && c === coord) return { papel: 'coordenacao', codigo: '', nome: '' };
  if (bolsista && c === bolsista) return { papel: 'bolsista', codigo: '', nome: '' };
  var marca = marcaDaChave_(c);
  var x = lerRegistros_(planilha_(), ABAS.EQU).filter(function (e) { return e.marca === marca && e.ativo === 'Sim'; })[0];
  if (!x) throw new Error('CHAVE_INVALIDA');
  return { papel: x.papel === PAPEIS.coordenacao ? 'coordenacao' : 'bolsista', codigo: String(x.codigo), nome: String(x.nome) };
}

/** Código de quem age: o da chave pessoal, ou o informado quando a chave é a antiga, compartilhada. */
function codigoDe_(ss, chave, informado) {
  return quem_(chave).codigo || exigirAvaliador_(ss, informado);
}

function urlApp_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

// ---------------------------------------------------------------- página inicial

/** O que a pessoa encontra ao entrar: quem ela é e o que espera por ela. */
function getInicio(chave) {
  var eu = quem_(chave), ss = planilha_(), t = lerTriagem_(ss), coord = eu.papel === 'coordenacao';
  var fontes = lerRegistros_(ss, ABAS.DOC).concat(lerRegistros_(ss, ABAS.BIB));
  var com = function (s) { return t.regs.filter(function (r) { return r.situacao === s; }).length; };
  var fichas = function (s) { return fontes.filter(function (f) { return f.status === s && (!eu.codigo || coord || f.coletor === eu.codigo); }).length; };
  var r = {
    eu: eu, urlApp: urlApp_(), treino: t.treino,
    total: t.regs.filter(function (x) { return !x.idFonte; }).length + fontes.length,
    avaliar: eu.codigo ? filaDe_(t, eu.codigo).length : com(t.treino ? 'Em treino' : 'Aguardando'),
    preencher: t.regs.filter(function (x) { return x.situacao === 'Incluído' && x.nivel === NIVEL_PE; }).length,
    corrigir: fichas('Pendente de correção'), incompletas: fichas('Em preenchimento')
  };
  if (coord) {
    r.decidir = com('Divergência') + t.regs.filter(function (x) { return x.situacao === 'Incluído' && x.nivel === NIVEL_PE && semTema_(x); }).length;
    r.revisar = fichas('Concluído');
    r.equipe = listaEquipe_(ss);
  }
  return r;
}

function semTema_(r) { var t = temaDe_(r, r.pars); return !t || t === 'Outro tema'; }

// ---------------------------------------------------------------- pessoas (só a coordenação)

function listaEquipe_(ss) {
  return lerRegistros_(ss, ABAS.EQU).map(function (e) { return { codigo: String(e.codigo), nome: String(e.nome), papel: e.papel, ativo: e.ativo === 'Sim' }; });
}

/** Cria a pessoa e devolve a chave dela. É a única vez que a chave aparece. */
function criarPessoa(chave, d) {
  exigirCoordenacao_(chave);
  var ss = planilha_(), nome = String(d.nome || '').replace(/\s+/g, ' ').trim(), papel = PAPEIS[d.papel], nova = novaChave_(), codigo = '';
  var erros = [];
  if (nome.length < 2) erros.push('Escreva o nome da pessoa.');
  if (!papel) erros.push('Escolha se é coordenação ou bolsista.');
  if (erros.length) throw erroValidacao_(erros);
  if (!ss.getSheetByName(ABAS.EQU)) throw new Error('Falta a aba Equipe. Na planilha, abra o menu Repositório e clique em Configurar.');
  comTrava_(function (desfazer) {
    var equipe = lerRegistros_(ss, ABAS.EQU);
    if (equipe.some(function (e) { return e.ativo === 'Sim' && normalizar_(e.nome) === normalizar_(nome); })) throw new Error('Já existe um acesso ativo para ' + nome + '. Se a chave se perdeu, use "Trocar a chave".');
    codigo = codigoLivre_(ss, equipe);
    gravarLinhas_(ss.getSheetByName(ABAS.EQU), ABAS.EQU, [{ codigo: codigo, nome: nome, papel: papel, ativo: 'Sim', criado: hoje_(), marca: marcaDaChave_(nova) }], desfazer);
  });
  return { chave: nova, codigo: codigo, nome: nome, url: urlApp_(), equipe: listaEquipe_(ss) };
}

/** Primeiro código da lista Coletor que ainda não é de ninguém e nunca foi usado; se acabarem, cria o seguinte. */
function codigoLivre_(ss, equipe) {
  var codigos = lerListas_(ss).Coletor || [], usados = {};
  equipe.forEach(function (e) { usados[e.codigo] = 1; });
  lerRegistros_(ss, ABAS.PAR).forEach(function (p) { usados[p.avaliador] = 1; });
  lerRegistros_(ss, ABAS.DOC).concat(lerRegistros_(ss, ABAS.BIB)).forEach(function (f) { usados[f.coletor] = 1; });
  var livre = codigos.filter(function (c) { return !usados[c]; })[0];
  if (livre) return livre;
  var n = 0;
  codigos.concat(Object.keys(usados)).forEach(function (c) { var m = /^C(\d+)$/.exec(c); if (m) n = Math.max(n, +m[1]); });
  var novo = 'C' + (n + 1 < 10 ? '0' : '') + (n + 1), lis = ss.getSheetByName(ABAS.LIS), col = lerCabecalho_(lis).indexOf('Coletor') + 1;
  garantirTamanho_(lis, codigos.length + 2, col);
  lis.getRange(codigos.length + 2, col, 1, 1).setValues([[novo]]);
  return novo;
}

/** acao: 'trocar' (chave nova; a antiga para de valer), 'desligar' ou 'religar'. O que a pessoa já fez continua guardado. */
function mudarPessoa(chave, codigo, acao) {
  exigirCoordenacao_(chave);
  if (quem_(chave).codigo === codigo && acao === 'desligar') throw new Error('Você não pode desligar o seu próprio acesso.');
  var ss = planilha_(), nova = acao === 'trocar' ? novaChave_() : '', nome = '';
  comTrava_(function (desfazer) {
    var sh = ss.getSheetByName(ABAS.EQU), linha = localizarLinha_(sh, ABAS.EQU, codigo);
    if (!linha) throw new Error('Pessoa não encontrada: ' + codigo);
    nome = String(lerRegistros_(ss, ABAS.EQU).filter(function (e) { return String(e.codigo) === codigo; })[0].nome);
    var mudar = acao === 'trocar' ? { marca: marcaDaChave_(nova), ativo: 'Sim' } : acao === 'desligar' ? { ativo: 'Não' } : acao === 'religar' ? { ativo: 'Sim' } : null;
    if (!mudar) throw new Error('Ação desconhecida.');
    regravarLinha_(sh, ABAS.EQU, linha, mudar, desfazer);
  });
  return { chave: nova, codigo: codigo, nome: nome, url: urlApp_(), equipe: listaEquipe_(ss) };
}

/** Endereço da página inicial, para as telas que ainda não têm a chave. */
function enderecoDoApp() { return urlApp_(); }

/**
 * ENVIO DE DOCUMENTOS
 * -------------------
 * A página Enviar.html lê o texto do arquivo no próprio computador da pessoa. Aqui o servidor compara
 * esse texto com o repositório e devolve sugestões: tipo, título, autoria, ano, tema, se parece pertinente
 * e se parece repetido. São regras simples (palavras e formatos), sem inteligência artificial.
 *
 * Nada entra sozinho: a pessoa confere, corrige e confirma. Depois:
 *   texto acadêmico   vai para a triagem, onde duas pessoas avaliam, como os trabalhos das bases
 *   documento         vai para a lista de fichas a preencher; com dúvida, vai para a coordenação decidir
 */

var DOCUMENTO = 'Documento';
var BASE_ENVIO = 'Envio direto';
var EXTENSOES = ['pdf', 'doc', 'docx', 'odt', 'rtf', 'txt', 'jpg', 'jpeg', 'png', 'xls', 'xlsx', 'csv', 'ppt', 'pptx'];

// Além dos termos da aba Protocolo: plurais, sinônimos da lei e inglês
var TERMOS_EXTRAS = {
  tema: ['abusos sexuais', 'violências sexuais', 'violência e exploração sexual', 'abuso e exploração sexual', 'abuso e a exploração sexual', 'estupro', 'crimes sexuais', 'dignidade sexual', 'pornografia infantil', 'sexual abuse', 'sexual violence', 'sexual exploitation', 'abuso sexual'],
  publico: ['menores de idade', 'infância', 'adolescência', 'juventude', 'children', 'child', 'adolescents', 'niños', 'niñas']
};

function getDadosEnvio(chave) {
  var eu = quem_(chave), ss = planilha_(), listas = lerListas_(ss);
  return { eu: eu, urlApp: urlApp_(), coletores: listas.Coletor || [], tiposDoc: listas.TipoDoc || [], tiposRef: listas.TipoRef || [],
    temas: lerTemas_(ss).map(function (t) { return t.tema; }), limiteMB: LIMITE_ARQUIVO_MB, extensoes: EXTENSOES };
}

// ---------------------------------------------------------------- leitura

function limpar_(s) { return String(s || '').replace(/\s+/g, ' ').trim(); }

/** Tipo de documento ou de referência pelo que está escrito no começo do texto. */
function adivinharTipo_(texto, nome) {
  var ini = texto.slice(0, 4000), topo = texto.slice(0, 1200), rot = limpar_(nome).replace(/[_\-.]+/g, ' ');
  var regras = [
    ['bib', 'Tese', /\btese\s+(apresentada|de\s+doutorado|submetida)|tese\s*\((doutorado|livre)/i, ini],
    ['bib', 'Dissertação', /disserta[çc][ãa]o\s+(apresentada|de\s+mestrado|submetida)|disserta[çc][ãa]o\s*\(mestrado/i, ini],
    ['bib', 'TCC/monografia', /trabalho\s+de\s+conclus[ãa]o\s+de\s+(curso|resid)|monografia\s+(apresentada|submetida)/i, ini],
    ['doc', 'Legislação', /^\s*(lei(\s+(complementar|municipal|estadual|federal|ordin[áa]ria))*\s+(n|de\s+\d)|c[óo]digo\s+penal|constitui[çc][ãa]o)/im, topo],
    ['doc', 'Decreto', /^\s*decreto(-lei)?(\s+(estadual|municipal|federal|legislativo))?\s+(n|de\s+\d)/im, topo],
    ['doc', 'Portaria', /^\s*portaria\b/im, topo],
    ['doc', 'Resolução', /^\s*resolu[çc][ãa]o\b/im, topo],
    ['doc', 'Boletim epidemiológico', /boletim\s+epidemiol[óo]gico/i, topo],
    ['doc', 'Nota técnica', /^\s*nota\s+(t[ée]cnica|informativa)/im, topo],
    ['doc', 'Ata de reunião', /^\s*ata\s+(da|de|n)/im, topo],
    ['doc', 'Correspondência/ofício', /^\s*(of[íi]cio|memorando)\b/im, topo],
    ['bib', 'Artigo', /\b(issn|doi\.org|doi:)|\b(resumo|abstract|resumen)\b[\s\S]{0,4000}\b(palavras[- ]chave|descritores|keywords)/i, ini],
    ['doc', 'Plano/Política', /\bplano\s+(nacional|estadual|municipal|decenal|de\s+a[çc][ãa]o)|pol[íi]tica\s+(nacional|estadual|municipal)/i, topo],
    ['doc', 'Relatório técnico ou de gestão', /\brelat[óo]rio\b/i, topo],
    ['doc', 'Material de campanha', /\b(cartilha|campanha|folder|panfleto|faça\s+bonito)\b/i, topo]
  ];
  for (var i = 0; i < regras.length; i++) if (regras[i][2].test(regras[i][3])) return { fonte: regras[i][0], tipo: regras[i][1] };
  // Sem pista no texto (digitalizado, foto): tenta o nome do arquivo
  for (i = 0; i < regras.length; i++) if (regras[i][1] !== 'Artigo' && normalizar_(rot).indexOf(normalizar_(regras[i][1].split('/')[0]).trimEnd()) !== -1) return { fonte: regras[i][0], tipo: regras[i][1] };
  if (/^\s*lei\b/i.test(rot)) return { fonte: 'doc', tipo: 'Legislação' };
  return { fonte: '', tipo: '' };
}

var MESES_ = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];

/** Título de lei, decreto, portaria ou resolução: "Lei nº 13.431, de 4 de abril de 2017". */
function atoNormativo_(texto) {
  var m = /^\s*((?:lei|decreto|portaria|resolu[çc][ãa]o)[^\n]{0,80}?)\s*n\s*[.ºo°ª]*\s*([\d.]+(?:[\/-]\d{2,4})?)\s*[,\-–]?\s*(?:de\s+)?(\d{1,2})[ºo°]?\s*(?:de\s+|\/)([a-zç]+|\d{1,2})\s*(?:de\s+|\/)(\d{4})/im.exec(texto.slice(0, 1500));
  if (!m) return null;
  var mes = /^\d/.test(m[4]) ? MESES_[+m[4] - 1] : m[4].toLowerCase(), especie = limpar_(m[1]).toLowerCase();
  if (!mes) return null;
  var resto = texto.slice(m.index + m[0].length, m.index + m[0].length + 900).replace(/^[\s.;,–-]+/, '');
  var ementa = limpar_(resto.split(/\n\s*\n|\bO PRESIDENTE\b|\bA PRESIDENT|\bO GOVERNADOR|\bA GOVERNADORA|\bO PREFEITO|\bO MINISTRO|\bA MINISTRA|\bO CONSELHO|\bO PLEN/)[0]).slice(0, 500);
  return { titulo: especie.charAt(0).toUpperCase() + especie.slice(1) + ' nº ' + m[2] + ', de ' + (+m[3]) + ' de ' + mes + ' de ' + m[5], ano: m[5], ementa: ementa };
}

function adivinharAno_(texto, nome) {
  var atual = Number(hoje_().slice(0, 4)), ok = function (a) { return +a >= 1900 && +a <= atual; }, m;
  var topo = texto.slice(0, 3000), re = /(?:recife|pernambuco|bras[íi]lia|caruaru|olinda|petrolina)[^\n\d]{0,20}\n?\s*((?:19|20)\d{2})\b/ig;
  while ((m = re.exec(topo))) if (ok(m[1])) return m[1];
  var conta = {}; (texto.slice(0, 6000).match(/\b(?:19|20)\d{2}\b/g) || []).filter(ok).forEach(function (a) { conta[a] = (conta[a] || 0) + 1; });
  var anos = Object.keys(conta).sort(function (a, b) { return conta[b] - conta[a] || b - a; });
  if (anos.length) return anos[0];
  m = /(?:19|20)\d{2}/.exec(nome); return m && ok(m[0]) ? m[0] : '';
}

/** Órgão que assina, quando aparece por extenso no começo. */
function adivinharOrgao_(texto) {
  var m = /((?:secretaria|minist[ée]rio|prefeitura|conselho|tribunal|assembleia|c[âa]mara municipal|defensoria|governo do estado|governo de)[^\n.;:]{4,90})/i.exec(texto.slice(0, 1500));
  if (m) { var s = limpar_(m[1]); return s === s.toUpperCase() ? s.toLowerCase().replace(/(^|\s)([a-zà-ú])(?=[a-zà-ú]{3,})/g, function (_, a, b) { return a + b.toUpperCase(); }) : s; }
  return /presid[êe]ncia da rep[úu]blica|congresso nacional/i.test(texto.slice(0, 1500)) ? 'Brasil' : '';
}

function trechoEntre_(texto, inicio, fim, max) {
  var m = inicio.exec(texto); if (!m) return '';
  var r = texto.slice(m.index + m[0].length, m.index + m[0].length + max * 2), f = fim.exec(r);
  return f && f.index > 80 ? limpar_(r.slice(0, f.index)).slice(0, max) : '';
}

/** Quantas vezes os termos aparecem. Palavras separadas por dois espaços, para dois termos vizinhos contarem os dois. */
function contarTermos_(plano, termos) {
  var visto = {}, n = 0;
  termos.map(function (t) { return ' ' + normalizar_(t).trim().replace(/ /g, '  ') + ' '; }).filter(function (t) { return t.trim() && !visto[t] && (visto[t] = 1); })
    .sort(function (a, b) { return b.length - a.length; })
    .forEach(function (t) { var p = plano.split(t); n += p.length - 1; plano = p.join(' # '); });
  return n;
}

/** Fala do tema? Fala de crianças ou adolescentes? Cita Pernambuco? */
function pertinencia_(ss, texto) {
  var sh = ss.getSheetByName(ABAS.PRO), pro = {}, plano = normalizar_(texto).replace(/ /g, '  ');
  (sh ? sh.getDataRange().getValues().slice(1) : PROTOCOLO_PADRAO).forEach(function (l) { pro[String(l[0]).trim()] = String(l[1]).split(';'); });
  var conta = function (l) { return contarTermos_(plano, l); };
  var tema = conta((pro['Termos do tema'] || []).concat(TERMOS_EXTRAS.tema)), publico = conta((pro['Termos do público'] || []).concat(TERMOS_EXTRAS.publico)), lugar = conta(pro['Termos do território'] || ['Pernambuco']);
  var nivel = tema >= 3 && publico >= 3 ? 'sim' : tema && publico ? 'talvez' : 'nao';
  return { nivel: nivel, tema: tema, publico: publico, lugar: lugar };
}

// ---------------------------------------------------------------- repetidos

function palavrasDe_(s) { var o = {}; normalizar_(s).trim().split(' ').forEach(function (w) { if (w.length > 2) o[w] = 1; }); return Object.keys(o); }

function parecidos_(ss, d) {
  var regs = lerRegistros_(ss, ABAS.REG), fontes = lerRegistros_(ss, ABAS.DOC).concat(lerRegistros_(ss, ABAS.BIB)), doi = String(d.doi || '').toLowerCase();
  var alvo = palavrasDe_(d.titulo), saida = [];
  var ver = function (x, ehReg) {
    var porque = '', b = palavrasDe_(x.titulo);
    if (d.hash && x.hash === d.hash) porque = 'É o mesmo arquivo';
    else if (doi && String(x.doi || '').toLowerCase().indexOf(doi) !== -1) porque = 'Tem o mesmo DOI';
    else if (alvo.length >= 3 && b.length >= 3) {
      var comuns = alvo.filter(function (w) { return b.indexOf(w) !== -1; }).length;
      if (comuns / (alvo.length + b.length - comuns) >= 0.75) porque = 'O título é igual ou quase igual';
    }
    if (porque) saida.push({ id: String(x.id), titulo: String(x.titulo), ano: String(x.ano || x.dataDoc || '').slice(0, 4), porque: porque, podeAnexar: ehReg && !x.arquivo && !x.idFonte, identico: porque === 'É o mesmo arquivo' });
  };
  regs.forEach(function (r) { ver(r, true); });
  var comFicha = {}; regs.forEach(function (r) { if (r.idFonte) comFicha[r.idFonte] = 1; });
  fontes.forEach(function (f) { if (!comFicha[f.id]) ver(f, false); });
  return saida.sort(function (a, b) { return b.identico - a.identico; }).slice(0, 3);
}

/** Recebe o texto já lido no navegador e devolve as sugestões. Não grava nada. */
function analisarDocumento(chave, d) {
  verificarChave_(chave);
  var ss = planilha_(), texto = String(d.texto || '').slice(0, 400000), nome = String(d.nome || ''), listas = lerListas_(ss);
  var nomeLimpo = limpar_(nome.replace(/\.[a-z0-9]{2,5}$/i, '').replace(/[_]+/g, ' '));
  var tipo = adivinharTipo_(texto, nome), ato = tipo.fonte === 'doc' ? atoNormativo_(texto) : null;
  if ((listas[tipo.fonte === 'bib' ? 'TipoRef' : 'TipoDoc'] || []).indexOf(tipo.tipo) === -1) tipo.tipo = '';
  var doi = (/\b10\.\d{4,9}\/[^\s"<>]+[^\s"<>.,;)\]]/.exec(texto.slice(0, 5000)) || [''])[0];
  var resumo = ato ? ato.ementa : trechoEntre_(texto.slice(0, 60000), /(^|\n)\s*resumo\s*[:.\n–-]/i, /(palavras[- ]chave|descritores|unitermos|\babstract\b|\n\s*introdu[çc][ãa]o)/i, 3000);
  var palavras = limpar_((/(?:palavras[- ]chave|descritores)\s*[:.–-]\s*([^\n]{5,250}(?:\n[^\n]{0,60})?)/i.exec(texto.slice(0, 60000)) || ['', ''])[1].split(/abstract/i)[0]).replace(/\.\s+(?=[A-ZÀ-Ú])/g, '; ').replace(/\.$/, '');
  var titulo = ato ? ato.titulo : limpar_(d.tituloVisual) || limpar_(d.tituloMeta) || nomeLimpo;
  var r = { fonte: tipo.fonte, tipo: tipo.tipo, titulo: titulo.slice(0, 400), autoria: tipo.fonte === 'doc' ? adivinharOrgao_(texto) : '', ano: ato ? ato.ano : adivinharAno_(texto, nome),
    veiculo: '', doi: doi, resumo: resumo, palavras: palavras, daCrossref: false };
  if (ato && tipo.tipo === 'Legislação' && !r.autoria) r.autoria = 'Brasil';
  // Com DOI, os dados oficiais da obra valem mais do que a leitura do arquivo
  if (doi && tipo.fonte !== 'doc') {
    try {
      var o = buscarDoi(chave, doi);
      ['titulo', 'autoria', 'ano', 'veiculo', 'tipo'].forEach(function (k) { if (o[k]) r[k] = o[k]; });
      r.fonte = 'bib'; r.daCrossref = true;
    } catch (e) { /* sem resposta: fica o que foi lido no arquivo */ }
  }
  r.pertinencia = pertinencia_(ss, [r.titulo, texto].join('\n'));
  if (r.fonte === 'bib' && r.pertinencia.nivel === 'sim' && !r.pertinencia.lugar) r.pertinencia.nivel = 'talvez'; // estudo que não cita Pernambuco pede leitura
  var sug = sugerirTema_({ titulo: r.titulo, palavras: r.palavras, resumo: r.fonte === 'bib' && r.resumo ? r.resumo : r.resumo + ' ' + texto.slice(0, 6000) }, lerTemas_(ss));
  r.tema = sug ? sug.tema : ''; r.termosTema = sug ? sug.termos.map(function (t) { return t.replace(/\*/g, '…'); }) : [];
  r.repetidos = parecidos_(ss, { titulo: r.titulo, doi: r.doi, hash: String(d.hash || '') });
  return r;
}

// ---------------------------------------------------------------- gravação

function marcaDoArquivo_(base64) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.base64Decode(base64)).map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

/** Uma só linha na aba Buscas representa os envios diretos: toda referência precisa dizer de onde veio. */
function buscaDosEnvios_(ss, desfazer) {
  var achada = lerRegistros_(ss, ABAS.BUS).filter(function (b) { return b.string === BASE_ENVIO; })[0];
  if (achada) return String(achada.id);
  var sh = ss.getSheetByName(ABAS.BUS), id = proximoId_(sh, ABAS.BUS).id, coletor = (lerListas_(ss).Coletor || [''])[0];
  gravarLinhas_(sh, ABAS.BUS, [{ id: id, base: 'Outra', dataBusca: hoje_(), coletor: coletor, string: BASE_ENVIO, nResultados: 0, obs: 'Criada pela ferramenta. Reúne os arquivos enviados pela equipe, fora das buscas em bases.' }], desfazer);
  return id;
}

/**
 * Guarda o arquivo e cria o registro.
 * d: {fonte: 'doc'|'bib', campos, duvida, nota, arquivo: {nome, tipo, base64}, anexarA, confirmaSigilo, coletor}
 */
function enviarDocumento(chave, d) {
  var eu = quem_(chave), ss = planilha_(), c = d.campos || {}, a = d.arquivo || {}, listas = lerListas_(ss);
  exigirSigilo_(d);
  var quem = eu.codigo || (d.coletor || eu.papel !== 'coordenacao' ? exigirAvaliador_(ss, d.coletor) : PAPEIS.coordenacao);
  var ext = (/\.([a-z0-9]{2,5})$/i.exec(a.nome || '') || ['', ''])[1].toLowerCase(), doc = d.fonte === 'doc', nota = limpar_(d.nota), erros = [];
  if (!a.base64) erros.push('O arquivo não chegou. Escolha de novo.');
  if (EXTENSOES.indexOf(ext) === -1) erros.push('Este tipo de arquivo não é aceito.');
  if (String(a.base64 || '').length * 0.75 / 1048576 > LIMITE_ARQUIVO_MB) erros.push('O arquivo passa de ' + LIMITE_ARQUIVO_MB + ' MB.');
  if (!d.anexarA) {
    if (['doc', 'bib'].indexOf(d.fonte) === -1) erros.push('Diga se é um documento ou um texto acadêmico.');
    else if ((listas[doc ? 'TipoDoc' : 'TipoRef'] || []).indexOf(c.tipo) === -1) erros.push('Escolha o tipo.');
    if (limpar_(c.titulo).length < 5) erros.push('Escreva o título.');
    if (!limpar_(c.autoria)) erros.push(doc ? 'Escreva o órgão ou a instituição que assina.' : 'Escreva a autoria.');
    if (!/^\d{4}$/.test(String(c.ano || '')) || !anoPlausivel_(c.ano)) erros.push('Escreva o ano com quatro números.');
    if (doc && !d.duvida && !lerTemas_(ss).some(function (t) { return t.tema === c.tema; })) erros.push('Escolha o tema.');
    if (d.duvida && !nota) erros.push('Escreva em uma frase qual é a dúvida.');
  }
  if (erros.length) throw erroValidacao_(erros);

  var hash = marcaDoArquivo_(a.base64), criado = null, saida = null;
  try {
    saida = comTrava_(function (desfazer) {
      var sh = ss.getSheetByName(ABAS.REG), regs = lerRegistros_(ss, ABAS.REG);
      var igual = regs.filter(function (r) { return r.hash === hash; })[0];
      if (igual) throw new Error('Este mesmo arquivo já está no repositório: ' + igual.id + ', ' + igual.titulo + '.');
      if (d.anexarA) {
        var alvo = regs.filter(function (r) { return r.id === d.anexarA; })[0];
        if (!alvo) throw new Error('Trabalho não encontrado: ' + d.anexarA);
        if (alvo.arquivo) throw new Error(alvo.id + ' já tem um arquivo.');
        criado = salvarArquivo_('Enviados', alvo.id, alvo.titulo, a);
        regravarLinha_(sh, ABAS.REG, localizarLinha_(sh, ABAS.REG, alvo.id), { arquivo: criado.getUrl(), hash: hash, enviadoPor: quem }, desfazer);
        return { id: alvo.id, titulo: String(alvo.titulo), destino: 'anexado' };
      }
      var id = proximoId_(sh, ABAS.REG).id;
      var reg = { id: id, titulo: limpar_(c.titulo), autoria: limpar_(c.autoria), ano: String(c.ano), tipo: c.tipo, veiculo: doc ? '' : limpar_(c.veiculo), doi: limpar_(c.doi), url: /^https?:\/\/\S+$/i.test(limpar_(c.url)) ? limpar_(c.url) : '',
        resumo: String(c.resumo || '').trim().slice(0, 8000), palavras: limpar_(c.palavras), bases: BASE_ENVIO, idBusca: buscaDosEnvios_(ss, desfazer), nivel: NIVEL_PE,
        citaPE: d.citaPE ? 'Sim' : 'Não', dataCarga: hoje_(), categoria: doc ? DOCUMENTO : 'Bibliografia', hash: hash, enviadoPor: quem, municipios: limpar_(c.municipios) };
      if (doc && !d.duvida) { reg.decisaoFinal = 'Incluir'; reg.temaFinal = c.tema; reg.decididoPor = quem; reg.dataDecisao = hoje_(); }
      reg.notaFinal = nota;
      reg.situacao = situacao_(reg, [], false);
      criado = salvarArquivo_('Enviados', id, reg.titulo, a);
      reg.arquivo = criado.getUrl();
      gravarLinhas_(sh, ABAS.REG, [reg], desfazer);
      marcarUsados_(ABAS.REG, [id]); marcarUsados_(ABAS.BUS, [reg.idBusca]);
      return { id: id, titulo: reg.titulo, destino: !doc ? 'triagem' : d.duvida ? 'coordenacao' : 'ficha' };
    });
  } catch (e) {
    if (criado) { try { criado.setTrashed(true); } catch (e2) {} }
    throw e;
  }
  return saida;
}

/**
 * Entrega o arquivo a quem tem chave. A pasta do Drive continua fechada: ninguém precisa de acesso a ela.
 * Só devolve arquivos que estão dentro da pasta do repositório.
 */
function getArquivo(chave, id) {
  verificarChave_(chave);
  var ss = planilha_(); id = String(id || '');
  var x = lerRegistros_(ss, ABAS.REG).concat(lerRegistros_(ss, ABAS.DOC), lerRegistros_(ss, ABAS.BIB)).filter(function (r) { return String(r.id) === id; })[0];
  var m = x && /\/d\/([\w-]+)|[?&]id=([\w-]+)/.exec(String(x.arquivo || ''));
  if (!m) throw new Error('Não há arquivo guardado para ' + id + '.');
  var f = DriveApp.getFileById(m[1] || m[2]), raiz = props_().getProperty('PASTA_ID'), dentro = false, pais = f.getParents();
  while (pais.hasNext() && !dentro) {
    var p = pais.next(); if (p.getId() === raiz) dentro = true;
    else { var avos = p.getParents(); while (avos.hasNext()) if (avos.next().getId() === raiz) dentro = true; }
  }
  if (!dentro) throw new Error('Este arquivo está fora da pasta do repositório. Peça à coordenação.');
  var b = f.getBlob();
  return { nome: f.getName(), tipo: b.getContentType(), base64: Utilities.base64Encode(b.getBytes()) };
}

/**
 * LEVANTAMENTO NAS BASES
 * ----------------------
 * A coordenação define termos, período e alcance na página Buscar.html e a ferramenta pergunta às bases
 * abertas: OpenAlex, BDTD e PubMed. As demais (SciELO, LILACS/BVS, Scopus, Web of Science) não aceitam
 * busca por programa ou exigem assinatura: a pessoa exporta o arquivo no site e a página lê.
 *
 * O Google encerra qualquer execução em 6 minutos. Por isso a página pede uma folha de resultados por vez
 * (paginaDaBusca) e junta tudo no navegador. Nada é gravado até a coordenação conferir e enviar.
 * Uma busca nova só acrescenta: trabalhos já registrados, avaliações e fichas nunca são alterados.
 *
 * As regras de leitura e de repetidos são as mesmas de coletor.py.
 */

var NIVEL_BR = 'Brasil (amostra)';
var INDEFINIDO = 'Outro (especificar)';
var BASES_ABERTAS = ['OpenAlex', 'BDTD', 'PubMed'];
var MAX_ENVIO_BUSCA = 1000;

function lerProtocolo_(ss) {
  var sh = ss.getSheetByName(ABAS.PRO), p = {};
  (sh ? sh.getDataRange().getValues().slice(1) : PROTOCOLO_PADRAO).forEach(function (l) { if (String(l[0]).trim()) p[String(l[0]).trim()] = String(celulaParaTexto_(l[1])).trim(); });
  return p;
}

function listaDeTermos_(t) {
  var visto = {};
  return (Array.isArray(t) ? t : String(t || '').split(/[;\n]/)).map(function (x) { return String(x).replace(/["“”,|:()\[\]\\]+/g, ' ').replace(/\s+/g, ' ').trim(); })
    .filter(function (x) { var k = x.toLowerCase(); if (!x || visto[k]) return false; return (visto[k] = true); });
}

function getDadosBusca(chave) {
  exigirCoordenacao_(chave);
  var ss = planilha_(), p = lerProtocolo_(ss), regs = lerRegistros_(ss, ABAS.REG), vindos = {};
  regs.forEach(function (r) { String(r.idBusca || '').split(';').forEach(function (b) { b = b.trim(); if (b) vindos[b] = (vindos[b] || 0) + 1; }); });
  return {
    eu: quem_(chave), urlApp: urlApp_(), total: regs.length, aprovado: normalizar_(p['Situação do protocolo']).trim() === 'aprovado',
    bases: BASES_ABERTAS, outrasBases: (lerListas_(ss).Base || []).filter(function (b) { return BASES_ABERTAS.indexOf(b) === -1; }),
    amostra: Number(p['Amostra nacional']) || 100, temChave: !!props_().getProperty('CHAVE_OPENALEX'), maximo: MAX_ENVIO_BUSCA,
    padrao: { tema: listaDeTermos_(p['Termos do tema']), publico: listaDeTermos_(p['Termos do público']), territorio: listaDeTermos_(p['Termos do território']),
      anoIni: p['Ano inicial'] || '', anoFim: p['Ano final'] || '', pubmed: p['Termos do PubMed'] || '', nivel: 'PE' },
    historico: lerRegistros_(ss, ABAS.BUS).filter(function (b) { return b.string !== BASE_ENVIO; }).map(function (b) {
      return { id: String(b.id), base: String(b.base), data: String(b.dataBusca), coletor: String(b.coletor), string: String(b.string), filtros: String(b.filtros || ''), n: Number(b.nResultados) || 0, vieram: vindos[b.id] || 0, obs: String(b.obs || '') };
    }).reverse()
  };
}

/** Chave gratuita do OpenAlex. Fica nas propriedades do projeto, não na planilha. Vazio apaga. */
function guardarChaveOpenAlex(chave, valor) {
  exigirCoordenacao_(chave);
  valor = String(valor || '').trim();
  if (valor && !/^[\w-]{10,100}$/.test(valor)) throw new Error('Isso não parece uma chave do OpenAlex. Copie de novo, sem espaços.');
  if (valor) props_().setProperty('CHAVE_OPENALEX', valor); else props_().deleteProperty('CHAVE_OPENALEX');
  return !!valor;
}

// ---------------------------------------------------------------- parâmetros

function conferirParametros_(par) {
  par = par || {};
  var p = { tema: listaDeTermos_(par.tema), publico: listaDeTermos_(par.publico), territorio: listaDeTermos_(par.territorio), pubmed: String(par.pubmed || '').trim(), nivel: par.nivel === 'BR' ? 'BR' : 'PE' }, erros = [];
  if (!p.tema.length) erros.push('Escreva ao menos um termo do tema.');
  if (!p.publico.length) erros.push('Escreva ao menos um termo do público.');
  if (p.nivel === 'PE' && !p.territorio.length) erros.push('Escreva ao menos um lugar, ou mude o alcance para Brasil.');
  ['anoIni', 'anoFim'].forEach(function (k) { p[k] = String(par[k] || '').trim(); if (p[k] && !/^(19|20)\d{2}$/.test(p[k])) erros.push('Escreva o ano com quatro números, como 2015.'); });
  if (!erros.length && p.anoIni && p.anoFim && p.anoIni > p.anoFim) erros.push('O ano inicial vem depois do ano final.');
  if (erros.length) throw erroValidacao_(erros);
  return p;
}

function grupoOu_(l) { return '(' + l.map(function (t) { return / /.test(t) ? '"' + t + '"' : t; }).join(' OR ') + ')'; }

function expressao_(base, p) {
  if (base !== 'PubMed') return [p.tema, p.publico].concat(p.nivel === 'PE' ? [p.territorio] : []).map(grupoOu_).join(' AND ');
  if (!p.pubmed) throw new Error('Faltam os termos em inglês do PubMed. Estão em "Opções avançadas".');
  return p.pubmed + ' AND (' + (p.nivel === 'PE' ? p.territorio.map(function (t) { return '"' + t + '"[tiab]'; }).join(' OR ') : 'Brazil*[tiab] OR Brazil[mh]') + ')' +
    (p.anoIni || p.anoFim ? ' AND ' + (p.anoIni || 1800) + ':' + (p.anoFim || 3000) + '[dp]' : '');
}

function filtrosDa_(base, p) { var n = base === 'BDTD' ? partesBdtd_(p).length : 1; return periodoTexto_(p) + (n > 1 ? '. Feita em ' + n + ' partes, pelo limite de termos da base' : ''); }

function periodoTexto_(p) { return p.anoIni || p.anoFim ? 'Anos: ' + (p.anoIni || 'início') + ' a ' + (p.anoFim || 'hoje') : 'Sem limite de período'; }

// ---------------------------------------------------------------- conversa com as bases

/** Lê um endereço, esperando mais a cada recusa temporária. Bloqueios não são contornados. */
function lerDaBase_(base, url) {
  var codigo = 0;
  for (var i = 0; i < 4; i++) {
    if (i) Utilities.sleep(2000 * i);
    var r;
    try { r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'coletor-bibliografico/1.0' } }); } catch (e) { codigo = 0; continue; }
    codigo = r.getResponseCode();
    if (codigo === 200) return r.getContentText('UTF-8');
    if ([429, 500, 502, 503, 504].indexOf(codigo) === -1) break;
  }
  if (base === 'OpenAlex' && [401, 403, 409, 429].indexOf(codigo) !== -1) throw new Error('O OpenAlex atingiu o limite de consultas de hoje. Cadastre a chave gratuita em "Opções avançadas" ou tente amanhã.');
  throw new Error(codigo ? base + ' respondeu com erro ' + codigo + '. Tente de novo mais tarde.' : base + ' não respondeu. Tente de novo em alguns minutos.');
}

function consulta_(o) { return Object.keys(o).map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(o[k]); }).join('&'); }

/**
 * Uma folha de resultados. passo: null para só contar; {i: 0, p: 1} para começar a ler; depois, o `proximo` devolvido.
 * A BDTD repete itens entre as folhas. A página diz em passo.unicos quantos já tem; se faltar, `proximo` percorre ano a ano.
 */
function paginaDaBusca(chave, base, par, passo) {
  exigirCoordenacao_(chave);
  if (BASES_ABERTAS.indexOf(base) === -1) throw new Error('Base desconhecida.');
  var p = conferirParametros_(par), s = expressao_(base, p), r = { OpenAlex: folhaOpenAlex_, BDTD: folhaBdtd_, PubMed: folhaPubmed_ }[base](p, s, passo);
  r.string = s; r.filtros = filtrosDa_(base, p);
  return r;
}

function limparTexto_(t) {
  return String(t || '').replace(/<[^>]+>/g, ' ').replace(/&(amp|lt|gt|quot|apos|nbsp|#\d+);/g, function (_, e) { return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' }[e] || String.fromCharCode(+e.slice(1)); }).replace(/\s+/g, ' ').trim();
}

function nomeAbnt_(nome) {
  nome = limparTexto_(nome);
  if (nome.indexOf(',') !== -1) { var q = nome.split(','), s = q.shift().trim().toUpperCase(), r = q.join(',').trim(); return r ? s + ', ' + r : s; }
  var p = nome.split(' '); if (p.length < 2) return nome.toUpperCase();
  var n = /^(filho|j[úu]nior|neto|sobrinho|segundo)$/i.test(p[p.length - 1].replace(/\./g, '')) && p.length > 2 ? 2 : 1;
  return p.slice(-n).join(' ').toUpperCase() + ', ' + p.slice(0, -n).join(' ');
}

function idiomaDe_(c) { return { pt: 'Português', po: 'Português', es: 'Espanhol', sp: 'Espanhol', en: 'Inglês', in: 'Inglês' }[String(c || '').toLowerCase().slice(0, 2)] || ''; }

function trabalho_(base, o) {
  var r = { base: base };
  ['titulo', 'autoria', 'ano', 'tipo', 'veiculo', 'idioma', 'doi', 'url', 'resumo', 'palavras'].forEach(function (k) { r[k] = limparTexto_(o[k]).replace(/^[=+@]+\s*/, ''); }); // sem "=" no começo: o Sheets leria como fórmula
  r.doi = (/10\.\d{4,9}\/\S+/.exec(r.doi) || [''])[0].toLowerCase().replace(/[.,;)]+$/, '');
  r.ano = (/\b(1[89]|20)\d\d\b/.exec(r.ano) || [''])[0];
  r.resumo = r.resumo.slice(0, 12000);
  if (!/^https?:\/\/\S+$/i.test(r.url)) r.url = '';
  return r;
}

function teseOuDissertacao_(t) { t = normalizar_(t); return /(esta|desta|nesta|presente) tese /.test(t) ? 'Tese' : /(esta|desta|nesta|presente) dissertacao /.test(t) ? 'Dissertação' : INDEFINIDO; }

function folhaOpenAlex_(p, s, passo) {
  var f = 'title_and_abstract.search:' + s + (p.anoIni ? ',from_publication_date:' + p.anoIni + '-01-01' : '') + (p.anoFim ? ',to_publication_date:' + p.anoFim + '-12-31' : '');
  var q = { filter: f, sort: 'publication_date:desc', 'per-page': passo ? 100 : 1, page: passo ? passo.p : 1, select: passo ? 'id,doi,title,publication_year,language,type,abstract_inverted_index,authorships,primary_location' : 'id' };
  var k = props_().getProperty('CHAVE_OPENALEX'); if (k) q.api_key = k;
  var d = JSON.parse(lerDaBase_('OpenAlex', 'https://api.openalex.org/works?' + consulta_(q))), total = d.meta.count;
  if (!passo) return { total: total, registros: [], proximo: null };
  var tipos = { article: 'Artigo', review: 'Artigo', book: 'Livro', 'book-chapter': 'Capítulo de livro', 'conference-paper': 'Trabalho em anais', report: 'Relatório de pesquisa' };
  var rs = d.results.map(function (w) {
    var pos = [], ix = w.abstract_inverted_index || {}, aut = w.authorships || [], fonte = ((w.primary_location || {}).source || {}).display_name || '', inst = '';
    Object.keys(ix).forEach(function (t) { ix[t].forEach(function (i) { pos[i] = t; }); });
    aut.some(function (a) { return (a.institutions || []).some(function (i) { return (inst = i.display_name || ''); }); });
    var resumo = pos.filter(function (x) { return x !== undefined; }).join(' '), grau = w.type === 'dissertation';
    return trabalho_('OpenAlex', { titulo: w.title, autoria: aut.map(function (a) { return a.author && a.author.display_name ? nomeAbnt_(a.author.display_name) : ''; }).filter(String).join('; '), ano: w.publication_year,
      tipo: grau ? teseOuDissertacao_(w.title + ' ' + resumo) : tipos[w.type] || INDEFINIDO, veiculo: grau ? inst || fonte : fonte, idioma: idiomaDe_(w.language), doi: w.doi, url: w.doi || w.id, resumo: resumo });
  });
  // A paginação simples do OpenAlex vai até 10 mil resultados
  return { total: total, registros: rs, proximo: rs.length && passo.p * 100 < Math.min(total, 10000) ? { i: 0, p: passo.p + 1 } : null };
}

function faixasBdtd_(p) {
  var de = Number(p.anoIni) || 1900, ate = Number(p.anoFim) || Number(hoje_().slice(0, 4)) + 1, f = [];
  if (de <= 2004) f.push([de, Math.min(2004, ate)]);
  for (var a = Math.max(2005, de); a <= ate; a++) f.push([a, a]);
  return f;
}

/**
 * A BDTD recusa expressões com mais de 13 termos. Ela já junta singular e plural, então os plurais saem;
 * se ainda sobrar, a busca é feita em partes e a página junta os resultados.
 */
var MAX_TERMOS_BDTD = 13;
function partesBdtd_(p) {
  var raiz = function (t) { return normalizar_(t).trim().split(' ').map(function (w) { return w.length > 4 ? w.replace(/s$/, '') : w; }).join(' '); };
  var enxugar = function (l) { var v = {}; return l.filter(function (t) { var r = raiz(t); if (v[r]) return false; return (v[r] = true); }); };
  var dividir = function (l) {
    if (l[0].length + l[1].length + l[2].length <= MAX_TERMOS_BDTD) return [l];
    var k = l[0].length >= l[1].length && l[0].length >= l[2].length ? 0 : l[1].length >= l[2].length ? 1 : 2, meio = Math.ceil(l[k].length / 2);
    return [l[k].slice(0, meio), l[k].slice(meio)].reduce(function (a, x) { var c = l.slice(); c[k] = x; return a.concat(dividir(c)); }, []);
  };
  return dividir([enxugar(p.tema), enxugar(p.publico), p.nivel === 'PE' ? enxugar(p.territorio) : []]).map(function (l) { return l.filter(function (x) { return x.length; }).map(grupoOu_).join(' AND '); });
}

function folhaBdtd_(p, s, passo) {
  var partes = partesBdtd_(p), e = passo && passo.e || 0;
  if (!passo) return { total: partes.reduce(function (n, x) { return n + lerFolhaBdtd_(p, x, null).total; }, 0), aproximado: partes.length > 1, registros: [], proximo: null };
  var r = lerFolhaBdtd_(p, partes[e], passo);
  if (r.proximo) r.proximo.e = e;
  r.outraParte = e + 1 < partes.length ? { e: e + 1, i: 0, p: 1 } : null; // vem depois de esgotar esta parte
  return r;
}

function lerFolhaBdtd_(p, s, passo) {
  var faixas = faixasBdtd_(p), i = passo ? passo.i : 0, faixa = i ? faixas[i - 1] : p.anoIni || p.anoFim ? [p.anoIni || '*', p.anoFim || '*'] : null;
  var u = 'https://bdtd.ibict.br/vufind/api/v1/search?' + consulta_({ type: 'AllFields', lookfor: s, limit: passo ? 100 : 0, page: passo ? passo.p : 1, sort: 'title' });
  if (faixa) u += '&' + consulta_({ 'filter[]': 'publishDate:[' + faixa[0] + ' TO ' + faixa[1] + ']' });
  if (passo) u += ['id', 'title', 'authors', 'formats', 'languages', 'publicationDates', 'institutions', 'subjects', 'summary'].map(function (c) { return '&' + consulta_({ 'field[]': c }); }).join('');
  var d = JSON.parse(lerDaBase_('BDTD', u)), nomes = function (x) { return Array.isArray(x) ? x : Object.keys(x || {}); }, valores = function (x) { return Array.isArray(x) ? x : x && typeof x === 'object' ? Object.keys(x).map(function (k) { return x[k]; }) : x ? [x] : []; };
  if (!passo) return { total: d.resultCount, registros: [], proximo: null };
  var rs = (d.records || []).map(function (w) {
    var a = w.authors || {}, f = valores(w.formats)[0];
    return trabalho_('BDTD', { titulo: w.title, autoria: nomes(a.primary).concat(nomes(a.corporate)).map(nomeAbnt_).join('; '), ano: valores(w.publicationDates).join(' '), tipo: { masterThesis: 'Dissertação', doctoralThesis: 'Tese' }[f] || INDEFINIDO,
      veiculo: valores(w.institutions).join('; '), idioma: idiomaDe_(valores(w.languages)[0]), url: 'https://bdtd.ibict.br/vufind/Record/' + encodeURIComponent(w.id), resumo: valores(w.summary).join(' '),
      palavras: valores(w.subjects).map(function (x) { return valores(x).join(' '); }).filter(function (x) { return x.indexOf('::') === -1 && !/CNPQ|NÃO INFORMADO/i.test(x); }).join('; ') });
  });
  var prox = passo.p * 100 < d.resultCount ? { i: i, p: passo.p + 1 } : i < faixas.length ? { i: i + 1, p: 1, seFaltar: true } : null;
  return { total: i ? null : d.resultCount, registros: rs, proximo: prox };
}

function folhaPubmed_(p, s, passo) {
  var raiz = 'https://eutils.ncbi.nlm.nih.gov/entrez/eutils/', ini = passo ? (passo.p - 1) * 100 : 0;
  var d = JSON.parse(lerDaBase_('PubMed', raiz + 'esearch.fcgi?' + consulta_({ db: 'pubmed', retmode: 'json', retstart: ini, retmax: passo ? 100 : 0, term: s }))).esearchresult;
  if (d.ERROR || d.count === undefined) throw new Error('O PubMed não entendeu os termos em inglês. Confira em "Opções avançadas".');
  var total = Number(d.count), ids = d.idlist || [];
  if (!passo || !ids.length) return { total: total, registros: [], proximo: null };
  Utilities.sleep(400);
  var rs = lerMedline_(lerDaBase_('PubMed', raiz + 'efetch.fcgi?' + consulta_({ db: 'pubmed', rettype: 'medline', retmode: 'text', id: ids.join(',') })));
  return { total: total, registros: rs, proximo: ini + 100 < total ? { i: 0, p: passo.p + 1 } : null };
}

/** Formato MEDLINE: "TI  - título", com as continuações recuadas. */
function lerMedline_(txt) {
  return ('\n' + txt).split(/\n(?=PMID- )/).slice(1).map(function (bloco) {
    var c = {}, k = '';
    bloco.split(/\r?\n/).forEach(function (l) {
      var m = /^([A-Z]{2,4})\s*- (.*)$/.exec(l);
      if (m) { k = m[1]; (c[k] = c[k] || []).push(m[2]); } else if (k && /^ {6}/.test(l)) c[k][c[k].length - 1] += ' ' + l.trim();
    });
    var um = function (x) { return (c[x] || [''])[0]; };
    return trabalho_('PubMed', { titulo: um('TT') || um('TI').replace(/^\[|\]\.?$/g, ''), autoria: (c.FAU || []).map(nomeAbnt_).join('; '), ano: um('DP'), tipo: 'Artigo', veiculo: um('JT'), idioma: idiomaDe_({ por: 'pt', spa: 'es', eng: 'en' }[um('LA')]),
      doi: ((c.LID || []).concat(c.AID || []).filter(function (x) { return /\[doi\]/.test(x); })[0] || '').replace(/\s*\[doi\].*/, ''), url: 'https://pubmed.ncbi.nlm.nih.gov/' + um('PMID').trim() + '/', resumo: um('AB'), palavras: (c.OT || []).join('; ') });
  });
}

// ---------------------------------------------------------------- repetidos

/** Mesmo DOI, ou mesmo título com tipo e ano compatíveis. Tese e artigo de mesmo título são publicações diferentes. */
function mesmoTrabalho_(a, b) {
  if (a.doi && b.doi) return a.doi === b.doi;
  if (a.t !== b.t || a.t.trim().length < 12) return false;
  var tese = function (x) { return x.tipo === 'Tese' || x.tipo === 'Dissertação'; };
  if (tese(a) !== tese(b) && a.tipo !== INDEFINIDO && b.tipo !== INDEFINIDO) return false;
  return !a.ano || !b.ano || Math.abs(a.ano - b.ano) <= 1;
}

function indiceDeTrabalhos_(regs) {
  var porDoi = {}, porTitulo = {}, preparar = function (x) { return { doi: (/10\.\d{4,9}\/\S+/.exec(String(x.doi || '').toLowerCase()) || [''])[0], t: normalizar_(x.titulo), tipo: String(x.tipo || ''), ano: Number(String(x.ano || '').slice(0, 4)) || 0, id: x.id || '', alvo: x }; };
  var indice = {
    achar: function (x) { var a = preparar(x); return ((a.doi && porDoi['d' + a.doi] || []).concat(porTitulo[a.t] || []).filter(function (b) { return mesmoTrabalho_(a, b); })[0] || { alvo: null }).alvo; },
    por: function (x, alvo) { var a = preparar(x); a.alvo = alvo || x; if (a.doi) (porDoi['d' + a.doi] = porDoi['d' + a.doi] || []).push(a); (porTitulo[a.t] = porTitulo[a.t] || []).push(a); }
  };
  regs.forEach(function (r) { indice.por(r); });
  return indice;
}

/** Tudo o que já está no repositório: registros, e fichas criadas à mão. */
function jaNoRepositorio_(ss) {
  return lerRegistros_(ss, ABAS.REG).concat(lerRegistros_(ss, ABAS.BIB).map(function (f) { return { id: f.id, titulo: f.titulo, doi: f.doi, tipo: f.tipo || INDEFINIDO, ano: f.ano, autoria: f.autoria }; }));
}

/**
 * Recebe só título, DOI, ano e tipo de cada resultado, na ordem lida.
 * Devolve, para cada um: o código de quem já está no repositório, ou a posição do primeiro igual (a própria, se é o primeiro).
 */
function compararBusca(chave, leves) {
  exigirCoordenacao_(chave);
  var ix = indiceDeTrabalhos_(jaNoRepositorio_(planilha_()));
  return (leves || []).map(function (l, i) {
    var x = { titulo: l[0], doi: l[1], ano: l[2], tipo: l[3], pos: i }, a = ix.achar(x);
    if (a) { ix.por(x, a); return a.id || a.pos; }
    ix.por(x); return i;
  });
}

/** Mesmo primeiro autor e título muito parecido: tese e artigo dela, por exemplo. É só um aviso na triagem. */
function marcarParentes_(novos, antigos) {
  var porAutor = {}, sobrenome = function (r) { return normalizar_(String(r.autoria || '').split(';')[0].split(',')[0]); }, palavras = function (r) { var o = {}; normalizar_(r.titulo).trim().split(' ').forEach(function (w) { if (w.length > 3) o[w] = 1; }); return Object.keys(o); };
  antigos.concat(novos).forEach(function (r) { var s = sobrenome(r); if (s.trim()) (porAutor[s] = porAutor[s] || []).push({ r: r, w: palavras(r) }); });
  novos.forEach(function (r) {
    var w = palavras(r); if (w.length < 3) return;
    r.grupo = (porAutor[sobrenome(r)] || []).filter(function (o) { if (o.r === r || o.w.length < 3) return false; var c = w.filter(function (x) { return o.w.indexOf(x) !== -1; }).length; return c / (w.length + o.w.length - c) >= 0.6; }).map(function (o) { return o.r.id; }).join('; ');
  });
}

// ---------------------------------------------------------------- gravação

/**
 * Registra as buscas e manda os trabalhos conferidos para a triagem.
 * d: {par, buscas: [{base, total, lidos, string?, arquivo?}], registros: [trabalho com `bases`], retirados, sorteio: {de, semente} ou null, guardarTermos}
 */
function enviarBusca(chave, d) {
  exigirCoordenacao_(chave);
  var ss = planilha_(), eu = quem_(chave), p = conferirParametros_(d.par), pro = lerProtocolo_(ss), listas = lerListas_(ss), buscas = d.buscas || [], recebidos = d.registros || [];
  if (!buscas.length) throw new Error('Nenhuma busca para registrar.');
  if (recebidos.length > MAX_ENVIO_BUSCA) throw new Error('São ' + recebidos.length + ' trabalhos. Envie até ' + MAX_ENVIO_BUSCA + ' por vez.');
  buscas.forEach(function (b) {
    if ((listas.Base || []).concat(BASES_ABERTAS).indexOf(b.base) === -1) throw new Error('Base desconhecida: ' + b.base);
    if (b.arquivo && !limpar_(b.string)) throw new Error('Escreva a expressão que você usou em ' + b.base + '.');
  });
  var coletor = eu.codigo || pro['Código de quem faz a busca'] || (listas.Coletor || [''])[0], oficial = normalizar_(pro['Situação do protocolo']).trim() === 'aprovado', lugares = p.territorio.length ? p.territorio : listaDeTermos_(pro['Termos do território']);
  return comTrava_(function (desfazer) {
    var shB = ss.getSheetByName(ABAS.BUS), shR = ss.getSheetByName(ABAS.REG), antigos = jaNoRepositorio_(ss), ix = indiceDeTrabalhos_(antigos), porBase = {}, hoje = hoje_(), nB = proximoId_(shB, ABAS.BUS).n, nR = proximoId_(shR, ABAS.REG).n;
    var codigo = function (aba, n) { var t = String(n); while (t.length < PREFIXOS[aba].digitos) t = '0' + t; return PREFIXOS[aba].prefixo + t; };
    var linhas = buscas.map(function (b) {
      var id = codigo(ABAS.BUS, nB++); (porBase[b.base] = porBase[b.base] || []).push(id);
      return { id: id, base: b.base, dataBusca: hoje, coletor: coletor, string: b.arquivo ? limpar_(b.string).slice(0, 5000) : expressao_(b.base, p), filtros: b.arquivo ? 'Conforme a exportação' : filtrosDa_(b.base, p), nResultados: Number(b.total) || 0,
        obs: (oficial ? 'Busca oficial' : 'Busca-piloto') + ', nível ' + (p.nivel === 'PE' ? 'Pernambuco' : 'Brasil') + ', feita pelo painel. Lidos: ' + (Number(b.lidos) || 0) + '.' + (b.arquivo ? ' Arquivo: ' + limpar_(b.arquivo).slice(0, 120) + '.' : '') +
          (d.retirados ? ' Retirados pela coordenação antes da triagem, somando as bases: ' + Number(d.retirados) + '.' : '') + (d.sorteio ? ' Sorteados ' + (Number(d.sorteio.total) || recebidos.length) + ' de ' + Number(d.sorteio.de) + ' (semente ' + Number(d.sorteio.semente) + ').' : '') };
    });
    var repetidos = 0, novos = [];
    recebidos.forEach(function (o) {
      var r = trabalho_('', o); if (r.titulo.length < 3) return;
      if (ix.achar(r)) { repetidos++; return; }
      var bases = (o.bases || []).filter(function (b) { return porBase[b]; });
      if ((listas.TipoRef || []).indexOf(r.tipo) === -1) r.tipo = INDEFINIDO;
      delete r.base; r.id = codigo(ABAS.REG, nR++); r.bases = bases.join('; '); r.idBusca = [].concat.apply([], bases.map(function (b) { return porBase[b]; })).join('; '); r.nivel = p.nivel === 'PE' ? NIVEL_PE : NIVEL_BR;
      var t = normalizar_([r.titulo, r.resumo, r.palavras].join(' ')); r.citaPE = lugares.some(function (l) { return t.indexOf(normalizar_(l)) !== -1; }) ? 'Sim' : 'Não';
      r.dataCarga = hoje; r.situacao = 'Aguardando'; novos.push(r); ix.por(r);
    });
    marcarParentes_(novos, antigos);
    // Buscas primeiro: assim nenhum trabalho aponta para uma busca que não foi registrada
    gravarLinhas_(shB, ABAS.BUS, linhas, desfazer); gravarLinhas_(shR, ABAS.REG, novos, desfazer);
    if (d.guardarTermos) guardarProtocolo_(ss, p);
    marcarUsados_(ABAS.BUS, linhas.map(function (l) { return l.id; })); marcarUsados_(ABAS.REG, novos.map(function (r) { return r.id; }));
    return { enviados: novos.length, repetidos: repetidos, buscas: linhas.map(function (l) { return l.id; }), primeiro: novos.length ? novos[0].id : '', ultimo: novos.length ? novos[novos.length - 1].id : '' };
  });
}

/** Os termos usados viram o ponto de partida da próxima busca, na aba Protocolo. */
function guardarProtocolo_(ss, p) {
  var sh = ss.getSheetByName(ABAS.PRO); if (!sh) return;
  var v = { 'Termos do tema': p.tema.join('; '), 'Termos do público': p.publico.join('; '), 'Ano inicial': p.anoIni, 'Ano final': p.anoFim };
  if (p.territorio.length) v['Termos do território'] = p.territorio.join('; ');
  if (p.pubmed) v['Termos do PubMed'] = p.pubmed;
  sh.getDataRange().getValues().forEach(function (l, i) { var k = String(l[0]).trim(); if (i && v[k] !== undefined) { var c = sh.getRange(i + 1, 2, 1, 1); c.setNumberFormat('@'); c.setValues([[v[k]]]); } });
}

configurar();
var BANCO_BUSCA = null;
function bancoDaBusca_() {
  if (BANCO_BUSCA) return BANCO_BUSCA;
  var l = lerRegistros_(planilha_(), ABAS.REG).filter(function (r) { return r.nivel === NIVEL_PE && /^BUS-00[123]/.test(r.idBusca); }).map(function (r) { return { base: String(r.bases).split(';')[0], bases: String(r.bases).split(';').map(function (b) { return b.trim(); }), titulo: r.titulo, autoria: r.autoria, ano: r.ano, tipo: r.tipo, veiculo: r.veiculo, idioma: r.idioma, doi: r.doi, url: r.url, resumo: r.resumo, palavras: r.palavras, pe: 1 }; });
  return (BANCO_BUSCA = l.concat(window.__BANCO));
}
var getDadosBuscaReal_ = getDadosBusca;
getDadosBusca = function (chave) { bancoDaBusca_(); var d = getDadosBuscaReal_(chave); d.padrao.tema.push('maus-tratos'); d.padrao.territorio.push('Caruaru', 'Petrolina'); return d; };
paginaDaBusca = function (chave, base, par, passo) {
  exigirCoordenacao_(chave); var p = conferirParametros_(par), s = expressao_(base, p), raiz = function (t) { return normalizar_(t).trim().replace(/s$/, ''); };
  var tem = function (t, l) { return l.some(function (x) { return t.indexOf(' ' + raiz(x)) !== -1; }); }, original = tem(' ' + p.tema.map(raiz).join(' ') + ' ', ['violência sexual', 'abuso sexual']), estado = tem(' ' + p.territorio.map(raiz).join(' ') + ' ', ['Pernambuco', 'Recife']);
  var l = bancoDaBusca_().filter(function (x) {
    if (x.bases.indexOf(base) === -1) return false; var t = ' ' + normalizar_([x.titulo, x.resumo, x.palavras, x.veiculo].join(' ')) + ' ', ano = Number(x.ano) || 0;
    if ((p.anoIni && ano < +p.anoIni) || (p.anoFim && ano > +p.anoFim)) return false;
    if (p.nivel === 'PE' && !(x.pe && estado) && !tem(t, p.territorio)) return false;
    return x.idioma === 'Português' ? tem(t, p.tema) && tem(t, p.publico) : original;
  });
  var n = passo ? passo.p : 0, rs = passo ? l.slice((n - 1) * 100, n * 100).map(function (x) { return trabalho_(base, x); }) : [];
  return { total: l.length, registros: rs, proximo: passo && n * 100 < l.length ? { i: 0, p: n + 1 } : null, string: s, filtros: periodoTexto_(p) };
};
guardarChaveOpenAlex = function (chave, v) { exigirCoordenacao_(chave); return !!String(v || '').trim(); };
function getArquivo(chave) { verificarChave_(chave); return { nome: 'teste', tipo: 'text/plain', base64: '' }; }
