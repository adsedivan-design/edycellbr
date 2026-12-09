/***** EDY CELL BR — Loja virtual (Google Apps Script) *****
 * Planilha: "Produtos - EDY CELL"
 * Abas: Página1 (produtos: Nome | Preço | Estoque | Categoria | FotoURL)
 *       Pedidos (Data | Pedido | Cliente | Telefone | Itens | Subtotal | Frete | Total | Entrega | Endereço | Pagamento | Status | InfinitePay)
 * Pagamento InfinitePay (Checkout Integrado): o cliente paga na página da
 * InfinitePay (Pix ou cartão em até 12x). O pedido só vira "Pago" depois de
 * confirmado no /payment_check — o webhook NÃO tem assinatura e nunca
 * libera o pedido sozinho. Chave de API (inchk_) só nas Script Properties
 * (INFINITE_API_KEY); nunca no site, na planilha ou neste código.
 *       Config (Chave | Valor)
 *       Paginas (Titulo | Slug | Conteudo | FotoURL | Ativa)
 * Fotos: pasta do Google Drive "EDY CELL - Fotos" (criada sozinha no 1º envio)
 *
 * COMO PUBLICAR: veja loja-virtual/LEIA-ME-DEPLOY.md
 * Troque CHAVE_SECRETA e SENHA_PADRAO abaixo ANTES de implantar.
 * Implante como: Executar como "Eu" • Acesso: "Qualquer pessoa".
 ******************************************************************/

var SPREADSHEET_ID = "146acCPdL7IIu21DCse0ylOGXC47eHPI9zS2RdV_0Ums";
var CHAVE_SECRETA = "3BM9zxsWFFUSS5r7pKiTTZrsHDYPN2ZUwSuqDjst";
var SENHA_PADRAO = "6h2j3h9v";
var ABA_PRODUTOS = "Página1";
var ABA_PEDIDOS = "Pedidos";
var ABA_CONFIG = "Config";
var ABA_PAGINAS = "Paginas";
var PASTA_FOTOS = "EDY CELL - Fotos";
var CABECALHO_PRODUTOS = ["Nome", "Preço", "Estoque", "Categoria", "FotoURL"];
var CABECALHO_PEDIDOS = ["Data", "Pedido", "Cliente", "Telefone", "Itens", "Subtotal", "Frete", "Total", "Entrega", "Endereço", "Pagamento", "Status", "InfinitePay"];
var CABECALHO_PAGINAS = ["Titulo", "Slug", "Conteudo", "FotoURL", "Ativa"];
var STATUS_VALIDOS = ["Novo", "Preparando", "Enviado", "Entregue", "Cancelado", "Aguardando pagamento", "Pago"];
/* Pixel da Meta da loja: conjunto de dados "EDYCELLBR" (Gerenciador de
   Eventos, portfólio Ifedyassistencia), ID 1392288865288514. Não usar os
   outros conjuntos do portfólio (ex.: "edycellbr" de aplicativo e
   "EDY CELL ASSISTENCIA18PIXEL" — não são o Pixel do site). */
var PIXEL_ID_PADRAO = "1392288865288514";
var CONFIG_PADRAO = {
  paleta_ativa: "3",
  cor_fundo: "#0a0a0a",
  cor_dourado: "#d4af37",
  cor_destaque: "#d4af37",
  cor_texto: "#f5f5f5",
  taxa_entrega_fernandopolis: "0",
  taxa_correios: "",
  pixel_id: PIXEL_ID_PADRAO,
  nome_loja: "EDY CELL BR — Assistência Técnica",
  whatsapp_numero: "5517997472315",
  chave_pix: "(17) 99747-2315",
  endereco: "Av. Paulo Saravalli, 890A – Centro, Fernandópolis - SP",
  infinite_handle: "edycellbr",
  senha_admin: SENHA_PADRAO,
  senha_alterada: "não"
};
/* Categorias padrão dos 13 produtos Kaidi (pelo código do produto).
   Todo o resto vira "Acessórios" até o Edy mudar no admin. */
var CATEGORIA_POR_CODIGO = {
  "KD-108": "Carregadores", "CQ-1502CC": "Carregadores", "KD-667CL": "Carregadores", "KD-692CL": "Carregadores",
  "KD-26": "Cabos", "KD-27": "Cabos", "KD-308C": "Cabos", "KD-308A": "Cabos",
  "KD-727": "Fones", "KD-729": "Fones",
  "KD-955": "Powerbank",
  "KMF4-C": "Microfones", "KMF4-A": "Microfones"
};
function codigoDoProduto(nome) {
  var m = String(nome || "").match(/\b(KMF4-[AC]|KD-\d+[A-Z]{0,2}|CQ-\d+[A-Z]{0,2})\b/);
  return m ? m[1] : "";
}
function categoriaPadrao(nome) {
  return CATEGORIA_POR_CODIGO[codigoDoProduto(nome)] || "Acessórios";
}

/* ---------- Respostas ---------- */
function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
function ok(d) { d = d || {}; d.ok = true; return responder(d); }
function erro(msg) { return responder({ ok: false, erro: msg }); }

/* ---------- Planilha ---------- */
function abrirPlanilha() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}
function abaComCabecalho(nome, cabecalho) {
  var planilha = abrirPlanilha();
  var aba = planilha.getSheetByName(nome);
  if (!aba) {
    aba = planilha.insertSheet(nome);
    aba.getRange(1, 1, 1, cabecalho.length).setValues([cabecalho]);
  } else if (aba.getLastRow() === 0) {
    aba.getRange(1, 1, 1, cabecalho.length).setValues([cabecalho]);
  }
  return aba;
}
function autorizado(d) {
  return d && d.chave === CHAVE_SECRETA;
}

/* ---------- Formatação ---------- */
function formatarBRL(centavos) {
  var v = Number(centavos) || 0;
  var negativo = v < 0;
  var reais = Math.floor(Math.abs(v) / 100);
  var cent = Math.abs(v) % 100;
  var rs = String(reais).replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  return (negativo ? "-R$ " : "R$ ") + rs + "," + (cent < 10 ? "0" : "") + cent;
}
function formatarPreco(v) {
  if (v === null || v === undefined || String(v).trim() === "") { return ""; }
  if (typeof v === "number") { return formatarBRL(Math.round(v * 100)); }
  var s = String(v).trim();
  s = s.replace(/^R\$\s*/, "");
  if (/^\d+(\.\d{3})*,\d{2}$/.test(s)) { return "R$ " + s; }
  if (/^\d+,\d{1,2}$/.test(s)) {
    return "R$ " + s.replace(/,(\d)$/, function (m, d) { return "," + d + "0"; });
  }
  if (/^\d+(\.\d{1,2})?$/.test(s)) { return formatarBRL(Math.round(parseFloat(s) * 100)); }
  return s;
}
function numeroOuNull(v) {
  if (v === null || v === undefined || String(v).trim() === "") { return null; }
  var n = Number(String(v).replace(",", "."));
  return isNaN(n) ? null : n;
}
function gerarSlug(titulo) {
  var s = String(titulo || "").toLowerCase();
  var mapa = {"á": "a", "à": "a", "ã": "a", "â": "a", "é": "e", "ê": "e", "í": "i", "ó": "o", "ô": "o", "õ": "o", "ú": "u", "ç": "c"};
  s = s.replace(/[áàãâéêíóôõúç]/g, function (c) { return mapa[c] || ""; });
  s = s.replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "");
  return s || "pagina";
}

/* ---------- Config ---------- */
function lerConfig() {
  var aba = abaComCabecalho(ABA_CONFIG, ["Chave", "Valor"]);
  var linhas = aba.getDataRange().getValues();
  var cfg = {};
  for (var k in CONFIG_PADRAO) { cfg[k] = CONFIG_PADRAO[k]; }
  for (var i = 1; i < linhas.length; i++) {
    if (linhas[i][0]) { cfg[String(linhas[i][0])] = linhas[i][1]; }
  }
  return cfg;
}
function salvarConfig(novos) {
  var aba = abaComCabecalho(ABA_CONFIG, ["Chave", "Valor"]);
  var linhas = aba.getDataRange().getValues();
  var pos = {};
  for (var i = 1; i < linhas.length; i++) { pos[String(linhas[i][0])] = i + 1; }
  for (var chave in novos) {
    if (!(chave in CONFIG_PADRAO)) { continue; }
    var valor = novos[chave];
    if (pos[chave]) {
      aba.getRange(pos[chave], 2).setValue(valor);
    } else {
      aba.appendRow([chave, valor]);
    }
  }
}
function configPublica() {
  var cfg = lerConfig();
  var taxaCorreios = numeroOuNull(cfg.taxa_correios);
  return {
    paleta_ativa: String(cfg.paleta_ativa || "3"),
    cores: {
      fundo: String(cfg.cor_fundo || "#0a0a0a"),
      dourado: String(cfg.cor_dourado || "#d4af37"),
      destaque: String(cfg.cor_destaque || "#d4af37"),
      texto: String(cfg.cor_texto || "#f5f5f5")
    },
    taxa_entrega_fernandopolis: numeroOuNull(cfg.taxa_entrega_fernandopolis) || 0,
    taxa_correios: taxaCorreios,
    pixel_id: String(cfg.pixel_id || PIXEL_ID_PADRAO),
    infinite_handle: String(cfg.infinite_handle || "edycellbr"),
    infinite_configurado: infiniteConfigurado(),
    loja: {
      nome: String(cfg.nome_loja || "EDY CELL BR — Assistência Técnica"),
      whatsapp: String(cfg.whatsapp_numero || "5517997472315"),
      pix: String(cfg.chave_pix || "(17) 99747-2315"),
      endereco: String(cfg.endereco || "Av. Paulo Saravalli, 890A – Centro, Fernandópolis - SP")
    },
    senha_alterada: String(cfg.senha_alterada) === "sim"
  };
}

/* ---------- Ações (GET, públicas) ---------- */
function doGet(e) {
  try {
    var acao = (e.parameter && e.parameter.action) || "";
    if (acao === "getConfig") { return ok(configPublica()); }
    if (acao === "getProducts") { return ok({ products: lerProdutos() }); }
    if (acao === "getPages") { return ok({ pages: lerPaginas(false) }); }
    if (acao === "infiniteStatus") {
      if (!e.parameter || e.parameter.chave !== CHAVE_SECRETA) { return erro("Chave secreta inválida."); }
      var cfgSt = lerConfig();
      var handleOk = !!String(cfgSt.infinite_handle || "").trim();
      var chaveOk = !!chaveInfinitePay();
      return ok({ chave_configurada: chaveOk, handle_configurado: handleOk, configurado: chaveOk && handleOk });
    }
    return erro("Ação desconhecida: " + acao);
  } catch (err) {
    return erro("Erro: " + err.message);
  }
}

function lerProdutos() {
  var aba = abaComCabecalho(ABA_PRODUTOS, CABECALHO_PRODUTOS);
  var linhas = aba.getDataRange().getValues();
  var lista = [];
  for (var i = 1; i < linhas.length; i++) {
    var nome = String(linhas[i][0] || "").trim();
    if (!nome) { continue; }
    var estoque = (linhas[i][2] === "" || linhas[i][2] === null) ? null : parseInt(linhas[i][2], 10);
    var categoria = String(linhas[i][3] || "").trim() || categoriaPadrao(nome);
    lista.push({
      nome: nome,
      preco: formatarPreco(linhas[i][1]),
      estoque: isNaN(estoque) ? null : estoque,
      categoria: categoria,
      foto: String(linhas[i][4] || "").trim()
    });
  }
  return lista;
}

function lerPaginas(todas) {
  var aba = abaComCabecalho(ABA_PAGINAS, CABECALHO_PAGINAS);
  var linhas = aba.getDataRange().getValues();
  var lista = [];
  for (var i = 1; i < linhas.length; i++) {
    var titulo = String(linhas[i][0] || "").trim();
    if (!titulo) { continue; }
    var ativaTxt = String(linhas[i][4] || "").toLowerCase();
    var isAtiva = (ativaTxt === "sim" || ativaTxt === "true" || ativaTxt === "x");
    if (!todas && !isAtiva) { continue; }
    lista.push({
      titulo: titulo,
      slug: String(linhas[i][1] || gerarSlug(titulo)).trim(),
      conteudo: String(linhas[i][2] || ""),
      foto: String(linhas[i][3] || "").trim(),
      ativa: isAtiva
    });
  }
  return lista;
}

/* ---------- Ações (POST) ---------- */
function doPost(e) {
  try {
    var d = {};
    if (e.postData && e.postData.contents) {
      d = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      d = e.parameter;
    }
    var acao = d.action || "";
    if (acao === "verificarSenha") { return acaoVerificarSenha(d); }
    if (acao === "placeOrder") { return acaoPlaceOrder(d); }
    /* Pagamento InfinitePay: ações públicas de propósito. O site é público e
       não pode carregar a chave secreta. A segurança vem da InfinitePay: o
       link só cria cobrança para a conta da loja, e o pedido só vira "Pago"
       quando o /payment_check responde paid: true. */
    if (acao === "criarLinkInfinitePay") { return acaoCriarLinkInfinitePay(d); }
    if (acao === "confirmarPagamentoInfinitePay") { return acaoConfirmarPagamento(d); }
    /* Webhook da InfinitePay: chega sem "action" e sem chave. O corpo traz
       event (created/paid/settled/canceled/refunded/payment_failed),
       invoice_slug, transaction_nsu e order_nsu. */
    if (!acao) {
      var wb = tratarWebhookInfinitePay(d);
      if (wb) { return wb; }
    }
    if (!autorizado(d)) { return erro("Chave secreta inválida."); }
    if (acao === "setConfig") { return acaoSetConfig(d); }
    if (acao === "saveProducts") { return acaoSaveProducts(d); }
    if (acao === "getOrders") { return ok({ orders: lerPedidos() }); }
    if (acao === "setOrderStatus") { return acaoSetOrderStatus(d); }
    if (acao === "mudarSenha") { return acaoMudarSenha(d); }
    if (acao === "uploadFoto") { return acaoUploadFoto(d); }
    if (acao === "getPagesAdmin") { return ok({ pages: lerPaginas(true) }); }
    if (acao === "savePages") { return acaoSavePages(d); }
    return erro("Ação desconhecida: " + acao);
  } catch (err) {
    return erro("Erro: " + err.message);
  }
}

function acaoVerificarSenha(d) {
  var cfg = lerConfig();
  var senhaCerta = String(cfg.senha_admin || SENHA_PADRAO);
  if (String(d.senha || "") === senhaCerta) {
    return ok({ isDefault: senhaCerta === SENHA_PADRAO });
  }
  return erro("Senha incorreta.");
}

function acaoMudarSenha(d) {
  var cfg = lerConfig();
  var senhaCerta = String(cfg.senha_admin || SENHA_PADRAO);
  if (String(d.senha_atual || "") !== senhaCerta) { return erro("Senha atual incorreta."); }
  if (!d.senha_nova || String(d.senha_nova).length < 6) { return erro("A senha nova precisa ter no mínimo 6 caracteres."); }
  salvarConfig({ senha_admin: String(d.senha_nova), senha_alterada: "sim" });
  return ok({ mensagem: "Senha trocada." });
}

function acaoSetConfig(d) {
  if (!d.config || typeof d.config !== "object") { return erro("config ausente."); }
  var permitidas = ["paleta_ativa", "cor_fundo", "cor_dourado", "cor_destaque", "cor_texto", "taxa_entrega_fernandopolis", "taxa_correios", "pixel_id", "nome_loja", "whatsapp_numero", "chave_pix", "endereco", "infinite_handle"];
  var novos = {};
  for (var i = 0; i < permitidas.length; i++) {
    var chave = permitidas[i];
    if (chave in d.config) {
      var valor = d.config[chave];
      if (chave === "paleta_ativa") {
        valor = String(valor);
        if (valor !== "1" && valor !== "2" && valor !== "3" && valor !== "custom") { return erro("Paleta inválida."); }
      }
      if (chave === "pixel_id") {
        valor = String(valor || "").trim();
        if (valor && !/^\d{10,20}$/.test(valor)) { return erro("ID do Pixel inválido (só números)."); }
        if (!valor) { valor = PIXEL_ID_PADRAO; }
      }
      if (chave === "infinite_handle") {
        valor = String(valor || "").trim().replace(/^\$/, "").replace(/\s+/g, "").toLowerCase();
        if (valor && !/^[a-z0-9_.\-]{3,32}$/.test(valor)) { return erro("Handle da InfinitePay inválido: use sua InfiniteTag sem o $ (só letras, números e _)."); }
      }
      if (chave === "whatsapp_numero") {
        valor = String(valor || "").replace(/\D/g, "");
        if (valor && (valor.length < 10 || valor.length > 13)) { return erro("WhatsApp inválido (use só números, com DDD)."); }
        if (!valor) { valor = "5517997472315"; }
      }
      if (chave === "taxa_entrega_fernandopolis" || chave === "taxa_correios") {
        valor = (valor === "" || valor === null || valor === undefined) ? "" : String(valor);
      }
      novos[chave] = valor;
    }
  }
  salvarConfig(novos);
  return ok(configPublica());
}

function acaoSaveProducts(d) {
  var lista = d.products || [];
  if (!lista.length) { return erro("Nenhum produto para salvar."); }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var aba = abaComCabecalho(ABA_PRODUTOS, CABECALHO_PRODUTOS);
    aba.clearContents();
    aba.getRange(1, 1, 1, CABECALHO_PRODUTOS.length).setValues([CABECALHO_PRODUTOS]);
    var linhas = [];
    for (var i = 0; i < lista.length; i++) {
      var p = lista[i];
      if (!p.nome || !String(p.nome).trim()) { continue; }
      var nome = String(p.nome).trim();
      linhas.push([
        nome,
        formatarPreco(p.preco),
        (p.estoque === null || p.estoque === undefined || p.estoque === "") ? "" : parseInt(p.estoque, 10),
        String(p.categoria || "").trim() || categoriaPadrao(nome),
        String(p.foto || "").trim()
      ]);
    }
    if (!linhas.length) { return erro("Nenhum produto válido."); }
    aba.getRange(2, 1, linhas.length, 5).setValues(linhas);
    return ok({ total: linhas.length });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Fotos (Google Drive) ---------- */
function pastaFotos() {
  var pastas = DriveApp.getFoldersByName(PASTA_FOTOS);
  if (pastas.hasNext()) { return pastas.next(); }
  return DriveApp.createFolder(PASTA_FOTOS);
}
function acaoUploadFoto(d) {
  var imagem = String(d.imagem || "");
  var m = imagem.match(/^data:(image\/[a-z]+);base64,(.+)$/);
  if (!m) { return erro("Imagem inválida. Envie uma foto JPG ou PNG."); }
  var tipo = m[1];
  if (tipo !== "image/jpeg" && tipo !== "image/png") { return erro("Formato não suportado: " + tipo + ". Use JPG ou PNG."); }
  var bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 5 * 1024 * 1024) { return erro("Foto muito grande (máximo 5 MB depois de reduzida)."); }
  var nomeBase = String(d.nome || "foto").replace(/[^\wÀ-ÿ\- ]+/g, "").replace(/\s+/g, "-").substring(0, 40) || "foto";
  var nomeArquivo = nomeBase + "-" + new Date().getTime() + ".jpg";
  var pasta = pastaFotos();
  var blob = Utilities.newBlob(bytes, "image/jpeg", nomeArquivo);
  var arquivo = pasta.createFile(blob);
  arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return ok({
    url: "https://drive.google.com/thumbnail?id=" + arquivo.getId() + "&sz=w800",
    arquivo: nomeArquivo
  });
}

/* ---------- Páginas da loja ---------- */
function acaoSavePages(d) {
  var lista = d.pages || [];
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var aba = abaComCabecalho(ABA_PAGINAS, CABECALHO_PAGINAS);
    aba.clearContents();
    aba.getRange(1, 1, 1, CABECALHO_PAGINAS.length).setValues([CABECALHO_PAGINAS]);
    var linhas = [];
    var slugs = {};
    for (var i = 0; i < lista.length; i++) {
      var pg = lista[i];
      if (!pg.titulo || !String(pg.titulo).trim()) { continue; }
      var slug = String(pg.slug || "").trim().toLowerCase();
      if (!/^[a-z0-9\-]+$/.test(slug)) { slug = gerarSlug(pg.titulo); }
      if (slugs[slug]) { slug = slug + "-" + (i + 1); }
      slugs[slug] = true;
      linhas.push([
        String(pg.titulo).trim(),
        slug,
        String(pg.conteudo || ""),
        String(pg.foto || "").trim(),
        pg.ativa ? "sim" : ""
      ]);
    }
    if (linhas.length) {
      aba.getRange(2, 1, linhas.length, 5).setValues(linhas);
    }
    return ok({ total: linhas.length });
  } finally {
    lock.releaseLock();
  }
}

function lerPedidos() {
  var aba = abaComCabecalho(ABA_PEDIDOS, CABECALHO_PEDIDOS);
  var linhas = aba.getDataRange().getValues();
  var lista = [];
  for (var i = linhas.length - 1; i >= 1; i--) {
    var r = linhas[i];
    if (!r[1]) { continue; }
    var data = r[0];
    var dataTxt = "";
    if (data instanceof Date) {
      dataTxt = Utilities.formatDate(data, "America/Sao_Paulo", "dd/MM/yyyy HH:mm");
    } else if (data) {
      dataTxt = String(data);
    }
    lista.push({
      data: dataTxt,
      numero: String(r[1] || ""),
      cliente: String(r[2] || ""),
      telefone: String(r[3] || ""),
      itens: String(r[4] || ""),
      subtotal: String(r[5] || ""),
      frete: String(r[6] || ""),
      total: String(r[7] || ""),
      entrega: String(r[8] || ""),
      endereco: String(r[9] || ""),
      pagamento: String(r[10] || ""),
      status: String(r[11] || "Novo"),
      infinitepay: String(r[12] || "")
    });
  }
  return lista;
}

/* ---------- Estoque e aviso de pedido novo ----------
 * baixarEstoquePedido(numero): quando um pedido vira "Pago", desconta a
 * quantidade de cada item do estoque na aba Página1 (nunca abaixo de 0).
 * O texto dos itens vem como "1x Nome (R$ X,XX); 2x Outro (R$ Y,YY)".
 * Item sem correspondência na planilha é ignorado (não trava o pedido).
 * Nunca lança exceção: qualquer falha é engolida para não travar o fluxo.
 * O "descontar uma só vez" é garantido por quem chama: só chama quando o
 * pedido ESTÁ VIRANDO Pago (não quando já estava Pago).
 * enviarAvisoPedidoNovo(...): e-mail para o dono avisando do pedido novo.
 * Também nunca trava a criação do pedido (try/catch interno). */
var EMAIL_AVISOS = "ifedyassistencia@gmail.com";

function parseItensPedido(itensTxt) {
  var lista = [];
  var partes = String(itensTxt || "").split(";");
  for (var i = 0; i < partes.length; i++) {
    var p = partes[i].trim();
    if (!p) { continue; }
    var m = p.match(/^(\d+)x\s+(.+)\s+\(R\$\s*[^)]*\)\s*$/);
    if (m) {
      lista.push({ nome: m[2].trim(), qty: parseInt(m[1], 10) || 0 });
    }
  }
  return lista;
}

function baixarEstoquePedido(numero) {
  try {
    var abaPedidos = abaComCabecalho(ABA_PEDIDOS, CABECALHO_PEDIDOS);
    var linha = acharPedidoPorNumero(abaPedidos, numero);
    if (linha === -1) { return; }
    var itensTxt = String(abaPedidos.getRange(linha, 5).getValue() || "");
    var itens = parseItensPedido(itensTxt);
    if (!itens.length) { return; }
    var aba = abaComCabecalho(ABA_PRODUTOS, CABECALHO_PRODUTOS);
    var linhas = aba.getDataRange().getValues();
    for (var i = 0; i < itens.length; i++) {
      var nome = itens[i].nome;
      var qty = itens[i].qty;
      if (!qty) { continue; }
      for (var j = 1; j < linhas.length; j++) {
        if (String(linhas[j][0] || "").trim() === nome) {
          var atual = aba.getRange(j + 1, 3).getValue();
          if (atual === "" || atual === null || atual === undefined) { break; }
          var est = parseInt(atual, 10);
          if (isNaN(est)) { break; }
          aba.getRange(j + 1, 3).setValue(Math.max(0, est - qty));
          break;
        }
      }
    }
  } catch (e) { /* estoque nunca trava o pedido */ }
}

function enviarAvisoPedidoNovo(numero, cliente, telefone, itensTxt, subtotalTxt, freteTxt, totalTxt, entrega, endereco, pagamento) {
  try {
    var assunto = "Novo pedido " + numero + " — EDY CELL";
    var corpo = "Novo pedido na loja EDY CELL BR.\n\n"
      + "Pedido: " + numero + "\n"
      + "Cliente: " + cliente + "\n"
      + "Telefone: " + telefone + "\n"
      + "Itens: " + itensTxt + "\n"
      + "Subtotal: " + subtotalTxt + "\n"
      + "Frete: " + freteTxt + "\n"
      + "Total: " + totalTxt + "\n"
      + "Entrega: " + entrega + "\n"
      + "Endereço: " + endereco + "\n"
      + "Pagamento: " + pagamento + "\n\n"
      + "Veja o pedido no admin: https://edycellbr.com.br/admin.html";
    MailApp.sendEmail(EMAIL_AVISOS, assunto, corpo);
  } catch (e) { /* aviso nunca trava o pedido */ }
}

function acaoPlaceOrder(d) {
  var p = d.pedido || {};
  if (!p.nome || !p.itens || !p.itens.length) { return erro("Pedido incompleto."); }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var aba = abaComCabecalho(ABA_PEDIDOS, CABECALHO_PEDIDOS);
    garantirColunaInfinitePay(aba);
    var numero = String(p.numero || "");
    if (!numero) {
      numero = "#" + Utilities.formatDate(new Date(), "America/Sao_Paulo", "yyMMdd")
        + "-" + String(aba.getLastRow()).padStart(3, "0");
    }
    var existentes = aba.getDataRange().getValues();
    var usado = false;
    for (var i = 1; i < existentes.length; i++) {
      if (String(existentes[i][1]) === numero) { usado = true; break; }
    }
    if (usado) { numero = numero + "-2"; }
    var itensTxt = [];
    for (var j = 0; j < p.itens.length; j++) {
      var it = p.itens[j];
      itensTxt.push(String(it.qty || 1) + "x " + String(it.nome || "") + " (" + formatarBRL(it.precoCents || 0) + ")");
    }
    var subtotal = Number(p.subtotal) || 0;
    var frete = (p.frete === null || p.frete === undefined) ? null : Number(p.frete) || 0;
    var total = (frete === null) ? subtotal : subtotal + frete;
    aba.appendRow([
      new Date(),
      numero,
      String(p.nome),
      String(p.telefone || ""),
      itensTxt.join("; "),
      formatarBRL(subtotal),
      frete === null ? "A combinar" : formatarBRL(frete),
      formatarBRL(total),
      String(p.entrega || ""),
      String(p.endereco || ""),
      String(p.pagamento || ""),
      "Novo",
      ""
    ]);
    enviarAvisoPedidoNovo(numero, String(p.nome), String(p.telefone || ""), itensTxt.join("; "), formatarBRL(subtotal), frete === null ? "A combinar" : formatarBRL(frete), formatarBRL(total), String(p.entrega || ""), String(p.endereco || ""), String(p.pagamento || ""));
    return ok({ numero: numero });
  } finally {
    lock.releaseLock();
  }
}

function acaoSetOrderStatus(d) {
  var numero = String(d.numero || "");
  var status = String(d.status || "");
  if (!numero) { return erro("Número do pedido ausente."); }
  if (STATUS_VALIDOS.indexOf(status) === -1) { return erro("Status inválido."); }
  var aba = abaComCabecalho(ABA_PEDIDOS, CABECALHO_PEDIDOS);
  var linhas = aba.getDataRange().getValues();
  for (var i = 1; i < linhas.length; i++) {
    if (String(linhas[i][1]) === numero) {
      var statusAnterior = String(linhas[i][11] || "");
      aba.getRange(i + 1, 12).setValue(status);
      if (status === "Pago" && statusAnterior !== "Pago") {
        baixarEstoquePedido(numero);
      }
      return ok({ numero: numero, status: status });
    }
  }
  return erro("Pedido não encontrado: " + numero);
}

