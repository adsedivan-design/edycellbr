/* ---------- Pagamento InfinitePay (Checkout Integrado) ----------
 * O cliente paga na página da InfinitePay (Pix com taxa zero ou cartão em
 * até 12x) e volta para o site. A chave de API (inchk_) fica SÓ nas Script
 * Properties (INFINITE_API_KEY) — nunca neste código, na planilha ou no site.
 * O webhook da InfinitePay NÃO tem assinatura: nenhum aviso libera o pedido
 * sozinho; tudo é confirmado no /payment_check (paid: true).
 * Documentação oficial: https://www.infinitepay.io/checkout-documentacao
 * Endpoints: POST https://api.checkout.infinitepay.io/links
 *            POST https://api.checkout.infinitepay.io/payment_check
 **********************************************************************/
var INFINITE_API_BASE = "https://api.checkout.infinitepay.io";
function chaveInfinitePay() {
  return String(PropertiesService.getScriptProperties().getProperty("INFINITE_API_KEY") || "").trim();
}
function infiniteConfigurado() {
  var cfg = lerConfig();
  return !!(String(cfg.infinite_handle || "").trim() && chaveInfinitePay());
}
function chamarInfinitePay(caminho, corpo, usarChave) {
  var opcoes = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(corpo),
    muteHttpExceptions: true
  };
  if (usarChave) {
    var k = chaveInfinitePay();
    if (k) { opcoes.headers = { "X-Api-Key": k }; }
  }
  var resp = UrlFetchApp.fetch(INFINITE_API_BASE + caminho, opcoes);
  var codigo = resp.getResponseCode();
  var texto = resp.getContentText();
  var dados = {};
  try { dados = JSON.parse(texto); } catch (e) { dados = { erro: texto }; }
  return { codigo: codigo, dados: dados };
}
/* order_nsu: número do pedido sem caracteres especiais (# vira nada),
   porque ele viaja na URL de retorno e no webhook. */
function nsuDoPedido(numero) {
  return String(numero || "").replace(/[^a-zA-Z0-9\-_]/g, "");
}
function garantirColunaInfinitePay(aba) {
  var ultimaCol = Math.max(aba.getLastColumn(), 1);
  var cab = aba.getRange(1, 1, 1, ultimaCol).getValues()[0];
  if (String(cab[12] || "") !== "InfinitePay") {
    aba.getRange(1, 13).setValue("InfinitePay");
  }
}
function acharPedidoPorNumero(aba, numero) {
  var linhas = aba.getDataRange().getValues();
  var alvo = String(numero || "");
  var nsu = nsuDoPedido(alvo);
  for (var i = 1; i < linhas.length; i++) {
    var n = String(linhas[i][1] || "");
    if (!n) { continue; }
    if (n === alvo || nsuDoPedido(n) === nsu) { return i + 1; }
  }
  return -1;
}
function acharPedidoPorSlug(aba, slug) {
  var linhas = aba.getDataRange().getValues();
  for (var i = 1; i < linhas.length; i++) {
    var inf = String(linhas[i][12] || "");
    if (slug && inf.indexOf("slug:" + slug) !== -1) { return i + 1; }
  }
  return -1;
}
/* "R$ 1.234,56" -> 123456 (centavos). A planilha guarda valores formatados. */
function centavosDeBRL(txt) {
  var s = String(txt || "").replace(/[R$\s]/g, "").replace(/\./g, "").replace(",", ".");
  var v = parseFloat(s);
  return isNaN(v) ? 0 : Math.round(v * 100);
}
/* Confere um pagamento na InfinitePay. Só retorna pago: true quando o
   /payment_check responde paid: true (handle + order_nsu + slug + txn). */
function verificarPagamentoInfinitePay(handle, orderNsu, txn, slug) {
  var corpo = { handle: handle, order_nsu: nsuDoPedido(orderNsu), slug: slug };
  if (txn) { corpo.transaction_nsu = txn; }
  var resp = chamarInfinitePay("/payment_check", corpo, false);
  var dados = resp.dados || {};
  if (resp.codigo < 200 || resp.codigo >= 300) {
    return { pago: false, erro: String(dados.message || dados.error || ("HTTP " + resp.codigo)) };
  }
  if (dados.paid === true) {
    return {
      pago: true,
      capture_method: String(dados.capture_method || ""),
      installments: Number(dados.installments) || 0,
      paid_amount: Number(dados.paid_amount) || 0
    };
  }
  return { pago: false };
}
/* Marca "Pago" quando confirmado; devolve os dados para o site. Usado pela
   volta do cliente e pelo webhook. Nunca marca pago sem o payment_check. */
function confirmarPagamentoServidor(numero, slug, txn) {
  var cfg = lerConfig();
  var handle = String(cfg.infinite_handle || "").trim();
  if (!handle) { return { ok: false, erro: "InfinitePay não configurada." }; }
  var aba = abaComCabecalho(ABA_PEDIDOS, CABECALHO_PEDIDOS);
  garantirColunaInfinitePay(aba);
  var linha = -1;
  if (numero) { linha = acharPedidoPorNumero(aba, numero); }
  if (linha === -1 && slug) { linha = acharPedidoPorSlug(aba, slug); }
  if (linha === -1) { return { ok: false, erro: "Pedido não encontrado: " + (numero || slug) }; }
  var valores = aba.getRange(linha, 1, 1, 13).getValues()[0];
  var numeroPlanilha = String(valores[1] || "");
  var statusAtual = String(valores[11] || "");
  var totalCents = centavosDeBRL(valores[7]);
  if (statusAtual === "Pago") {
    return { ok: true, pago: true, status: "pago", numero: numeroPlanilha, total_cents: totalCents, ja_confirmado: true };
  }
  if (!slug) {
    var m = String(valores[12] || "").match(/slug:([A-Za-z0-9\-_]+)/);
    if (m) { slug = m[1]; }
  }
  if (!slug) {
    return { ok: true, pago: false, status: "aguardando", numero: numeroPlanilha, total_cents: totalCents, mensagem: "Ainda sem código de pagamento. Aguarde a confirmação." };
  }
  var check = verificarPagamentoInfinitePay(handle, numeroPlanilha, txn, slug);
  if (check.pago) {
    aba.getRange(linha, 12).setValue("Pago");
    aba.getRange(linha, 13).setValue("slug:" + slug + (check.capture_method ? " — " + check.capture_method : ""));
    baixarEstoquePedido(numeroPlanilha);
    return { ok: true, pago: true, status: "pago", numero: numeroPlanilha, total_cents: totalCents, capture_method: check.capture_method || "", installments: check.installments || 0 };
  }
  return { ok: true, pago: false, status: "aguardando", numero: numeroPlanilha, total_cents: totalCents, mensagem: "Pagamento ainda não confirmado pela InfinitePay." };
}
function acaoConfirmarPagamento(d) {
  var numero = String(d.numero || d.order_nsu || "");
  var slug = String(d.invoice_slug || d.slug || "");
  var txn = String(d.transaction_nsu || "");
  if (!numero && !slug) { return erro("Falta o número do pedido."); }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var r = confirmarPagamentoServidor(numero, slug, txn);
    if (!r.ok) { return erro(r.erro); }
    return ok(r);
  } finally {
    lock.releaseLock();
  }
}
function acaoCriarLinkInfinitePay(d) {
  var p = d.pedido || {};
  if (!p.nome || !p.itens || !p.itens.length) { return erro("Pedido incompleto."); }
  var cfg = lerConfig();
  var handle = String(cfg.infinite_handle || "").trim();
  var chave = chaveInfinitePay();
  if (!handle) { return erro("Pagamento pela InfinitePay ainda não configurado: falta o handle (InfiniteTag) no admin, em Configurações."); }
  if (!chave) { return erro("Pagamento pela InfinitePay ainda não configurado: falta a chave de API nas Script Properties do Apps Script (INFINITE_API_KEY)."); }
  var frete = (p.frete === null || p.frete === undefined) ? null : Number(p.frete) || 0;
  if (frete === null) { return erro("Para envio via Correios o frete ainda não está definido. Escolha Pix ou pagamento na entrega — a loja confirma o frete no WhatsApp."); }
  var subtotal = Number(p.subtotal) || 0;
  var total = subtotal + frete;
  if (total < 100) { return erro("O valor mínimo para pagar pela InfinitePay é R$ 1,00."); }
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
    if (acharPedidoPorNumero(aba, numero) !== -1) { numero = numero + "-2"; }
    var itens = [];
    for (var j = 0; j < p.itens.length; j++) {
      var it = p.itens[j];
      itens.push({
        description: String(it.nome || "Produto EDY CELL").substring(0, 100),
        price: Math.round(Number(it.precoCents) || 0),
        quantity: Number(it.qty) || 1
      });
    }
    /* O frete vai como item, para o total do link bater com o total do pedido. */
    if (frete > 0) {
      itens.push({ description: "Frete — " + String(p.entrega || "entrega"), price: frete, quantity: 1 });
    }
    var redirectUrl = "https://edycellbr.com.br/?pagamento=confirmar&pedido=" + encodeURIComponent(numero);
    var webhookUrl = "";
    try { webhookUrl = ScriptApp.getService().getUrl(); } catch (e) { webhookUrl = ""; }
    var corpo = {
      handle: handle,
      items: itens,
      order_nsu: nsuDoPedido(numero),
      redirect_url: redirectUrl,
      customer: {
        name: String(p.nome).substring(0, 100),
        phone_number: String(p.telefone || "").replace(/\D/g, "")
      },
      options: { single_payment: true, require_delivery_address: false }
    };
    if (p.email) { corpo.customer.email = String(p.email).substring(0, 100); }
    if (webhookUrl) { corpo.webhook_url = webhookUrl; }
    var resp = chamarInfinitePay("/links", corpo, true);
    var dados = resp.dados || {};
    var url = String(dados.url || dados.link || dados.checkout_url || "");
    if (resp.codigo < 200 || resp.codigo >= 300 || !url) {
      var msgApi = String((dados && (dados.message || dados.error || dados.code)) || "");
      if (resp.codigo === 403 || /forbidden|contas diferentes/i.test(msgApi)) {
        return erro("A chave de API e o handle são de contas diferentes. Use uma chave criada na mesma conta da InfiniteTag.");
      }
      if (/external_checkout_not_enabled/i.test(msgApi)) {
        return erro("O Checkout Integrado não está habilitado na conta InfinitePay. Ative em Checkout → Configurações → Habilitar checkout integrado.");
      }
      return erro("A InfinitePay não criou o link de pagamento" + (msgApi ? " (" + msgApi + ")" : "") + ". Tente de novo ou pague com Pix.");
    }
    var slugLink = String(dados.slug || dados.invoice_slug || "");
    var itensTxt = [];
    for (var k = 0; k < p.itens.length; k++) {
      var it2 = p.itens[k];
      itensTxt.push(String(it2.qty || 1) + "x " + String(it2.nome || "") + " (" + formatarBRL(it2.precoCents || 0) + ")");
    }
    aba.appendRow([
      new Date(),
      numero,
      String(p.nome),
      String(p.telefone || ""),
      itensTxt.join("; "),
      formatarBRL(subtotal),
      formatarBRL(frete),
      formatarBRL(total),
      String(p.entrega || ""),
      String(p.endereco || ""),
      "infinitepay",
      "Aguardando pagamento",
      slugLink ? "slug:" + slugLink : "link:" + url
    ]);
    enviarAvisoPedidoNovo(numero, String(p.nome), String(p.telefone || ""), itensTxt.join("; "), formatarBRL(subtotal), formatarBRL(frete), formatarBRL(total), String(p.entrega || ""), String(p.endereco || ""), "infinitepay");
    return ok({ url: url, numero: numero, invoice_slug: slugLink });
  } finally {
    lock.releaseLock();
  }
}
/* Webhook da InfinitePay: sem assinatura, sem chave. Só confirma pagamento
   depois de verificar no /payment_check. Responde 200 rápido sempre. */
function tratarWebhookInfinitePay(d) {
  var evento = String(d.event || d.type || d.status || d.evento || "").toLowerCase();
  var slug = String(d.invoice_slug || d.slug || "");
  var txn = String(d.transaction_nsu || d.transactionNSU || "");
  var orderNsu = String(d.order_nsu || d.orderNSU || "");
  var eventos = ["created", "paid", "settled", "canceled", "refunded", "payment_failed"];
  if (!slug && !orderNsu) { return null; }
  if (evento && eventos.indexOf(evento) === -1) { return null; }
  if (evento === "paid") {
    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var r = confirmarPagamentoServidor(orderNsu, slug, txn);
      return responder({ ok: true, recebido: true, pago: !!(r && r.pago) });
    } finally {
      lock.releaseLock();
    }
  }
  if (evento === "canceled" || evento === "refunded") {
    var lock2 = LockService.getScriptLock();
    lock2.waitLock(10000);
    try {
      var aba = abaComCabecalho(ABA_PEDIDOS, CABECALHO_PEDIDOS);
      garantirColunaInfinitePay(aba);
      var linha = -1;
      if (orderNsu) { linha = acharPedidoPorNumero(aba, orderNsu); }
      if (linha === -1 && slug) { linha = acharPedidoPorSlug(aba, slug); }
      if (linha !== -1) {
        var st = String(aba.getRange(linha, 12).getValue() || "");
        if (st === "Aguardando pagamento") { aba.getRange(linha, 12).setValue("Cancelado"); }
      }
    } finally {
      lock2.releaseLock();
    }
  }
  return responder({ ok: true, recebido: true });
}
