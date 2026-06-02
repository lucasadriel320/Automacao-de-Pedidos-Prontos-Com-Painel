// ============================================================
//  QÓculos — Apps Script Backend
// ============================================================

var ABA_NOME       = "Página1";
var ABA_HISTORICO  = "Histórico";

var COL = {
  DATA_VENDA: 1,   // A
  PREVISAO:   2,   // B
  OS:         3,   // C
  CLIENTE:    4,   // D
  USUARIO:    5,   // E
  VENDEDOR:   6,   // F
  TIPO:       7,   // G
  TEL:        8,   // H
  STATUS:     9,   // I
  AVISADO:    10,  // J
  ENTREGUE:   11,  // K
  LOG:        12,  // L
  OBS:        13   // M ← observação
};

// Colunas do Histórico
var HCOL = {
  DATA_HORA:  1,   // A
  OS:         2,   // B
  CLIENTE:    3,   // C
  TEL:        4,   // D
  TIPO_MSG:   5,   // E
  STATUS:     6,   // F
  ERRO:       7,   // G
  LINHA:      8    // H
};

// ============================================================
//  ROTEADOR
// ============================================================
function doGet(e) {
  return HtmlService
    .createHtmlOutputFromFile("Index")
    .setTitle("QÓculos — Painel de Automação")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ============================================================
//  LISTAR PEDIDOS
// ============================================================
function listarPedidos() {
  var aba   = getAba();
  var dados = aba.getDataRange().getValues();
  var pedidos = [];

  for (var i = 1; i < dados.length; i++) {
    var l  = dados[i];
    var os = String(l[COL.OS - 1]).trim();
    if (!os) continue;

    pedidos.push({
      linha:      i + 1,
      dataVenda:  formatarData(l[COL.DATA_VENDA - 1]),
      previsao:   formatarData(l[COL.PREVISAO   - 1]),
      os:         os,
      cliente:    String(l[COL.CLIENTE  - 1]).trim(),
      usuario:    String(l[COL.USUARIO  - 1]).trim(),
      vendedor:   String(l[COL.VENDEDOR - 1]).trim(),
      tipo:       String(l[COL.TIPO     - 1]).trim().toLowerCase(),
      tel:        String(l[COL.TEL      - 1]).replace(/\D/g, ""),
      status:     String(l[COL.STATUS   - 1]).trim().toLowerCase(),
      avisado:    String(l[COL.AVISADO  - 1]).trim().toLowerCase(),
      entregue:   String(l[COL.ENTREGUE - 1]).trim(),
      log:        String(l[COL.LOG      - 1]).trim(),
      obs:        (String(l[COL.OBS - 1]).trim() === "undefined" ? "" : String(l[COL.OBS - 1]).trim()),
      bloqueado:  String(l[COL.LOG      - 1]).includes("[AGUARDANDO LIBERAÇÃO]")
    });
  }

  return { ok: true, pedidos: pedidos };
}

// ============================================================
//  LISTAR HISTÓRICO — retorna as últimas 200 linhas
// ============================================================
function listarHistorico() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var aba = ss.getSheetByName(ABA_HISTORICO);

  // Cria a aba se não existir
  if (!aba) {
    aba = ss.insertSheet(ABA_HISTORICO);
    aba.appendRow(["Data/Hora","OS","Cliente","Telefone","Tipo Mensagem","Status","Motivo Erro","Linha"]);
    return { ok: true, registros: [] };
  }

  var dados = aba.getDataRange().getValues();
  if (dados.length <= 1) return { ok: true, registros: [] };

  // Pega as últimas 200 entradas (excluindo cabeçalho), mais recente primeiro
  var linhas = dados.slice(1).reverse().slice(0, 200);

  var registros = linhas.map(function(l) {
    return {
      dataHora: String(l[HCOL.DATA_HORA - 1]).trim(),
      os:       String(l[HCOL.OS        - 1]).trim(),
      cliente:  String(l[HCOL.CLIENTE   - 1]).trim(),
      tel:      String(l[HCOL.TEL       - 1]).trim(),
      tipoMsg:  String(l[HCOL.TIPO_MSG  - 1]).trim(),
      status:   String(l[HCOL.STATUS    - 1]).trim(),
      erro:     String(l[HCOL.ERRO      - 1]).trim(),
      linha:    String(l[HCOL.LINHA     - 1]).trim()
    };
  });

  return { ok: true, registros: registros };
}

// ============================================================
//  MARCAR COMO PRONTO
// ============================================================
function marcarPronto(d) {
  if (!d.linhas || !d.linhas.length) return { ok: false, erro: "Nenhuma linha informada." };
  var aba = getAba();
  var marcados = [], erros = [];

  d.linhas.forEach(function(linha) {
    try {
      var atual = String(aba.getRange(linha, COL.STATUS).getValue()).trim().toLowerCase();
      if (atual === "pronto") { erros.push("Linha " + linha + " já estava Pronto."); return; }
      aba.getRange(linha, COL.STATUS).setValue("Pronto");
      aba.getRange(linha, COL.LOG).setValue("");
      marcados.push(linha);
    } catch(e) { erros.push("Erro linha " + linha + ": " + e.message); }
  });

  if (!marcados.length) return { ok: false, erro: erros.join(" | ") };

  var msg = marcados.length === 1
    ? "1 pedido marcado como Pronto. O bot enviará a mensagem no próximo ciclo."
    : marcados.length + " pedidos marcados como Pronto. O bot enviará as mensagens no próximo ciclo.";

  return { ok: true, mensagem: msg, marcados: marcados, erros: erros };
}

// ============================================================
//  SALVAR PEDIDO
// ============================================================
function salvarPedido(d) {
  if (!d.os || !d.cliente || !d.tel) return { ok: false, erro: "OS, cliente e telefone são obrigatórios." };
  var tel = d.tel.replace(/\D/g, "");
  var val = validarTelefone(tel);
  if (!val.ok) return { ok: false, erro: val.erro };

  var aba   = getAba();
  var dados = aba.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][COL.OS - 1]).trim() === d.os.trim()) {
      return { ok: false, erro: "OS " + d.os + " já existe na linha " + (i+1) + " (" + dados[i][COL.CLIENTE-1] + ")." };
    }
  }

  var proxima = aba.getLastRow() + 1;
  aba.appendRow([
    d.dataVenda || "", d.previsao || "", d.os, d.cliente,
    d.usuario || "", d.vendedor || "", d.tipo, tel,
    d.status || "", "", "", "", d.obs || ""
  ]);

  return { ok: true, linha: proxima, mensagem: "Pedido de " + d.cliente + " salvo na linha " + proxima + "." };
}

// ============================================================
//  REGISTRAR ENTREGA
// ============================================================
function registrarEntrega(d) {
  if (!d.linha || !d.data) return { ok: false, erro: "Linha e data são obrigatórios." };
  var aba = getAba();
  aba.getRange(d.linha, COL.ENTREGUE).setValue(d.data);
  aba.getRange(d.linha, COL.LOG).setValue("");
  return { ok: true, mensagem: "Entrega registrada! O bot enviará a avaliação em 1 dia." };
}

// ============================================================
//  LIBERAR PEDIDO BLOQUEADO — remove o log de bloqueio
//  para que o bot envie na próxima execução
// ============================================================
function liberarPedido(d) {
  if (!d.linha) return { ok: false, erro: "Linha não informada." };
  var aba = getAba();
  var log = String(aba.getRange(d.linha, COL.LOG).getValue()).trim();
  if (!log.includes("[AGUARDANDO LIBERAÇÃO]")) {
    return { ok: false, erro: "Este pedido não está bloqueado." };
  }
  aba.getRange(d.linha, COL.LOG).setValue("");
  return { ok: true, mensagem: "Pedido liberado! O bot enviará a mensagem no próximo ciclo." };
}

// ============================================================
//  CORRIGIR TELEFONE
// ============================================================
function corrigirTelefone(d) {
  if (!d.linha || !d.tel) return { ok: false, erro: "Dados insuficientes." };
  var tel = d.tel.replace(/\D/g, "");
  var val = validarTelefone(tel);
  if (!val.ok) return { ok: false, erro: val.erro };
  var aba = getAba();
  aba.getRange(d.linha, COL.TEL).setValue(tel);
  aba.getRange(d.linha, COL.LOG).setValue("");
  return { ok: true, mensagem: "Telefone atualizado com sucesso." };
}

// ============================================================
//  UTILITÁRIOS
// ============================================================
function getAba() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_NOME);
}

function formatarData(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return val.getDate().toString().padStart(2,"0") + "/" +
           (val.getMonth()+1).toString().padStart(2,"0") + "/" +
           val.getFullYear();
  }
  return String(val).trim();
}

function validarTelefone(tel) {
  if (!tel) return { ok: false, erro: "Telefone vazio." };
  if (!tel.startsWith("55"))  return { ok: false, erro: "Deve começar com 55. Ex: 5562991234567" };
  if (tel.length < 12)        return { ok: false, erro: "Muito curto — " + tel.length + " dígitos (mínimo 12)" };
  if (tel.length > 13)        return { ok: false, erro: "Muito longo — " + tel.length + " dígitos (máximo 13)" };
  return { ok: true };
}
