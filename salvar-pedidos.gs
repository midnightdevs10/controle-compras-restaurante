// ==============================================================
//  WEB APP — recebe os pedidos do formulário local/página e
//  grava automaticamente na aba de respostas da planilha.
//
//  ⚡ COMO INSTALAR:
//  1) Abra a planilha: Extensões → Apps Script
//  2) Apague o conteúdo e cole TODO este arquivo
//  3) Salve (Ctrl+S)
//  4) Deploy → Novo deploy → ⚙️ "Aplicativo da Web"
//       "Executar como":  Eu
//       "Quem pode acessar": Qualquer pessoa
//  5) Autorize (Revisar permissões → Avançado → Ir para... → Permitir)
//  6) Copie a URL que termina em /exec e cole no bloco
//     "CONFIGURAÇÃO RÁPIDA" do index.html (WEBAPP_URL)
// ==============================================================

// Nome EXATO da aba onde as respostas do formulário caem
var ABA_RESPOSTAS = "Respostas ao formulário 1";

// Ordem dos produtos (fardos) = ordem das colunas na planilha
var PRODUTOS = [
  "684826543",   // Água Tônica (Lata 350ml)
  "943652278",   // Cerveja Heineken (Lata 350ml)
  "813338237",   // Coca-Cola Original (Lata 350ml)
  "1036086817",  // Cola-Cola Original (600ml)
  "1276858744",  // Coca-Cola Original (200ml Pet)
  "911398148",   // Coca-Cola Zero (Lata 350ml)
  "697862842",   // Coca-Cola Zero (600ml)
  "1844174207",  // Coca-Cola zero Cafeína (Lata 350ml)
  "724785337",   // Guaraná Antartica Original (Lata 350ml)
  "2102335489",  // Guaraná Antartica Original (600ml)
  "1862707843",  // Guaraná Antartica Zero (Lata 350ml)
  "1882838168",  // Guarará Antarctica Zero (600ml)
  "1059156049",  // Fanta Laranja (Lata 350ml)
  "2073388033",  // Fanta Uva (Lata 350ml)
  "189853921",   // H2O (500ml)
  "646221695",   // Limoneto (500ml)
  "194822820",   // Schweppes Original (Lata 350ml)
  "620208777",   // Schweppes Água Tônica (Lata 350ml)
  "1795869959",  // Schweppes Citrus (Lata 350ml)
  "116700442",   // Sprite Original (Lata 350ml)
  "669357667",   // Sprite Original (600ml)
  "873035710",   // Sprite Zero (Lata 350ml)
  "974393632",   // Sprite Zero (600ml)
  "1714844994",  // Suco Dell Vale Pêssego (Lata 350ml)
  "1533081317"   // Suco Dell Vale Uva (Lata 350ml)
];
var GELO = "1079387516";

/**
 * Recebe o POST do formulário HTML (enviado pelo navegador).
 */
function doPost(e) {
  try {
    var p = e.parameter || {};
    var sh = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName(ABA_RESPOSTAS) || SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];

    var row = [];
    row.push(new Date());                       // Carimbo de data/hora
    row.push(p["entry.2097075382"] || "");      // Solicitante
    row.push(p["entry.2005192686"] || "");      // Data do Pedido
    for (var i = 0; i < PRODUTOS.length; i++) { // 25 produtos (fardos)
      var v = p["entry." + PRODUTOS[i]];
      row.push(v ? Number(v) : "");
    }
    row.push(p["entry.2118286110"] || "");      // Observações Gerais
    var gelo = p["entry." + GELO];
    row.push(gelo ? Number(gelo) : "");         // GELO (Pacote)
    row.push("");                               // Coluna 30
    row.push("");                               // STATUS NF
    row.push("");                               // VALOR TOTAL

    sh.appendRow(row);
    return resposta({ ok: true, linha: sh.getLastRow() });
  } catch (erro) {
    return resposta({ ok: false, erro: String(erro) });
  }
}

/**
 * Teste manual: selecione "teste" e clique ▶ para gravar uma linha de exemplo.
 */
function teste() {
  var falso = { parameter: {
    "entry.2097075382": "Teste",
    "entry.2005192686": Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy"),
    "entry.685256455": "Coca-Cola",
    "entry.1079387516": "1",
    "entry.2118286110": "TESTE AUTOMATICO — pode apagar esta linha"
  } };
  var r = doPost(falso);
  Logger.log(r.getContent());
}

function resposta(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
