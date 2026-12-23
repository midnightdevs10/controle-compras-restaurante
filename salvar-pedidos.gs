// ==============================================================
//  WEB APP — recebe os pedidos do formulário local/página e
//  grava automaticamente na aba de respostas da planilha.
//  Ao gravar, Status NF já entra como "Aguardando NF".
//
//  ⚡ ATUALIZAÇÃO: cole ESTA versão no arquivo gravarPedido.gs
//     (substitua tudo) e depois:
//     Implantar → Gerenciar implantações → ✏️ (caneta) →
//     Versão: "Nova versão" → Implantar
//     (A URL /exec permanece a mesma — não precisa mexer no site.)
// ==============================================================

// Nome EXATO da aba onde as respostas do formulário caem
var ABA_RESPOSTAS = "Respostas ao formul\u00e1rio 1";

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

/** GET e POST dos dois funcionam (o site usa GET com query na URL). */
function doGet(e) {
  return processar(e);
}

function doPost(e) {
  return processar(e);
}

function processar(e) {
  try {
    var p = (e && e.parameter) || {};
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(ABA_RESPOSTAS) || ss.getSheets()[0];

    // Detecta as colunas pelos cabeçalhos (à prova de mudanças na planilha)
    var ultimaCol = Math.max(sh.getLastColumn(), 1);
    var headers = sh.getRange(1, 1, 1, ultimaCol).getValues()[0];
    function colunaDe(nome, padrao) {
      var i = headers.indexOf(nome);
      return i >= 0 ? i : (padrao - 1); // índice 0-based
    }

    var tam = Math.max(ultimaCol, 34);
    var row = [];
    for (var i = 0; i < tam; i++) row.push("");

    row[colunaDe("Carimbo de data/hora", 1)] = new Date();              // carimbo
    row[colunaDe("Solicitante", 2)] = p["entry.2097075382"] || "";      // solicitante
    row[colunaDe("Data do Pedido", 3)] = p["entry.2005192686"] || "";   // data
    for (var j = 0; j < PRODUTOS.length; j++) {                         // 25 productos (cols 4-28)
      var idx = colunaDe(headers[3 + j], 4 + j); // na ordem original
      var v = p["entry." + PRODUTOS[j]];
      if (idx === 3 + j && v) row[idx] = Number(v);
    }
    row[colunaDe("Observa\u00e7\u00f5es Gerais:", 29)] = p["entry.2118286110"] || "";
    var gelo = p["entry." + GELO];
    if (gelo) row[colunaDe(" [GELO (Pacote)]", 30)] = Number(gelo);
    row[colunaDe("Coluna 30", 31)] = "";                                // em branco
    row[colunaDe("STATUS NF", 33)] = "Aguardando NF";                   // ⭐ automático
    // VALOR TOTAL fica em branco de propósito

    // Itens "Fora da lista": cada item vira uma coluna com o NOME digitado,
    // no fim da planilha; se o pedido repetir o item, reusa a mesma coluna.
    // A célula recebe a quantidade (número).
    var mapaOutros = {};   // nome -> qtd (agrupa duplicados somando)
    var ordemOutros = [];
    for (var k = 1; k <= 20; k++) {
      var nomeO = (p["outroNome" + k] || "").trim();
      var qtdO = Number(p["outroQtd" + k]);
      if (!nomeO || !(qtdO > 0)) continue;
      var chave = nomeO.toLowerCase();
      if (mapaOutros[chave] !== undefined) {
        mapaOutros[chave] += qtdO;
      } else {
        mapaOutros[chave] = qtdO;
        ordemOutros.push({ nome: nomeO, chave: chave });
      }
    }
    ordemOutros.forEach(function (o) {
      var idx = -1;
      for (var i = 0; i < headers.length; i++) {
        if (String(headers[i]).trim().toLowerCase() === o.chave) { idx = i; break; }
      }
      if (idx < 0) {
        idx = headers.length;                          // coluna nova no fim
        sh.getRange(1, idx + 1).setValue(o.nome);      // cabeçalho = nome digitado
        headers.push(o.nome);
      }
      while (row.length <= idx) row.push("");
      row[idx] = mapaOutros[o.chave];
    });

    sh.appendRow(row);

    return resposta({
      ok: true,
      linha: sh.getLastRow(),
      aba: sh.getName(),
      colSTATUS_NF: colunaDe("STATUS NF", 33) + 1,
      colunas_detectadas: {
        carimbo: colunaDe("Carimbo de data/hora", 1) + 1,
        solicitante: colunaDe("Solicitante", 2) + 1,
        data: colunaDe("Data do Pedido", 3) + 1,
        gelo: colunaDe(" [GELO (Pacote)]", 30) + 1
      }
    });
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
    "entry.2118286110": "TESTE AUTOMATICO \u2014 pode apagar esta linha",
    "outroNome1": "Salgadinho teste",
    "outroQtd1": "3"
  } };
  var r = processar(falso);
  Logger.log(r.getContent());
}

function resposta(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
