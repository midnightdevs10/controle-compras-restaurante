// ==============================================================
//  WEB APP — recebe os pedidos do site e grava na planilha.
//  • Fornecedor, carimbo, data e Status NF ("Aguardando NF") automáticos
//  • Itens "fora da lista" viram colunas com o NOME DIGITADO,
//    inseridas a partir da coluna D (empurrando o resto pra frente)
//  • Colunas localizadas pelo CABEÇALHO — à prova de deslocamentos
//
//  ⚡ ATUALIZAÇÃO: cole ESTA versão em gravarPedido.gs (substitua tudo),
//     salve e: Implantar → Gerenciar implantações → ✏️ →
//     Versão: "Nova versão" → Implantar (a URL /exec continua a mesma)
// ==============================================================

var ABA_RESPOSTAS = "Respostas ao formulário 1";

// Entry IDs dos produtos da LISTA, NA ORDEM DAS COLUNAS da planilha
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
var GELO_HEADER = " [GELO (Pacote)]";
const COLUNA_INICIO_NOVOS = 4;   // itens fora da lista entram a partir da coluna D

function doGet(e) { return processar(e); }
function doPost(e) { return processar(e); }

function processar(e) {
  try {
    var p = (e && e.parameter) || {};
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(ABA_RESPOSTAS) || ss.getSheets()[0];

    var headers = lerHeaders(sh);

    // Memoriza o NOME das colunas fixas (produtos/gelo) na posição atual,
    // para reencontrá-las depois que as novas colunas empurrarem tudo.
    var nomesProdutos = [];
    for (var j = 0; j < PRODUTOS.length; j++) {
      nomesProdutos.push(String(headers[COLUNA_INICIO_NOVOS - 1 + j] || ""));
    }
    var geloHeader = String(headers[COLUNA_INICIO_NOVOS - 1 + PRODUTOS.length] || "");

    // ---------------------------------------------------------
    // 1) Itens fora da lista: agrupa (soma duplicados) e cria as
    //    colunas que ainda não existem, a partir da coluna D.
    // ---------------------------------------------------------
    var mapaOutros = {};
    var ordemOutros = [];
    for (var k = 1; k <= 20; k++) {
      var nomeO = String(p["outroNome" + k] || "").trim();
      var qtdO = Number(p["outroQtd" + k]);
      if (!nomeO || !(qtdO > 0)) continue;
      var chave = nomeO.toLowerCase();
      if (mapaOutros[chave] === undefined) {
        mapaOutros[chave] = 0;
        ordemOutros.push({ nome: nomeO, chave: chave });
      }
      mapaOutros[chave] += qtdO;
    }
    var novasColunas = 0;
    ordemOutros.forEach(function (o) {
      var idx = indiceDe(headers, o.chave);
      if (idx < 0) {
        var pos = COLUNA_INICIO_NOVOS + novasColunas;   // D, depois E, depois F…
        sh.insertColumns(pos, 1);                        // empurra o resto pra frente
        sh.getRange(1, pos).setValue(o.nome);            // cabeçalho = nome digitado
        headers.splice(pos - 1, 0, o.nome);
        novasColunas++;
      }
    });

    // ---------------------------------------------------------
    // 2) Monta a linha — procurando cada coluna pelo CABEÇALHO
    //    (funciona com qualquer quantidade de colunas extras)
    // ---------------------------------------------------------
    var headers = lerHeaders(sh); // relê após as inserções

    var row = [];
    for (var i = 0; i < Math.max(sh.getLastColumn(), 1); i++) row.push("");

    row[indiceDe(headers, "Carimbo de data/hora")] = new Date();
    row[indiceDe(headers, "Solicitante")] = p["entry.2097075382"] || "";
    row[indiceDe(headers, "Data do Pedido")] = p["entry.2005192686"] || "";
    row[indiceDe(headers, "Pedido feito para qual fornecedor?")] = p["entry.685256455"] || "—";

    // produtos da lista (pelo nome capturado antes das inserções)
    for (var j = 0; j < PRODUTOS.length; j++) {
      var idxP = indiceDe(headers, nomesProdutos[j]);
      var v = p["entry." + PRODUTOS[j]];
      if (idxP >= 0 && v) row[idxP] = Number(v);
    }

    var idxG = indiceDe(headers, geloHeader || GELO_HEADER);
    var gelo = p["entry." + GELO];
    if (idxG >= 0 && gelo) row[idxG] = Number(gelo);

    row[indiceDe(headers, "Observações Gerais:")] = p["entry.2118286110"] || "";
    row[indiceDe(headers, "STATUS NF")] = "Aguardando NF";   // ⭐ automático

    // itens fora da lista (colunas garantidas acima)
    ordemOutros.forEach(function (o) {
      var idxO = indiceDe(headers, o.chave);
      if (idxO >= 0) row[idxO] = mapaOutros[o.chave];
    });

    sh.appendRow(row);

    return resposta({
      ok: true,
      linha: sh.getLastRow(),
      aba: sh.getName(),
      colunas_novas: novasColunas
    });
  } catch (erro) {
    return resposta({ ok: false, erro: String(erro) });
  }
}

// ---------- utilidades ----------

function lerHeaders(sh) {
  var n = Math.max(sh.getLastColumn(), 1);
  return sh.getRange(1, 1, 1, n).getValues()[0];
}

/** Índice (0-based) da coluna cujo cabeçalho bate (ignora espaços e maiúsculas). */
function indiceDe(headers, nomeOuChave) {
  var alvo = String(nomeOuChave).trim().toLowerCase();
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().toLowerCase() === alvo) return i;
  }
  return -1;
}

/**
 * Teste manual: selecione "teste" e clique ▶ para gravar uma linha de exemplo.
 */
function teste() {
  var falso = { parameter: {
    "entry.2097075382": "Teste",
    "entry.685256455": "Coca-Cola",
    "entry.1079387516": "1",
    "entry.2118286110": "TESTE AUTOMATICO — pode apagar esta linha",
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

/**
 * ⭐ Disparado "Ao enviar o formulário" (acionador da planilha) para os
 * pedidos que chegam pelo FORMULÁRIO GOOGLE. Agora localiza a coluna
 * STATUS NF pelo cabeçalho — continua certa mesmo com colunas sendo
 * inseridas pela coluna D pelo gravarPedido (site).
 *
 * IMPORTANTE: apague a versão antiga (número fixo 33) do Código.gs
 * para não haver função duplicada no projeto!
 */
function preencherStatusNF(e) {
  const NOME_ABA = 'Respostas ao formulário 1';

  const sheet = e && e.range
    ? e.range.getSheet()
    : SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOME_ABA);

  if (!sheet || sheet.getName() !== NOME_ABA) return;

  const linha = e && e.range ? e.range.getRow() : sheet.getLastRow();
  if (linha <= 1) return;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const colIdx = headers.map(function (v) { return String(v).trim().toLowerCase(); })
                        .indexOf('status nf');
  if (colIdx < 0) return;

  const celulaStatus = sheet.getRange(linha, colIdx + 1);
  if (String(celulaStatus.getValue() || '').trim() === '') {
    celulaStatus.setValue('Aguardando NF');
  }
}
