// ==============================================================
//  WEB APP — recebe os pedidos do site e grava na planilha.
//
//  • Carimbo, data+hora, fornecedor e Status NF ("Aguardando NF") automáticos
//  • Itens "fora da lista" viram colunas com o NOME DIGITADO, inseridas
//    a partir da coluna D — permanentes, reutilizadas nos próximos pedidos
//  • Se chamado SEM parâmetros de pedido, retorna a lista de itens extras
//    (para o site montar a lista "Itens do pedido" dinamicamente)
//  • Colunas localizadas pelo CABEÇALHO — à prova de deslocamentos
//
//  ⚡ ATUALIZAÇÃO: cole ESTA versão em gravarPedido.gs (substitua tudo),
//     salve e: Implantar → Gerenciar implantações → ✏️ →
//     Versão: "Nova versão" → Implantar (a URL /exec é a mesma)
// ==============================================================

var ABA_RESPOSTAS = "Respostas ao formulário 1";

// Itens fora da lista começam a ser inseridos nesta coluna
var COLUNA_INICIO_NOVOS = 4;   // D

// Produtos da LISTA FIXA: entry id + cabeçalho EXATO da coluna na planilha
var PRODUTOS = [
  { id: "684826543",   hdr: " [Água Tônica (Lata 350ml) - Fardo]" },
  { id: "943652278",   hdr: " [Cerveja Heineken (Lata 350ml) - Fardo]" },
  { id: "813338237",   hdr: " [Coca-Cola Original (Lata 350ml) - Fardo]" },
  { id: "1036086817",  hdr: " [Cola-Cola Original (600ml) - Fardo]" },          // typo do original
  { id: "1276858744",  hdr: " [Coca-Cola Original (200ml Pet) - Fardo]" },
  { id: "911398148",   hdr: " [Coca-Cola Zero (Lata 350ml) - Fardo]" },
  { id: "697862842",   hdr: " [Coca-Cola Zero (600ml) - Fardo]" },
  { id: "1844174207",  hdr: " [Coca-Cola zero Cafeína (Lata 350ml) - Fardo]" },
  { id: "724785337",   hdr: " [Guaraná Antartica Original (Lata 350ml) - Fardo]" },
  { id: "2102335489",  hdr: " [Guaraná Antartica Original (600ml) - Fardo]" },
  { id: "1862707843",  hdr: " [Guaraná Antartica Zero (Lata 350ml) - Fardo]" },
  { id: "1882838168",  hdr: " [Guarará Antarctica Zero (600ml) -Fardo]" },      // typo do original
  { id: "1059156049",  hdr: " [Fanta Laranja (Lata 350ml) - Fardo]" },
  { id: "2073388033",  hdr: " [Fanta Uva (Lata 350ml) - Fardo]" },
  { id: "189853921",   hdr: " [H2O - (500ml) - Fardo]" },
  { id: "646221695",   hdr: " [Limoneto (500ml - Fardo]" },                     // typo do original
  { id: "194822820",   hdr: " [Schweppes Original (Lata 350ml) - Fardo]" },
  { id: "620208777",   hdr: " [Schweppes Água Tônica (Lata 350ml) - Fardo]" },
  { id: "1795869959",  hdr: " [Schweppes Citrus (Lata 350ml) - Fardo]" },
  { id: "116700442",   hdr: " [Sprite Original (Lata 350ml) - Fardo]" },
  { id: "669357667",   hdr: " [Sprite Original (600ml) - Fardo]" },
  { id: "873035710",   hdr: " [Sprite Zero (Lata 350ml) - Fardo]" },
  { id: "974393632",   hdr: " [Sprite Zero (600ml) - Fardo]" },
  { id: "1714844994",  hdr: " [Suco Dell Vale Pêssego (Lata 350ml) - Fardo]" },
  { id: "1533081317",  hdr: " [Suco Dell Vale Uva (Lata 350ml) - Fardo]" }
];
var GELO_ID = "1079387516";
var GELO_HDR = " [GELO (Pacote)]";

/** GET e POST funcionam dos dois jeitos (o site usa GET com query). */
function doGet(e) { return processar(e); }
function doPost(e) { return processar(e); }

function processar(e) {
  try {
    var p = (e && e.parameter) || {};
    if (!ehPedido(p)) return listarExtras();   // chamada sem pedido = pedir lista de extras

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(ABA_RESPOSTAS) || ss.getSheets()[0];
    var headers = lerHeaders(sh);

    // -------------------------------------------------------------
    // 1) Itens fora da lista: agrupa (soma repetidos) e cria as
    //    colunas que faltam, a partir da coluna D (empurrando o resto)
    // -------------------------------------------------------------
    var outros = agruparOutros(p);
    var novasColunas = 0;
    outros.ordem.forEach(function (o) {
      if (indiceDe(headers, o.chave) < 0) {
        var pos = COLUNA_INICIO_NOVOS + novasColunas;   // D, depois E, depois F…
        sh.insertColumns(pos, 1);                        // empurra o resto pra frente
        sh.getRange(1, pos).setValue(o.nome);            // cabeçalho = nome digitado
        headers.splice(pos - 1, 0, o.nome);
        novasColunas++;
      }
    });

    // -------------------------------------------------------------
    // 2) Monta a linha — toda coluna localizada pelo cabeçalho
    // -------------------------------------------------------------
    headers = lerHeaders(sh);   // relê após as inserções
    var row = [];
    for (var i = 0; i < Math.max(sh.getLastColumn(), 1); i++) row.push("");

    var diag = { colunas_faltando: [] };
    function escrever(hdr, valor, rotulo) {
      var idx = indiceDe(headers, hdr);
      if (idx >= 0) { row[idx] = valor; return idx; }
      diag.colunas_faltando.push(rotulo || hdr);
      return -1;
    }

    escrever("Carimbo de data/hora", new Date());
    escrever("Solicitante", p["entry.2097075382"] || "");
    escrever("Data do Pedido", p["entry.2005192686"] || "");
    var colForn = escrever("Pedido feito para qual fornecedor?", p["entry.685256455"] || "");
    PRODUTOS.forEach(function (prod) {
      var v = p["entry." + prod.id];
      escrever(prod.hdr, v ? Number(v) : "", prod.id);
    });
    var gelo = p["entry." + GELO_ID];
    escrever(GELO_HDR, gelo ? Number(gelo) : "", GELO_ID);
    escrever("Observações Gerais:", p["entry.2118286110"] || "");
    escrever("Coluna 30", "");
    escrever("STATUS NF", "Aguardando NF");   // ⭐ automático
    // VALOR TOTAL fica em branco de propósito

    // itens fora da lista (colunas garantidas no passo 1)
    outros.ordem.forEach(function (o) {
      var idx = indiceDe(headers, o.chave);
      if (idx >= 0) row[idx] = outros.mapa[o.chave];
    });

    sh.appendRow(row);

    return resposta({
      ok: true,
      linha: sh.getLastRow(),
      aba: sh.getName(),
      colunas_novas: novasColunas,
      fornecedor: p["entry.685256455"] || "",
      fornecedor_coluna: colForn + 1,
      itens_descartados: diag.colunas_faltando      // headers que NÃO existem na planilha
    });
  } catch (erro) {
    return resposta({ ok: false, erro: String(erro) });
  }
}

// ---------------------------------------------------------------
// Lista de extras: devolve os itens "fora da lista" já cadastrados
// (colunas cujo cabeçalho não é de nenhum item fixo) — o site usa
// isso para montar a lista de itens permanentemente.
// ---------------------------------------------------------------
function listarExtras() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(ABA_RESPOSTAS) || ss.getSheets()[0];
    var headers = lerHeaders(sh);
    var conhecidas = nomesConhecidos();
    var extras = [];
    for (var i = COLUNA_INICIO_NOVOS - 1; i < headers.length; i++) {
      var nome = String(headers[i]).trim();
      if (!nome) continue;
      if (conhecidas.indexOf(nome.toLowerCase()) >= 0) continue;
      extras.push(nome);
    }
    return resposta({ ok: true, extras: extras });
  } catch (erro) {
    return resposta({ ok: false, extras: [], erro: String(erro) });
  }
}

function nomesConhecidos() {
  var lista = [
    "pedido feito para qual fornecedor?",
    "observações gerais:",
    GELO_HDR,
    "coluna 30",
    "status nf",
    "valor total"
  ];
  PRODUTOS.forEach(function (prod) { lista.push(prod.hdr); });
  return lista.map(function (s) { return String(s).trim().toLowerCase(); });
}

// ---------------------------------------------------------------
// utilidades
// ---------------------------------------------------------------

/** É um pedido (tem algum parâmetro de entrada) ou uma consulta de lista? */
function ehPedido(p) {
  return !!(p["entry.2097075382"] || p["entry.685256455"] || p["entry.1079387516"] || p["outroNome1"]);
}

/** Agrupa os itens fora da lista por nome (repetidos somam). */
function agruparOutros(p) {
  var mapa = {};
  var ordem = [];
  for (var k = 1; k <= 20; k++) {
    var nome = String(p["outroNome" + k] || "").trim();
    var qtd = Number(p["outroQtd" + k]);
    if (!nome || !(qtd > 0)) continue;
    var chave = nome.toLowerCase();
    if (mapa[chave] === undefined) {
      mapa[chave] = 0;
      ordem.push({ nome: nome, chave: chave });
    }
    mapa[chave] += qtd;
  }
  return { mapa: mapa, ordem: ordem };
}

function lerHeaders(sh) {
  var n = Math.max(sh.getLastColumn(), 1);
  return sh.getRange(1, 1, 1, n).getValues()[0];
}

/** Índice (0-based) da coluna cujo cabeçalho bate (ignora espaços/maiúsculas). */
function indiceDe(headers, nomeOuChave) {
  var alvo = String(nomeOuChave).trim().toLowerCase();
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().toLowerCase() === alvo) return i;
  }
  return -1;
}

/** Teste manual: selecione "teste" e clique ▶ (grava uma linha de exemplo). */
function teste() {
  var falso = { parameter: {
    "entry.2097075382": "Teste",
    "entry.685256455": "Coca-Cola",
    "entry.1079387516": "1",
    "entry.2118286110": "TESTE AUTOMATICO — pode apagar esta linha"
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
 * pedidos vindos do FORMULÁRIO GOOGLE. Localiza a coluna STATUS NF pelo
 * cabeçalho — continua certa com as inserções de colunas pelo site.
 *
 * IMPORTANTE: apague a versão antiga (número fixo) do Código.gs!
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
