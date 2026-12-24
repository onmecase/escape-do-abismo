// =========================================================================
// MOTOR DE RAMIFICAÇÕES PERMANENTES & IA - UNIVERSO PLOTTWIST (PLANILHA 2)
// =========================================================================
var GEMINI_API_KEY = "";

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    garantirEstruturaAbas(ss);
    var arvore = listarNosUniverso(ss);
    return responderJSON({ status: "ok", arvoreUniverso: arvore });
  } catch (err) {
    return responderJSON({ status: "erro", msg: err.message });
  }
}

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    garantirEstruturaAbas(ss);
    var dados = JSON.parse(e.postData.contents);

    if (dados.tipo === "bau") {
      salvarNoBauSolido(ss, dados);
      return responderJSON({ status: "ok", msg: "Item solidificado no Baú!" });
    }

    if (dados.idNoExistente) {
      var noSalvo = buscarNoPorId(ss, dados.idNoExistente);
      if (noSalvo) {
        return responderJSON({ status: "ok", origem: "ramificacao_permanente", no: noSalvo });
      }
    }

    var novoNo = gerarCapituloComGemini(dados);
    salvarNoNaArvore(ss, novoNo, dados);

    if (dados.idPai && dados.idPai !== "RAIZ" && typeof dados.indiceOpcaoPai === "number") {
      vincularFilhoNoPai(ss, dados.idPai, dados.indiceOpcaoPai, novoNo.idNo);
    }

    return responderJSON({ status: "ok", origem: "nova_ramificacao", no: novoNo });
  } catch (err) {
    return responderJSON({ status: "erro", msg: err.message });
  }
}

function garantirEstruturaAbas(ss) {
  var abaArvore = ss.getSheetByName("Universo_Ramificacoes");
  if (!abaArvore) abaArvore = ss.insertSheet("Universo_Ramificacoes");
  if (abaArvore.getLastRow() === 0) {
    abaArvore.appendRow(["ID_NO", "ID_PAI", "AUTOR_EMAIL", "AUTOR_NOME", "TITULO_SALA", "TEXTO_ROBUSTO", "OPCOES_JSON", "DATA"]);
  }

  var abaBau = ss.getSheetByName("Bau_Solido_Leitores");
  if (!abaBau) abaBau = ss.insertSheet("Bau_Solido_Leitores");
  if (abaBau.getLastRow() === 0) {
    abaBau.appendRow(["EMAIL", "CODIGO", "NOME_ITEM", "LINK_AFILIADO", "STATUS", "DATA"]);
  }
}

function gerarCapituloComGemini(dados) {
  if (!GEMINI_API_KEY || GEMINI_API_KEY === "") {
    throw new Error("Configure a GEMINI_API_KEY no Código.gs da Planilha 2.");
  }

  var mochilaTexto = (dados.itensMochila || []).map(function(i) {
    return "- " + (i.nome || i.categoria) + " (Link: " + (i.link || "") + ")";
  }).join("\n");

  var catalogoTexto = (dados.catalogoAmostra || []).slice(0, 15).map(function(i) {
    return "- " + (i.nome || i.categoria) + " | Link: " + (i.link || "");
  }).join("\n");

  var prompt = "Você é o Arquiteto do Universo de 'Escape do Abismo (PlotTwistList)'.\n" +
    "Escreva um capítulo imersivo em português do Brasil (3 a 4 parágrafos ricos, separados por \\n\\n).\n" +
    "Ficha do Protagonista: Nome=" + (dados.nomeLeitor || "Viajante") + ", Gênero=" + dados.genero +
    ", Momento de Vida=" + dados.categoria + ", Natureza=" + dados.natureza + ".\n" +
    "Tema/Desejo do Leitor: " + dados.tema + "\n" +
    (dados.resumoAnterior ? "Contexto da sala anterior: " + dados.resumoAnterior + "\n" : "") +
    (dados.coringaComprado ? "CORINGA SOLIDIFICADO: O jogador comprou '" + dados.coringaComprado + "' e deve usá-lo para escapar!\n" : "") +
    "Itens na Mochila:\n" + mochilaTexto + "\n\n" +
    "Catálogo de Referência:\n" + catalogoTexto + "\n\n" +
    "REGRAS OBRIGATÓRIAS:\n" +
    "1. Crie exatamente 5 opções de ação para esta sala, cada uma ligada a um produto real da mochila ou do catálogo acima, mantendo exatamente o link correspondente.\n" +
    "2. Responda EXCLUSIVAMENTE com um JSON válido neste formato exato, sem crases markdown:\n" +
    '{"titulo":"Título da Sala","texto":"Parágrafo 1\\n\\nParágrafo 2\\n\\nParágrafo 3","opcoes":[{"acao":"O que o jogador faz","produto":"Nome exato do produto","link":"URL exata do produto"}]}';

  var url = "https://googleapis.com" + GEMINI_API_KEY;
  var resp = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { temperature: 0.85, responseMimeType: "application/json" }
    }),
    muteHttpExceptions: true
  });

  var jsonResp = JSON.parse(resp.getContentText());
  if (jsonResp.error) {
    throw new Error("Erro Gemini: " + jsonResp.error.message);
  }

  var textoGerado = jsonResp.candidates[0].content.parts[0].text;
  textoGerado = textoGerado.replace(/```json/gi, "").replace(/```/g, "").trim();
  var parsed = JSON.parse(textoGerado);

  var prefixo = (dados.idPai && dados.idPai !== "RAIZ") ? "RAM" : "CAP1";
  parsed.idNo = prefixo + "_" + new Date().getTime();
  return parsed;
}

function salvarNoNaArvore(ss, no, dados) {
  var aba = ss.getSheetByName("Universo_Ramificacoes");
  aba.appendRow([
    no.idNo,
    dados.idPai || "RAIZ",
    dados.emailLeitor || "",
    dados.nomeLeitor || "Viajante",
    no.titulo,
    no.texto,
    JSON.stringify(no.opcoes || []),
    new Date()
  ]);
}

function listarNosUniverso(ss) {
  var aba = ss.getSheetByName("Universo_Ramificacoes");
  var valores = aba.getDataRange().getValues();
  var lista = [];
  for (var i = valores.length - 1; i >= 1; i--) {
    if (valores[i][0]) {
      lista.push({
        idNo: String(valores[i][0]),
        idPai: String(valores[i][1]),
        autor: String(valores[i][3] || "Viajante"),
        titulo: String(valores[i][4] || "Capítulo")
      });
    }
  }
  return lista;
}

function buscarNoPorId(ss, idNo) {
  var aba = ss.getSheetByName("Universo_Ramificacoes");
  var valores = aba.getDataRange().getValues();
  for (var i = 1; i < valores.length; i++) {
    if (String(valores[i][0]) === String(idNo)) {
      return {
        idNo: String(valores[i][0]),
        titulo: String(valores[i][4]),
        texto: String(valores[i][5]),
        opcoes: JSON.parse(valores[i][6] || "[]")
      };
    }
  }
  return null;
}

function vincularFilhoNoPai(ss, idPai, indiceOpcao, idFilho) {
  var aba = ss.getSheetByName("Universo_Ramificacoes");
  var valores = aba.getDataRange().getValues();
  for (var i = 1; i < valores.length; i++) {
    if (String(valores[i][0]) === String(idPai)) {
      var opcoes = JSON.parse(valores[i][6] || "[]");
      if (opcoes[indiceOpcao]) {
        opcoes[indiceOpcao].proximoNoId = idFilho;
        aba.getRange(i + 1, 7).setValue(JSON.stringify(opcoes));
      }
      break;
    }
  }
}

function salvarNoBauSolido(ss, dados) {
  var aba = ss.getSheetByName("Bau_Solido_Leitores");
  aba.appendRow([
    dados.email || "",
    "{@CORINGA}",
    dados.nome || "",
    dados.link || "",
    dados.status || "SOLIDIFICADO",
    new Date()
  ]);
}

function responderJSON(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
