// ============================================================================
// CONFIGURAÇÃO
// ============================================================================
// A chave NÃO fica mais hardcoded aqui. Configure em:
// Editor do Apps Script >  Configurações do projeto > Propriedades do script

function getGeminiApiKey() {
  var chave = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!chave) {
    throw new Error("GEMINI_API_KEY não configurada em Propriedades do script. " +
      "Vá em Configurações do projeto > Propriedades do script e adicione GEMINI_API_KEY.");
  }
  return chave;
}

var MODELO = "gemini-3.5-flash"; // modelo estável (GA) atual — confirmado ainda válido/GA
var LOTE_MAX_EMAILS = 10;        // quantos .eml agrupar por chamada à IA
var LIMITE_TEMPO_MS = 5 * 60 * 1000; // margem de segurança (5 min) antes do limite de 6 min
var MAX_TENTATIVAS_IA = 3;       // quantas vezes tentar de novo em caso de erro 503/429
var ESPERA_BASE_RETRY_MS = 8000; // espera inicial entre tentativas (cresce a cada retry) — 8s/16s/32s
var ESPERA_ENTRE_LOTES_MS = 4500; // espera entre lotes bem-sucedidos, para respeitar RPM da cota gratuita
var NOME_ABA_PROCESSADOS = "IDsProcessados"; // aba de controle (não editar manualmente)

/**
 * Função principal / ponto de entrada do script.
 *
 * PROPÓSITO:
 * Varre todas as conversas do Gmail marcadas com o marcador "EmailsComAnexos",
 * extrai os e-mails anexados em formato .eml de cada conversa, envia para a IA
 * (Gemini) em lotes, e grava o resultado na planilha do Google Sheets.
 *
 * MUDANÇA IMPORTANTE EM RELAÇÃO À VERSÃO ANTERIOR:
 * Antes, se um lote de uma conversa falhasse, a conversa INTEIRA (todos os
 * .eml dela) era reprocessada do zero na próxima execução — mesmo os .eml
 * que já tinham sido classificados com sucesso. Isso multiplicava chamadas
 * à IA desnecessariamente e piorava o rate limit.
 * Agora, cada .eml processado com sucesso é registrado na aba "IDsProcessados"
 * (chave = idMensagem + nomeArquivo). Antes de montar um lote, o script pula
 * qualquer .eml que já esteja nessa aba. Assim, uma nova execução só reenvia
 * o que realmente falhou.
 *
 * @returns {void}
 */
function extrairDadosDeAnexosEml() {
  var inicio = new Date().getTime();
  var nomeMarcador = "EmailsComAnexos";
  var arquivoPlanilha = SpreadsheetApp.openById("1KNALGKLTqYrlUCkzcX14X2o9pq74uWjf5mBoveMWFdw");
  var planilha = arquivoPlanilha.getSheetByName("Pagina1");
  var abaProcessados = obterOuCriarAbaProcessados(arquivoPlanilha);
  var chavesProcessadas = carregarChavesProcessadas(abaProcessados);

  var marcador = GmailApp.getUserLabelByName(nomeMarcador);

  if (!marcador) {
    Logger.log("Marcador não encontrado! Crie o marcador '" + nomeMarcador + "' no Gmail primeiro.");
    return;
  }

  var conversas = marcador.getThreads();
  Logger.log("Encontradas " + conversas.length + " conversas para processar.");

  for (var i = 0; i < conversas.length; i++) {
    // Verifica tempo restante para não estourar o limite de execução
    if (new Date().getTime() - inicio > LIMITE_TEMPO_MS) {
      Logger.log("Tempo limite se aproximando. Parando aqui. Rode a função novamente para continuar.");
      agendarContinuacao();
      return;
    }

    var mensagens = conversas[i].getMessages();
    var loteTextos = [];   // textos limpos do lote atual (apenas .eml NOVOS, ainda não processados)
    var loteNomes = [];    // nomes dos anexos do lote atual
    var loteChaves = [];   // chave idMensagem|nomeArquivo de cada item do lote atual
    var totalEmlEncontrados = 0; // total de .eml vistos nessa conversa (novos + já processados)
    var totalNovosParaProcessar = 0; // quantos .eml novos essa conversa tinha para enviar à IA
    var conversaTeveFalha = false; // true se algum lote NOVO dessa conversa não foi processado com sucesso

    for (var j = 0; j < mensagens.length; j++) {
      var msgPrincipal = mensagens[j];
      var idMsg = msgPrincipal.getId();
      var emlsDaMensagem = extrairEmlsAninhados(idMsg);

      Logger.log("Mensagem " + (j + 1) + ": " + emlsDaMensagem.length + " .eml encontrados via Gmail API.");

      for (var k = 0; k < emlsDaMensagem.length; k++) {
        var emlInfo = emlsDaMensagem[k];
        totalEmlEncontrados++;

        var chave = idMsg + "|" + emlInfo.nome;
        if (chavesProcessadas.has(chave)) {
          // Já processado com sucesso numa execução anterior — pula, não reenvia.
          continue;
        }

        var textoLimpo = limparTextoEml(emlInfo.conteudo);
        loteTextos.push(textoLimpo);
        loteNomes.push({ assunto: msgPrincipal.getSubject(), anexo: emlInfo.nome });
        loteChaves.push(chave);
        totalNovosParaProcessar++;

        // Quando o lote atingir o tamanho máximo, envia para a IA de uma vez
        if (loteTextos.length >= LOTE_MAX_EMAILS) {
          var sucessoLote = processarLote(loteTextos, loteNomes, planilha);
          if (!sucessoLote) {
            conversaTeveFalha = true;
          } else {
            registrarChavesProcessadas(abaProcessados, loteChaves, chavesProcessadas);
          }
          loteTextos = [];
          loteNomes = [];
          loteChaves = [];
          Utilities.sleep(ESPERA_ENTRE_LOTES_MS); // respeita rate limit entre lotes
        }
      }
    }

    // Processa o que sobrou do lote (menos que o máximo)
    if (loteTextos.length > 0) {
      var sucessoUltimoLote = processarLote(loteTextos, loteNomes, planilha);
      if (!sucessoUltimoLote) {
        conversaTeveFalha = true;
      } else {
        registrarChavesProcessadas(abaProcessados, loteChaves, chavesProcessadas);
      }
      Utilities.sleep(ESPERA_ENTRE_LOTES_MS);
    }

    // Remove o marcador quando não sobrar nada pendente para essa conversa:
    // - se não havia .eml novos (tudo já tinha sido processado antes), ou
    // - se havia .eml novos e todos foram processados com sucesso agora.
    if (totalEmlEncontrados > 0 && totalNovosParaProcessar === 0) {
      conversas[i].removeLabel(marcador);
      Logger.log("Conversa " + (i + 1) + "/" + conversas.length + ": nada pendente (já processada antes). Marcador removido.");
    } else if (totalNovosParaProcessar > 0 && !conversaTeveFalha) {
      conversas[i].removeLabel(marcador);
      Logger.log("Conversa " + (i + 1) + "/" + conversas.length + " concluída (" + totalNovosParaProcessar + " .eml novos). Marcador removido.");
    } else if (conversaTeveFalha) {
      Logger.log("Conversa " + (i + 1) + "/" + conversas.length + ": houve falha em pelo menos um lote novo. Marcador MANTIDO (só o que faltou será reenviado).");
    } else {
      Logger.log("Conversa " + (i + 1) + "/" + conversas.length + ": nenhum .eml encontrado. Marcador MANTIDO para investigação.");
    }
  }

  Logger.log("Todos os anexos foram processados!");
  removerTriggersDeContinuacao();
}

/**
 * Retorna a aba de controle "IDsProcessados", criando-a se ainda não existir.
 * Essa aba guarda, um por linha, a chave (idMensagem|nomeArquivo) de cada
 * .eml já classificado com sucesso pela IA — é o que permite pular .eml
 * já processados em execuções futuras, evitando reenvio desnecessário.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} arquivoPlanilha
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function obterOuCriarAbaProcessados(arquivoPlanilha) {
  var aba = arquivoPlanilha.getSheetByName(NOME_ABA_PROCESSADOS);
  if (!aba) {
    aba = arquivoPlanilha.insertSheet(NOME_ABA_PROCESSADOS);
    aba.appendRow(["chave (idMensagem|nomeArquivo)"]);
    aba.hideSheet();
  }
  return aba;
}

/**
 * Carrega todas as chaves já registradas na aba de controle para um Set em
 * memória, usado para checagem rápida (O(1)) durante o loop principal.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} abaProcessados
 * @returns {Set<string>}
 */
function carregarChavesProcessadas(abaProcessados) {
  var ultimaLinha = abaProcessados.getLastRow();
  var chaves = new Set();
  if (ultimaLinha < 2) return chaves; // só tem o cabeçalho

  var valores = abaProcessados.getRange(2, 1, ultimaLinha - 1, 1).getValues();
  for (var i = 0; i < valores.length; i++) {
    if (valores[i][0]) chaves.add(String(valores[i][0]));
  }
  return chaves;
}

/**
 * Grava um lote de chaves recém-processadas com sucesso na aba de controle,
 * e também atualiza o Set em memória (para o resto da execução atual já
 * saber que esses .eml estão feitos).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} abaProcessados
 * @param {Array<string>} chaves
 * @param {Set<string>} chavesProcessadasEmMemoria
 * @returns {void}
 */
function registrarChavesProcessadas(abaProcessados, chaves, chavesProcessadasEmMemoria) {
  if (chaves.length === 0) return;
  var linhas = chaves.map(function(c) { return [c]; });
  abaProcessados.getRange(abaProcessados.getLastRow() + 1, 1, linhas.length, 1).setValues(linhas);
  for (var i = 0; i < chaves.length; i++) {
    chavesProcessadasEmMemoria.add(chaves[i]);
  }
}

/**
 * Busca, dentro de uma mensagem específica do Gmail, todos os anexos que são
 * e-mails encapsulados (.eml / MIME type "message/rfc822").
 * (sem mudanças em relação à versão anterior)
 *
 * @param {string} idMensagem
 * @returns {Array<{nome: string, conteudo: string}>}
 */
function extrairEmlsAninhados(idMensagem) {
  var resultado = [];
  var msg;

  try {
    msg = Gmail.Users.Messages.get("me", idMensagem, { format: "full" });
  } catch (e) {
    Logger.log("Erro ao buscar mensagem via Gmail API: " + e.toString());
    return resultado;
  }

  if (!msg.payload) return resultado;

  percorrerPartes(msg.payload, idMensagem, resultado);
  return resultado;
}

/**
 * Percorre recursivamente a árvore de partes MIME de uma mensagem do Gmail.
 * (sem mudanças em relação à versão anterior)
 */
function percorrerPartes(parte, idMensagem, resultado) {
  if (!parte) return;

  var mimeType = parte.mimeType || "";
  var nomeArquivo = parte.filename || "";

  var pareceEml = mimeType === "message/rfc822" || nomeArquivo.toLowerCase().endsWith(".eml");

  if (pareceEml) {
    var dadosBase64 = null;

    if (parte.body && parte.body.data) {
      dadosBase64 = parte.body.data;
    } else if (parte.body && parte.body.attachmentId) {
      try {
        var anexo = Gmail.Users.Messages.Attachments.get("me", idMensagem, parte.body.attachmentId);
        dadosBase64 = anexo.data;
      } catch (e) {
        Logger.log("Erro ao baixar anexo: " + e.toString());
      }
    }

    if (dadosBase64) {
      try {
        var bytes;

        if (Array.isArray(dadosBase64)) {
          bytes = dadosBase64;
        } else {
          bytes = decodificarBase64UrlSeguro(dadosBase64);
        }

        var conteudoTexto = Utilities.newBlob(bytes).getDataAsString();
        resultado.push({
          nome: nomeArquivo || ("email_anexado_" + resultado.length + ".eml"),
          conteudo: conteudoTexto
        });
      } catch (e) {
        Logger.log("Falha ao decodificar anexo '" + nomeArquivo + "': " + e.toString());
      }
    }
  }

  if (parte.parts && parte.parts.length > 0) {
    for (var i = 0; i < parte.parts.length; i++) {
      percorrerPartes(parte.parts[i], idMensagem, resultado);
    }
  }
}

/**
 * Monta um prompt com vários e-mails de uma vez, envia para a IA (Gemini) e
 * grava os resultados na planilha.
 * (lógica interna igual à versão anterior — quem mudou foi o CHAMADOR, que
 * agora só passa .eml ainda não processados)
 *
 * @param {Array<string>} textos
 * @param {Array<{assunto: string, anexo: string}>} nomes
 * @param {GoogleAppsScript.Spreadsheet.Sheet} planilha
 * @returns {boolean}
 */
function processarLote(textos, nomes, planilha) {
  var promptEmails = "";
  for (var i = 0; i < textos.length; i++) {
    promptEmails += "\n\n--- EMAIL " + (i + 1) + " ---\n" + textos[i];
  }

  var prompt = "Você é um assistente especialista em analisar chamados de suporte/TI. " +
    "Abaixo há " + textos.length + " e-mails de abertura/fechamento de chamados, cada um separado por '--- EMAIL N ---'. " +
    "Para CADA e-mail, extraia de forma curta e objetiva: o tipo de chamado (abertura ou fechamento) e a ação/serviço realizado ou solicitado. " +
    "Responda em formato JSON, um array de objetos com os campos: \"numero\" (o N do email), \"tipo\" (abertura/fechamento), \"resumo\" (curto, direto). " +
    "Não escreva nada fora do JSON." +
    promptEmails;

  var respostaIA = chamarGeminiAI(prompt);
  var itens = null;

  if (!respostaIA.sucesso) {
    planilha.appendRow([new Date(), "LOTE (" + textos.length + " emails) - FALHA", nomes.map(function(n){return n.anexo;}).join(", "), "", respostaIA.texto, ""]);
    return false;
  }

  try {
    var jsonLimpo = respostaIA.texto.replace(/```json|```/g, "").trim();
    itens = JSON.parse(jsonLimpo);
  } catch (e) {
    Logger.log("Falha ao parsear JSON do lote: " + e.toString());
  }

  if (itens && Array.isArray(itens)) {
    for (var i = 0; i < itens.length; i++) {
      var idx = (itens[i].numero || (i + 1)) - 1;
      var nomeInfo = nomes[idx] || {};

      var textoParaDetectar = (nomeInfo.assunto || "") + " " + (itens[i].resumo || "");
      var periodicidade = determinarPeriodicidade(textoParaDetectar);

      planilha.appendRow([
        new Date(),
        nomeInfo.assunto || "",
        nomeInfo.anexo || "",
        itens[i].tipo || "",
        itens[i].resumo || "",
        periodicidade.texto
      ]);

      if (periodicidade.cor) {
        var linhaEscrita = planilha.getLastRow();
        planilha.getRange(linhaEscrita, 6).setBackground(periodicidade.cor);
      }
    }
    return true;
  } else {
    planilha.appendRow([new Date(), "LOTE (" + textos.length + " emails)", nomes.map(function(n){return n.anexo;}).join(", "), "", respostaIA.texto, ""]);
    return true;
  }
}

/**
 * Detecta a periodicidade de um serviço a partir de um texto livre.
 * (sem mudanças em relação à versão anterior)
 */
function determinarPeriodicidade(texto) {
  var textoMin = (texto || "").toLowerCase();

  if (/\bquinzenal(mente)?\b/.test(textoMin)) {
    return { texto: "Quinzenal", cor: "#9FC5E8" };
  }
  if (/\bmensal(mente)?\b/.test(textoMin)) {
    return { texto: "Mensal", cor: "#F4B6C2" };
  }
  if (/\bsemanal(mente)?\b/.test(textoMin)) {
    return { texto: "Semanal", cor: "#FFF2A8" };
  }

  return { texto: "", cor: null };
}

/**
 * Decodifica uma string em base64url para bytes brutos.
 * (sem mudanças em relação à versão anterior)
 */
function decodificarBase64UrlSeguro(dados) {
  if (dados === null || dados === undefined) {
    throw new Error("dados veio nulo/indefinido");
  }

  var s = String(dados);

  s = s.replace(/-/g, "+").replace(/_/g, "/");
  s = s.replace(/[\r\n\s]/g, "");

  var resto = s.length % 4;
  if (resto === 2) {
    s += "==";
  } else if (resto === 3) {
    s += "=";
  } else if (resto === 1) {
    s = s.substring(0, s.length - 1);
  }

  return Utilities.base64Decode(s);
}

/**
 * Limpa e reduz o texto bruto de um arquivo .eml antes de enviá-lo à IA.
 * (sem mudanças em relação à versão anterior)
 */
function limparTextoEml(conteudoEml) {
  var linhas = conteudoEml.split("\n");
  var linhasFiltradas = linhas.filter(function(linha) {
    return !linha.match(/^(MIME-Version|Content-Type|Content-Transfer-Encoding|X-[-A-Za-z]+|Received):/i);
  });
  return linhasFiltradas.slice(0, 150).join("\n");
}

/**
 * Faz a chamada HTTP à API do Gemini (generateContent) com retry automático.
 * Mudança: usa getGeminiApiKey() ao invés de constante hardcoded, e os
 * tempos de espera entre tentativas agora vêm de ESPERA_BASE_RETRY_MS (8s
 * base, dobrando: 8s/16s/32s) para respeitar melhor a janela de 1 minuto do
 * rate limit da camada gratuita.
 *
 * @param {string} promptTexto
 * @returns {{sucesso: boolean, texto: string}}
 */
function chamarGeminiAI(promptTexto) {
  var url = "https://generativelanguage.googleapis.com/v1beta/models/" + MODELO + ":generateContent?key=" + getGeminiApiKey();

  var payload = {
    "contents": [{ "parts": [{ "text": promptTexto }] }]
  };

  var options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  var ultimoErro = "";

  for (var tentativa = 1; tentativa <= MAX_TENTATIVAS_IA; tentativa++) {
    try {
      var resposta = UrlFetchApp.fetch(url, options);
      var codigo = resposta.getResponseCode();
      var texto = resposta.getContentText();

      if (codigo === 200) {
        var json = JSON.parse(texto);
        if (json.candidates && json.candidates[0].content.parts[0].text) {
          return { sucesso: true, texto: json.candidates[0].content.parts[0].text.trim() };
        } else {
          return { sucesso: false, texto: "IA retornou 200 mas sem texto utilizável: " + texto.substring(0, 300) };
        }
      }

      if (codigo === 503 || codigo === 429) {
        ultimoErro = "Erro HTTP " + codigo + ": " + texto.substring(0, 300);
        Logger.log("Tentativa " + tentativa + "/" + MAX_TENTATIVAS_IA + " falhou (" + codigo + "). " +
          (tentativa < MAX_TENTATIVAS_IA ? "Tentando novamente..." : "Sem mais tentativas."));

        if (tentativa < MAX_TENTATIVAS_IA) {
          Utilities.sleep(ESPERA_BASE_RETRY_MS * Math.pow(2, tentativa - 1));
          continue;
        }
      } else {
        Logger.log("Erro HTTP " + codigo + " (não elegível para retry): " + texto);
        return { sucesso: false, texto: "Erro na IA (HTTP " + codigo + "): " + texto.substring(0, 300) };
      }
    } catch (erro) {
      ultimoErro = "Erro na IA: " + erro.toString();
      Logger.log("Tentativa " + tentativa + "/" + MAX_TENTATIVAS_IA + " lançou exceção: " + erro.toString());
      if (tentativa < MAX_TENTATIVAS_IA) {
        Utilities.sleep(ESPERA_BASE_RETRY_MS * Math.pow(2, tentativa - 1));
      }
    }
  }

  return { sucesso: false, texto: ultimoErro || "Falha desconhecida após " + MAX_TENTATIVAS_IA + " tentativas." };
}

/**
 * Agenda a re-execução automática de extrairDadosDeAnexosEml() em 1 minuto.
 * (sem mudanças em relação à versão anterior)
 */
function agendarContinuacao() {
  removerTriggersDeContinuacao();
  ScriptApp.newTrigger("extrairDadosDeAnexosEml")
    .timeBased()
    .after(1 * 60 * 1000)
    .create();
}

/**
 * Remove todos os triggers de continuação associados à função
 * extrairDadosDeAnexosEml.
 * (sem mudanças em relação à versão anterior)
 */
function removerTriggersDeContinuacao() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "extrairDadosDeAnexosEml") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}
