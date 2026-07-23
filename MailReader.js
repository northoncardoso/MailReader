
// INSIRA AQUI A SUA CHAVE DE API DO GOOGLE AI STUDIO
// IMPORTANTE: regenere sua chave antiga, pois foi exposta anteriormente no chat.
var GEMINI_API_KEY = "SUA_CHAVE_DE_API_AQUI"; // substitua pela sua chave real
var MODELO = "gemini-3.5-flash"; // modelo estável (GA) atual — gemini-1.5-flash foi descontinuado pelo Google
var LOTE_MAX_EMAILS = 10;        // quantos .eml agrupar por chamada à IA
var LIMITE_TEMPO_MS = 5 * 60 * 1000; // margem de segurança (5 min) antes do limite de 6 min
var MAX_TENTATIVAS_IA = 3;       // quantas vezes tentar de novo em caso de erro 503/429
var ESPERA_BASE_RETRY_MS = 5000; // espera inicial entre tentativas (cresce a cada retry)

/**
 * Função principal / ponto de entrada do script.
 *
 * PROPÓSITO:
 * Varrer todas as conversas do Gmail marcadas com o marcador "EmailsComAnexos",
 * extrair os e-mails anexados em formato .eml de cada conversa, enviar esses
 * e-mails em lotes para a IA (Gemini) para classificação/resumo, e grava o
 * resultado na planilha do Google Sheets.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Controla o próprio tempo de execução (LIMITE_TEMPO_MS) porque o Apps Script
 *   tem um limite rígido de 6 minutos por execução. Se estourar o limite, ele para
 *   no meio e agenda uma continuação automática via trigger (ver agendarContinuacao()).
 * - Só remover o marcador de uma conversa quando TODOS os lotes daquela conversa
 *   foram processados com sucesso — isso evita perder e-mails da fila caso a
 *   IA falhe (proteção contra erros como o 503 de sobrecarga).
 * - Não recebe parâmetros e não retorna valor; seus efeitos são:
 *   (1) escrever linhas na planilha, (2) remover/manter marcadores no Gmail,
 *   (3) criar/remover triggers de continuação.
 *
 * @returns {void}
 * 
 *  Você precisa de uma chave API do Gemini e, no Apps Script, adicionar o Gmail como Serviço,
 *  e também de uma planilha (usei Excel) para os dados serem anexados.
 * 
 */
function extrairDadosDeAnexosEml() {
  var inicio = new Date().getTime();
  var nomeMarcador = "EmailsComAnexos";
  var planilha = SpreadsheetApp.openById("SUA_PLANILHA_ID").getSheetByName("Página1");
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
    var loteTextos = [];   // textos limpos do lote atual
    var loteNomes = [];    // nomes dos anexos do lote atual
    var totalEmlEncontrados = 0;
    var conversaTeveFalha = false; // true se algum lote dessa conversa não foi processado com sucesso

    for (var j = 0; j < mensagens.length; j++) {
      var msgPrincipal = mensagens[j];
      var emlsDaMensagem = extrairEmlsAninhados(msgPrincipal.getId());

      Logger.log("Mensagem " + (j + 1) + ": " + emlsDaMensagem.length + " .eml encontrados via Gmail API.");

      for (var k = 0; k < emlsDaMensagem.length; k++) {
        var emlInfo = emlsDaMensagem[k];
        var textoLimpo = limparTextoEml(emlInfo.conteudo);

        loteTextos.push(textoLimpo);
        loteNomes.push({ assunto: msgPrincipal.getSubject(), anexo: emlInfo.nome });
        totalEmlEncontrados++;

        // Quando o lote atingir o tamanho máximo, envia para a IA de uma vez
        if (loteTextos.length >= LOTE_MAX_EMAILS) {
          var sucessoLote = processarLote(loteTextos, loteNomes, planilha);
          if (!sucessoLote) conversaTeveFalha = true;
          loteTextos = [];
          loteNomes = [];
          Utilities.sleep(1500); // respeita rate limit entre lotes
        }
      }
    }

    // Processa o que sobrou do lote (menos que o máximo)
    if (loteTextos.length > 0) {
      var sucessoUltimoLote = processarLote(loteTextos, loteNomes, planilha);
      if (!sucessoUltimoLote) conversaTeveFalha = true;
      Utilities.sleep(1500);
    }

    // Só remove o marcador se processamos algo E todos os lotes tiveram sucesso real.
    // Se algum lote falhou (mesmo após os retries), o marcador é mantido para
    // que esses e-mails continuem na fila e sejam reprocessados na próxima execução.
    if (totalEmlEncontrados > 0 && !conversaTeveFalha) {
      conversas[i].removeLabel(marcador);
      Logger.log("Conversa " + (i + 1) + "/" + conversas.length + " concluída (" + totalEmlEncontrados + " .eml). Marcador removido.");
    } else if (conversaTeveFalha) {
      Logger.log("Conversa " + (i + 1) + "/" + conversas.length + ": houve falha em pelo menos um lote. Marcador MANTIDO para reprocessamento.");
    } else {
      Logger.log("Conversa " + (i + 1) + "/" + conversas.length + ": nenhum .eml encontrado. Marcador MANTIDO para investigação.");
    }
  }

  Logger.log("Todos os anexos foram processados!");
  removerTriggersDeContinuacao();
}

/**
 * Busca, dentro de uma mensagem específica do Gmail, todos os anexos que são
 * e-mails encapsulados (.eml / MIME type "message/rfc822").
 *
 * PROPÓSITO:
 * O GmailApp.getAttachments() padrão do Apps Script frequentemente NÃO retorna
 * anexos do tipo "e-mail dentro de e-mail" (comuns em encaminhamentos e
 * sistemas de chamados). Por isso esta função usa o serviço avançado da
 * Gmail API diretamente, que expõe a estrutura MIME completa da mensagem.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Depende do serviço avançado "Gmail API" estar habilitado no projeto
 *   Apps Script (Serviços > Gmail API).
 * - Delega a varredura recursiva da árvore MIME para percorrerPartes().
 * - Trata erros de forma silenciosa (loga e retorna array vazio) para não
 *   interromper o processamento das demais mensagens/conversas.
 *
 * @param {string} idMensagem - ID da mensagem do Gmail (msgPrincipal.getId()).
 * @returns {Array<{nome: string, conteudo: string}>} Lista de anexos .eml
 *          encontrados, cada um com o nome do arquivo e o conteúdo em texto puro.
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
 * Percorre recursivamente a árvore de partes MIME de uma mensagem do Gmail,
 * identificando e extraindo anexos .eml em qualquer nível de aninhamento.
 *
 * PROPÓSITO:
 * Uma mensagem de e-mail pode ter partes multipart aninhadas em vários
 * níveis (ex: multipart/mixed contendo multipart/alternative contendo o
 * anexo .eml). Esta função caminha por toda essa árvore até encontrar
 * partes cujo mimeType seja "message/rfc822" ou cujo nome de arquivo termine
 * em ".eml", decodifica o conteúdo (via corpo direto ou via download de
 * anexo separado) e acumula o resultado no array passado por referência.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - É recursiva: chama a si mesma para cada sub-parte (parte.parts).
 * - Não retorna valor — acumula os resultados diretamente no array
 *   `resultado`, que é passado por referência (efeito colateral proposital).
 * - Lida com dois formatos de dados possíveis vindos da API: base64url em
 *   string (precisa de decodificarBase64UrlSeguro) ou já como array de bytes.
 * - Erros de decodificação de um anexo específico são logados e não
 *   interrompem a varredura das demais partes.
 *
 * @param {Object} parte - Nó da árvore MIME (payload da mensagem ou uma
 *        sub-parte dela), conforme retornado pela Gmail API.
 * @param {string} idMensagem - ID da mensagem, necessário para baixar anexos
 *        que não vêm embutidos no corpo da parte (attachmentId).
 * @param {Array<{nome: string, conteudo: string}>} resultado - Array
 *        acumulador (passado por referência) onde os .eml encontrados são
 *        inseridos.
 * @returns {void}
 */
function percorrerPartes(parte, idMensagem, resultado) {
  if (!parte) return;

  var mimeType = parte.mimeType || "";
  var nomeArquivo = parte.filename || "";

  var pareceEml = mimeType === "message/rfc822" || nomeArquivo.toLowerCase().endsWith(".eml");

  if (pareceEml) {
    var dadosBase64 = null;

    if (parte.body && parte.body.data) {
      // Conteúdo veio direto no corpo da parte
      dadosBase64 = parte.body.data;
    } else if (parte.body && parte.body.attachmentId) {
      // Conteúdo precisa ser baixado separadamente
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
          // Os dados já vieram como array de bytes decodificado — usa direto.
          bytes = dadosBase64;
        } else {
          // Os dados vieram como string base64url — decodifica.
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

  // Continua procurando em sub-partes (MIME multipart pode ser aninhado)
  if (parte.parts && parte.parts.length > 0) {
    for (var i = 0; i < parte.parts.length; i++) {
      percorrerPartes(parte.parts[i], idMensagem, resultado);
    }
  }
}

/**
 * Monta um prompt com vários e-mails de uma vez, envia para a IA (Gemini) e
 * grava os resultados na planilha.
 *
 * PROPÓSITO:
 * Processar um "lote" (batch) de até LOTE_MAX_EMAILS e-mails em uma única
 * chamada à IA — em vez de uma chamada por e-mail — para reduzir o número
 * de requisições e economizar tempo/cota da API.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Pede à IA uma resposta em JSON estruturado (array de objetos com
 *   numero/tipo/resumo) e tenta fazer o parse dessa resposta.
 * - Tem 3 caminhos de saída possíveis, cada um grava algo na planilha:
 *   1) Falha de comunicação com a IA (após os retries) → grava uma linha de
 *      fallback marcada como "FALHA" e retorna false.
 *   2) IA respondeu mas o texto não é um JSON válido → grava o texto bruto
 *      como fallback e retorna true (comunicação funcionou, só o formato
 *      veio inesperado).
 *   3) JSON válido → grava uma linha por e-mail do lote, com tipo e resumo
 *      extraídos, e retorna true.
 * - O valor de retorno (true/false) é usado pela função chamadora
 *   (extrairDadosDeAnexosEml) para decidir se o marcador da conversa pode
 *   ser removido ou deve ser mantido para reprocessamento.
 * - Usa apenas planilha.appendRow() — nunca apaga ou sobrescreve linhas
 *   existentes.
 *
 * @param {Array<string>} textos - Textos já limpos (ver limparTextoEml) dos
 *        e-mails .eml do lote atual.
 * @param {Array<{assunto: string, anexo: string}>} nomes - Metadados de cada
 *        e-mail do lote, na mesma ordem/índice de `textos`.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} planilha - Referência da aba
 *        do Google Sheets onde os resultados serão gravados.
 * @returns {boolean} true se o lote foi processado com sucesso (mesmo que o
 *          JSON não tenha vindo perfeito), false se houve falha de
 *          comunicação/servidor mesmo após os retries.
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
    // Falhou mesmo após todas as tentativas de retry. Grava um fallback na planilha
    // (para não perder o rastro do lote), mas sinaliza falha para o chamador.
    planilha.appendRow([new Date(), "LOTE (" + textos.length + " emails) - FALHA", nomes.map(function(n){return n.anexo;}).join(", "), "", respostaIA.texto]);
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
      planilha.appendRow([
        new Date(),
        nomeInfo.assunto || "",
        nomeInfo.anexo || "",
        itens[i].tipo || "",
        itens[i].resumo || ""
      ]);
    }
    return true;
  } else {
    // A IA respondeu, mas não veio um JSON válido. Salva o bruto como fallback.
    // Consideramos "sucesso" de comunicação (não é erro de rede/servidor), mas
    // deixamos registrado para revisão manual. Ajuste aqui para 'return false'
    // se preferir que esses casos também mantenham o marcador para reprocessar.
    planilha.appendRow([new Date(), "LOTE (" + textos.length + " emails)", nomes.map(function(n){return n.anexo;}).join(", "), "", respostaIA.texto]);
    return true;
  }
}

/**
 * Decodifica uma string em base64url (formato usado pela Gmail API) para
 * bytes brutos, corrigindo problemas de padding ausente.
 *
 * PROPÓSITO:
 * A Gmail API retorna dados binários (corpo de mensagens, anexos) em
 * base64url, e às vezes sem os caracteres de padding ('=') no final. O
 * decodificador nativo do Apps Script (Utilities.base64DecodeWebSafe) pode
 * falhar nesses casos. Esta função normaliza a string antes de decodificar.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Converte os caracteres especiais de base64url ('-' e '_') para os
 *   equivalentes de base64 padrão ('+' e '/').
 * - Remove espaços em branco e quebras de linha que eventualmente vêm no
 *   meio da string.
 * - Ajusta o padding conforme o resto da divisão do comprimento por 4:
 *   resto 2 → adiciona "=="; resto 3 → adiciona "="; resto 1 → caso inválido,
 *   remove o último caractere (string malformada, não deveria ocorrer em
 *   base64 válido, mas evita lançar exceção).
 * - Lança erro explícito se `dados` vier nulo/indefinido, para falhar de
 *   forma clara em vez de silenciosa.
 *
 * @param {string|*} dados - String em base64url (ou algo conversível para
 *        string) a ser decodificada.
 * @returns {number[]} Array de bytes decodificados, pronto para uso com
 *          Utilities.newBlob().
 */
function decodificarBase64UrlSeguro(dados) {
  if (dados === null || dados === undefined) {
    throw new Error("dados veio nulo/indefinido");
  }

  // Garante que estamos trabalhando com uma string primitiva,
  // independente do tipo exato retornado pelo serviço avançado.
  var s = String(dados);

  s = s.replace(/-/g, "+").replace(/_/g, "/");
  // Remove espaços/quebras de linha que às vezes vêm no meio da string base64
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
 *
 * PROPÓSITO:
 * Arquivos .eml costumam ter um cabeçalho técnico extenso (MIME-Version,
 * Content-Type, headers X-*, cadeia de Received, etc.) que não agrega
 * informação útil para a análise do conteúdo do chamado e só consome tokens
 * na chamada à IA. Esta função remove essas linhas e trunca o resultado.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Remove linhas que começam com os headers técnicos listados via regex
 *   (case-insensitive).
 * - Mantém apenas as primeiras 150 linhas restantes (`.slice(0, 150)`) como
 *   proteção adicional contra e-mails muito longos.
 * - É uma função pura: recebe uma string e devolve outra, sem efeitos
 *   colaterais nem chamadas de rede.
 *
 * @param {string} conteudoEml - Conteúdo bruto do arquivo .eml (texto).
 * @returns {string} Texto limpo e truncado, pronto para compor o prompt
 *          enviado à IA.
 */
function limparTextoEml(conteudoEml) {
  var linhas = conteudoEml.split("\n");
  var linhasFiltradas = linhas.filter(function(linha) {
    return !linha.match(/^(MIME-Version|Content-Type|Content-Transfer-Encoding|X-[-A-Za-z]+|Received):/i);
  });
  return linhasFiltradas.slice(0, 150).join("\n");
}

/**
 * Faz a chamada HTTP à API do Gemini (generateContent) com retry automático
 * para erros transitórios.
 *
 * PROPÓSITO:
 * Centralizar toda a comunicação com a API de IA em um único ponto,
 * incluindo tratamento de instabilidades do serviço (erros 503/429), para
 * que o restante do script não precise lidar com essa complexidade.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Usa `muteHttpExceptions: true` para poder inspecionar o código HTTP da
 *   resposta manualmente, em vez de deixar o UrlFetchApp lançar exceção.
 * - Retry com backoff exponencial: tenta até MAX_TENTATIVAS_IA vezes,
 *   dobrando o tempo de espera a cada tentativa (ESPERA_BASE_RETRY_MS,
 *   2x, 4x, ...), apenas para os códigos 503 (sobrecarga) e 429 (rate
 *   limit) — que são erros temporários do lado do Google.
 * - Erros que não são transitórios (ex: 400 requisição malformada, 401/403
 *   chave inválida ou sem permissão) NÃO entram em retry, pois tentar de
 *   novo não resolveria — retorna a falha imediatamente.
 * - Exceções de rede/runtime (ex: timeout) também são capturadas e entram
 *   no mesmo mecanismo de retry.
 * - Sempre retorna um objeto com formato consistente `{ sucesso, texto }`,
 *   nunca lança exceção para quem chamou — isso simplifica o tratamento de
 *   erro em processarLote().
 *
 * @param {string} promptTexto - Texto completo do prompt (instruções +
 *        e-mails do lote) a ser enviado ao modelo.
 * @returns {{sucesso: boolean, texto: string}} Objeto indicando se a
 *          chamada teve sucesso; `texto` contém a resposta da IA (quando
 *          sucesso=true) ou a mensagem de erro (quando sucesso=false).
 */
function chamarGeminiAI(promptTexto) {
  var url = "https://generativelanguage.googleapis.com/v1beta/models/" + MODELO + ":generateContent?key=" + GEMINI_API_KEY;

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

      // Erros transitórios que valem retry: 503 (sobrecarga) e 429 (rate limit)
      if (codigo === 503 || codigo === 429) {
        ultimoErro = "Erro HTTP " + codigo + ": " + texto.substring(0, 300);
        Logger.log("Tentativa " + tentativa + "/" + MAX_TENTATIVAS_IA + " falhou (" + codigo + "). " +
          (tentativa < MAX_TENTATIVAS_IA ? "Tentando novamente..." : "Sem mais tentativas."));

        if (tentativa < MAX_TENTATIVAS_IA) {
          // Backoff exponencial: 5s, 10s, 20s...
          Utilities.sleep(ESPERA_BASE_RETRY_MS * Math.pow(2, tentativa - 1));
          continue;
        }
      } else {
        // Erro que não é de sobrecarga/rate-limit (ex: 400, 401, 403) — não adianta tentar de novo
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
 *
 * PROPÓSITO:
 * Como o Apps Script tem limite de tempo por execução (6 minutos), se o
 * script precisar parar no meio do processamento (por causa do
 * LIMITE_TEMPO_MS), esta função cria um trigger time-based para retomar o
 * trabalho automaticamente, sem exigir intervenção manual.
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Primeiro remove qualquer trigger de continuação já existente (via
 *   removerTriggersDeContinuacao) para evitar duplicidade/acúmulo de
 *   triggers a cada chamada.
 * - Cria um novo trigger único, disparado 1 minuto após a criação.
 * - Não recebe parâmetros nem retorna valor; seu efeito é inteiramente
 *   sobre a configuração de triggers do projeto (ScriptApp).
 *
 * @returns {void}
 */
function agendarContinuacao() {
  removerTriggersDeContinuacao();
  ScriptApp.newTrigger("extrairDadosDeAnexosEml")
    .timeBased()
    .after(1 * 60 * 1000) // tenta de novo em 1 minuto
    .create();
}

/**
 * Remove todos os triggers de continuação associados à função
 * extrairDadosDeAnexosEml.
 *
 * PROPÓSITO:
 * Fazer a limpeza dos triggers criados por agendarContinuacao(), tanto para
 * evitar execuções duplicadas/acumuladas quanto para desligar o mecanismo
 * de continuação quando o processamento é finalmente concluído com sucesso
 * (chamada ao final de extrairDadosDeAnexosEml).
 *
 * CARACTERÍSTICAS IMPORTANTES:
 * - Percorre TODOS os triggers do projeto (ScriptApp.getProjectTriggers()),
 *   filtrando apenas os que apontam para a função
 *   "extrairDadosDeAnexosEml" — não afeta triggers de outras funções.
 * - É idempotente: pode ser chamada mesmo quando não há triggers a remover,
 *   sem gerar erro.
 * - Não recebe parâmetros nem retorna valor.
 *
 * @returns {void}
 */
function removerTriggersDeContinuacao() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "extrairDadosDeAnexosEml") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}