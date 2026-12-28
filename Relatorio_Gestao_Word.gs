/**
 * ============================================================================
 * MÓDULO: GERADOR DE RELATÓRIO DE GESTÃO (WORD / .DOCX) - UFPE / PROAD / DGPD
 * ============================================================================
 * Consolida os dados do Sistema Atual (2026) e dos Controles Anteriores,
 * integra opcionalmente o Relatório Anual de Inventário da pasta do Drive
 * e utiliza a API do Gemini (com fallback automático entre modelos) para
 * redigir as análises executivas no padrão institucional TCU/MEC/UFPE.
 */

const PROP_GEMINI_KEY = "GEMINI_API_KEY";
const PASTA_INVENTARIOS_DRIVE_ID = "1mG76UJjLkKRr1xJNsyN5vQAKwP6nSD24";

const MODELOS_GEMINI_FALLBACK = [
  "gemini-3.6-flash",
  "gemini-3.5-flash",
  "gemini-3.1-flash-lite",
  "gemini-2.5-flash"
];

/**
 * Verifica se a chave da API do Gemini está configurada nas propriedades do script.
 */
function verificarStatusChaveGemini() {
  const chave = PropertiesService.getScriptProperties().getProperty(PROP_GEMINI_KEY);
  const configurada = Boolean(chave && chave.trim().length > 10);
  return {
    configurada: configurada,
    modelosFallback: MODELOS_GEMINI_FALLBACK
  };
}

/**
 * Salva ou remove a chave da API do Gemini nas Propriedades do Script.
 */
function salvarChaveGemini(novaChave) {
  const props = PropertiesService.getScriptProperties();
  const limpa = String(novaChave || "").trim();
  if (!limpa) {
    props.deleteProperty(PROP_GEMINI_KEY);
    return { sucesso: true, configurada: false, message: "Chave da API do Gemini removida." };
  }
  props.setProperty(PROP_GEMINI_KEY, limpa);
  return { sucesso: true, configurada: true, message: "Chave da API do Gemini salva com segurança." };
}

/**
 * Função principal chamada pelo front-end para consolidar métricas,
 * buscar opcionalmente o inventário anual no Drive e gerar os textos do relatório.
 */
function gerarRelatorioGestaoConsolidado(params) {
  try {
    params = params || {};
    const dtInicio = parseDataGestaoISO_(params.dataInicio);
    const dtFim = parseDataGestaoISO_(params.dataFim);

    if (!dtInicio || !dtFim) {
      return { sucesso: false, message: "Informe datas inicial e final válidas." };
    }
    if (dtInicio > dtFim) {
      return { sucesso: false, message: "A data inicial não pode ser posterior à data final." };
    }
    dtFim.setHours(23, 59, 59, 999);

    const incluirAtual = params.incluirAtual !== false;
    const incluirHistorico = params.incluirHistorico !== false;
    const incluirInventario = params.incluirInventario === true;
    const usarIA = params.usarIA !== false;
    const forcarAtualizacao = Boolean(params.forcarAtualizacao);

    if (!incluirAtual && !incluirHistorico) {
      return { sucesso: false, message: "Selecione ao menos uma fonte de dados (Sistema Atual ou Controles Anteriores)." };
    }

    const tituloPeriodo = String(params.tituloPeriodo || "").trim() || formatarTituloPeriodo_(dtInicio, dtFim);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mapaUGs = carregarMapaSiglasUG_(ss);
    const mapaTombosDesc = carregarMapaDescricaoTombos_(ss);

    const entradas = [];
    const movimentacoes = [];

    if (incluirAtual) {
      coletarEntradasSistemaAtual_(ss, dtInicio, dtFim, mapaUGs, entradas);
      coletarMovimentacoesSistemaAtual_(ss, dtInicio, dtFim, mapaUGs, mapaTombosDesc, movimentacoes);
    }

    if (incluirHistorico) {
      coletarEntradasHistoricas_(dtInicio, dtFim, mapaUGs, entradas, forcarAtualizacao);
      coletarMovimentacoesHistoricas_(dtInicio, dtFim, mapaUGs, mapaTombosDesc, movimentacoes, forcarAtualizacao);
    }

    const metricas = consolidarMetricasGestao_(tituloPeriodo, dtInicio, dtFim, entradas, movimentacoes);
    let textos = gerarTextosInstitucionaisFallback_(metricas);
    let iaUtilizada = false;
    let modeloUtilizado = "";
    let avisoIA = "";

    const apiKey = PropertiesService.getScriptProperties().getProperty(PROP_GEMINI_KEY);
    const temChave = Boolean(apiKey && apiKey.trim().length > 10);

    if (usarIA) {
      if (temChave) {
        const resIA = gerarTextosComGemini_(apiKey.trim(), metricas);
        if (resIA.sucesso && resIA.textos) {
          textos = Object.assign(textos, resIA.textos);
          iaUtilizada = true;
          modeloUtilizado = resIA.modeloUtilizado || "";
        } else {
          avisoIA = resIA.erro || "Falha ao consultar modelos Gemini; utilizado texto institucional padrão.";
        }
      } else {
        avisoIA = "Propriedade GEMINI_API_KEY não encontrada; utilizado texto institucional padrão.";
      }
    }

    // Processamento opcional do Tópico 1.8 - Inventário Físico Anual (Pasta no Drive)
    let inventario = {
      solicitado: incluirInventario,
      encontrado: false,
      nomeArquivo: "",
      urlArquivo: "",
      dataAtualizacao: "",
      aviso: "",
      resumoKPIs: null,
      estadoConservacao: [],
      tabelaUGs: [],
      tabelaContas: [],
      totalContasQtd: 0,
      totalContasValor: 0
    };

    if (incluirInventario) {
      const anoRef = extrairAnoReferenciaInventario_(dtInicio, dtFim, tituloPeriodo);
      const resInv = processarRelatorioInventarioDrive_(anoRef, temChave ? apiKey.trim() : "");
      inventario = Object.assign(inventario, resInv);
      if (resInv.textoAnalitico) {
        textos.inventarioAnual = resInv.textoAnalitico;
        if (resInv.modeloUtilizado && !modeloUtilizado) {
          modeloUtilizado = resInv.modeloUtilizado;
          iaUtilizada = true;
        }
      } else {
        textos.inventarioAnual = gerarTextoFallbackInventario_(anoRef, resInv.aviso);
      }
    }

    return {
      sucesso: true,
      tituloPeriodo: tituloPeriodo,
      incluirInventario: incluirInventario,
      iaUtilizada: iaUtilizada,
      modeloUtilizado: modeloUtilizado,
      avisoIA: avisoIA,
      metricas: metricas,
      inventario: inventario,
      textos: textos
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao consolidar Relatório de Gestão: " + e.message };
  }
}

/**
 * Identifica o ano de referência (4 dígitos) a partir do período selecionado.
 */
function extrairAnoReferenciaInventario_(dtInicio, dtFim, tituloPeriodo) {
  const mTitulo = String(tituloPeriodo || "").match(/\b(20\d{2})\b/);
  if (mTitulo) return mTitulo[1];
  if (dtFim instanceof Date && !isNaN(dtFim.getTime())) return String(dtFim.getFullYear());
  if (dtInicio instanceof Date && !isNaN(dtInicio.getTime())) return String(dtInicio.getFullYear());
  return String(new Date().getFullYear());
}

/**
 * Localiza na pasta do Drive o relatório anual de inventário referente ao ano
 * selecionado (suporta PDF, DOCX e Google Docs) e extrai texto + tabelas via Gemini.
 */
function processarRelatorioInventarioDrive_(anoRef, apiKey) {
  const resultado = {
    solicitado: true,
    encontrado: false,
    anoReferencia: anoRef,
    nomeArquivo: "",
    urlArquivo: "",
    dataAtualizacao: "",
    aviso: "",
    modeloUtilizado: "",
    textoAnalitico: "",
    resumoKPIs: null,
    estadoConservacao: [],
    tabelaUGs: [],
    tabelaContas: [],
    totalContasQtd: 0,
    totalContasValor: 0
  };

  let pasta;
  try {
    pasta = DriveApp.getFolderById(PASTA_INVENTARIOS_DRIVE_ID);
  } catch (e) {
    resultado.aviso = "Não foi possível acessar a pasta de inventários no Google Drive (" + e.message + ").";
    return resultado;
  }

  const arquivos = pasta.getFiles();
  const candidatos = [];
  const regexAno = new RegExp("\\b" + anoRef + "\\b");

  while (arquivos.hasNext()) {
    const file = arquivos.next();
    if (file.isTrashed()) continue;
    const nome = file.getName();
    const mime = file.getMimeType();

    const ehSuportado =
      mime === MimeType.PDF ||
      mime === MimeType.GOOGLE_DOCS ||
      mime === MimeType.MICROSOFT_WORD ||
      mime === "application/vnd.openxmlformats-officedocument.wordprocessingml.document" ||
      /\.(pdf|docx|doc)$/i.test(nome);

    if (!ehSuportado) continue;

    if (regexAno.test(nome) || nome.indexOf(anoRef) !== -1) {
      candidatos.push({
        file: file,
        nome: nome,
        mime: mime,
        updated: file.getLastUpdated().getTime(),
        prioridade: /relat[oó]rio.*invent[aá]rio/i.test(nome) ? 2 : 1
      });
    }
  }

  if (candidatos.length === 0) {
    resultado.aviso = "Nenhum relatório de inventário referente ao exercício " + anoRef + " foi localizado na pasta do Drive.";
    return resultado;
  }

  // Ordena priorizando arquivos com "Relatório" + "Inventário" e mais recentes
  candidatos.sort((a, b) => (b.prioridade - a.prioridade) || (b.updated - a.updated));
  const escolhido = candidatos[0];
  const file = escolhido.file;

  resultado.encontrado = true;
  resultado.nomeArquivo = escolhido.nome;
  resultado.urlArquivo = file.getUrl();
  resultado.dataAtualizacao = Utilities.formatDate(file.getLastUpdated(), Session.getScriptTimeZone(), "dd/MM/yyyy 'às' HH:mm");

  if (!apiKey) {
    resultado.aviso = "Arquivo '" + escolhido.nome + "' localizado no Drive, mas a propriedade GEMINI_API_KEY não está configurada para leitura automática do conteúdo.";
    return resultado;
  }

  try {
    const extracao = extrairInventarioComGemini_(apiKey, file, anoRef);
    if (!extracao.sucesso) {
      resultado.aviso = "Arquivo '" + escolhido.nome + "' localizado, porém houve falha na leitura via IA: " + extracao.erro;
      return resultado;
    }

    const dados = extracao.dados || {};
    resultado.modeloUtilizado = extracao.modeloUtilizado || "";
    resultado.textoAnalitico = String(dados.textoAnalitico || "").trim();
    resultado.resumoKPIs = dados.resumoKPIs || null;
    resultado.estadoConservacao = Array.isArray(dados.estadoConservacao) ? dados.estadoConservacao : [];
    resultado.tabelaUGs = Array.isArray(dados.tabelaUGs) ? dados.tabelaUGs : [];
    resultado.tabelaContas = Array.isArray(dados.tabelaContas) ? dados.tabelaContas : [];
    resultado.totalContasQtd = Number(dados.totalContasQtd) || resultado.tabelaContas.reduce((acc, c) => acc + (Number(c.quantidade) || 0), 0);
    resultado.totalContasValor = Number(dados.totalContasValor) || resultado.tabelaContas.reduce((acc, c) => acc + (Number(c.valor) || 0), 0);

    return resultado;
  } catch (err) {
    resultado.aviso = "Erro ao processar o arquivo de inventário '" + escolhido.nome + "': " + err.message;
    return resultado;
  }
}

/**
 * Envia o arquivo de inventário (PDF multimodal ou texto+tabelas de DOCX/Google Docs)
 * para a cadeia de fallback do Gemini e extrai a síntese narrativa + dados estruturados.
 */
function extrairInventarioComGemini_(apiKey, file, anoRef) {
  const mime = file.getMimeType();
  const nome = file.getName();
  const partsPrompt = [];

  const instrucoes =
    "Você é um analista sênior de Gestão Patrimonial da Universidade Federal de Pernambuco (UFPE / PROAD / DGPD / CBMAC).\n" +
    "Analise o Relatório de Inventário Anual de Bens Móveis do exercício " + anoRef + " anexo/fornecido e extraia uma síntese executiva formal para compor o tópico '1.8. Inventário Físico Anual de Bens Móveis' do Relatório de Gestão institucional (padrão TCU/MEC/UFPE).\n\n" +
    "REGRAS OBRIGATÓRIAS:\n" +
    "1. Retorne EXCLUSIVAMENTE um objeto JSON válido, sem markdown, seguindo exatamente o esquema abaixo:\n" +
    "{\n" +
    '  "textoAnalitico": "Texto formal de 3 a 4 parágrafos separados por \\n\\n abordando: (1) governança, comissão/portaria, adesão das unidades gestoras, percentual de entrega e unidades inadimplentes; (2) posição da carga patrimonial ativa em 31/12, valor contábil total, justificativa de baixas/variações em relação ao ano anterior e cobertura física inventariada; (3) classificação do estado de conservação conforme Decreto nº 9.373/2018 e UGs com maior volume de inservíveis; (4) perfil contábil PCASP por quantidade e valor, adequação aos sistemas SIADS/SIPAC e encaminhamentos à Auditoria Interna.",\n' +
    '  "resumoKPIs": {\n' +
    '    "anoExercicio": "' + anoRef + '",\n' +
    '    "totalBensAtivos": 0,\n' +
    '    "valorTotalAtivo": 0,\n' +
    '    "totalBensInventariados": 0,\n' +
    '    "percCobertura": 0,\n' +
    '    "percEntregaUnidades": 0,\n' +
    '    "ugsParticipantes": 0,\n' +
    '    "servidoresDesignados": 0,\n' +
    '    "totalInserviveis": 0\n' +
    "  },\n" +
    '  "estadoConservacao": [\n' +
    '    { "estado": "Em Uso", "quantidade": 0, "percentual": 0 },\n' +
    '    { "estado": "Ocioso", "quantidade": 0, "percentual": 0 },\n' +
    '    { "estado": "Irrecuperável", "quantidade": 0, "percentual": 0 },\n' +
    '    { "estado": "Recuperável", "quantidade": 0, "percentual": 0 },\n' +
    '    { "estado": "Antieconômico", "quantidade": 0, "percentual": 0 },\n' +
    '    { "estado": "Não Informado / Incorreto", "quantidade": 0, "percentual": 0 }\n' +
    "  ],\n" +
    '  "tabelaUGs": [\n' +
    '    { "ug": "153083", "sigla": "CB", "unidade": "DIRETORIA DO CENTRO DE BIOCIÊNCIAS", "bensAtivos": 0, "bensInventariados": 0, "percCobertura": 0 }\n' +
    "  ],\n" +
    '  "tabelaContas": [\n' +
    '    { "conta": "123110303", "descricao": "MOBILIARIO EM GERAL", "quantidade": 0, "valor": 0 }\n' +
    "  ],\n" +
    '  "totalContasQtd": 0,\n' +
    '  "totalContasValor": 0\n' +
    "}\n" +
    "2. Todos os campos numéricos devem ser números puros (sem pontos de milhar, sem 'R$', sem '%').\n" +
    "3. Em 'tabelaUGs', inclua TODAS as Unidades Gestoras listadas na tabela de relação entre bens inventariados e bens no sistema, ordenadas de forma decrescente por 'bensInventariados'.\n" +
    "4. Em 'tabelaContas', inclua as 10 principais contas contábeis ordenadas de forma decrescente por 'valor', e preencha 'totalContasQtd' e 'totalContasValor' com o TOTAL GERAL da tabela contábil do relatório.\n" +
    "5. Seja rigorosamente fiel aos números do documento.";

  partsPrompt.push({ text: instrucoes });

  if (mime === MimeType.PDF || /\.pdf$/i.test(nome)) {
    const blob = file.getBlob();
    const bytes = blob.getBytes();
    if (bytes.length > 18 * 1024 * 1024) {
      return { sucesso: false, erro: "O arquivo PDF excede 18 MB para processamento direto." };
    }
    partsPrompt.push({
      inlineData: {
        mimeType: "application/pdf",
        data: Utilities.base64Encode(bytes)
      }
    });
  } else {
    const textoExtraido = extrairTextoETabelasDocumentoDrive_(file);
    if (!textoExtraido || textoExtraido.trim().length < 50) {
      return { sucesso: false, erro: "Não foi possível extrair texto legível do arquivo '" + nome + "'." };
    }
    partsPrompt.push({
      text: "CONTEÚDO INTEGRAL EXTRAÍDO DO DOCUMENTO (" + nome + "):\n\n" + textoExtraido.slice(0, 180000)
    });
  }

  const payload = {
    contents: [{ parts: partsPrompt }],
    generationConfig: {
      temperature: 0.2,
      responseMimeType: "application/json"
    }
  };

  const opcoesFetch = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const errosTentativas = [];

  for (let i = 0; i < MODELOS_GEMINI_FALLBACK.length; i++) {
    const modelo = MODELOS_GEMINI_FALLBACK[i];
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelo)}:generateContent?key=${encodeURIComponent(apiKey)}`;

    try {
      const resp = UrlFetchApp.fetch(endpoint, opcoesFetch);
      const code = resp.getResponseCode();

      if (code !== 200) {
        errosTentativas.push(`${modelo} (HTTP ${code})`);
        Logger.log(`Inventário Gemini - Falha em ${modelo}: HTTP ${code} - ${resp.getContentText()}`);
        continue;
      }

      const body = JSON.parse(resp.getContentText());
      const textoGerado =
        body.candidates &&
        body.candidates[0] &&
        body.candidates[0].content &&
        body.candidates[0].content.parts &&
        body.candidates[0].content.parts[0] &&
        body.candidates[0].content.parts[0].text;

      if (!textoGerado) {
        errosTentativas.push(`${modelo} (resposta vazia)`);
        continue;
      }

      const limpo = textoGerado.replace(/^```json\s*/i, "").replace(/```\s*$/i, "").trim();
      const objDados = JSON.parse(limpo);

      return {
        sucesso: true,
        modeloUtilizado: modelo,
        dados: objDados
      };
    } catch (e) {
      errosTentativas.push(`${modelo} (${e.message})`);
      Logger.log(`Inventário Gemini - Exceção em ${modelo}: ${e.message}`);
    }
  }

  return {
    sucesso: false,
    erro: "Todos os modelos Gemini falharam na leitura do inventário: " + errosTentativas.join(" | ")
  };
}

/**
 * Extrai parágrafos e tabelas estruturadas de um Google Doc ou arquivo .docx
 * (convertendo temporariamente o .docx via Drive API v3 sem depender de serviços avançados).
 */
function extrairTextoETabelasDocumentoDrive_(file) {
  const mime = file.getMimeType();
  let docIdParaLer = file.getId();
  let tempFileId = null;

  try {
    if (mime !== MimeType.GOOGLE_DOCS) {
      const blob = file.getBlob();
      const boundary = "-------314159265358979323846";
      const metadata = JSON.stringify({
        name: "TEMP_INVENTARIO_" + Date.now(),
        mimeType: "application/vnd.google-apps.document"
      });

      const corpoReq = Utilities.newBlob(
        "--" + boundary + "\r\n" +
        "Content-Type: application/json; charset=UTF-8\r\n\r\n" +
        metadata + "\r\n" +
        "--" + boundary + "\r\n" +
        "Content-Type: " + blob.getContentType() + "\r\n" +
        "Content-Transfer-Encoding: base64\r\n\r\n" +
        Utilities.base64Encode(blob.getBytes()) + "\r\n" +
        "--" + boundary + "--"
      ).getBytes();

      const respUpload = UrlFetchApp.fetch("https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart", {
        method: "post",
        contentType: "multipart/related; boundary=" + boundary,
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        payload: corpoReq,
        muteHttpExceptions: true
      });

      if (respUpload.getResponseCode() >= 200 && respUpload.getResponseCode() < 300) {
        const jsonUp = JSON.parse(respUpload.getContentText());
        tempFileId = jsonUp.id;
        docIdParaLer = tempFileId;
      } else {
        throw new Error("Conversão de DOCX para Google Docs falhou (HTTP " + respUpload.getResponseCode() + ").");
      }
    }

    const doc = DocumentApp.openById(docIdParaLer);
    const body = doc.getBody();
    const numFilhos = body.getNumChildren();
    const linhas = [];

    for (let i = 0; i < numFilhos; i++) {
      const el = body.getChild(i);
      const tipo = el.getType();
      if (tipo === DocumentApp.ElementType.PARAGRAPH || tipo === DocumentApp.ElementType.LIST_ITEM) {
        const txt = el.asText().getText().trim();
        if (txt) linhas.push(txt);
      } else if (tipo === DocumentApp.ElementType.TABLE) {
        const tbl = el.asTable();
        linhas.push("\n--- INÍCIO TABELA ---");
        for (let r = 0; r < tbl.getNumRows(); r++) {
          const row = tbl.getRow(r);
          const celulas = [];
          for (let c = 0; c < row.getNumCells(); c++) {
            celulas.push(row.getCell(c).getText().replace(/\s+/g, " ").trim());
          }
          linhas.push(celulas.join(" | "));
        }
        linhas.push("--- FIM TABELA ---\n");
      }
    }

    return linhas.join("\n");
  } finally {
    if (tempFileId) {
      try {
        DriveApp.getFileById(tempFileId).setTrashed(true);
      } catch (eClean) {}
    }
  }
}

/**
 * Texto padrão caso o inventário ainda não esteja disponível ou sem chave IA.
 */
function gerarTextoFallbackInventario_(anoRef, aviso) {
  return (
    "O Inventário Físico Anual de Bens Móveis referente ao exercício de " + anoRef +
    " constitui instrumento essencial de controle patrimonial, destinado a comprovar a existência física, o estado de conservação, a localização e a responsabilidade administrativa sobre o acervo da Universidade Federal de Pernambuco, em conformidade com a Lei nº 4.320/1964, o Decreto nº 9.373/2018 e a Instrução Normativa SEDAP nº 205/1988.\n\n" +
    (aviso ? "[Nota: " + aviso + " Utilize este campo para complementar manualmente a síntese dos resultados do inventário antes de exportar o arquivo Word.]" : "")
  );
}

/**
 * Constrói o mapa institucional completo de UGs, cruzando as abas UG,
 * ORGANOGRAMA e UORGS DE PATRIMONIO para consolidar qualquer UORG/departamento na UG.
 */
function carregarMapaSiglasUG_(ss) {
  const porCodigo = {};
  const porSigla = {};
  const porDescricao = {};

  const registrar = (codRaw, siglaRaw, descRaw) => {
    const cod = String(codRaw || "").replace(/\D/g, "").trim();
    const sig = String(siglaRaw || "").trim().toUpperCase();
    const desc = String(descRaw || "").trim();
    if (!cod) return;

    const rotulo = sig ? `${cod} - ${sig}` : (desc ? `${cod} - ${desc}` : cod);
    const info = { cod: cod, sigla: sig || desc || cod, rotulo: rotulo };
    porCodigo[cod] = info;

    if (sig) {
      const kSig = normalizarChaveUnidadeGestao_(sig);
      if (kSig && !porSigla[kSig]) porSigla[kSig] = info;
    }
    if (desc) {
      const kDesc = normalizarChaveUnidadeGestao_(desc);
      if (kDesc && !porDescricao[kDesc]) porDescricao[kDesc] = info;
    }
  };

  const abaUg = ss.getSheetByName("UG");
  if (abaUg && abaUg.getLastRow() >= 2) {
    const dados = abaUg.getDataRange().getDisplayValues();
    for (let i = 1; i < dados.length; i++) {
      const c0 = String(dados[i][0] || "").trim();
      const c1 = String(dados[i][1] || "").trim();
      const c2 = String(dados[i][2] || "").trim();
      const sigla = c2 && c2.length <= 20 ? c2 : (c1.length <= 20 ? c1 : c2);
      const desc = sigla === c2 ? c1 : c2;
      registrar(c0, sigla, desc);
    }
  }

  const abaOrg = ss.getSheetByName("ORGANOGRAMA");
  if (abaOrg && abaOrg.getLastRow() >= 2) {
    const dadosOrg = abaOrg.getDataRange().getDisplayValues();
    for (let i = 1; i < dadosOrg.length; i++) {
      const codUg = String(dadosOrg[i][0] || "").replace(/\D/g, "").trim();
      const sigOrg = String(dadosOrg[i][1] || "").trim();
      const deptoOrg = String(dadosOrg[i][2] || "").trim();
      const uorgCod = String(dadosOrg[i][3] || "").replace(/\D/g, "").trim();
      if (!codUg || !porCodigo[codUg]) continue;
      const info = porCodigo[codUg];
      const kDepto = normalizarChaveUnidadeGestao_(deptoOrg);
      const kSig = normalizarChaveUnidadeGestao_(sigOrg);
      if (kDepto && !porDescricao[kDepto]) porDescricao[kDepto] = info;
      if (kSig && !porSigla[kSig]) porSigla[kSig] = info;
      if (uorgCod && !porCodigo[uorgCod]) porCodigo[uorgCod] = info;
    }
  }

  const abaUorgs = ss.getSheetByName("UORGS DE PATRIMONIO");
  if (abaUorgs && abaUorgs.getLastRow() >= 2) {
    const dadosU = abaUorgs.getDataRange().getDisplayValues();
    for (let i = 1; i < dadosU.length; i++) {
      const codUg = String(dadosU[i][0] || "").replace(/\D/g, "").trim();
      const uorgCod = String(dadosU[i][1] || "").replace(/\D/g, "").trim();
      const uorgNome = String(dadosU[i][2] || "").trim();
      if (!codUg || !porCodigo[codUg]) continue;
      const info = porCodigo[codUg];
      if (uorgCod && !porCodigo[uorgCod]) porCodigo[uorgCod] = info;
      const kNome = normalizarChaveUnidadeGestao_(uorgNome);
      if (kNome && !porDescricao[kNome]) porDescricao[kNome] = info;
    }
  }

  return { porCodigo, porSigla, porDescricao };
}

function normalizarChaveUnidadeGestao_(txt) {
  return String(txt || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/[^A-Z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function resolverNomeUnidade_(ug, uorg, mapaUGs) {
  const ugLimpa = String(ug || "").trim();
  const uorgLimpa = String(uorg || "").trim();
  const combinado = `${ugLimpa} ${uorgLimpa}`.trim();
  if (!combinado) return "UNIDADE NÃO INFORMADA";

  if (mapaUGs && mapaUGs.porCodigo) {
    const matchCod = combinado.match(/\b(\d{5,6})\b/);
    if (matchCod && mapaUGs.porCodigo[matchCod[1]]) {
      return mapaUGs.porCodigo[matchCod[1]].rotulo;
    }

    const kUg = normalizarChaveUnidadeGestao_(ugLimpa);
    const kUorg = normalizarChaveUnidadeGestao_(uorgLimpa);

    if (kUg && mapaUGs.porSigla[kUg]) return mapaUGs.porSigla[kUg].rotulo;
    if (kUorg && mapaUGs.porSigla[kUorg]) return mapaUGs.porSigla[kUorg].rotulo;
    if (kUorg && mapaUGs.porDescricao[kUorg]) return mapaUGs.porDescricao[kUorg].rotulo;
    if (kUg && mapaUGs.porDescricao[kUg]) return mapaUGs.porDescricao[kUg].rotulo;

    const kTotal = normalizarChaveUnidadeGestao_(combinado);
    if (/\b(CBMAC|DBM|ALMOXARIFADO|DGPD|DEPOSITO DE BENS)\b/.test(kTotal) && mapaUGs.porCodigo["153409"]) {
      return mapaUGs.porCodigo["153409"].rotulo;
    }
    if (/\b(REITORIA|GABINETE DO REITOR)\b/.test(kTotal) && mapaUGs.porCodigo["153105"]) {
      return mapaUGs.porCodigo["153105"].rotulo;
    }
  }

  return ugLimpa || uorgLimpa || "UNIDADE NÃO INFORMADA";
}

/**
 * Registra um número de tombo no mapa (com e sem zeros à esquerda) -> descrição do material.
 */
function registrarTomboNoMapa_(mapa, tomboBruto, desc) {
  const tb = String(tomboBruto || "").replace(/\.0$/, "").trim();
  const d = String(desc || "").trim();
  if (!tb || !d || tb === "-" || tb.toUpperCase() === "PENDENTE") return;

  mapa[tb] = d;
  const semZeros = tb.replace(/^0+/, "");
  if (semZeros) mapa[semZeros] = d;
}

/**
 * Busca a descrição de um tombo individual no mapa indexado.
 */
function buscarDescricaoPorTombo_(mapaTombosDesc, tomboBruto) {
  const tb = String(tomboBruto || "").replace(/\.0$/, "").trim();
  if (!tb) return "";
  if (mapaTombosDesc[tb]) return mapaTombosDesc[tb];
  const semZeros = tb.replace(/^0+/, "");
  return semZeros && mapaTombosDesc[semZeros] ? mapaTombosDesc[semZeros] : "";
}

/**
 * Extrai lista limpa de números de tombamento de uma célula ou texto auxiliar.
 */
function extrairListaTombosGestao_(textoBruto) {
  let str = String(textoBruto || "").trim();
  if (!str) return [];

  // Suporta tanto "Tombos: 12345; 67890" quanto "Tombo: 12345"
  const matchPrefixo = str.match(/Tombos?:\s*([^|]+)/i);
  if (matchPrefixo) {
    str = matchPrefixo[1].trim();
  } else if (/^(Bem|Carac\.|Emp|Proc\.|Solicitante|SIADS):/i.test(str)) {
    // Texto auxiliar sem campo Tombo/Tombos: não tenta extrair palavras como números de tombo
    return [];
  }

  // Trata intervalo numérico (ex.: "12345 a 12350")
  const matchIntervalo = str.match(/^(\d+)\s+a\s+(\d+)$/i);
  if (matchIntervalo) {
    const ini = parseInt(matchIntervalo[1], 10);
    const fim = parseInt(matchIntervalo[2], 10);
    if (!isNaN(ini) && !isNaN(fim) && Math.abs(fim - ini) <= 2000) {
      const lista = [];
      for (let n = Math.min(ini, fim); n <= Math.max(ini, fim); n++) {
        lista.push(String(n));
      }
      return lista;
    }
  }

  return str
    .split(/[\s,;\n\r|/]+/)
    .map(x => x.replace(/\.0$/, "").trim())
    .filter(x => x && x !== "-" && !/^(TOMBOS?|SIADS|SIPAC|N\/A|SEM)$/i.test(x));
}

/**
 * Mapeia número de tombo (SIADS e SIPAC) -> descrição do bem (abas TOMBOS e ENTRADA).
 */
function carregarMapaDescricaoTombos_(ss) {
  const mapa = {};

  // 1. Fonte principal: aba TOMBOS (Coluna A = tombo_SIADS, Coluna C = nome_material, Coluna E = tombo_SIPAC)
  const abaTombos = ss.getSheetByName("TOMBOS");
  if (abaTombos && abaTombos.getLastRow() >= 2) {
    const dados = abaTombos.getDataRange().getDisplayValues();
    for (let i = 1; i < dados.length; i++) {
      const tomboSiads = dados[i][0]; // Coluna A
      const desc = dados[i][2];       // Coluna C (nome_material)
      const tomboSipac = dados[i][4]; // Coluna E
      registrarTomboNoMapa_(mapa, tomboSiads, desc);
      registrarTomboNoMapa_(mapa, tomboSipac, desc);
    }
  }

  // 2. Fonte complementar: aba ENTRADA (Coluna AE = índice 30 tombo, Coluna Y = índice 24 descrição)
  const abaEntrada = ss.getSheetByName("ENTRADA");
  if (abaEntrada && abaEntrada.getLastRow() >= 3) {
    const dadosEnt = abaEntrada.getDataRange().getDisplayValues();
    for (let i = 2; i < dadosEnt.length; i++) {
      const descEnt = String(dadosEnt[i][24] || "").trim();
      const tomboEnt = String(dadosEnt[i][30] || "").trim();
      if (!descEnt || !tomboEnt) continue;

      const matchIntervalo = tomboEnt.match(/^(\d+)\s+a\s+(\d+)$/i);
      if (matchIntervalo) {
        const ini = parseInt(matchIntervalo[1], 10);
        const fim = parseInt(matchIntervalo[2], 10);
        if (!isNaN(ini) && !isNaN(fim) && Math.abs(fim - ini) <= 2000) {
          for (let n = Math.min(ini, fim); n <= Math.max(ini, fim); n++) {
            registrarTomboNoMapa_(mapa, String(n), descEnt);
          }
        }
      } else {
        extrairListaTombosGestao_(tomboEnt).forEach(tb => registrarTomboNoMapa_(mapa, tb, descEnt));
      }
    }
  }

  return mapa;
}

/**
 * Formata e resolve descrição PCASP da conta contábil (integrado com Utils.gs).
 */
function formatarDadosContaPCASP_(contaRaw) {
  const original = String(contaRaw || "").trim();
  if (!original || original.toUpperCase() === "SEM CONTA") {
    return {
      conta: "SEM CONTA",
      contaFormatada: "SEM CONTA",
      descricao: "CONTA NÃO INFORMADA",
      rotulo: "SEM CONTA - CONTA NÃO INFORMADA"
    };
  }

  // 1. Consulta o resolvedor oficial em Utils.gs ({ codigo, formatada, descricao, rotulo })
  if (typeof resolverContaContabilPCASP_ === "function") {
    const res = resolverContaContabilPCASP_(original);
    if (res && (res.formatada || res.codigo)) {
      const cod = res.codigo || original.replace(/\D/g, "") || original;
      const fmt = res.formatada || cod;
      const desc = res.descricao || "";
      return {
        conta: cod,
        contaFormatada: fmt,
        descricao: desc || "CONTA NÃO CATALOGADA",
        rotulo: res.rotulo || (desc ? `${fmt} - ${desc}` : fmt)
      };
    }
  }

  // 2. Fallback direto no dicionário global DICIONARIO_CONTAS_PCASP
  let digitos = original.split(/\s*[-–]\s*/)[0].replace(/\D/g, "").trim();
  if (digitos.length === 3) digitos = "0" + digitos;
  if (digitos.length === 4) digitos = "12311" + digitos;
  else if (digitos.length === 8 && /^(231[01]|2411)/.test(digitos)) digitos = "1" + digitos;

  const dic = typeof DICIONARIO_CONTAS_PCASP !== "undefined" ? DICIONARIO_CONTAS_PCASP : {};
  const fmt = /^12[34]1\d{5}$/.test(digitos)
    ? `${digitos[0]}.${digitos[1]}.${digitos[2]}.${digitos[3]}.${digitos[4]}.${digitos.slice(5, 7)}.${digitos.slice(7, 9)}`
    : (digitos || original);
  const descDic = dic[digitos] || "";

  return {
    conta: digitos || original,
    contaFormatada: fmt,
    descricao: descDic || "CONTA NÃO CATALOGADA",
    rotulo: descDic ? `${fmt} - ${descDic}` : fmt
  };
}

/**
 * Coleta registros ativos da aba ENTRADA do sistema atual.
 */
function coletarEntradasSistemaAtual_(ss, dtInicio, dtFim, mapaUGs, destino) {
  const aba = ss.getSheetByName("ENTRADA");
  if (!aba || aba.getLastRow() < 3) return;

  const range = aba.getDataRange();
  const vals = range.getValues();
  const txts = range.getDisplayValues();

  for (let i = 2; i < vals.length; i++) {
    const r = vals[i];
    const t = txts[i];

    const seq = String(t[0] || "").trim();
    if (!seq) continue;

    const status = String(t[32] || "ATIVO").trim().toUpperCase();
    if (status.startsWith("ANULAD") || status.startsWith("CANCELAD")) continue;

    const dataObj = parseDataGestaoQualquer_(r[1], t[1]) || parseDataGestaoQualquer_(r[4], t[4]);
    if (!dataObj || dataObj < dtInicio || dataObj > dtFim) continue;

    const qtd = parseNumGestao_(r[27], t[27]);
    const valorTotal = parseNumGestao_(r[29], t[29]);
    const ug = String(t[6] || "").trim();
    const uorg = String(t[7] || "").trim();
    const tombo = String(t[30] || "").trim();
    const nl = String(t[31] || "").trim();
    const infoConta = formatarDadosContaPCASP_(t[26]);

    destino.push({
      fonte: "ATUAL",
      sequencial: seq,
      dataObj: dataObj,
      tipo: String(t[3] || "").trim() || "AQUISIÇÃO / OUTROS",
      processo: String(t[5] || "").trim(),
      unidade: resolverNomeUnidade_(ug, uorg, mapaUGs),
      fornecedor: String(t[19] || "").trim() || String(t[10] || "").trim(),
      descricao: String(t[24] || "").trim(),
      conta: infoConta.conta,
      contaFormatada: infoConta.contaFormatada,
      contaDescricao: infoConta.descricao,
      contaRotulo: infoConta.rotulo,
      qtd: qtd > 0 ? qtd : 1,
      valor: valorTotal,
      tombado: tombo !== "" && tombo !== "-",
      comNL: nl !== "" && nl !== "-"
    });
  }
}

/**
 * Coleta registros históricos de entradas (Relatorio_Entrada_Historico.gs).
 */
function coletarEntradasHistoricas_(dtInicio, dtFim, mapaUGs, destino, forcarAtualizacao) {
  if (typeof obterDadosHistoricosEntradas_ !== "function") return;
  const lista = obterDadosHistoricosEntradas_(Boolean(forcarAtualizacao));

  lista.forEach(e => {
    const dataObj = e.dataMs ? new Date(e.dataMs) : e.dataObj;
    if (!dataObj || dataObj < dtInicio || dataObj > dtFim) return;

    const infoConta = formatarDadosContaPCASP_(e.contaFormatada || e.conta);
    if ((!infoConta.descricao || infoConta.descricao === "CONTA NÃO CATALOGADA") && e.contaDescricao) {
      infoConta.descricao = e.contaDescricao;
      infoConta.rotulo = `${infoConta.contaFormatada} - ${e.contaDescricao}`;
    }
    destino.push({
      fonte: e.origem || "HISTORICO",
      sequencial: e.sequencial || "",
      dataObj: dataObj,
      tipo: String(e.tipoEntrada || "AQUISIÇÃO / OUTROS").trim(),
      processo: String(e.processo || "").trim(),
      unidade: resolverNomeUnidade_(e.ug, e.unidade, mapaUGs),
      fornecedor: String(e.fornecedor || "").trim(),
      descricao: String(e.descricao || "").trim(),
      conta: infoConta.conta,
      contaFormatada: infoConta.contaFormatada,
      contaDescricao: infoConta.descricao,
      contaRotulo: infoConta.rotulo,
      qtd: e.qtd > 0 ? e.qtd : 1,
      valor: Number(e.valorTotal) || 0,
      tombado: Boolean(e.tombado),
      comNL: Boolean(e.comNL)
    });
  });
}

/**
 * Coleta todas as modalidades de movimentação do sistema atual (2026)
 * cruzando DOCUMENTO_MOVIMENTO, TRANSFERENCIA e RECOLHIMENTO sem duplicidade.
 */
function coletarMovimentacoesSistemaAtual_(ss, dtInicio, dtFim, mapaUGs, mapaTombosDesc, destino) {
  const chavesJaColetadas = new Set();
  const procsRecolhimentoColetados = new Set();

  const mapaRecolhimento = {};
  let abaRec = ss.getSheetByName("RECOLHIMENTO");
  if (!abaRec) {
    try {
      abaRec = SpreadsheetApp.openById("1qrUFrqUnYvi51FoUfmAYdV2h6lOMh3fHM3-tjDz3Zyc").getSheetByName("RECOLHIMENTO");
    } catch (e) {}
  }

  if (abaRec && abaRec.getLastRow() >= 2) {
    const rRec = abaRec.getDataRange().getValues();
    const tRec = abaRec.getDataRange().getDisplayValues();
    for (let i = 1; i < rRec.length; i++) {
      const procOrig = String(tRec[i][0] || "").trim();
      const procNorm = normalizarProcGestao_(procOrig);
      if (!procNorm) continue;

      const statusRec = String(tRec[i][11] || "").trim().toUpperCase();
      // Coluna H (índice 7) = DATA DE COLETA
      const dataColeta = parseDataGestaoQualquer_(rRec[i][7], tRec[i][7]);

      mapaRecolhimento[procNorm] = {
        processo: procOrig,
        ug: String(tRec[i][1] || "").trim(),
        departamento: String(tRec[i][2] || "").trim(),
        qtd: parseNumGestao_(rRec[i][4], tRec[i][4]),
        status: statusRec,
        dataColeta: dataColeta
      };
    }
  }

  const mapaDatasTransf = {};
  const abaTransf = ss.getSheetByName("TRANSFERENCIA");
  let dadosTransfVals = null;
  let dadosTransfTxts = null;

  if (abaTransf && abaTransf.getLastRow() >= 2) {
    dadosTransfVals = abaTransf.getDataRange().getValues();
    dadosTransfTxts = abaTransf.getDataRange().getDisplayValues();
    for (let i = 1; i < dadosTransfVals.length; i++) {
      const procNorm = normalizarProcGestao_(dadosTransfTxts[i][2]);
      if (!procNorm) continue;
      const dtT = parseDataGestaoQualquer_(dadosTransfVals[i][3], dadosTransfTxts[i][3]) ||
                  parseDataGestaoQualquer_(dadosTransfVals[i][7], dadosTransfTxts[i][7]);
      if (dtT && !mapaDatasTransf[procNorm]) {
        mapaDatasTransf[procNorm] = dtT;
      }
    }
  }

  // 1) DOCUMENTO_MOVIMENTO
  const abaDoc = ss.getSheetByName("DOCUMENTO_MOVIMENTO");
  if (abaDoc && abaDoc.getLastRow() >= 2) {
    const vals = abaDoc.getDataRange().getValues();
    const txts = abaDoc.getDataRange().getDisplayValues();

    for (let i = 1; i < vals.length; i++) {
      const r = vals[i];
      const t = txts[i];

      const seq = String(t[0] || "").trim();
      if (!seq) continue;

      const tipoColB = String(t[1] || "").trim();
      const tipoColC = String(t[2] || "").trim();
      let tipoNorm = normalizarModalidadeMovimentacao_(tipoColB);
      if (tipoNorm === "OUTRAS_MOVIMENTACOES" && tipoColC) {
        tipoNorm = normalizarModalidadeMovimentacao_(tipoColC);
      }

      const proc = String(t[3] || "").trim();
      const procNorm = normalizarProcGestao_(proc);

      let dataObj = parseDataGestaoQualquer_(r[12], t[12]) || parseDataGestaoQualquer_(r[2], t[2]);
      if (!dataObj && procNorm) {
        if (tipoNorm === "RECOLHIMENTO" && mapaRecolhimento[procNorm]) {
          dataObj = mapaRecolhimento[procNorm].dataColeta;
        } else if (mapaDatasTransf[procNorm]) {
          dataObj = mapaDatasTransf[procNorm];
        }
      }

      if (!dataObj || dataObj < dtInicio || dataObj > dtFim) continue;

      const qtdRaw = parseNumGestao_(r[4], t[4]);
      const qtdTotal = qtdRaw > 0 ? qtdRaw : 1;
      const listaTombos = extrairListaTombosGestao_(t[5]);

      if (procNorm) {
        chavesJaColetadas.add(tipoNorm + "|" + procNorm);
        if (tipoNorm === "RECOLHIMENTO") procsRecolhimentoColetados.add(procNorm);
      }

      const origNome = resolverNomeUnidade_(t[6], t[8], mapaUGs);
      const destNome = resolverNomeUnidade_(t[7], t[9], mapaUGs);

      if (listaTombos.length > 0 && (tipoNorm === "DISTRIBUICAO" || tipoNorm === "REAPROVEITAMENTO")) {
        const contagemPorDesc = {};
        listaTombos.forEach(tb => {
          const descBem = buscarDescricaoPorTombo_(mapaTombosDesc, tb);
          contagemPorDesc[descBem] = (contagemPorDesc[descBem] || 0) + 1;
        });

        if (qtdTotal > listaTombos.length) {
          contagemPorDesc[""] = (contagemPorDesc[""] || 0) + (qtdTotal - listaTombos.length);
        }

        Object.keys(contagemPorDesc).forEach(descBem => {
          destino.push({
            fonte: "ATUAL_DOC",
            sequencial: seq,
            tipoNormalizado: tipoNorm,
            tipoOriginal: tipoColB || tipoColC,
            dataObj: dataObj,
            processo: proc,
            qtd: contagemPorDesc[descBem],
            origem: origNome,
            destino: destNome,
            descricao: descBem
          });
        });
      } else {
        const descTombo = listaTombos.length > 0 ? buscarDescricaoPorTombo_(mapaTombosDesc, listaTombos[0]) : "";

        destino.push({
          fonte: "ATUAL_DOC",
          sequencial: seq,
          tipoNormalizado: tipoNorm,
          tipoOriginal: tipoColB || tipoColC,
          dataObj: dataObj,
          processo: proc,
          qtd: qtdTotal,
          origem: origNome,
          destino: destNome,
          descricao: descTombo
        });
      }
    }
  }

  // 2) TRANSFERENCIA (complementar)
  if (dadosTransfVals && dadosTransfTxts) {
    for (let i = 1; i < dadosTransfVals.length; i++) {
      const r = dadosTransfVals[i];
      const t = dadosTransfTxts[i];

      const tipoBruto = String(t[0] || "").trim();
      if (!tipoBruto) continue;

      const status = String(t[8] || "").trim().toUpperCase();
      if (status.startsWith("CANCELAD") || status.startsWith("ANULAD")) continue;

      const tipoNorm = normalizarModalidadeMovimentacao_(tipoBruto);
      const proc = String(t[2] || "").trim();
      const procNorm = normalizarProcGestao_(proc);

      if (procNorm && chavesJaColetadas.has(tipoNorm + "|" + procNorm)) continue;

      const dataObj = parseDataGestaoQualquer_(r[3], t[3]) || parseDataGestaoQualquer_(r[7], t[7]);
      if (!dataObj || dataObj < dtInicio || dataObj > dtFim) continue;

      if (procNorm) {
        chavesJaColetadas.add(tipoNorm + "|" + procNorm);
        if (tipoNorm === "RECOLHIMENTO") procsRecolhimentoColetados.add(procNorm);
      }

      destino.push({
        fonte: "ATUAL_TRANSF",
        sequencial: "",
        tipoNormalizado: tipoNorm,
        tipoOriginal: tipoBruto,
        dataObj: dataObj,
        processo: proc,
        qtd: 1,
        origem: resolverNomeUnidade_(t[9], t[10], mapaUGs),
        destino: resolverNomeUnidade_(t[4], t[5], mapaUGs),
        descricao: ""
      });
    }
  }

  // 3) RECOLHIMENTO (somente efetivados com DATA DE COLETA válida)
  Object.keys(mapaRecolhimento).forEach(procNorm => {
    if (procsRecolhimentoColetados.has(procNorm) || chavesJaColetadas.has("RECOLHIMENTO|" + procNorm)) return;

    const item = mapaRecolhimento[procNorm];
    if (item.status.includes("CANCELAD") || item.status.includes("ANULAD")) return;
    if (!item.dataColeta) return;
    if (item.dataColeta < dtInicio || item.dataColeta > dtFim) return;

    procsRecolhimentoColetados.add(procNorm);
    chavesJaColetadas.add("RECOLHIMENTO|" + procNorm);

    destino.push({
      fonte: "ATUAL_RECOLH",
      sequencial: "",
      tipoNormalizado: "RECOLHIMENTO",
      tipoOriginal: "RECOLHIMENTO",
      dataObj: item.dataColeta,
      processo: item.processo,
      qtd: item.qtd > 0 ? item.qtd : 1,
      origem: resolverNomeUnidade_(item.ug, item.departamento, mapaUGs),
      destino: "PROAD (DEPÓSITO DE INSERVÍVEIS)",
      descricao: ""
    });
  });
}

/**
 * Coleta registros históricos de movimentações (Relatorio_Movimentacao_Historico.gs)
 * cruzando cada número de tombamento com a aba TOMBOS e a aba ENTRADA.
 */
function coletarMovimentacoesHistoricas_(dtInicio, dtFim, mapaUGs, mapaTombosDesc, destino, forcarAtualizacao) {
  if (typeof obterDadosHistoricosMovimentacoes_ !== "function") return;
  const lista = obterDadosHistoricosMovimentacoes_(Boolean(forcarAtualizacao));

  lista.forEach(m => {
    const tipoNorm = m.ehDistribuicao === true
      ? "DISTRIBUICAO"
      : normalizarModalidadeMovimentacao_(m.tipoMovimentacao);

    const dataRefObj = (tipoNorm === "DISTRIBUICAO" && m.dataEntregaMs)
      ? new Date(m.dataEntregaMs)
      : m.dataObj;

    if (!dataRefObj || dataRefObj < dtInicio || dataRefObj > dtFim) return;

    const orig = m.ugOrigem
      ? resolverNomeUnidade_(m.ugOrigem, m.unidadeOrigem, mapaUGs)
      : (m.unidadeOrigem || "CBMAC / ALMOXARIFADO");

    const dest = m.ugDestino
      ? resolverNomeUnidade_(m.ugDestino, m.unidadeDestino, mapaUGs)
      : (m.unidadeDestino || "UNIDADE NÃO INFORMADA");

    const qtdTotal = m.qtd > 0 ? m.qtd : 1;
    const fonteTombos = m.tombamentos || m.detalhesExtras || "";
    const listaTombos = extrairListaTombosGestao_(fonteTombos);

    // Descrição textual caso já venha preenchida (ex.: aba "(NOVO) DISTRIBUIÇÃO DE COMPRAS")
    const descFallback = String(m.detalhesExtras || "")
      .replace(/Tombos?:\s*[^|]+(\|\s*)?/gi, "")
      .replace(/SIADS:\s*[^|]+(\|\s*)?/gi, "")
      .trim();

    if (listaTombos.length > 0 && (tipoNorm === "DISTRIBUICAO" || tipoNorm === "REAPROVEITAMENTO")) {
      const contagemPorDesc = {};
      listaTombos.forEach(tb => {
        const descBem = buscarDescricaoPorTombo_(mapaTombosDesc, tb) || descFallback;
        contagemPorDesc[descBem] = (contagemPorDesc[descBem] || 0) + 1;
      });

      if (qtdTotal > listaTombos.length) {
        contagemPorDesc[descFallback] = (contagemPorDesc[descFallback] || 0) + (qtdTotal - listaTombos.length);
      }

      Object.keys(contagemPorDesc).forEach(descBem => {
        destino.push({
          fonte: m.origem,
          sequencial: m.sequencial || "",
          tipoNormalizado: tipoNorm,
          tipoOriginal: m.tipoMovimentacao || "MOVIMENTAÇÃO HISTÓRICA",
          dataObj: dataRefObj,
          processo: m.processo || "",
          qtd: contagemPorDesc[descBem],
          origem: orig,
          destino: dest,
          descricao: descBem
        });
      });
    } else {
      const descTombo = listaTombos.length > 0
        ? (buscarDescricaoPorTombo_(mapaTombosDesc, listaTombos[0]) || descFallback)
        : descFallback;

      destino.push({
        fonte: m.origem,
        sequencial: m.sequencial || "",
        tipoNormalizado: tipoNorm,
        tipoOriginal: m.tipoMovimentacao || "MOVIMENTAÇÃO HISTÓRICA",
        dataObj: dataRefObj,
        processo: m.processo || "",
        qtd: qtdTotal,
        origem: orig,
        destino: dest,
        descricao: descTombo
      });
    }
  });
}

function normalizarProcGestao_(proc) {
  return String(proc || "").replace(/\D/g, "").trim();
}

function normalizarModalidadeMovimentacao_(tipo) {
  const s = String(tipo || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .trim();

  if (s.includes("RECOLHIMENTO") || s.includes("INSERVIVEL") || s.includes("DESFAZIMENTO")) return "RECOLHIMENTO";
  if (s.includes("DISTRIBUICAO") || s.includes("COMPRA") || s.includes("BEM NOVO")) return "DISTRIBUICAO";
  if (s.includes("REAPROVEITAMENTO") || s.includes("CESSAO") || s.includes("DOACAO")) return "REAPROVEITAMENTO";
  if (s.includes("INTERNA")) return "MOVIMENTACAO_INTERNA";
  if (s.includes("ACAUTELAMENTO") || s.includes("EMPRESTIMO")) return "ACAUTELAMENTO";
  if (s.includes("TRANSFERENCIA")) return "TRANSFERENCIA";
  return "OUTRAS_MOVIMENTACOES";
}

/**
 * Classifica o bem nas 4 categorias institucionais:
 * Equipamentos de TIC | Eletrônicos | Mobiliário | Outros Bens Permanentes
 */
function classificarCategoriaEquipamento_(descricao) {
  const d = String(descricao || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase();

  if (!d) return "Outros Bens Permanentes";

  // 1. Equipamentos de TIC
  if (
    d.includes("NOTEBOOK") ||
    d.includes("LAPTOP") ||
    d.includes("ULTRABOOK") ||
    d.includes("MONITOR") ||
    d.includes("COMPUTADOR") ||
    d.includes("MICROCOMPUTADOR") ||
    d.includes("DESKTOP") ||
    d.includes("WORKSTATION") ||
    d.includes("CPU") ||
    d.includes("SERVIDOR") ||
    d.includes("TABLET") ||
    d.includes("IPAD") ||
    d.includes("IMPRESSORA") ||
    d.includes("SCANNER") ||
    d.includes("MULTIFUNCIONAL") ||
    d.includes("PROJETOR") ||
    d.includes("DATASHOW") ||
    d.includes("NOBREAK") ||
    d.includes("NO-BREAK") ||
    d.includes("SWITCH") ||
    d.includes("ROTEADOR") ||
    d.includes("ACCESS POINT") ||
    d.includes("WEBCAM") ||
    d.includes("HEADSET") ||
    d.includes("HD EXTERNO") ||
    d.includes("SSD") ||
    d.includes("TECLADO") ||
    d.includes("MOUSE") ||
    d.includes("TERMINAL") ||
    d.includes("INFORMATICA")
  ) {
    return "Equipamentos de TIC";
  }

  // 2. Eletrônicos (climatização, refrigeração, áudio/vídeo e eletroeletrônicos)
  if (
    d.includes("AR CONDICIONADO") ||
    d.includes("AR-CONDICIONADO") ||
    d.includes("CONDICIONADOR DE AR") ||
    d.includes("SPLIT") ||
    d.includes("BTU") ||
    d.includes("TELEVISOR") ||
    d.includes("SMART TV") ||
    /\bTV\b/.test(d) ||
    d.includes("REFRIGERADOR") ||
    d.includes("GELADEIRA") ||
    d.includes("FREEZER") ||
    d.includes("FRIGOBAR") ||
    d.includes("BEBEDOURO") ||
    d.includes("PURIFICADOR") ||
    d.includes("MICROONDAS") ||
    d.includes("MICRO-ONDAS") ||
    d.includes("TELEFONE") ||
    d.includes("APARELHO TELEFONICO") ||
    d.includes("VENTILADOR") ||
    d.includes("CLIMATIZADOR") ||
    d.includes("CAIXA DE SOM") ||
    d.includes("AMPLIFICADOR") ||
    d.includes("MICROFONE") ||
    d.includes("CAMERA") ||
    d.includes("FILMADORA") ||
    d.includes("FRAGMENTADORA") ||
    d.includes("ELETRONICO")
  ) {
    return "Eletrônicos";
  }

  // 3. Mobiliário
  if (
    d.includes("CADEIRA") ||
    d.includes("MESA") ||
    d.includes("ARMARIO") ||
    d.includes("ESTANTE") ||
    d.includes("GAVETEIRO") ||
    d.includes("POLTRONA") ||
    d.includes("LONGARINA") ||
    d.includes("QUADRO") ||
    d.includes("LOUSA") ||
    d.includes("SOFA") ||
    d.includes("BANCO") ||
    d.includes("BANQUETA") ||
    d.includes("BALCAO") ||
    d.includes("PRATELEIRA") ||
    d.includes("ARQUIVO") ||
    d.includes("FICHARIO") ||
    d.includes("ROUPEIRO") ||
    d.includes("ESCRIVANINHA") ||
    d.includes("ESTACAO DE TRABALHO") ||
    d.includes("BELICHE") ||
    d.includes("CAMA") ||
    d.includes("COLCHAO") ||
    d.includes("BIOMBO") ||
    d.includes("CARTEIRA ESCOLAR") ||
    d.includes("MURAL") ||
    d.includes("EXPOSITOR") ||
    d.includes("RACK") ||
    d.includes("MOBILIARIO")
  ) {
    return "Mobiliário";
  }

  // 4. Outros Bens Permanentes
  return "Outros Bens Permanentes";
}

function classificarMacroReaproveitamento_(descricao) {
  return classificarCategoriaEquipamento_(descricao);
}

/**
 * Consolida todas as métricas quantitativas e financeiras do período.
 */
function consolidarMetricasGestao_(tituloPeriodo, dtInicio, dtFim, entradas, movimentacoes) {
  let totalBensRegistrados = 0;
  let valorTotalRegistrado = 0;
  let bensTombados = 0;
  let bensComNL = 0;
  const procsRegistro = new Set();
  const porConta = {};
  const porTipoEntrada = {};

  let totalBensDoados = 0;
  let valorTotalDoado = 0;
  const doacoesPorUnidade = {};

  entradas.forEach(e => {
    totalBensRegistrados += e.qtd;
    valorTotalRegistrado += e.valor;
    if (e.tombado) bensTombados += e.qtd;
    if (e.comNL) bensComNL += e.qtd;
    if (e.processo) procsRegistro.add(normalizarProcGestao_(e.processo) || e.processo);

    if (!porConta[e.conta]) {
      porConta[e.conta] = {
        conta: e.conta,
        contaFormatada: e.contaFormatada || e.conta,
        descricao: e.contaDescricao || "",
        rotulo: e.contaRotulo || e.conta,
        registros: 0,
        bens: 0,
        valor: 0
      };
    }
    porConta[e.conta].registros++;
    porConta[e.conta].bens += e.qtd;
    porConta[e.conta].valor += e.valor;

    const tipoUp = e.tipo.toUpperCase();
    porTipoEntrada[tipoUp] = (porTipoEntrada[tipoUp] || 0) + e.qtd;

    if (tipoUp.includes("DOA")) {
      totalBensDoados += e.qtd;
      valorTotalDoado += e.valor;
      if (!doacoesPorUnidade[e.unidade]) {
        doacoesPorUnidade[e.unidade] = { unidade: e.unidade, bens: 0, valor: 0 };
      }
      doacoesPorUnidade[e.unidade].bens += e.qtd;
      doacoesPorUnidade[e.unidade].valor += e.valor;
    }
  });

  let totalBensRecolhidos = 0;
  const procsRecolhimento = new Set();
  const recolhimentoPorUnidade = {};

  let totalBensTransferidos = 0;
  const procsTransferencia = new Set();
  const transferenciaPorDestino = {};

  let totalBensDistribuidos = 0;
  const procsDistribuicao = new Set();
  const distribuicaoPorCategoria = {};
  const distribuicaoPorUnidade = {};

  let totalBensReaproveitados = 0;
  const procsReaproveitamento = new Set();
  const reaproveitamentoPorCategoria = {};
  const reaproveitamentoPorUnidade = {};

  let bensInternos = 0;
  let bensAcautelados = 0;

  const resumoModalidades = {};

  movimentacoes.forEach(m => {
    const mod = m.tipoNormalizado;
    if (!resumoModalidades[mod]) {
      resumoModalidades[mod] = {
        modalidade: rotuloModalidade_(mod),
        processosSet: new Set(),
        lancamentos: 0,
        bens: 0
      };
    }
    resumoModalidades[mod].lancamentos++;
    resumoModalidades[mod].bens += m.qtd;
    const pNorm = normalizarProcGestao_(m.processo) || m.processo;
    if (pNorm) resumoModalidades[mod].processosSet.add(pNorm);

    if (mod === "RECOLHIMENTO") {
      totalBensRecolhidos += m.qtd;
      if (pNorm) procsRecolhimento.add(pNorm);
      const u = m.origem || "UNIDADE NÃO INFORMADA";
      recolhimentoPorUnidade[u] = (recolhimentoPorUnidade[u] || 0) + m.qtd;
    } else if (mod === "TRANSFERENCIA") {
      totalBensTransferidos += m.qtd;
      if (pNorm) procsTransferencia.add(pNorm);
      const d = m.destino || "UNIDADE NÃO INFORMADA";
      transferenciaPorDestino[d] = (transferenciaPorDestino[d] || 0) + m.qtd;
    } else if (mod === "DISTRIBUICAO") {
      totalBensDistribuidos += m.qtd;
      if (pNorm) procsDistribuicao.add(pNorm);
      const cat = classificarCategoriaEquipamento_(m.descricao);
      distribuicaoPorCategoria[cat] = (distribuicaoPorCategoria[cat] || 0) + m.qtd;
      const d = m.destino || "UNIDADE NÃO INFORMADA";
      distribuicaoPorUnidade[d] = (distribuicaoPorUnidade[d] || 0) + m.qtd;
    } else if (mod === "REAPROVEITAMENTO") {
      totalBensReaproveitados += m.qtd;
      if (pNorm) procsReaproveitamento.add(pNorm);
      const cat = classificarCategoriaEquipamento_(m.descricao);
      reaproveitamentoPorCategoria[cat] = (reaproveitamentoPorCategoria[cat] || 0) + m.qtd;
      const d = m.destino || "UNIDADE NÃO INFORMADA";
      reaproveitamentoPorUnidade[d] = (reaproveitamentoPorUnidade[d] || 0) + m.qtd;
    } else if (mod === "MOVIMENTACAO_INTERNA") {
      bensInternos += m.qtd;
    } else if (mod === "ACAUTELAMENTO") {
      bensAcautelados += m.qtd;
    }
  });

  const tabelaModalidades = Object.values(resumoModalidades)
    .map(item => ({
      modalidade: item.modalidade,
      processos: item.processosSet.size,
      lancamentos: item.lancamentos,
      bens: item.bens
    }))
    .sort((a, b) => b.bens - a.bens);

  return {
    periodo: {
      titulo: tituloPeriodo,
      inicio: Utilities.formatDate(dtInicio, Session.getScriptTimeZone(), "dd/MM/yyyy"),
      fim: Utilities.formatDate(dtFim, Session.getScriptTimeZone(), "dd/MM/yyyy")
    },
    registro: {
      totalBens: totalBensRegistrados,
      valorTotal: valorTotalRegistrado,
      processos: procsRegistro.size,
      bensTombados: bensTombados,
      percTombado: totalBensRegistrados > 0 ? (bensTombados / totalBensRegistrados) * 100 : 0,
      bensComNL: bensComNL,
      tabelaContas: Object.values(porConta).sort((a, b) => b.valor - a.valor),
      tabelaTiposEntrada: Object.entries(porTipoEntrada)
        .map(([tipo, bens]) => ({ tipo, bens }))
        .sort((a, b) => b.bens - a.bens)
    },
    recolhimento: (function() {
      const porSigla = {};
      Object.entries(recolhimentoPorUnidade).forEach(([unidade, bens]) => {
        const sigla = String(unidade || "").replace(/^\d+\s*[-–]\s*/, "").trim() || unidade;
        porSigla[sigla] = (porSigla[sigla] || 0) + bens;
      });
      return {
        totalBens: totalBensRecolhidos,
        processos: procsRecolhimento.size,
        tabelaUnidades: Object.entries(porSigla)
          .map(([unidade, bens]) => ({ unidade, bens }))
          .sort((a, b) => b.bens - a.bens)
      };
    })(),
    transferencia: {
      totalBens: totalBensTransferidos,
      processos: procsTransferencia.size,
      tabelaDestinos: Object.entries(transferenciaPorDestino)
        .map(([unidade, bens]) => ({ unidade, bens }))
        .sort((a, b) => b.bens - a.bens)
    },
    distribuicao: {
      totalBens: totalBensDistribuidos,
      processos: procsDistribuicao.size,
      tabelaCategorias: Object.entries(distribuicaoPorCategoria)
        .map(([categoria, bens]) => ({ categoria, bens }))
        .sort((a, b) => b.bens - a.bens),
      tabelaUnidades: Object.entries(distribuicaoPorUnidade)
        .map(([unidade, bens]) => ({ unidade, bens }))
        .sort((a, b) => b.bens - a.bens)
    },
    reaproveitamento: {
      totalBens: totalBensReaproveitados,
      processos: procsReaproveitamento.size,
      tabelaMacros: Object.entries(reaproveitamentoPorCategoria)
        .map(([categoria, bens]) => ({ categoria, bens }))
        .sort((a, b) => b.bens - a.bens),
      tabelaUnidades: Object.entries(reaproveitamentoPorUnidade)
        .map(([unidade, bens]) => ({ unidade, bens }))
        .sort((a, b) => b.bens - a.bens)
    },
    doacoes: {
      totalBens: totalBensDoados,
      valorTotal: valorTotalDoado,
      tabelaUnidades: Object.values(doacoesPorUnidade).sort((a, b) => b.bens - a.bens)
    },
    outrasOperacoes: {
      bensInternos: bensInternos,
      bensAcautelados: bensAcautelados,
      tabelaModalidades: tabelaModalidades
    }
  };
}

function rotuloModalidade_(mod) {
  const mapa = {
    RECOLHIMENTO: "Recolhimento de Bens Inservíveis",
    TRANSFERENCIA: "Transferência de Bens Permanentes",
    DISTRIBUICAO: "Distribuição de Bens Novos",
    REAPROVEITAMENTO: "Reaproveitamento de Bens Usados",
    MOVIMENTACAO_INTERNA: "Movimentações Internas",
    ACAUTELAMENTO: "Acautelamento de Bens",
    OUTRAS_MOVIMENTACOES: "Outras Movimentações Patrimoniais"
  };
  return mapa[mod] || mod;
}

/**
 * Fallback institucional quando a IA falhar em todos os modelos ou estiver desmarcada.
 */
function gerarTextosInstitucionaisFallback_(m) {
  const fmtInt = n => (Number(n) || 0).toLocaleString("pt-BR");
  const fmtBRL = v => (Number(v) || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });

  const topRec = m.recolhimento.tabelaUnidades.slice(0, 5).map(u => `${u.unidade} (${fmtInt(u.bens)} bens)`).join(", ");
  const topDist = m.distribuicao.tabelaUnidades.slice(0, 6).map(u => u.unidade).join(", ");
  const topReap = m.reaproveitamento.tabelaUnidades.slice(0, 6).map(u => u.unidade).join(", ");

  return {
    introducaoPatrimonial:
      "A gestão patrimonial desempenha um papel fundamental na preservação do patrimônio público, no controle e transparência das ações da instituição e na prestação de contas à sociedade. Por meio dessa gestão, a UFPE assegura a eficiência operacional, evitando desperdícios e garantindo que os bens e recursos estejam sempre disponíveis nas condições ideais e no momento adequado, atendendo tanto às necessidades acadêmicas quanto administrativas.\n\n" +
      "Além disso, a gestão patrimonial contribui de forma estratégica para a redução de custos, ao possibilitar o reaproveitamento de bens, otimizar as aquisições e alinhar os investimentos às necessidades reais da instituição. Ela também é crucial para assegurar a segurança e o controle rigoroso dos ativos, prevenindo perdas e danos, e facilitando a tomada de decisões embasadas para uma melhor alocação de recursos.",
    registroPatrimonial:
      `No período de referência (${m.periodo.titulo}), foram incorporados e registrados ${fmtInt(m.registro.totalBens)} bens móveis permanentes em ${fmtInt(m.registro.processos)} processos administrativos, totalizando o montante patrimonial de ${fmtBRL(m.registro.valorTotal)}. Desse total, ${fmtInt(m.registro.bensTombados)} bens (${m.registro.percTombado.toFixed(1)}%) já contam com tombamento patrimonial vinculado, fortalecendo a rastreabilidade, a conformidade contábil junto ao SIADS e o controle institucional em consonância com a legislação vigente.`,
    recolhimentoInserviveis:
      m.recolhimento.totalBens > 0
        ? `Foram realizados os recolhimentos de ${fmtInt(m.recolhimento.totalBens)} bens permanentes inservíveis ou ociosos provenientes de diversas unidades acadêmicas e administrativas, contribuindo diretamente para a otimização dos espaços físicos e assegurando a destinação ambiental e legalmente adequada dos materiais. Destacaram-se em volume de recolhimento as seguintes unidades: ${topRec || "diversos centros e pró-reitorias"}.`
        : "Não houve registros de recolhimento de bens permanentes inservíveis consolidados na base selecionada para este período.",
    transferenciaBens:
      m.transferencia.totalBens > 0
        ? `Foram transferidos ${fmtInt(m.transferencia.totalBens)} bens permanentes entre diversas unidades administrativas e acadêmicas da Universidade no sistema patrimonial, garantindo a tempestiva atualização das cargas patrimoniais, a responsabilização dos agentes detentores e o adequado controle dos ativos institucionais.`
        : "Não houve registros de transferências patrimoniais consolidadas na base selecionada para este período.",
    distribuicaoNovos:
      m.distribuicao.totalBens > 0
        ? `Foram distribuídos ${fmtInt(m.distribuicao.totalBens)} bens permanentes novos às unidades acadêmicas e administrativas da UFPE, atendendo às demandas de infraestrutura de ensino, pesquisa, extensão e gestão, com destaque para o atendimento às unidades: ${topDist || "diversos centros acadêmicos e pró-reitorias"}.`
        : "Não houve registros de distribuição de bens permanentes novos consolidados na base selecionada para este período.",
    reaproveitamentoBens:
      m.reaproveitamento.totalBens > 0
        ? `Por meio das ações de redistribuição e economia circular interna, foram reaproveitados ${fmtInt(m.reaproveitamento.totalBens)} bens permanentes usados em condições de operacionalidade, evitando novas despesas de capital e beneficiando unidades como ${topReap || "diversos setores da Universidade"}.`
        : "Não houve registros de reaproveitamento de bens permanentes usados consolidados na base selecionada para este período.",
    recebimentoDoacoes:
      m.doacoes.totalBens > 0
        ? `Foram incorporados ao acervo institucional ${fmtInt(m.doacoes.totalBens)} bens permanentes recebidos mediante doação, correspondentes ao valor total de ${fmtBRL(m.doacoes.valorTotal)}, ampliando a capacidade operacional dos laboratórios e setores beneficiados.`
        : "Não houve registros de recebimento de doações de bens permanentes consolidados na base selecionada para este período.",
    operacoesComplementares:
      `Complementarmente, foram registradas ${fmtInt(m.outrasOperacoes.bensInternos)} movimentações internas de bens permanentes e ${fmtInt(m.outrasOperacoes.bensAcautelados)} bens sob termo de acautelamento, assegurando a rastreabilidade integral da localização física e da guarda temporária dos equipamentos patrimoniais.`,
    notasComplementares:
      "As atividades desenvolvidas pela Diretoria de Gestão Patrimonial e Documental (DGPD) e pela Coordenação de Bens Móveis e Almoxarifado Central (CBMAC) permaneceram alinhadas às diretrizes de modernização administrativa da PROAD/UFPE, incluindo o suporte contínuo aos gestores patrimoniais setoriais e o aprimoramento dos controles internos junto ao SIADS."
  };
}

/**
 * Redige os textos analíticos formais via API do Gemini com cadeia de fallback:
 * gemini-3.6-flash -> gemini-3.5-flash -> gemini-3.1-flash-lite -> gemini-2.5-flash
 */
function gerarTextosComGemini_(apiKey, metricas) {
  const resumoSeguro = {
    periodo: metricas.periodo.titulo,
    registro: {
      totalBens: metricas.registro.totalBens,
      valorTotalBRL: metricas.registro.valorTotal.toFixed(2),
      processos: metricas.registro.processos,
      percTombado: metricas.registro.percTombado.toFixed(1) + "%",
      topContas: metricas.registro.tabelaContas.slice(0, 6),
      tiposEntrada: metricas.registro.tabelaTiposEntrada.slice(0, 6)
    },
    recolhimento: {
      totalBens: metricas.recolhimento.totalBens,
      processos: metricas.recolhimento.processos,
      topUnidades: metricas.recolhimento.tabelaUnidades.slice(0, 8)
    },
    transferencia: {
      totalBens: metricas.transferencia.totalBens,
      processos: metricas.transferencia.processos,
      topDestinos: metricas.transferencia.tabelaDestinos.slice(0, 8)
    },
    distribuicaoNovos: {
      totalBens: metricas.distribuicao.totalBens,
      processos: metricas.distribuicao.processos,
      categorias: metricas.distribuicao.tabelaCategorias.slice(0, 8),
      topUnidades: metricas.distribuicao.tabelaUnidades.slice(0, 8)
    },
    reaproveitamento: {
      totalBens: metricas.reaproveitamento.totalBens,
      processos: metricas.reaproveitamento.processos,
      categorias: metricas.reaproveitamento.tabelaMacros,
      topUnidades: metricas.reaproveitamento.tabelaUnidades.slice(0, 8)
    },
    doacoes: {
      totalBens: metricas.doacoes.totalBens,
      valorTotalBRL: metricas.doacoes.valorTotal.toFixed(2),
      topUnidades: metricas.doacoes.tabelaUnidades.slice(0, 6)
    },
    outrasOperacoes: {
      bensInternos: metricas.outrasOperacoes.bensInternos,
      bensAcautelados: metricas.outrasOperacoes.bensAcautelados
    }
  };

  const prompt =
    "Você é um redator técnico especializado em Gestão Patrimonial na Administração Pública Federal (Universidade Federal de Pernambuco - UFPE, Pró-Reitoria de Administração - PROAD, Diretoria de Gestão Patrimonial e Documental - DGPD).\n" +
    "Com base exclusivamente nos indicadores reais consolidados no JSON abaixo, redija os textos analíticos formais em português do Brasil para o capítulo '1. GESTÃO DE BENS MÓVEIS PERMANENTES E DE ALMOXARIFADO CENTRAL' do Relatório de Gestão.\n" +
    "Regras obrigatórias:\n" +
    "1. Use linguagem formal, objetiva, impessoal e institucional (padrão TCU/MEC/UFPE).\n" +
    "2. Cite os números exatos do JSON (formatados no padrão brasileiro com ponto para milhar e R$ para valores).\n" +
    "3. Destaque as unidades/centros com maior participação quando houver dados.\n" +
    "4. Se algum indicador estiver zerado, redija uma frase breve informando que não houve registros consolidados nessa modalidade no período.\n" +
    "5. Retorne EXCLUSIVAMENTE um objeto JSON válido com exatamente estas 7 chaves de string:\n" +
    "   - registroPatrimonial\n" +
    "   - recolhimentoInserviveis\n" +
    "   - transferenciaBens\n" +
    "   - distribuicaoNovos\n" +
    "   - reaproveitamentoBens\n" +
    "   - recebimentoDoacoes\n" +
    "   - operacoesComplementares\n\n" +
    "DADOS CONSOLIDADOS DO PERÍODO:\n" +
    JSON.stringify(resumoSeguro);

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.3,
      responseMimeType: "application/json"
    }
  };

  const opcoesFetch = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const errosTentativas = [];

  for (let i = 0; i < MODELOS_GEMINI_FALLBACK.length; i++) {
    const modelo = MODELOS_GEMINI_FALLBACK[i];
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelo)}:generateContent?key=${encodeURIComponent(apiKey)}`;

    try {
      const resp = UrlFetchApp.fetch(endpoint, opcoesFetch);
      const code = resp.getResponseCode();

      if (code !== 200) {
        errosTentativas.push(`${modelo} (HTTP ${code})`);
        Logger.log(`Fallback Gemini - Falha em ${modelo}: HTTP ${code} - ${resp.getContentText()}`);
        continue;
      }

      const body = JSON.parse(resp.getContentText());
      const textoGerado =
        body.candidates &&
        body.candidates[0] &&
        body.candidates[0].content &&
        body.candidates[0].content.parts &&
        body.candidates[0].content.parts[0] &&
        body.candidates[0].content.parts[0].text;

      if (!textoGerado) {
        errosTentativas.push(`${modelo} (resposta vazia)`);
        continue;
      }

      const limpo = textoGerado.replace(/^```json\s*/i, "").replace(/```\s*$/i, "").trim();
      const objTextos = JSON.parse(limpo);

      return {
        sucesso: true,
        modeloUtilizado: modelo,
        textos: objTextos
      };
    } catch (e) {
      errosTentativas.push(`${modelo} (${e.message})`);
      Logger.log(`Fallback Gemini - Exceção em ${modelo}: ${e.message}`);
    }
  }

  return {
    sucesso: false,
    erro: "Todos os modelos Gemini falharam: " + errosTentativas.join(" | ")
  };
}

function formatarTituloPeriodo_(dtInicio, dtFim) {
  const anoIni = dtInicio.getFullYear();
  const anoFim = dtFim.getFullYear();
  if (
    anoIni === anoFim &&
    dtInicio.getMonth() === 0 && dtInicio.getDate() === 1 &&
    dtFim.getMonth() === 11 && dtFim.getDate() === 31
  ) {
    return "Exercício " + anoIni;
  }
  const tz = Session.getScriptTimeZone();
  return Utilities.formatDate(dtInicio, tz, "dd/MM/yyyy") + " a " + Utilities.formatDate(dtFim, tz, "dd/MM/yyyy");
}

function parseDataGestaoISO_(iso) {
  const s = String(iso || "").trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 0, 0, 0, 0);
}

function parseDataGestaoQualquer_(valObj, valStr) {
  if (valObj instanceof Date && !isNaN(valObj.getTime())) {
    return new Date(valObj.getFullYear(), valObj.getMonth(), valObj.getDate(), 0, 0, 0, 0);
  }
  const s = String(valStr || valObj || "").trim();
  if (!s) return null;

  const mBR = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (mBR) {
    return new Date(Number(mBR[3]), Number(mBR[2]) - 1, Number(mBR[1]), 0, 0, 0, 0);
  }
  const mISO = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (mISO) {
    return new Date(Number(mISO[1]), Number(mISO[2]) - 1, Number(mISO[3]), 0, 0, 0, 0);
  }
  return null;
}

function parseNumGestao_(valObj, valStr) {
  if (typeof valObj === "number" && !isNaN(valObj)) return valObj;
  const s = String(valStr || valObj || "")
    .replace(/R\$/gi, "")
    .replace(/\s+/g, "")
    .trim();
  if (!s) return 0;

  if (s.includes(",") && s.includes(".")) {
    return Number(s.replace(/\./g, "").replace(",", ".")) || 0;
  }
  if (s.includes(",")) {
    return Number(s.replace(",", ".")) || 0;
  }
  return Number(s) || 0;
}