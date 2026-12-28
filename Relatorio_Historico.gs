/**
 * ============================================================================
 * MÓDULO DE RELATÓRIO DE ENTRADAS - CONTROLES ANTERIORES (CONSOLIDADO)
 * ============================================================================
 * Fonte única: Planilha BASE DOS ANOS ANTERIORES
 * Aba: REGISTROS ANOS ANTERIORES
 * Regra: Considera apenas registros com TOMBAMENTO preenchido e não anulados.
 */

const CONFIG_HISTORICO = {
  ID_PLANILHA_CONSOLIDADA: "1VUegGrB41jYEMqXKN6DnJTGQ9tQG3gBE5bDHpRiNf44",
  NOME_ABA: "REGISTROS ANOS ANTERIORES",
  CACHE_KEY_PREFIX: "DADOS_HIST_ACOMP_V6_",
  CACHE_TTL_SEGUNDOS: 21600 // 6 horas
};

// Layout da aba REGISTROS ANOS ANTERIORES (36 colunas: A a AJ)
const MAPA_REG_ANTERIORES = {
  SEQUENCIAL: 0,           // A - SEQUENCIAL DOCUMENTO
  DATA_REGISTRO: 1,        // B - DATA_REGISTRO
  USUARIO: 2,              // C - USUARIO
  TIPO: 3,                 // D - TIPO
  DATA_PROCESSO: 4,        // E - DATA DO PROCESSO
  PROCESSO: 5,             // F - PROCESSO
  UG: 6,                   // G - UG
  UORG: 7,                 // H - UORG
  EMPENHO: 8,              // I - EMPENHO
  UG_EMPENHO: 9,           // J - UG EMPENHO
  EDITAL: 10,              // K - EDITAL
  BENEFICIARIO: 11,        // L - BENEFICIARIO
  CPF: 12,                 // M - CPF
  SIAPE: 13,               // N - SIAPE
  TTP: 14,                 // O - TTP
  CORRESPONSAVEL: 15,      // P - COORESPONSÁVEL
  CPF_CORRESP: 16,         // Q - CPF CORRESPONSÁVEL
  SIAPE_CORRESP: 17,       // R - SIAPE CORRESPONSÁVEL
  NUM_DOCUMENTO: 18,       // S - Nº DOCUMENTO
  FORNECEDOR: 19,          // T - FORNECEDOR
  VLR_FRETE: 20,           // U - VLR. FRETE
  VLR_TOTAL_NF: 21,        // V - VLR TOTAL NF
  ORDEM_ITENS: 22,         // W - ORDEM DOS ITENS DA NF
  CADMAT: 23,              // X - CADMAT
  DESCRICAO: 24,           // Y - INFORMAÇÃO COMPLEMENTAR
  MARCA: 25,               // Z - MARCA
  CONTA: 26,               // AA - CONTA
  QUANTIDADE: 27,          // AB - QUANTIDADE
  VALOR_UNITARIO: 28,      // AC - VALOR UNITARIO (SOMADO AO RATEIO FRETE (UNIT.)
  TOTAL_ITEM: 29,          // AD - TOTAL DO ITEM (C/FRETE)
  TOMBAMENTO: 30,          // AE - TOMBAMENTO
  NL: 31,                  // AF - NL
  STATUS: 32,              // AG - STATUS
  USUARIO_ANULACAO: 33,    // AH - USUARIO DA ANULAÇÃO
  DATA_ANULACAO: 34,       // AI - DATA DA ANULAÇÃO
  MOTIVO_ANULACAO: 35      // AJ - MOTIVO DA ANULAÇÃO
};

/**
 * Verifica se o campo de tombamento possui identificação patrimonial válida.
 */
function possuiTombamentoValido_(valorTombo) {
  const s = String(valorTombo || "").trim();
  if (!s || s === "-" || s === "0") return false;
  if (/^(N[AÃ]O|NAO|PENDENTE|SEM\s*TOMBO|S\/T|NULL|N\/A)$/i.test(s)) return false;
  return true;
}

/**
 * Retorna listas distintas de Contas, UGs e Tipos de Entrada para os filtros da tela.
 */
function obterOpcoesFiltroRelatorioHistorico() {
  try {
    const registros = obterDadosHistoricosEntradas_(false);
    const mapaContas = {};
    const setUgs = new Set();
    const setTipos = new Set();

    registros.forEach(r => {
      if (r.conta) {
        mapaContas[r.conta] = r.contaRotulo || r.contaFormatada || r.conta;
      }
      if (r.ug) setUgs.add(r.ug);
      if (r.tipoEntrada && r.tipoEntrada !== "NÃO ESPECIFICADO") setTipos.add(r.tipoEntrada);
    });

    const contasOrdenadas = Object.keys(mapaContas)
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .map(cod => ({ codigo: cod, label: mapaContas[cod] }));

    return {
      sucesso: true,
      contas: contasOrdenadas,
      ugs: Array.from(setUgs).sort(),
      tipos: Array.from(setTipos).sort()
    };
  } catch (e) {
    return { sucesso: false, message: e.message };
  }
}

/**
 * Gera os KPIs, resumos consolidados e listagem analítica do Relatório Histórico.
 */
function gerarRelatorioEntradasHistorico(filtros) {
  try {
    const f = filtros || {};
    const forcarAtualizacao = f.forcarAtualizacao === true;
    const todosRegistros = obterDadosHistoricosEntradas_(forcarAtualizacao);

    const dataIniObj = f.dataInicio ? parseDataISO_(f.dataInicio) : null;
    const dataFimObj = f.dataFim ? parseDataISO_(f.dataFim) : null;
    const filtroFonte = String(f.fonte || "").trim(); // "", "HIST_24_25", "HIST_2026_INI"
    const filtroAno = String(f.ano || "").trim();
    const filtroConta = String(f.conta || "").replace(/\./g, "").trim();
    const filtroUg = String(f.ug || "").trim();
    const filtroTipo = String(f.tipoEntrada || "").trim().toUpperCase();
    const filtroSituacao = String(f.situacao || "").trim();
    const busca = String(f.busca || "").trim().toUpperCase();

    const filtrados = [];
    const processosUnicos = new Set();
    const termosUnicos = new Set();

    let valorTotal = 0;
    let qtdItensTotal = 0;
    let qtdTombados = 0;
    let qtdPendentesTombo = 0;

    const resumoPorConta = {};
    const resumoPorTipo = {};

    todosRegistros.forEach(item => {
      if (filtroFonte && item.origem !== filtroFonte) return;
      if (filtroAno && String(item.ano) !== filtroAno) return;

      if (dataIniObj && (!item.dataObj || item.dataObj < dataIniObj)) return;
      if (dataFimObj && (!item.dataObj || item.dataObj > dataFimObj)) return;

      if (filtroConta && item.conta !== filtroConta) return;
      if (filtroUg && item.ug !== filtroUg) return;
      if (filtroTipo && item.tipoEntrada.toUpperCase() !== filtroTipo) return;

      if (filtroSituacao === "TOMBADO" && !item.estaTombado) return;
      if (filtroSituacao === "PENDENTE" && item.estaTombado) return;
      if (filtroSituacao === "COM_NL" && !item.nl) return;

      if (busca) {
        const alvo = (
          item.termoLivro + " " + item.processo + " " + item.documentoNF + " " +
          item.fornecedor + " " + item.descricao + " " + item.empenho + " " +
          item.tombamento + " " + item.beneficiario + " " + item.nl + " " +
          (item.contaRotulo || item.conta)
        ).toUpperCase();
        if (!alvo.includes(busca)) return;
      }

      filtrados.push(item);

      if (item.processo) processosUnicos.add(item.processo);
      if (item.termoLivro) termosUnicos.add(item.origem + "_" + item.termoLivro);

      valorTotal += item.valorTotal;
      qtdItensTotal += item.qtd;
      if (item.estaTombado) qtdTombados++;
      else qtdPendentesTombo++;

      const chaveConta = item.conta || "SEM CONTA";
      if (!resumoPorConta[chaveConta]) {
        resumoPorConta[chaveConta] = {
          conta: chaveConta,
          contaFormatada: item.contaFormatada || chaveConta,
          descricao: item.contaDescricao || "",
          rotulo: item.contaRotulo || chaveConta,
          qtdLinhas: 0,
          qtdBens: 0,
          valor: 0
        };
      }
      resumoPorConta[chaveConta].qtdLinhas++;
      resumoPorConta[chaveConta].qtdBens += item.qtd;
      resumoPorConta[chaveConta].valor += item.valorTotal;

      const chaveTipo = item.tipoEntrada || "NÃO ESPECIFICADO";
      if (!resumoPorTipo[chaveTipo]) {
        resumoPorTipo[chaveTipo] = { tipo: chaveTipo, qtdLinhas: 0, qtdBens: 0, valor: 0 };
      }
      resumoPorTipo[chaveTipo].qtdLinhas++;
      resumoPorTipo[chaveTipo].qtdBens += item.qtd;
      resumoPorTipo[chaveTipo].valor += item.valorTotal;
    });

    filtrados.sort((a, b) => (b.dataMs || 0) - (a.dataMs || 0));

    const listaContas = Object.values(resumoPorConta).sort((a, b) => b.valor - a.valor);
    const listaTipos = Object.values(resumoPorTipo).sort((a, b) => b.valor - a.valor);

    const totalLinhas = filtrados.length;
    const percTombado = totalLinhas > 0 ? (qtdTombados / totalLinhas) * 100 : 0;
    const ticketMedio = qtdItensTotal > 0 ? (valorTotal / qtdItensTotal) : 0;

    return {
      sucesso: true,
      kpis: {
        valorTotal: valorTotal,
        qtdProcessos: processosUnicos.size,
        qtdTermos: termosUnicos.size,
        qtdBens: qtdItensTotal,
        qtdLinhas: totalLinhas,
        ticketMedio: ticketMedio,
        percTombado: percTombado,
        qtdTombados: qtdTombados,
        qtdPendentesTombo: qtdPendentesTombo
      },
      resumoContas: listaContas,
      resumoTipos: listaTipos,
      registros: filtrados.map(r => {
        const copia = Object.assign({}, r);
        delete copia.dataObj;
        return copia;
      })
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao gerar relatório histórico: " + e.message };
  }
}

/**
 * Lê e consolida os dados da planilha unificada com CacheService fragmentado.
 */
function obterDadosHistoricosEntradas_(forcarAtualizacao) {
  const cache = CacheService.getScriptCache();

  if (!forcarAtualizacao) {
    const cached = lerCacheFragmentado_(cache, CONFIG_HISTORICO.CACHE_KEY_PREFIX);
    if (cached) {
      return cached.map(item => {
        item.dataObj = item.dataMs ? new Date(item.dataMs) : null;
        return item;
      });
    }
  }

  const consolidado = lerPlanilhaRegistrosAnteriores_();

  const paraCache = consolidado.map(item => {
    const copia = Object.assign({}, item);
    delete copia.dataObj;
    return copia;
  });

  gravarCacheFragmentado_(
    cache,
    CONFIG_HISTORICO.CACHE_KEY_PREFIX,
    paraCache,
    CONFIG_HISTORICO.CACHE_TTL_SEGUNDOS
  );

  return consolidado;
}

/**
 * Leitura da aba REGISTROS ANOS ANTERIORES.
 * Considera APENAS linhas com TOMBAMENTO preenchido e STATUS ativo.
 */
function lerPlanilhaRegistrosAnteriores_() {
  const lista = [];
  const ssExt = SpreadsheetApp.openById(CONFIG_HISTORICO.ID_PLANILHA_CONSOLIDADA);
  const aba = ssExt.getSheetByName(CONFIG_HISTORICO.NOME_ABA);
  if (!aba) {
    throw new Error("Aba '" + CONFIG_HISTORICO.NOME_ABA + "' não encontrada na planilha consolidada.");
  }

  const ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 3) return lista;

  const range = aba.getDataRange();
  const dados = range.getValues();
  const textos = range.getDisplayValues();
  const tz = Session.getScriptTimeZone();
  const m = MAPA_REG_ANTERIORES;

  // Guarda cabeçalho do último documento válido para herdar em itens adicionais do mesmo sequencial
  let docAtual = null;

  // Inicia no índice 2 (Linha 3), pulando as 2 linhas de cabeçalho
  for (let i = 2; i < dados.length; i++) {
    const r = dados[i];
    const t = textos[i];

    const seq = String(t[m.SEQUENCIAL] || "").trim();
    const desc = String(t[m.DESCRICAO] || "").trim();
    const proc = String(t[m.PROCESSO] || "").trim();

    if (!seq && !desc && !proc) continue;

    // Ignora eventuais cabeçalhos repetidos ou linhas de totalização
    if (
      /^(SEQUENCIAL DOCUMENTO|DADOS DO CADASTRO|TOTAL|SUBTOTAL|SOMA|RESUMO)\b/i.test(seq) ||
      /^(TOTAL|SUBTOTAL|SOMA|RESUMO)\b/i.test(proc) ||
      /^(TOTAL|SUBTOTAL|SOMA|RESUMO)\b/i.test(desc)
    ) {
      continue;
    }

    // Atualiza o contexto do documento principal sempre que houver dados completos no sequencial
    const ugLinha = String(t[m.UG] || "").trim();
    const tipoLinha = String(t[m.TIPO] || "").trim();
    const fornLinha = String(t[m.FORNECEDOR] || "").trim();

    if (seq && (!docAtual || docAtual.seq !== seq || ugLinha || fornLinha)) {
      docAtual = {
        seq: seq,
        tipo: tipoLinha || (docAtual && docAtual.seq === seq ? docAtual.tipo : ""),
        processo: proc || (docAtual && docAtual.seq === seq ? docAtual.processo : ""),
        ug: ugLinha || (docAtual && docAtual.seq === seq ? docAtual.ug : ""),
        uorg: String(t[m.UORG] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.uorg : ""),
        empenho: String(t[m.EMPENHO] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.empenho : ""),
        ugEmpenho: String(t[m.UG_EMPENHO] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.ugEmpenho : ""),
        edital: String(t[m.EDITAL] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.edital : ""),
        beneficiario: String(t[m.BENEFICIARIO] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.beneficiario : ""),
        cpf: String(t[m.CPF] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.cpf : ""),
        siape: String(t[m.SIAPE] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.siape : ""),
        ttp: String(t[m.TTP] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.ttp : ""),
        numDoc: String(t[m.NUM_DOCUMENTO] || "").trim() || (docAtual && docAtual.seq === seq ? docAtual.numDoc : ""),
        fornecedor: fornLinha || (docAtual && docAtual.seq === seq ? docAtual.fornecedor : "")
      };
    }

    // Descarta registros anulados ou cancelados (Coluna AG)
    const status = String(t[m.STATUS] || "").trim().toUpperCase();
    const motivoAnul = String(t[m.MOTIVO_ANULACAO] || "").trim();
    if (status === "ANULADO" || status === "CANCELADO" || motivoAnul !== "") {
      continue;
    }

    // Regra obrigatória: considerar APENAS registros com TOMBAMENTO preenchido (Coluna AE)
    const tombamento = String(t[m.TOMBAMENTO] || "").trim();
    if (!possuiTombamentoValido_(tombamento)) {
      continue;
    }

    // Quantidade válida
    if (r[m.QUANTIDADE] instanceof Date) continue;
    const qtd = parseQuantidadeHistorica_(r[m.QUANTIDADE], t[m.QUANTIDADE]);
    if (qtd <= 0) continue;

    // Data de referência: DATA_REGISTRO (Col. B) ou DATA DO PROCESSO (Col. E)
    const dataObj =
      parseDataHistorica_(r[m.DATA_REGISTRO], t[m.DATA_REGISTRO]) ||
      parseDataHistorica_(r[m.DATA_PROCESSO], t[m.DATA_PROCESSO]);

    const dataFormatada = dataObj
      ? Utilities.formatDate(dataObj, tz, "dd/MM/yyyy")
      : String(t[m.DATA_REGISTRO] || t[m.DATA_PROCESSO] || "").trim();

    const ano = dataObj ? dataObj.getFullYear() : null;
    const origemTag = ano === 2026 ? "HIST_2026_INI" : "HIST_24_25";
    const origemLabel = ano === 2026 ? "2026 (Início)" : (ano ? String(ano) : "Anos Anteriores");

    // Valores: prioriza TOTAL DO ITEM (C/FRETE) (Col. AD); fallback para UNITÁRIO * QTD ou VLR TOTAL NF
    let valorTotal = parseValorHistorico_(r[m.TOTAL_ITEM], t[m.TOTAL_ITEM]);
    const valorUnitPlanilha = parseValorHistorico_(r[m.VALOR_UNITARIO], t[m.VALOR_UNITARIO]);
    if (valorTotal <= 0 && valorUnitPlanilha > 0) {
      valorTotal = valorUnitPlanilha * qtd;
    }
    const valorUnitario = valorUnitPlanilha > 0
      ? valorUnitPlanilha
      : (qtd > 0 ? valorTotal / qtd : valorTotal);

    const contaInfo = typeof resolverContaContabilPCASP_ === "function"
      ? resolverContaContabilPCASP_(t[m.CONTA])
      : {
          codigo: String(t[m.CONTA] || "").replace(/\./g, "").trim(),
          formatada: "",
          descricao: "",
          rotulo: ""
        };

    const ctx = docAtual && docAtual.seq === seq ? docAtual : {};
    const tipoFinal = tipoLinha || ctx.tipo || "NÃO ESPECIFICADO";
    const procFinal = proc || ctx.processo || "";
    const ugFinal = ugLinha || ctx.ug || "";
    const uorgFinal = String(t[m.UORG] || "").trim() || ctx.uorg || "";
    const nfFinal = String(t[m.NUM_DOCUMENTO] || "").trim() || ctx.numDoc || "Não Informada";
    const fornFinal = fornLinha || ctx.fornecedor || "";
    const empFinal = String(t[m.EMPENHO] || "").trim() || ctx.empenho || "";
    const ugEmpFinal = String(t[m.UG_EMPENHO] || "").trim() || ctx.ugEmpenho || "";
    const editalFinal = String(t[m.EDITAL] || "").trim() || ctx.edital || "";
    const benefFinal = String(t[m.BENEFICIARIO] || "").trim() || ctx.beneficiario || "";
    const marca = String(t[m.MARCA] || "").trim();
    const descCompleta = marca ? `${desc} (Marca: ${marca})` : desc;

    lista.push({
      origem: origemTag,
      origemLabel: origemLabel,
      termoLivro: seq || ("REG-" + (i + 1)),
      dataObj: dataObj,
      dataMs: dataObj ? dataObj.getTime() : null,
      dataRegistro: dataFormatada,
      ano: ano,
      tipoEntrada: tipoFinal,
      processo: procFinal,
      ug: ugFinal,
      uorg: uorgFinal,
      documentoNF: nfFinal,
      fornecedor: fornFinal,
      notaRepetida: "",
      qtd: qtd,
      descricao: descCompleta,
      conta: contaInfo.codigo,
      contaFormatada: contaInfo.formatada || "",
      contaDescricao: contaInfo.descricao || "",
      contaRotulo: contaInfo.rotulo || "",
      valorUnitario: valorUnitario,
      valorTotal: valorTotal,
      tombamento: tombamento,
      estaTombado: true,
      observacoes: "",
      empenho: empFinal,
      ugEmpenho: ugEmpFinal,
      nl: String(t[m.NL] || "").trim(),
      termoSipac: "",
      edital: editalFinal,
      beneficiario: benefFinal,
      cpf: String(t[m.CPF] || "").trim() || ctx.cpf || "",
      siape: String(t[m.SIAPE] || "").trim() || ctx.siape || "",
      ttp: String(t[m.TTP] || "").trim() || ctx.ttp || ""
    });
  }

  return lista;
}

function parseValorHistorico_(valNativo, valTexto) {
  if (typeof valNativo === "number" && !isNaN(valNativo)) return valNativo;
  const str = String(valTexto || valNativo || "").trim();
  if (!str) return 0;

  let limpo = str.replace(/R\$/gi, "").replace(/\s/g, "");

  if (limpo.includes(",") && limpo.includes(".")) {
    limpo = limpo.replace(/\./g, "").replace(",", ".");
  } else if (limpo.includes(",")) {
    limpo = limpo.replace(",", ".");
  } else if ((limpo.match(/\./g) || []).length > 1) {
    // Trata casos digitados com dois pontos sem vírgula, ex.: "4.589.90" -> "4589.90"
    const partes = limpo.split(".");
    const centavos = partes.pop();
    limpo = partes.join("") + "." + centavos;
  }

  const num = parseFloat(limpo);
  return isNaN(num) ? 0 : num;
}

function parseQuantidadeHistorica_(qtdNativa, qtdTexto) {
  if (typeof qtdNativa === "number" && !isNaN(qtdNativa)) return qtdNativa;
  const str = String(qtdTexto || qtdNativa || "").replace(/\./g, "").replace(",", ".").trim();
  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}

function parseDataISO_(strISO) {
  const p = String(strISO).split("-");
  if (p.length !== 3) return null;
  return new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10));
}

function parseDataHistorica_(dataNativa, dataTexto) {
  if (dataNativa instanceof Date && !isNaN(dataNativa.getTime())) {
    return new Date(dataNativa.getFullYear(), dataNativa.getMonth(), dataNativa.getDate());
  }
  const str = String(dataTexto || "").trim();
  if (!str) return null;
  const matchBR = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (matchBR) {
    let ano = parseInt(matchBR[3], 10);
    if (ano < 100) ano += 2000;
    const d = new Date(ano, parseInt(matchBR[2], 10) - 1, parseInt(matchBR[1], 10));
    return isNaN(d.getTime()) ? null : d;
  }
  const matchISO = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (matchISO) {
    const d = new Date(parseInt(matchISO[1], 10), parseInt(matchISO[2], 10) - 1, parseInt(matchISO[3], 10));
    return isNaN(d.getTime()) ? null : d;
  }
  return null;
}

function gravarCacheFragmentado_(cache, prefixo, objeto, ttl) {
  try {
    const json = JSON.stringify(objeto);
    const tamanhoBloco = 90000;
    const totalPartes = Math.ceil(json.length / tamanhoBloco);
    const mapa = {};
    mapa[prefixo + "META"] = String(totalPartes);
    for (let i = 0; i < totalPartes; i++) {
      mapa[prefixo + i] = json.substr(i * tamanhoBloco, tamanhoBloco);
    }
    cache.putAll(mapa, ttl);
  } catch (e) {
    console.warn("Aviso cache histórico: " + e.message);
  }
}

function lerCacheFragmentado_(cache, prefixo) {
  try {
    const meta = cache.get(prefixo + "META");
    if (!meta) return null;
    const totalPartes = parseInt(meta, 10);
    if (!totalPartes || totalPartes <= 0) return null;
    const chaves = [];
    for (let i = 0; i < totalPartes; i++) chaves.push(prefixo + i);
    const partes = cache.getAll(chaves);
    let jsonCompleto = "";
    for (let i = 0; i < totalPartes; i++) {
      if (!partes[prefixo + i]) return null;
      jsonCompleto += partes[prefixo + i];
    }
    return JSON.parse(jsonCompleto);
  } catch (e) {
    return null;
  }
}