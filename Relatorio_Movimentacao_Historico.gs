/**
 * ============================================================================
 * MÓDULO: RELATÓRIO DE MOVIMENTAÇÃO - CONTROLES ANTERIORES (CONSOLIDADO)
 * ============================================================================
 * Fonte única: Planilha BASE DOS ANOS ANTERIORES
 * Aba: MOVIMENTO ANOS ANTERIORES
 * Regra: Considera apenas registros com TOMBAMENTOS preenchidos e consolida
 *        os dados por Unidade Gestora (UG).
 */

const CONFIG_MOV_HISTORICO = {
  ID_PLANILHA_CONSOLIDADA: "1VUegGrB41jYEMqXKN6DnJTGQ9tQG3gBE5bDHpRiNf44",
  NOME_ABA: "MOVIMENTO ANOS ANTERIORES",
  CACHE_PREFIX: "DADOS_HIST_MOV_V10_",
  CACHE_EXPIRACAO_SEGUNDOS: 21600 // 6 horas
};

// Layout da aba MOVIMENTO ANOS ANTERIORES (19 colunas: A a S)
const MAPA_MOV_ANTERIORES = {
  SEQUENCIAL: 0,           // A - SEQUENCIAL DOCUMENTO
  TIPO_MOVIMENTACAO: 1,    // B - TIPO DE MOVIMENTAÇÃO
  TIPO_SIADS: 2,           // C - TIPO DE MOVIMENTAÇÃO SIADS
  PROCESSO: 3,             // D - PROCESSO
  QTD_BENS: 4,             // E - QUANTIDADE DE BENS
  TOMBAMENTOS: 5,          // F - TOMBAMENTOS
  UG_ORIGEM: 6,            // G - UG DE ORIGEM
  UG_DESTINO: 7,           // H - UG DE DESTINO
  UORG_ORIGEM: 8,          // I - UORG DE ORIGEM
  UORG_DESTINO: 9,         // J - UORG DE DESTINO
  UORG_PATRIMONIO: 10,     // K - UORG DE PATRIMONIO NA ORIGEM
  USUARIO: 11,             // L - USUÁRIO
  DATA_HORA: 12,           // M - DATA E HORA
  NL_SAIDA: 13,            // N - NL DE SAIDA
  CONTA_SAIDA: 14,         // O - CONTA DE SAIDA
  VALOR_SAIDA: 15,         // P - VALOR DE SAIDA
  NL_ENTRADA: 16,          // Q - NL DE ENTRADA
  CONTA_ENTRADA: 17,       // R - CONTA DE ENTRADA
  VALOR_ENTRADA: 18        // S - VALOR DE ENTRADA
};

/**
 * Normaliza texto para comparação sem acentos, pontuação extra ou diferença de caixa.
 */
function normalizarTextoChaveUG_(txt) {
  return String(txt || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/[^A-Z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Verifica se a célula de tombamentos possui ao menos um tombo válido preenchido.
 */
function possuiTombamentosMovValidos_(valorTombos) {
  const s = String(valorTombos || "").trim();
  if (!s || s === "-" || s === "0") return false;
  if (/^(N[AÃ]O|NAO|PENDENTE|SEM\s*TOMBO|S\/T|NULL|N\/A)$/i.test(s)) return false;
  return true;
}

/**
 * Constrói o resolvedor institucional de UG a partir das abas UG e ORGANOGRAMA.
 */
function criarResolvedorUG_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const porCodigo = {};
  const porSigla = {};
  const porDescricaoUg = {};
  const porDepartamentoOrg = {};
  const siglasOrdenadas = [];

  const registrarUg = (codigo, sigla, descricao) => {
    const cod = String(codigo || "").replace(/\D/g, "").trim();
    const sig = String(sigla || "").trim().toUpperCase();
    const desc = String(descricao || "").trim();
    if (!cod) return null;

    const rotulo = sig ? `${cod} - ${sig}` : `${cod} - ${desc || "UG"}`;
    const info = { ug: cod, sigla: sig, descricao: desc, rotulo: rotulo };

    porCodigo[cod] = info;
    if (sig) {
      const chaveSig = normalizarTextoChaveUG_(sig);
      if (chaveSig && !porSigla[chaveSig]) {
        porSigla[chaveSig] = info;
        if (sig.length >= 2) siglasOrdenadas.push({ sigla: sig, chave: chaveSig, info: info });
      }
    }
    if (desc) {
      const chaveDesc = normalizarTextoChaveUG_(desc);
      if (chaveDesc && !porDescricaoUg[chaveDesc]) {
        porDescricaoUg[chaveDesc] = info;
      }
    }
    return info;
  };

  // 1. Lê aba UG
  const abaUg = ss.getSheetByName("UG");
  if (abaUg && abaUg.getLastRow() >= 2) {
    const dadosUg = abaUg.getDataRange().getDisplayValues();
    for (let i = 1; i < dadosUg.length; i++) {
      registrarUg(dadosUg[i][0], dadosUg[i][2], dadosUg[i][1]);
    }
  }

  // 2. Lê aba ORGANOGRAMA para mapear UORGs/Departamentos -> UG
  const abaOrg = ss.getSheetByName("ORGANOGRAMA");
  if (abaOrg && abaOrg.getLastRow() >= 2) {
    const dadosOrg = abaOrg.getDataRange().getDisplayValues();
    for (let i = 1; i < dadosOrg.length; i++) {
      const codUg = String(dadosOrg[i][0] || "").replace(/\D/g, "").trim();
      const siglaOrg = String(dadosOrg[i][1] || "").trim();
      const deptoOrg = String(dadosOrg[i][2] || "").trim();
      if (!codUg || !porCodigo[codUg]) continue;

      const info = porCodigo[codUg];
      const chaveDepto = normalizarTextoChaveUG_(deptoOrg);
      if (chaveDepto && !porDepartamentoOrg[chaveDepto]) {
        porDepartamentoOrg[chaveDepto] = info;
      }
      const chaveSigOrg = normalizarTextoChaveUG_(siglaOrg);
      if (chaveSigOrg && !porSigla[chaveSigOrg]) {
        porSigla[chaveSigOrg] = info;
      }
    }
  }

  // Ordena siglas da maior para a menor para evitar falsos positivos parciais
  siglasOrdenadas.sort((a, b) => b.chave.length - a.chave.length);

  return function resolver(ugBruta, uorgBruta) {
    const rawUg = String(ugBruta || "").trim();
    const rawUorg = String(uorgBruta || "").trim();
    const combinado = `${rawUg} ${rawUorg}`.trim();

    if (!combinado) {
      return { ug: "", rotulo: "NÃO INFORMADA" };
    }

    // 1. Busca direta por código numérico de 6 dígitos
    const matchCod = combinado.match(/\b(\d{6})\b/);
    if (matchCod && porCodigo[matchCod[1]]) {
      return porCodigo[matchCod[1]];
    }

    // 2. Busca por sigla exata ou departamento no ORGANOGRAMA
    const chaveUg = normalizarTextoChaveUG_(rawUg);
    const chaveUorg = normalizarTextoChaveUG_(rawUorg);

    if (chaveUg && porSigla[chaveUg]) return porSigla[chaveUg];
    if (chaveUorg && porSigla[chaveUorg]) return porSigla[chaveUorg];
    if (chaveUorg && porDepartamentoOrg[chaveUorg]) return porDepartamentoOrg[chaveUorg];
    if (chaveUg && porDepartamentoOrg[chaveUg]) return porDepartamentoOrg[chaveUg];
    if (chaveUorg && porDescricaoUg[chaveUorg]) return porDescricaoUg[chaveUorg];
    if (chaveUg && porDescricaoUg[chaveUg]) return porDescricaoUg[chaveUg];

    // 3. Apelidos institucionais frequentes
    const chaveTotal = normalizarTextoChaveUG_(combinado);
    if (/\b(CBMAC|DBM|ALMOXARIFADO|DGPD|DEPOSITO DE BENS)\b/.test(chaveTotal) && porCodigo["153409"]) {
      return porCodigo["153409"];
    }
    if (/\b(REITORIA|GABINETE DO REITOR)\b/.test(chaveTotal) && porCodigo["153105"]) {
      return porCodigo["153105"];
    }

    // 4. Busca por sigla contida no texto
    for (let i = 0; i < siglasOrdenadas.length; i++) {
      const item = siglasOrdenadas[i];
      const regex = new RegExp(`\\b${item.chave}\\b`);
      if (regex.test(chaveTotal)) {
        return item.info;
      }
    }

    return {
      ug: matchCod ? matchCod[1] : rawUg,
      rotulo: rawUg || rawUorg
    };
  };
}

/**
 * Retorna os dados consolidados de movimentações históricas (com cache).
 */
function obterDadosHistoricosMovimentacoes_(forcarAtualizacao) {
  const cache = CacheService.getScriptCache();

  if (!forcarAtualizacao) {
    const cached = lerCacheMovFragmentado_(cache, CONFIG_MOV_HISTORICO.CACHE_PREFIX);
    if (cached) {
      return cached.map(item => {
        item.dataObj = item.dataMs ? new Date(item.dataMs) : null;
        return item;
      });
    }
  }

  const consolidado = lerPlanilhaMovimentoAnteriores_();

  const paraCache = consolidado.map(item => {
    const copia = Object.assign({}, item);
    delete copia.dataObj;
    return copia;
  });

  gravarCacheMovFragmentado_(
    cache,
    CONFIG_MOV_HISTORICO.CACHE_PREFIX,
    paraCache,
    CONFIG_MOV_HISTORICO.CACHE_EXPIRACAO_SEGUNDOS
  );

  return consolidado;
}

/**
 * Leitura da aba MOVIMENTO ANOS ANTERIORES.
 * Considera APENAS registros com TOMBAMENTOS preenchidos (Coluna F).
 */
function lerPlanilhaMovimentoAnteriores_() {
  const lista = [];
  const ssExt = SpreadsheetApp.openById(CONFIG_MOV_HISTORICO.ID_PLANILHA_CONSOLIDADA);
  const aba = ssExt.getSheetByName(CONFIG_MOV_HISTORICO.NOME_ABA);
  if (!aba) {
    throw new Error("Aba '" + CONFIG_MOV_HISTORICO.NOME_ABA + "' não encontrada na planilha consolidada.");
  }

  if (aba.getLastRow() < 2) return lista;

  const range = aba.getDataRange();
  const dados = range.getValues();
  const textos = range.getDisplayValues();
  const tz = Session.getScriptTimeZone();
  const m = MAPA_MOV_ANTERIORES;
  const resolverUG = criarResolvedorUG_();

  for (let i = 1; i < dados.length; i++) {
    const r = dados[i];
    const t = textos[i];

    const seq = String(t[m.SEQUENCIAL] || "").trim();
    const tipoBruto = String(t[m.TIPO_MOVIMENTACAO] || "").trim();
    const proc = String(t[m.PROCESSO] || "").trim();

    if (!seq && !tipoBruto && !proc) continue;

    // Pula eventuais linhas de cabeçalho ou totalização
    if (
      /^(SEQUENCIAL DOCUMENTO|TIPO DE MOVIMENTA[CÇ][AÃ]O|TOTAL|SUBTOTAL|SOMA|RESUMO)\b/i.test(seq) ||
      /^(TIPO DE MOVIMENTA[CÇ][AÃ]O|TOTAL|SUBTOTAL|SOMA|RESUMO)\b/i.test(tipoBruto) ||
      /^(PROCESSO|TOTAL|SUBTOTAL|SOMA|RESUMO)\b/i.test(proc)
    ) {
      continue;
    }

    // Regra obrigatória: considerar APENAS registros com TOMBAMENTOS preenchidos (Coluna F)
    const tombamentos = String(t[m.TOMBAMENTOS] || "").trim();
    if (!possuiTombamentosMovValidos_(tombamentos)) {
      continue;
    }

    // Quantidade de bens: Coluna E ou contagem dos tombos listados
    let qtd = (r[m.QTD_BENS] instanceof Date) ? 0 : parseNumeroMov_(r[m.QTD_BENS], t[m.QTD_BENS]);
    if (qtd <= 0) {
      const listaTb = tombamentos.split(/[\s,;\n\r]+/).map(x => x.trim()).filter(Boolean);
      qtd = listaTb.length > 0 ? listaTb.length : 1;
    }

    const dataObj = parseDataMovHistorica_(r[m.DATA_HORA], t[m.DATA_HORA]);
    const dataFormatada = dataObj
      ? Utilities.formatDate(dataObj, tz, "dd/MM/yyyy")
      : String(t[m.DATA_HORA] || "").trim();

    const ano = dataObj ? dataObj.getFullYear() : null;
    const origemTag = ano === 2026 ? "HIST_MOV_2026_INI" : "HIST_MOV_23_25";
    const origemLabel = ano === 2026 ? "2026 (Início)" : (ano ? String(ano) : "Anos Anteriores");

    const tipoUpper = tipoBruto.toUpperCase() || "MOVIMENTAÇÃO";
    const ehDistribuicao = tipoUpper
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .includes("DISTRIBUI");

    const origRes = resolverUG(t[m.UG_ORIGEM], t[m.UORG_ORIGEM]);
    const destRes = resolverUG(t[m.UG_DESTINO], t[m.UORG_DESTINO]);

    // Prioriza Conta e Valor de Saída (Cols. O e P), com fallback para Entrada (Cols. R e S)
    const contaBruta = String(t[m.CONTA_SAIDA] || t[m.CONTA_ENTRADA] || "").trim();
    const contaInfo = typeof resolverContaContabilPCASP_ === "function"
      ? resolverContaContabilPCASP_(contaBruta)
      : {
          codigo: contaBruta.replace(/\./g, "").trim(),
          formatada: contaBruta,
          descricao: "",
          rotulo: contaBruta
        };

    const valSaida = parseNumeroMov_(r[m.VALOR_SAIDA], t[m.VALOR_SAIDA]);
    const valEntrada = parseNumeroMov_(r[m.VALOR_ENTRADA], t[m.VALOR_ENTRADA]);
    const valor = valSaida > 0 ? valSaida : valEntrada;

    const tipoSiads = String(t[m.TIPO_SIADS] || "").trim();
    const extras = [`Tombos: ${tombamentos}`];
    if (tipoSiads) extras.push(`SIADS: ${tipoSiads}`);

    lista.push({
      origem: origemTag,
      origemLabel: origemLabel,
      sequencial: seq || ("MOV-" + (i + 1)),
      tipoMovimentacao: tipoUpper,
      ehDistribuicao: ehDistribuicao,
      dataObj: dataObj,
      dataMs: dataObj ? dataObj.getTime() : null,
      dataEntregaMs: dataObj ? dataObj.getTime() : null,
      dataRegistro: dataFormatada,
      dataConclusao: dataFormatada,
      ano: ano,
      processo: proc,
      qtd: qtd,
      tombamentos: tombamentos,
      ugOrigem: origRes.ug || String(t[m.UG_ORIGEM] || "").trim(),
      ugOrigemRotulo: origRes.rotulo,
      unidadeOrigem: String(t[m.UORG_ORIGEM] || "").trim() || origRes.rotulo,
      ugDestino: destRes.ug || String(t[m.UG_DESTINO] || "").trim(),
      ugDestinoRotulo: destRes.rotulo,
      unidadeDestino: String(t[m.UORG_DESTINO] || "").trim() || destRes.rotulo,
      conta: contaInfo.codigo,
      contaFormatada: contaInfo.formatada || "",
      contaDescricao: contaInfo.descricao || "",
      contaRotulo: contaInfo.rotulo || "",
      valor: valor,
      nlSaida: String(t[m.NL_SAIDA] || "").trim(),
      nlEntrada: String(t[m.NL_ENTRADA] || "").trim(),
      tr: "",
      gm: "",
      status: "CONCLUÍDO",
      detalhesExtras: extras.join(" | "),
      observacoes: ""
    });
  }

  return lista;
}

/**
 * Retorna as opções de filtros (tipos, contas e UGs consolidadas) para a tela.
 */
function obterOpcoesFiltroRelatorioMovHistorico() {
  try {
    const registros = obterDadosHistoricosMovimentacoes_(false);
    const setTipos = new Set();
    const mapaContas = {};
    const mapaUgs = {};

    registros.forEach(r => {
      if (r.tipoMovimentacao) setTipos.add(r.tipoMovimentacao);
      if (r.conta) mapaContas[r.conta] = r.contaRotulo || r.contaFormatada || r.conta;

      const rotOrig = r.ugOrigemRotulo || r.unidadeOrigem;
      if (rotOrig && rotOrig !== "NÃO INFORMADA") {
        mapaUgs[rotOrig] = r.ugOrigem || rotOrig;
      }

      const rotDest = r.ugDestinoRotulo || r.unidadeDestino;
      if (rotDest && rotDest !== "NÃO INFORMADA") {
        mapaUgs[rotDest] = r.ugDestino || rotDest;
      }
    });

    const contasOrdenadas = Object.keys(mapaContas)
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .map(cod => ({ codigo: cod, label: mapaContas[cod] }));

    const ugsOrdenadas = Object.keys(mapaUgs)
      .sort((a, b) => a.localeCompare(b, "pt-BR", { numeric: true }))
      .map(rotulo => ({ codigo: mapaUgs[rotulo], label: rotulo }));

    return {
      sucesso: true,
      tipos: Array.from(setTipos).sort(),
      contas: contasOrdenadas,
      ugs: ugsOrdenadas
    };
  } catch (e) {
    return { sucesso: false, message: e.message };
  }
}

/**
 * Gera os indicadores, resumos consolidados por UG e tabela analítica filtrada.
 */
function gerarRelatorioMovimentacoesHistorico(filtros) {
  try {
    filtros = filtros || {};
    const todos = obterDadosHistoricosMovimentacoes_(!!filtros.forcarAtualizacao);

    const msInicio = filtros.dataInicio ? new Date(filtros.dataInicio + "T00:00:00").getTime() : null;
    const msFim = filtros.dataFim ? new Date(filtros.dataFim + "T23:59:59").getTime() : null;
    const fonteFiltro = String(filtros.fonte || "").trim();
    const tipoFiltro = String(filtros.tipoMovimentacao || "").trim().toUpperCase();
    const contaFiltro = String(filtros.conta || "").replace(/\./g, "").trim();
    const ugOrigFiltro = String(filtros.ugOrigem || "").trim().toUpperCase();
    const ugDestFiltro = String(filtros.ugDestino || "").trim().toUpperCase();
    const buscaFiltro = String(filtros.busca || "").trim().toUpperCase();

    const filtrados = todos.filter(r => {
      if (fonteFiltro && r.origem !== fonteFiltro) return false;
      if (msInicio !== null && (!r.dataMs || r.dataMs < msInicio)) return false;
      if (msFim !== null && (!r.dataMs || r.dataMs > msFim)) return false;

      if (tipoFiltro && r.tipoMovimentacao !== tipoFiltro) return false;
      if (contaFiltro && r.conta !== contaFiltro) return false;

      if (ugOrigFiltro) {
        const alvoOrig = `${r.ugOrigem} ${r.ugOrigemRotulo} ${r.unidadeOrigem}`.toUpperCase();
        if (!alvoOrig.includes(ugOrigFiltro)) return false;
      }

      if (ugDestFiltro) {
        const alvoDest = `${r.ugDestino} ${r.ugDestinoRotulo} ${r.unidadeDestino}`.toUpperCase();
        if (!alvoDest.includes(ugDestFiltro)) return false;
      }

      if (buscaFiltro) {
        const textoGeral = `${r.sequencial} ${r.processo} ${r.tipoMovimentacao} ${r.tombamentos} ${r.ugOrigem} ${r.ugOrigemRotulo} ${r.unidadeOrigem} ${r.ugDestino} ${r.ugDestinoRotulo} ${r.unidadeDestino} ${r.contaRotulo || r.conta} ${r.nlSaida} ${r.nlEntrada} ${r.detalhesExtras}`.toUpperCase();
        if (!textoGeral.includes(buscaFiltro)) return false;
      }

      return true;
    });

    let qtdBensTotal = 0;
    let valorTotal = 0;
    const setProcessos = new Set();
    const setUgsDestino = new Set();
    const mapaTipos = {};
    const mapaDestinosUG = {};
    const mapaOrigensUG = {};

    filtrados.forEach(r => {
      const qtd = Number(r.qtd) || 0;
      const val = Number(r.valor) || 0;
      qtdBensTotal += qtd;
      valorTotal += val;

      if (r.processo) setProcessos.add(r.processo);

      const tp = r.tipoMovimentacao || "NÃO INFORMADO";
      if (!mapaTipos[tp]) {
        mapaTipos[tp] = { tipo: tp, qtdLinhas: 0, qtdBens: 0, valor: 0 };
      }
      mapaTipos[tp].qtdLinhas += 1;
      mapaTipos[tp].qtdBens += qtd;
      mapaTipos[tp].valor += val;

      const ugDestChave = r.ugDestinoRotulo || r.unidadeDestino || "NÃO INFORMADA";
      if (ugDestChave && ugDestChave !== "NÃO INFORMADA") {
        setUgsDestino.add(ugDestChave);
        if (!mapaDestinosUG[ugDestChave]) {
          mapaDestinosUG[ugDestChave] = {
            ug: ugDestChave,
            codigoUg: r.ugDestino || "",
            qtdLinhas: 0,
            processos: new Set(),
            qtdBens: 0,
            valor: 0
          };
        }
        mapaDestinosUG[ugDestChave].qtdLinhas += 1;
        if (r.processo) mapaDestinosUG[ugDestChave].processos.add(r.processo);
        mapaDestinosUG[ugDestChave].qtdBens += qtd;
        mapaDestinosUG[ugDestChave].valor += val;
      }

      const ugOrigChave = r.ugOrigemRotulo || r.unidadeOrigem || "NÃO INFORMADA";
      if (ugOrigChave && ugOrigChave !== "NÃO INFORMADA") {
        if (!mapaOrigensUG[ugOrigChave]) {
          mapaOrigensUG[ugOrigChave] = {
            ug: ugOrigChave,
            codigoUg: r.ugOrigem || "",
            qtdLinhas: 0,
            processos: new Set(),
            qtdBens: 0,
            valor: 0
          };
        }
        mapaOrigensUG[ugOrigChave].qtdLinhas += 1;
        if (r.processo) mapaOrigensUG[ugOrigChave].processos.add(r.processo);
        mapaOrigensUG[ugOrigChave].qtdBens += qtd;
        mapaOrigensUG[ugOrigChave].valor += val;
      }
    });

    filtrados.sort((a, b) => (b.dataMs || 0) - (a.dataMs || 0));

    const resumoTipos = Object.values(mapaTipos).sort((a, b) => b.qtdBens - a.qtdBens);
    const resumoDestinos = Object.values(mapaDestinosUG)
      .map(d => ({
        ug: d.ug,
        codigoUg: d.codigoUg,
        qtdProcessos: d.processos.size,
        qtdLinhas: d.qtdLinhas,
        qtdBens: d.qtdBens,
        valor: d.valor
      }))
      .sort((a, b) => b.qtdBens - a.qtdBens);

    const resumoOrigens = Object.values(mapaOrigensUG)
      .map(o => ({
        ug: o.ug,
        codigoUg: o.codigoUg,
        qtdProcessos: o.processos.size,
        qtdLinhas: o.qtdLinhas,
        qtdBens: o.qtdBens,
        valor: o.valor
      }))
      .sort((a, b) => b.qtdBens - a.qtdBens);

    return {
      sucesso: true,
      kpis: {
        totalMovimentacoes: filtrados.length,
        qtdProcessos: setProcessos.size,
        qtdBens: qtdBensTotal,
        valorTotal2026: valorTotal,
        qtdDestinos: setUgsDestino.size
      },
      resumoTipos: resumoTipos,
      resumoOrigens: resumoOrigens,
      resumoDestinos: resumoDestinos,
      registros: filtrados.map(r => {
        const copia = Object.assign({}, r);
        delete copia.dataObj;
        return copia;
      })
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao gerar relatório histórico de movimentação: " + e.message };
  }
}

function parseNumeroMov_(valNativo, valTexto) {
  if (typeof valNativo === "number" && !isNaN(valNativo)) return valNativo;
  const str = String(valTexto || valNativo || "").trim();
  if (!str) return 0;
  let limpo = str.replace(/R\$/gi, "").replace(/\s/g, "");
  if (limpo.includes(",") && limpo.includes(".")) {
    limpo = limpo.replace(/\./g, "").replace(",", ".");
  } else if (limpo.includes(",")) {
    limpo = limpo.replace(",", ".");
  }
  const num = parseFloat(limpo);
  return isNaN(num) ? 0 : num;
}

function parseDataMovHistorica_(dataNativa, dataTexto) {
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

function gravarCacheMovFragmentado_(cache, prefixo, objeto, ttl) {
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
    console.warn("Aviso cache mov histórico: " + e.message);
  }
}

function lerCacheMovFragmentado_(cache, prefixo) {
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