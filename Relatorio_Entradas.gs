/**
 * Carrega as opções iniciais para os filtros do Relatório Gerencial de Entradas
 * (Contas Contábeis, UGs e Tipos de Entrada)
 */
function obterOpcoesFiltroRelatorioEntradas() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const abaEntrada = ss.getSheetByName("ENTRADA");
    if (!abaEntrada) {
      return { sucesso: false, message: "Aba 'ENTRADA' não encontrada." };
    }

    // Mapa opcional de descrições de contas (caso exista aba CONTAS ou MAPA_RMB)
    const mapaDescContas = {};
    const abaContas = ss.getSheetByName("CONTAS") || ss.getSheetByName("PLANO_CONTAS");
    if (abaContas && abaContas.getLastRow() > 1) {
      const dadosContas = abaContas.getRange(2, 1, abaContas.getLastRow() - 1, 2).getDisplayValues();
      dadosContas.forEach(linha => {
        const cod = String(linha[0] || "").trim();
        const desc = String(linha[1] || "").trim();
        if (cod) mapaDescContas[cod] = desc;
      });
    }

    const setContas = new Set(Object.keys(mapaDescContas));
    const setUgs = new Set();
    const setTipos = new Set();

    const ultLinha = abaEntrada.getLastRow();
    if (ultLinha > 2) {
      const ultCol = Math.max(33, abaEntrada.getLastColumn());
      const dados = abaEntrada.getRange(3, 1, ultLinha - 2, ultCol).getDisplayValues();

      const idxConta = (typeof COL !== "undefined" && COL.CONTA !== undefined) ? COL.CONTA : 26;
      const idxUg = (typeof COL !== "undefined" && COL.UG !== undefined) ? COL.UG : 4;
      const idxTipo = (typeof COL !== "undefined" && COL.TIPO !== undefined) ? COL.TIPO : 3;

      for (let i = 0; i < dados.length; i++) {
        const r = dados[i];
        const conta = String(r[idxConta] || "").trim();
        const ug = String(r[idxUg] || "").trim();
        const tipo = String(r[idxTipo] || "").trim();

        if (conta) setContas.add(conta);
        if (ug) setUgs.add(ug);
        if (tipo) setTipos.add(tipo);
      }
    }

    const contas = Array.from(setContas)
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .map(cod => ({
        codigo: cod,
        label: mapaDescContas[cod] ? `${cod} - ${mapaDescContas[cod]}` : cod
      }));

    const ugs = Array.from(setUgs).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    const tipos = Array.from(setTipos).sort((a, b) => a.localeCompare(b));

    return {
      sucesso: true,
      contas: contas,
      ugs: ugs,
      tipos: tipos
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao carregar filtros: " + e.message };
  }
}

/**
 * Gera os dados analíticos e sintéticos do Relatório Gerencial de Entradas por período
 */
function gerarRelatorioGerencialEntradas(filtros) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName("ENTRADA");
    if (!aba) return { sucesso: false, message: "Aba 'ENTRADA' não encontrada." };

    const ultLinha = aba.getLastRow();
    if (ultLinha <= 2) {
      return {
        sucesso: true,
        itens: [],
        resumoContas: [],
        resumoTipos: [],
        kpis: {
          valorTotal: 0,
          qtdProcessos: 0,
          qtdItens: 0,
          qtdRegistros: 0,
          qtdSequenciais: 0,
          ticketMedio: 0,
          percRegularizado: 100,
          pendTombo: 0,
          pendNl: 0
        }
      };
    }

    const ultCol = Math.max(36, aba.getLastColumn());
    const cabecalhos = aba.getRange(1, 1, 2, ultCol).getDisplayValues();
    const valores = aba.getRange(3, 1, ultLinha - 2, ultCol).getValues();
    const textos = aba.getRange(3, 1, ultLinha - 2, ultCol).getDisplayValues();

    // Localiza dinamicamente colunas complementares pelo cabeçalho (linhas 1 e 2)
    const acharColunaPorNome = (termos) => {
      for (let col = 0; col < ultCol; col++) {
        const h = (String(cabecalhos[0][col] || "") + " " + String(cabecalhos[1][col] || "")).toUpperCase();
        if (termos.some(t => h.includes(t))) return col;
      }
      return -1;
    };

    // Índices mapeados via Schema.gs com fallback seguro
    const idxSeq = (typeof COL !== "undefined" && COL.SEQUENCIAL !== undefined) ? COL.SEQUENCIAL : 0;
    const idxData = (typeof COL !== "undefined" && COL.DATA_REGISTRO !== undefined) ? COL.DATA_REGISTRO : 1;
    const idxTipo = (typeof COL !== "undefined" && COL.TIPO !== undefined) ? COL.TIPO : 3;
    const idxUg = (typeof COL !== "undefined" && COL.UG !== undefined) ? COL.UG : acharColunaPorNome(["UG"]);
    const idxProcesso = (typeof COL !== "undefined" && COL.PROCESSO !== undefined) ? COL.PROCESSO : 5;
    const idxEmpenho = (typeof COL !== "undefined" && COL.EMPENHO !== undefined) ? COL.EMPENHO : acharColunaPorNome(["EMPENHO"]);
    const idxNf = (typeof COL !== "undefined" && COL.NF_NUMERO !== undefined) ? COL.NF_NUMERO : acharColunaPorNome(["NOTA FISCAL", "NF"]);
    const idxFornecedor = (typeof COL !== "undefined" && COL.FORNECEDOR !== undefined) ? COL.FORNECEDOR : acharColunaPorNome(["FORNECEDOR", "DOADOR"]);
    const idxInfoComp = (typeof COL !== "undefined" && COL.INFO_COMPLEMENTAR !== undefined) ? COL.INFO_COMPLEMENTAR : 24;
    const idxMarca = (typeof COL !== "undefined" && COL.MARCA !== undefined) ? COL.MARCA : 25;
    const idxConta = (typeof COL !== "undefined" && COL.CONTA !== undefined) ? COL.CONTA : 26;
    const idxQtd = (typeof COL !== "undefined" && COL.QUANTIDADE !== undefined) ? COL.QUANTIDADE : 27;
    const idxValorUnit = (typeof COL !== "undefined" && COL.VALOR_UNIT_COM_RATEIO !== undefined) ? COL.VALOR_UNIT_COM_RATEIO : 28;
    const idxTotalItem = (typeof COL !== "undefined" && COL.TOTAL_ITEM_COM_FRETE !== undefined) ? COL.TOTAL_ITEM_COM_FRETE : 29;
    const idxTombo = (typeof COL !== "undefined" && COL.TOMBAMENTO !== undefined) ? COL.TOMBAMENTO : 30;
    const idxNl = (typeof COL !== "undefined" && COL.NL !== undefined) ? COL.NL : 31;
    const idxStatus = (typeof COL !== "undefined" && COL.STATUS !== undefined) ? COL.STATUS : 32;
    const idxDescricao = acharColunaPorNome(["DESCRI", "ESPECIFICA", "MATERIAL", "ITEM"]);
    const idxUorg = acharColunaPorNome(["UORG"]);

    // Parse seguro das datas do filtro (evita deslocamento de fuso horário)
    let dtInicio = null;
    if (filtros.dataInicio) {
      const [a, m, d] = filtros.dataInicio.split("-").map(Number);
      dtInicio = new Date(a, m - 1, d, 0, 0, 0, 0);
    }

    let dtFim = null;
    if (filtros.dataFim) {
      const [a, m, d] = filtros.dataFim.split("-").map(Number);
      dtFim = new Date(a, m - 1, d, 23, 59, 59, 999);
    }

    const filtroConta = String(filtros.conta || "").trim();
    const filtroUg = String(filtros.ug || "").trim();
    const filtroTipo = String(filtros.tipo || "").trim().toUpperCase();
    const filtroSituacao = String(filtros.situacao || "ATIVOS").trim().toUpperCase();
    const filtroBusca = String(filtros.busca || "").trim().toLowerCase();

    const parseNumeroBR = (val) => {
      if (typeof val === "number") return isNaN(val) ? 0 : val;
      if (!val) return 0;
      let s = String(val).replace(/[R$\s]/g, "").trim();
      if (s.includes(",") && s.includes(".")) {
        s = s.replace(/\./g, "").replace(",", ".");
      } else if (s.includes(",")) {
        s = s.replace(",", ".");
      }
      const n = parseFloat(s);
      return isNaN(n) ? 0 : n;
    };

    const parseDataCelula = (val, txt) => {
      if (val instanceof Date && !isNaN(val.getTime())) return val;
      const str = String(txt || val || "").trim();
      const matchBR = str.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
      if (matchBR) {
        return new Date(Number(matchBR[3]), Number(matchBR[2]) - 1, Number(matchBR[1]), 12, 0, 0);
      }
      const d = new Date(str);
      return isNaN(d.getTime()) ? null : d;
    };

    const itens = [];
    const mapContas = {};
    const mapTipos = {};
    const setSequenciais = new Set();
    const setProcessos = new Set();

    let valorTotalGeral = 0;
    let qtdItensGeral = 0;
    let pendTombo = 0;
    let pendNl = 0;
    let regularizados = 0;

    for (let i = 0; i < valores.length; i++) {
      const v = valores[i];
      const t = textos[i];

      const statusReg = String(t[idxStatus] || v[idxStatus] || "ATIVO").trim().toUpperCase();
      const isAnulado = statusReg.startsWith("ANULADO");

      // Regra de status (por padrão desconsidera anulados)
      if (filtroSituacao !== "TODOS_COM_ANULADOS" && isAnulado) continue;

      const dataObj = parseDataCelula(v[idxData], t[idxData]);
      if (!dataObj) continue;
      if (dtInicio && dataObj < dtInicio) continue;
      if (dtFim && dataObj > dtFim) continue;

      const conta = String(t[idxConta] || "").trim();
      const ug = idxUg >= 0 ? String(t[idxUg] || "").trim() : "";
      const tipo = String(t[idxTipo] || "").trim() || "NÃO ESPECIFICADO";

      if (filtroConta && conta !== filtroConta) continue;
      if (filtroUg && ug !== filtroUg) continue;
      if (filtroTipo && tipo.toUpperCase() !== filtroTipo) continue;

      const tombo = String(t[idxTombo] || "").trim();
      const nl = String(t[idxNl] || "").trim();
      const temTombo = tombo !== "" && tombo !== "-";
      const temNl = nl !== "" && nl !== "-";

      if (filtroSituacao === "PEND_TOMBO" && temTombo) continue;
      if (filtroSituacao === "PEND_NL" && temNl) continue;
      if (filtroSituacao === "REGULARIZADOS" && (!temTombo || !temNl)) continue;

      const sequencial = String(t[idxSeq] || "").trim();
      const processo = String(t[idxProcesso] || "").trim();
      const empenho = idxEmpenho >= 0 ? String(t[idxEmpenho] || "").trim() : "";
      const nf = idxNf >= 0 ? String(t[idxNf] || "").trim() : "";
      const fornecedor = idxFornecedor >= 0 ? String(t[idxFornecedor] || "").trim() : "";
      const descricaoBase = idxDescricao >= 0 ? String(t[idxDescricao] || "").trim() : "";
      const infoComp = String(t[idxInfoComp] || "").trim();
      const marca = String(t[idxMarca] || "").trim();
      const uorg = idxUorg >= 0 ? String(t[idxUorg] || "").trim() : "";

      const descricaoCompleta = [descricaoBase, infoComp, marca ? `Marca: ${marca}` : ""]
        .filter(Boolean)
        .join(" | ") || "Item registrado";

      if (filtroBusca) {
        const alvoBusca = `${sequencial} ${processo} ${empenho} ${nf} ${fornecedor} ${descricaoCompleta} ${tombo} ${nl}`.toLowerCase();
        if (!alvoBusca.includes(filtroBusca)) continue;
      }

      const qtd = parseNumeroBR(v[idxQtd]) || 1;
      const valorUnit = parseNumeroBR(v[idxValorUnit]);
      const valorTotal = parseNumeroBR(v[idxTotalItem]);
      const dataFormatada = Utilities.formatDate(dataObj, Session.getScriptTimeZone(), "dd/MM/yyyy");

      itens.push({
        timestamp: dataObj.getTime(),
        dataRegistro: dataFormatada,
        sequencial: sequencial,
        processo: processo,
        tipo: tipo,
        ug: ug,
        uorg: uorg,
        conta: conta || "SEM CONTA",
        empenho: empenho,
        nf: nf,
        fornecedor: fornecedor,
        descricao: descricaoCompleta,
        qtd: qtd,
        valorUnit: valorUnit,
        valorTotal: valorTotal,
        tombo: temTombo ? tombo : "",
        nl: temNl ? nl : "",
        status: isAnulado ? "ANULADO" : "ATIVO"
      });

      if (!isAnulado) {
        valorTotalGeral += valorTotal;
        qtdItensGeral += qtd;
        if (sequencial) setSequenciais.add(sequencial);

        const procLimpo = processo.replace(/\s+/g, "").toUpperCase();
        if (
          procLimpo &&
          procLimpo !== "-" &&
          procLimpo !== "S/N" &&
          procLimpo !== "N/A" &&
          procLimpo !== "NAOINFORMADO" &&
          procLimpo !== "NÃOINFORMADO"
        ) {
          setProcessos.add(procLimpo);
        }

        if (!temTombo) pendTombo++;
        if (!temNl) pendNl++;
        if (temTombo && temNl) regularizados++;

        const chaveConta = conta || "SEM CONTA";
        if (!mapContas[chaveConta]) {
          mapContas[chaveConta] = { conta: chaveConta, registros: 0, qtdItens: 0, valorTotal: 0 };
        }
        mapContas[chaveConta].registros += 1;
        mapContas[chaveConta].qtdItens += qtd;
        mapContas[chaveConta].valorTotal += valorTotal;

        if (!mapTipos[tipo]) {
          mapTipos[tipo] = { tipo: tipo, registros: 0, qtdItens: 0, valorTotal: 0 };
        }
        mapTipos[tipo].registros += 1;
        mapTipos[tipo].qtdItens += qtd;
        mapTipos[tipo].valorTotal += valorTotal;
      }
    }

    // Ordenação: data mais recente primeiro, depois sequencial
    itens.sort((a, b) => (b.timestamp - a.timestamp) || b.sequencial.localeCompare(a.sequencial, undefined, { numeric: true }));

    const resumoContas = Object.values(mapContas)
      .sort((a, b) => a.conta.localeCompare(b.conta, undefined, { numeric: true }))
      .map(c => ({
        ...c,
        percentual: valorTotalGeral > 0 ? (c.valorTotal / valorTotalGeral) * 100 : 0
      }));

    const resumoTipos = Object.values(mapTipos)
      .sort((a, b) => b.valorTotal - a.valorTotal)
      .map(tp => ({
        ...tp,
        percentual: valorTotalGeral > 0 ? (tp.valorTotal / valorTotalGeral) * 100 : 0
      }));

    const totalAtivos = itens.filter(i => i.status === "ATIVO").length;
    const percRegularizado = totalAtivos > 0 ? (regularizados / totalAtivos) * 100 : 100;
    const ticketMedio = qtdItensGeral > 0 ? (valorTotalGeral / qtdItensGeral) : 0;

    return {
      sucesso: true,
      itens: itens,
      resumoContas: resumoContas,
      resumoTipos: resumoTipos,
      kpis: {
        valorTotal: valorTotalGeral,
        qtdProcessos: setProcessos.size,
        qtdItens: qtdItensGeral,
        qtdRegistros: totalAtivos,
        qtdSequenciais: setSequenciais.size,
        ticketMedio: ticketMedio,
        percRegularizado: percRegularizado,
        pendTombo: pendTombo,
        pendNl: pendNl
      }
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao gerar relatório: " + e.message };
  }
}