/**
 * Carrega as opções iniciais para os filtros do Relatório Gerencial de Movimentações
 * (UGs cadastradas, Contas Contábeis movimentadas, Tipos de Movimentação e Tipos SIADS)
 */
function obterOpcoesFiltroRelatorioMovimentacoes() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Carrega dicionário de UGs da aba "UG"
    const abaUg = ss.getSheetByName("UG");
    const listaUgs = [];
    if (abaUg && abaUg.getLastRow() > 1) {
      const dadosUg = abaUg.getRange(2, 1, abaUg.getLastRow() - 1, 3).getDisplayValues();
      dadosUg.forEach(r => {
        const cod = String(r[0] || "").replace(/\s+/g, "").trim();
        const desc = String(r[1] || "").trim();
        const sigla = String(r[2] || "").trim();
        if (!cod) return;
        listaUgs.push({
          codigo: cod,
          label: sigla ? `${cod} - ${sigla} (${desc})` : (desc ? `${cod} - ${desc}` : cod)
        });
      });
      listaUgs.sort((a, b) => a.codigo.localeCompare(b.codigo, undefined, { numeric: true }));
    }

    // 2. Mapa opcional de descrições de contas
    const mapaDescContas = {};
    const abaContas = ss.getSheetByName("CONTAS") || ss.getSheetByName("PLANO_CONTAS");
    if (abaContas && abaContas.getLastRow() > 1) {
      const dadosContas = abaContas.getRange(2, 1, abaContas.getLastRow() - 1, 2).getDisplayValues();
      dadosContas.forEach(r => {
        const cod = String(r[0] || "").trim();
        const desc = String(r[1] || "").trim();
        if (cod) mapaDescContas[cod] = desc;
      });
    }

    // 3. Varre DOCUMENTO_MOVIMENTO para coletar contas, tipos de movimentação (Col B) e tipos SIADS (Col C)
    const setContas = new Set(Object.keys(mapaDescContas));
    const mapTiposMov = {};
    const setTiposSiads = new Set();

    const abaMov = ss.getSheetByName("DOCUMENTO_MOVIMENTO");
    if (abaMov && abaMov.getLastRow() > 1) {
      const ultCol = Math.max(19, abaMov.getLastColumn());
      const dadosMov = abaMov.getRange(2, 1, abaMov.getLastRow() - 1, ultCol).getDisplayValues();

      dadosMov.forEach(r => {
        const tipoMovRaw = String(r[1] || "").trim();
        if (tipoMovRaw) {
          const chaveNorm = normalizarChaveTipoMov_(tipoMovRaw);
          if (!mapTiposMov[chaveNorm]) {
            mapTiposMov[chaveNorm] = {
              chave: chaveNorm,
              label: formatarLabelTipoMov_(tipoMovRaw)
            };
          }
        }

        const tipoSiads = String(r[2] || "").trim();
        if (tipoSiads) setTiposSiads.add(tipoSiads);

        // Coluna O (14) = Conta Saída | Coluna R (17) = Conta Entrada
        String(r[14] || "").split("|").forEach(c => {
          const limpo = c.trim();
          if (limpo && limpo !== "-") setContas.add(limpo);
        });
        String(r[17] || "").split("|").forEach(c => {
          const limpo = c.trim();
          if (limpo && limpo !== "-") setContas.add(limpo);
        });
      });
    }

    const contas = Array.from(setContas)
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .map(cod => ({
        codigo: cod,
        label: mapaDescContas[cod] ? `${cod} - ${mapaDescContas[cod]}` : cod
      }));

    const tiposMovimentacao = Object.values(mapTiposMov)
      .sort((a, b) => a.label.localeCompare(b.label, "pt-BR"));

    const tiposSiads = Array.from(setTiposSiads).sort((a, b) => a.localeCompare(b, "pt-BR"));

    return {
      sucesso: true,
      ugs: listaUgs,
      contas: contas,
      tiposMovimentacao: tiposMovimentacao,
      tiposSiads: tiposSiads
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao carregar filtros: " + e.message };
  }
}

/**
 * Normaliza chave de comparação para Tipo de Movimentação (evita duplicar "RECOLHIMENTO" e "Recolhimento")
 */
function normalizarChaveTipoMov_(str) {
  return String(str || "")
    .trim()
    .toUpperCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/_/g, " ")
    .replace(/\s+/g, " ");
}

/**
 * Padroniza a exibição legível do Tipo de Movimentação
 */
function formatarLabelTipoMov_(str) {
  const chave = normalizarChaveTipoMov_(str);
  const mapaPadrao = {
    "RECOLHIMENTO": "Recolhimento",
    "TRANSFERENCIA": "Transferência",
    "DISTRIBUICAO DE BENS": "Distribuição de Bens",
    "DISTRIBUICAO BENS": "Distribuição de Bens",
    "REAPROVEITAMENTO": "Reaproveitamento",
    "MOVIMENTACAO INTERNA": "Movimentação Interna"
  };
  return mapaPadrao[chave] || String(str || "").trim();
}

/**
 * Gera os dados analíticos e sintéticos do Relatório Gerencial de Movimentações por período
 */
function gerarRelatorioGerencialMovimentacoes(filtros) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const abaMov = ss.getSheetByName("DOCUMENTO_MOVIMENTO");
    if (!abaMov) {
      return { sucesso: false, message: "Aba 'DOCUMENTO_MOVIMENTO' não encontrada." };
    }

    const ultLinha = abaMov.getLastRow();
    if (ultLinha <= 1) {
      return {
        sucesso: true,
        itens: [],
        resumoTiposMov: [],
        resumoTiposSiads: [],
        resumoContas: [],
        resumoUgs: [],
        kpis: {
          valorSaidaTotal: 0,
          valorEntradaTotal: 0,
          qtdProcessos: 0,
          qtdProcessosComCarga: 0,
          qtdProcessosSemCarga: 0,
          qtdDocumentos: 0,
          qtdBensTotal: 0,
          qtdTransfUg: 0,
          qtdInternas: 0,
          percConformidadeNL: 100,
          pendNlSaida: 0,
          pendNlEntrada: 0
        }
      };
    }

    // Dicionário de nomes/siglas das UGs
    const dicioUg = {};
    const abaUg = ss.getSheetByName("UG");
    if (abaUg && abaUg.getLastRow() > 1) {
      const dadosUg = abaUg.getRange(2, 1, abaUg.getLastRow() - 1, 3).getDisplayValues();
      dadosUg.forEach(r => {
        const cod = String(r[0] || "").replace(/\s+/g, "").trim();
        const desc = String(r[1] || "").trim();
        const sigla = String(r[2] || "").trim();
        if (cod) {
          dicioUg[cod] = sigla ? `${cod} - ${sigla}` : (desc ? `${cod} - ${desc.substring(0, 28)}` : cod);
        }
      });
    }
    const formatarUg = (cod) => {
      const c = String(cod || "").replace(/\s+/g, "").trim();
      return c ? (dicioUg[c] || c) : "-";
    };

    const extrairProcessoValido = (procRaw) => {
      const p = String(procRaw || "").replace(/\s+/g, "").toUpperCase();
      if (!p || p === "-" || p === "S/N" || p === "N/A" || p === "NAOINFORMADO" || p === "NÃOINFORMADO") {
        return "";
      }
      return p;
    };

    const extrairDigitosProc = (procRaw) => String(procRaw || "").replace(/\D/g, "");

    // Mapeia Carga e Descarga (Coluna B) por Processo (Coluna C) na aba TRANSFERENCIA
    const mapaCargaTransf = {};
    const mapaCargaTransfDigitos = {};
    const abaTransf = ss.getSheetByName("TRANSFERENCIA");
    if (abaTransf && abaTransf.getLastRow() > 1) {
      const dadosTransf = abaTransf.getRange(2, 1, abaTransf.getLastRow() - 1, 3).getDisplayValues();
      dadosTransf.forEach(r => {
        const cargaRaw = String(r[1] || "")
          .trim()
          .toUpperCase()
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "");
        const procVal = extrairProcessoValido(r[2]);
        if (!procVal || !cargaRaw) return;

        const isSim = cargaRaw === "SIM";
        const procDig = extrairDigitosProc(procVal);

        if (isSim || mapaCargaTransf[procVal] === undefined) {
          mapaCargaTransf[procVal] = isSim;
        }
        if (procDig && (isSim || mapaCargaTransfDigitos[procDig] === undefined)) {
          mapaCargaTransfDigitos[procDig] = isSim;
        }
      });
    }

    // Mapeia processos da aba RECOLHIMENTO (sempre utilizam apoio de carga e descarga)
    const setProcRecolhimento = new Set();
    const setProcRecolhimentoDigitos = new Set();
    const abaRec = ss.getSheetByName("RECOLHIMENTO");
    if (abaRec && abaRec.getLastRow() > 1) {
      const dadosRec = abaRec.getRange(2, 1, abaRec.getLastRow() - 1, 1).getDisplayValues();
      dadosRec.forEach(r => {
        const procVal = extrairProcessoValido(r[0]);
        if (!procVal) return;
        setProcRecolhimento.add(procVal);
        const procDig = extrairDigitosProc(procVal);
        if (procDig) setProcRecolhimentoDigitos.add(procDig);
      });
    }

    const resolverCargaDescarga = (procValido, chaveTipoMov) => {
      const procDig = extrairDigitosProc(procValido);

      if (procValido && mapaCargaTransf[procValido] !== undefined) {
        return mapaCargaTransf[procValido];
      }
      if (procDig && mapaCargaTransfDigitos[procDig] !== undefined) {
        return mapaCargaTransfDigitos[procDig];
      }

      if (
        chaveTipoMov === "RECOLHIMENTO" ||
        (procValido && setProcRecolhimento.has(procValido)) ||
        (procDig && setProcRecolhimentoDigitos.has(procDig))
      ) {
        return true;
      }

      if (["REAPROVEITAMENTO", "DISTRIBUICAO DE BENS", "DISTRIBUICAO BENS", "MOVIMENTACAO INTERNA"].includes(chaveTipoMov)) {
        return true;
      }

      return false;
    };

    const ultCol = Math.max(19, abaMov.getLastColumn());
    const valores = abaMov.getRange(2, 1, ultLinha - 1, ultCol).getValues();
    const textos = abaMov.getRange(2, 1, ultLinha - 1, ultCol).getDisplayValues();

    // Parse seguro das datas do filtro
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

    const filtroTipoMov = String(filtros.tipoMov || "").trim();
    const filtroTipoSiads = String(filtros.tipoSiads || "").trim().toUpperCase();
    const filtroCargaDescarga = String(filtros.cargaDescarga || "").trim().toUpperCase();
    const filtroUgOrigem = String(filtros.ugOrigem || "").replace(/\s+/g, "").trim();
    const filtroUgDestino = String(filtros.ugDestino || "").replace(/\s+/g, "").trim();
    const filtroConta = String(filtros.conta || "").trim();
    const filtroSituacaoNL = String(filtros.situacaoNL || "TODAS").trim().toUpperCase();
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

    const normalizarTexto = (s) => String(s || "")
      .toUpperCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "");

    const itens = [];
    const mapTiposMov = {};
    const mapTiposSiads = {};
    const mapContas = {};
    const mapUgs = {};
    const setProcessosGeral = new Set();
    const setProcessosComCargaGeral = new Set();
    const setProcessosSemCargaGeral = new Set();

    let valorSaidaTotal = 0;
    let valorEntradaTotal = 0;
    let qtdBensTotal = 0;
    let qtdTransfUg = 0;
    let qtdInternas = 0;
    let pendNlSaida = 0;
    let pendNlEntrada = 0;
    let transfUgRegularizadas = 0;

    for (let i = 0; i < valores.length; i++) {
      const v = valores[i];
      const t = textos[i];

      const sequencial = String(t[0] || "").trim();
      if (!sequencial || sequencial.toUpperCase().includes("SEQUENCIAL")) continue;

      // Ignora caso exista coluna de STATUS marcada como ANULADO
      if (ultCol >= 20) {
        const statusCol = String(t[19] || "").trim().toUpperCase();
        if (statusCol.startsWith("ANULAD")) continue;
      }

      const dataObj = parseDataCelula(v[12], t[12]); // Coluna M (12)
      if (!dataObj) continue;
      if (dtInicio && dataObj < dtInicio) continue;
      if (dtFim && dataObj > dtFim) continue;

      const tipoMovBruto = String(t[1] || "").trim(); // Coluna B (1)
      const chaveTipoMov = tipoMovBruto ? normalizarChaveTipoMov_(tipoMovBruto) : "NAO ESPECIFICADO";
      const labelTipoMov = tipoMovBruto ? formatarLabelTipoMov_(tipoMovBruto) : "Não Especificado";

      const tipoSiads = String(t[2] || "").trim() || "NÃO ESPECIFICADO"; // Coluna C (2)
      const tipoSiadsNorm = normalizarTexto(tipoSiads);
      const isTransfUg = tipoSiadsNorm.includes("TRANSFERENCIA ENTRE UG");

      if (filtroTipoMov && chaveTipoMov !== filtroTipoMov) continue;
      if (filtroTipoSiads && tipoSiads.toUpperCase() !== filtroTipoSiads) continue;

      const processo = String(t[3] || "").trim(); // Coluna D (3)
      const procValido = extrairProcessoValido(processo);
      const comCargaDescarga = resolverCargaDescarga(procValido, chaveTipoMov);

      if (filtroCargaDescarga === "SIM" && !comCargaDescarga) continue;
      if (filtroCargaDescarga === "NAO" && comCargaDescarga) continue;

      const ugOrigem = String(t[6] || "").replace(/\s+/g, "").trim(); // Coluna G (6)
      const ugDestino = String(t[7] || "").replace(/\s+/g, "").trim(); // Coluna H (7)

      if (filtroUgOrigem && ugOrigem !== filtroUgOrigem) continue;
      if (filtroUgDestino && ugDestino !== filtroUgDestino) continue;

      // Desmembra lançamentos contábeis (podem estar separados por '|')
      const nlsSaidaArr = String(t[13] || "").split("|").map(s => s.trim()).filter(s => s && s !== "-");
      const ctsSaidaArr = String(t[14] || "").split("|").map(s => s.trim()).filter(s => s && s !== "-");
      const vlrsSaidaArr = String(t[15] || "").split("|").map(s => parseNumeroBR(s));

      const nlsEntradaArr = String(t[16] || "").split("|").map(s => s.trim()).filter(s => s && s !== "-");
      const ctsEntradaArr = String(t[17] || "").split("|").map(s => s.trim()).filter(s => s && s !== "-");
      const vlrsEntradaArr = String(t[18] || "").split("|").map(s => parseNumeroBR(s));

      if (filtroConta) {
        const envolveConta = ctsSaidaArr.includes(filtroConta) || ctsEntradaArr.includes(filtroConta);
        if (!envolveConta) continue;
      }

      const temNlSaida = nlsSaidaArr.length > 0;
      const temNlEntrada = nlsEntradaArr.length > 0;

      if (filtroSituacaoNL === "PEND_NL_GERAL" && (!isTransfUg || (temNlSaida && temNlEntrada))) continue;
      if (filtroSituacaoNL === "PEND_NL_SAIDA" && (!isTransfUg || temNlSaida)) continue;
      if (filtroSituacaoNL === "PEND_NL_ENTRADA" && (!isTransfUg || temNlEntrada)) continue;
      if (filtroSituacaoNL === "REGULARIZADAS" && (!isTransfUg || !temNlSaida || !temNlEntrada)) continue;
      if (filtroSituacaoNL === "INTERNAS" && isTransfUg) continue;

      const tombosStr = String(t[5] || "").trim(); // Coluna F (5)
      const listaTombos = tombosStr ? tombosStr.split(";").map(x => x.trim()).filter(Boolean) : [];
      let qtdBens = parseInt(v[4], 10); // Coluna E (4)
      if (isNaN(qtdBens) || qtdBens <= 0) {
        qtdBens = listaTombos.length || 1;
      }

      const uorgOrigem = String(t[8] || "").trim(); // Coluna I (8)
      const uorgDestino = String(t[9] || "").trim(); // Coluna J (9)
      const usuario = String(t[11] || "").trim(); // Coluna L (11)

      if (filtroBusca) {
        const alvoBusca = [
          sequencial,
          processo,
          labelTipoMov,
          tipoSiads,
          comCargaDescarga ? "com carga e descarga sim" : "sem carga e descarga nao",
          ugOrigem,
          formatarUg(ugOrigem),
          ugDestino,
          formatarUg(ugDestino),
          uorgOrigem,
          uorgDestino,
          tombosStr,
          usuario,
          nlsSaidaArr.join(" "),
          nlsEntradaArr.join(" "),
          ctsSaidaArr.join(" "),
          ctsEntradaArr.join(" ")
        ].join(" ").toLowerCase();

        if (!alvoBusca.includes(filtroBusca)) continue;
      }

      const somaSaidaDoc = vlrsSaidaArr.reduce((acc, n) => acc + n, 0);
      const somaEntradaDoc = vlrsEntradaArr.reduce((acc, n) => acc + n, 0);
      const dataFormatada = Utilities.formatDate(dataObj, Session.getScriptTimeZone(), "dd/MM/yyyy");

      itens.push({
        timestamp: dataObj.getTime(),
        dataMov: dataFormatada,
        sequencial: sequencial,
        processo: processo,
        tipoModalidade: labelTipoMov,
        tipoSiads: tipoSiads,
        comCargaDescarga: comCargaDescarga,
        isTransfUg: isTransfUg,
        ugOrigem: ugOrigem,
        ugOrigemLabel: formatarUg(ugOrigem),
        uorgOrigem: uorgOrigem,
        ugDestino: ugDestino,
        ugDestinoLabel: formatarUg(ugDestino),
        uorgDestino: uorgDestino,
        qtdBens: qtdBens,
        tombos: listaTombos,
        usuario: usuario,
        nlsSaida: nlsSaidaArr,
        contasSaida: ctsSaidaArr,
        valorSaida: somaSaidaDoc,
        nlsEntrada: nlsEntradaArr,
        contasEntrada: ctsEntradaArr,
        valorEntrada: somaEntradaDoc,
        temNlSaida: temNlSaida,
        temNlEntrada: temNlEntrada
      });

      // Acumula KPIs Gerais
      qtdBensTotal += qtdBens;
      valorSaidaTotal += somaSaidaDoc;
      valorEntradaTotal += somaEntradaDoc;
      if (procValido) {
        setProcessosGeral.add(procValido);
        if (comCargaDescarga) {
          setProcessosComCargaGeral.add(procValido);
          setProcessosSemCargaGeral.delete(procValido);
        } else if (!setProcessosComCargaGeral.has(procValido)) {
          setProcessosSemCargaGeral.add(procValido);
        }
      }

      if (isTransfUg) {
        qtdTransfUg++;
        if (!temNlSaida) pendNlSaida++;
        if (!temNlEntrada) pendNlEntrada++;
        if (temNlSaida && temNlEntrada) transfUgRegularizadas++;
      } else {
        qtdInternas++;
      }

      // Acumula Resumo por Tipo de Movimentação (Coluna B: processos com/sem carga e bens)
      if (!mapTiposMov[chaveTipoMov]) {
        mapTiposMov[chaveTipoMov] = {
          tipo: labelTipoMov,
          processosSet: new Set(),
          processosComCargaSet: new Set(),
          processosSemCargaSet: new Set(),
          qtdDocumentos: 0,
          qtdBens: 0,
          valorMovimentado: 0
        };
      }
      if (procValido) {
        mapTiposMov[chaveTipoMov].processosSet.add(procValido);
        if (comCargaDescarga) {
          mapTiposMov[chaveTipoMov].processosComCargaSet.add(procValido);
          mapTiposMov[chaveTipoMov].processosSemCargaSet.delete(procValido);
        } else if (!mapTiposMov[chaveTipoMov].processosComCargaSet.has(procValido)) {
          mapTiposMov[chaveTipoMov].processosSemCargaSet.add(procValido);
        }
      }
      mapTiposMov[chaveTipoMov].qtdDocumentos += 1;
      mapTiposMov[chaveTipoMov].qtdBens += qtdBens;
      mapTiposMov[chaveTipoMov].valorMovimentado += Math.max(somaSaidaDoc, somaEntradaDoc);

      // Acumula Resumo por Natureza SIADS (Coluna C: bens e processos distintos)
      if (!mapTiposSiads[tipoSiads]) {
        mapTiposSiads[tipoSiads] = {
          tipoSiads: tipoSiads,
          processosSet: new Set(),
          qtdDocumentos: 0,
          qtdBens: 0,
          valorMovimentado: 0
        };
      }
      if (procValido) mapTiposSiads[tipoSiads].processosSet.add(procValido);
      mapTiposSiads[tipoSiads].qtdDocumentos += 1;
      mapTiposSiads[tipoSiads].qtdBens += qtdBens;
      mapTiposSiads[tipoSiads].valorMovimentado += Math.max(somaSaidaDoc, somaEntradaDoc);

      // Acumula Resumo Contábil por Conta (Saídas e Entradas)
      const maxPartes = Math.max(ctsSaidaArr.length, vlrsSaidaArr.length);
      for (let s = 0; s < maxPartes; s++) {
        const cS = ctsSaidaArr[s] || "";
        const vS = vlrsSaidaArr[s] || 0;
        if (!cS && vS === 0) continue;
        if (filtroConta && cS !== filtroConta) continue;
        const chave = cS || "SEM CONTA";
        if (!mapContas[chave]) {
          mapContas[chave] = { conta: chave, qtdDocsSaida: 0, valorSaida: 0, qtdDocsEntrada: 0, valorEntrada: 0 };
        }
        mapContas[chave].qtdDocsSaida += 1;
        mapContas[chave].valorSaida += vS;
      }

      const maxPartesEnt = Math.max(ctsEntradaArr.length, vlrsEntradaArr.length);
      for (let e = 0; e < maxPartesEnt; e++) {
        const cE = ctsEntradaArr[e] || "";
        const vE = vlrsEntradaArr[e] || 0;
        if (!cE && vE === 0) continue;
        if (filtroConta && cE !== filtroConta) continue;
        const chave = cE || "SEM CONTA";
        if (!mapContas[chave]) {
          mapContas[chave] = { conta: chave, qtdDocsSaida: 0, valorSaida: 0, qtdDocsEntrada: 0, valorEntrada: 0 };
        }
        mapContas[chave].qtdDocsEntrada += 1;
        mapContas[chave].valorEntrada += vE;
      }

      // Acumula Resumo de Fluxo por UG (Origem = Saída | Destino = Entrada)
      if (ugOrigem) {
        if (!mapUgs[ugOrigem]) {
          mapUgs[ugOrigem] = { ug: ugOrigem, ugLabel: formatarUg(ugOrigem), bensEnviados: 0, valorEnviado: 0, bensRecebidos: 0, valorRecebido: 0 };
        }
        mapUgs[ugOrigem].bensEnviados += qtdBens;
        mapUgs[ugOrigem].valorEnviado += somaSaidaDoc;
      }
      if (ugDestino) {
        if (!mapUgs[ugDestino]) {
          mapUgs[ugDestino] = { ug: ugDestino, ugLabel: formatarUg(ugDestino), bensEnviados: 0, valorEnviado: 0, bensRecebidos: 0, valorRecebido: 0 };
        }
        mapUgs[ugDestino].bensRecebidos += qtdBens;
        mapUgs[ugDestino].valorRecebido += somaEntradaDoc;
      }
    }

    // Ordena itens analíticos por data mais recente primeiro e sequencial
    itens.sort((a, b) => (b.timestamp - a.timestamp) || b.sequencial.localeCompare(a.sequencial, undefined, { numeric: true }));

    const resumoTiposMov = Object.values(mapTiposMov)
      .map(t => ({
        tipo: t.tipo,
        qtdProcessosComCarga: t.processosComCargaSet.size,
        qtdProcessosSemCarga: t.processosSemCargaSet.size,
        qtdProcessos: t.processosSet.size,
        qtdDocumentos: t.qtdDocumentos,
        qtdBens: t.qtdBens,
        percentualBens: qtdBensTotal > 0 ? (t.qtdBens / qtdBensTotal) * 100 : 0,
        valorMovimentado: t.valorMovimentado
      }))
      .sort((a, b) => (b.qtdBens - a.qtdBens) || (b.qtdProcessos - a.qtdProcessos));

    const resumoTiposSiads = Object.values(mapTiposSiads)
      .map(t => ({
        tipoSiads: t.tipoSiads,
        qtdProcessos: t.processosSet.size,
        qtdDocumentos: t.qtdDocumentos,
        qtdBens: t.qtdBens,
        percentualBens: qtdBensTotal > 0 ? (t.qtdBens / qtdBensTotal) * 100 : 0,
        valorMovimentado: t.valorMovimentado
      }))
      .sort((a, b) => (b.qtdBens - a.qtdBens) || (b.qtdProcessos - a.qtdProcessos));

    const resumoContas = Object.values(mapContas)
      .sort((a, b) => a.conta.localeCompare(b.conta, undefined, { numeric: true }))
      .map(c => ({
        ...c,
        saldoLiquido: c.valorEntrada - c.valorSaida
      }));

    const resumoUgs = Object.values(mapUgs)
      .sort((a, b) => a.ug.localeCompare(b.ug, undefined, { numeric: true }));

    const percConformidadeNL = qtdTransfUg > 0 ? (transfUgRegularizadas / qtdTransfUg) * 100 : 100;

    return {
      sucesso: true,
      itens: itens,
      resumoTiposMov: resumoTiposMov,
      resumoTiposSiads: resumoTiposSiads,
      resumoContas: resumoContas,
      resumoUgs: resumoUgs,
      kpis: {
        valorSaidaTotal: valorSaidaTotal,
        valorEntradaTotal: valorEntradaTotal,
        qtdProcessos: setProcessosGeral.size,
        qtdProcessosComCarga: setProcessosComCargaGeral.size,
        qtdProcessosSemCarga: setProcessosSemCargaGeral.size,
        qtdDocumentos: itens.length,
        qtdBensTotal: qtdBensTotal,
        qtdTransfUg: qtdTransfUg,
        qtdInternas: qtdInternas,
        percConformidadeNL: percConformidadeNL,
        pendNlSaida: pendNlSaida,
        pendNlEntrada: pendNlEntrada
      }
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao gerar relatório de movimentações: " + e.message };
  }
}