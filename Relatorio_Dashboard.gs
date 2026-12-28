/**
 * =========================================================================
 * 📊 DASHBOARD EXECUTIVO DE ENTRADAS E MOVIMENTAÇÕES
 * Lê as abas: ENTRADA, DOCUMENTO_MOVIMENTO e UG
 * =========================================================================
 */

function obterDadosDashboardExecutivo(filtros) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const anoFiltro = parseInt(filtros && filtros.ano ? filtros.ano : new Date().getFullYear(), 10);
    const mesFiltro = filtros && filtros.mes ? String(filtros.mes).trim() : "TODOS"; // "TODOS" ou "01".."12"
    const ugFiltro  = filtros && filtros.ug  ? String(filtros.ug).trim()  : "TODAS";

    // ---------------------------------------------------------------------
    // 1. DICIONÁRIO DE UGs (Código -> Sigla / Descrição)
    // ---------------------------------------------------------------------
    const abaUg = ss.getSheetByName("UG");
    const dicioUg = {};
    const listaUgs = [];

    if (abaUg && abaUg.getLastRow() > 1) {
      const dadosUg = abaUg.getDataRange().getValues();
      for (let i = 1; i < dadosUg.length; i++) {
        const cod = String(dadosUg[i][0] || "").replace(/\s+/g, "").trim();
        const desc = String(dadosUg[i][1] || "").trim();
        const sigla = String(dadosUg[i][2] || "").trim();
        if (!cod) continue;
        const rotulo = sigla ? `${cod} - ${sigla}` : `${cod} - ${desc.substring(0, 28)}`;
        dicioUg[cod] = { codigo: cod, sigla: sigla || cod, descricao: desc, rotulo: rotulo };
        listaUgs.push({ codigo: cod, label: sigla ? `${cod} - ${sigla} (${desc})` : `${cod} - ${desc}` });
      }
      listaUgs.sort((a, b) => a.label.localeCompare(b.label));
    }

    const obterNomeUg = (cod) => {
      const limpo = String(cod || "").replace(/\s+/g, "").trim();
      if (!limpo) return "NÃO INFORMADA";
      return dicioUg[limpo] ? dicioUg[limpo].rotulo : `UG ${limpo}`;
    };

    // Auxiliar de parsing monetário seguro (suporta pipes "|" e padrão BR)
    const parseValorSeguro = (val) => {
      if (typeof val === "number") return isNaN(val) ? 0 : val;
      if (!val) return 0;
      const partes = String(val).split("|");
      let soma = 0;
      partes.forEach(p => {
        let s = String(p).replace(/R\$/g, "").replace(/\s/g, "").trim();
        if (!s) return;
        if (s.includes(",") && s.includes(".")) {
          s = s.replace(/\./g, "").replace(",", ".");
        } else if (s.includes(",")) {
          s = s.replace(",", ".");
        }
        const n = parseFloat(s);
        if (!isNaN(n)) soma += n;
      });
      return soma;
    };

    // Auxiliar de data segura (Date ou string dd/MM/yyyy)
    const parseDataSegura = (raw) => {
      if (!raw) return null;
      if (raw instanceof Date && !isNaN(raw.getTime())) return raw;
      const s = String(raw).trim();
      const matchBr = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
      if (matchBr) {
        return new Date(parseInt(matchBr[3], 10), parseInt(matchBr[2], 10) - 1, parseInt(matchBr[1], 10));
      }
      const d = new Date(s);
      return isNaN(d.getTime()) ? null : d;
    };

    // ---------------------------------------------------------------------
    // ESTRUTURAS DE CONSOLIDAÇÃO
    // ---------------------------------------------------------------------
    const evolucaoMensal = Array.from({ length: 12 }, (_, idx) => ({
      mes: idx + 1,
      valorEntradas: 0,
      qtdBensEntradas: 0,
      qtdDocsMov: 0,
      qtdBensMov: 0,
      valorMovimentado: 0
    }));

    const kpis = {
      valorTotalEntradas: 0,
      qtdBensEntradas: 0,
      qtdProcessosEntradas: 0,
      qtdDocsMov: 0,
      qtdBensMov: 0,
      valorTotalMovimentado: 0,
      qtdBensReaproveitados: 0,
      qtdBensRecolhidos: 0
    };

    const entradasPorTipo = {};
    const entradasPorConta = {};
    const movPorTipo = {};
    const mapaUgs = {}; // codUg -> { ug, nome, valorEntradas, qtdBensEntradas, movOrigem, movDestino }
    const processosUnicosEntrada = new Set();

    const garantirUgNoMapa = (cod) => {
      const k = String(cod || "").replace(/\s+/g, "").trim() || "SEM_UG";
      if (!mapaUgs[k]) {
        mapaUgs[k] = {
          codigo: k,
          nome: obterNomeUg(k),
          valorEntradas: 0,
          qtdBensEntradas: 0,
          movOrigemBens: 0,
          movDestinoBens: 0
        };
      }
      return mapaUgs[k];
    };

    // ---------------------------------------------------------------------
    // 2. LEITURA DA ABA ENTRADA (usa COL definido em Schema.gs)
    // ---------------------------------------------------------------------
    const abaEntrada = ss.getSheetByName("ENTRADA");
    if (abaEntrada && abaEntrada.getLastRow() > 1) {
      const rangeEnt = abaEntrada.getDataRange();
      const dadosEnt = rangeEnt.getValues();
      const textoEnt = rangeEnt.getDisplayValues();

      for (let i = 1; i < dadosEnt.length; i++) {
        const r = dadosEnt[i];
        const rTxt = textoEnt[i];

        const dataReg = parseDataSegura(r[COL.DATA_REGISTRO]);
        if (!dataReg || dataReg.getFullYear() !== anoFiltro) continue;

        const mesIdx = dataReg.getMonth(); // 0..11
        const mesStr = String(mesIdx + 1).padStart(2, "0");
        const ugCod  = String(rTxt[COL.UG] || "").replace(/\s+/g, "").trim();

        if (ugFiltro !== "TODAS" && ugCod !== ugFiltro) continue;

        const valor = parseValorSeguro(r[COL.TOTAL_ITEM_COM_FRETE]);
        const qtd   = parseInt(r[COL.QUANTIDADE], 10) || 1;
        const tipo  = String(rTxt[COL.TIPO] || "").trim() || "Não Especificado";
        const conta = String(rTxt[COL.CONTA] || "").trim() || "Sem Conta";
        const seq   = String(rTxt[COL.SEQUENCIAL] || "").trim();

        // Evolução mensal sempre acumula o ano todo (respeitando filtro de UG)
        evolucaoMensal[mesIdx].valorEntradas += valor;
        evolucaoMensal[mesIdx].qtdBensEntradas += qtd;

        // Demais KPIs e gráficos respeitam o filtro de Mês
        if (mesFiltro !== "TODOS" && mesStr !== mesFiltro) continue;

        kpis.valorTotalEntradas += valor;
        kpis.qtdBensEntradas += qtd;
        if (seq) processosUnicosEntrada.add(seq);

        if (!entradasPorTipo[tipo]) entradasPorTipo[tipo] = { tipo: tipo, valor: 0, qtd: 0 };
        entradasPorTipo[tipo].valor += valor;
        entradasPorTipo[tipo].qtd += qtd;

        if (!entradasPorConta[conta]) entradasPorConta[conta] = { conta: conta, valor: 0, qtd: 0 };
        entradasPorConta[conta].valor += valor;
        entradasPorConta[conta].qtd += qtd;

        const regUg = garantirUgNoMapa(ugCod);
        regUg.valorEntradas += valor;
        regUg.qtdBensEntradas += qtd;
      }
    }
    kpis.qtdProcessosEntradas = processosUnicosEntrada.size;

    // ---------------------------------------------------------------------
    // 3. LEITURA DA ABA DOCUMENTO_MOVIMENTO
    // ---------------------------------------------------------------------
    const abaMov = ss.getSheetByName("DOCUMENTO_MOVIMENTO");
    if (abaMov && abaMov.getLastRow() > 1) {
      const dadosMov = abaMov.getDataRange().getValues();

      for (let i = 1; i < dadosMov.length; i++) {
        const r = dadosMov[i];
        const dataMov = parseDataSegura(r[12]); // Coluna M: DATA E HORA
        if (!dataMov || dataMov.getFullYear() !== anoFiltro) continue;

        const mesIdx = dataMov.getMonth();
        const mesStr = String(mesIdx + 1).padStart(2, "0");

        const ugOrigem  = String(r[6] || "").replace(/\s+/g, "").trim();
        const ugDestino = String(r[7] || "").replace(/\s+/g, "").trim();

        if (ugFiltro !== "TODAS" && ugOrigem !== ugFiltro && ugDestino !== ugFiltro) continue;

        const tipoMovRaw = String(r[1] || "").trim() || "Não Especificado";
        const tipoNorm   = tipoMovRaw.toUpperCase();

        // Quantidade de bens (Coluna E ou contagem dos tombos na Coluna F)
        let qtdBens = parseInt(r[4], 10);
        if (isNaN(qtdBens) || qtdBens <= 0) {
          const tombosTxt = String(r[5] || "").trim();
          qtdBens = tombosTxt ? tombosTxt.split(";").map(t => t.trim()).filter(Boolean).length : 0;
        }

        // Valor financeiro (prioriza Valor de Saída Col P, fallback Valor Entrada Col S)
        const vSaida   = parseValorSeguro(r[15]);
        const vEntrada = parseValorSeguro(r[18]);
        const valorMov = vSaida > 0 ? vSaida : vEntrada;

        // Evolução mensal (ano inteiro)
        evolucaoMensal[mesIdx].qtdDocsMov += 1;
        evolucaoMensal[mesIdx].qtdBensMov += qtdBens;
        evolucaoMensal[mesIdx].valorMovimentado += valorMov;

        if (mesFiltro !== "TODOS" && mesStr !== mesFiltro) continue;

        kpis.qtdDocsMov += 1;
        kpis.qtdBensMov += qtdBens;
        kpis.valorTotalMovimentado += valorMov;

        if (tipoNorm.includes("REAPROVEIT") || tipoNorm.includes("DISTRIB")) {
          kpis.qtdBensReaproveitados += qtdBens;
        }
        if (tipoNorm.includes("RECOLH")) {
          kpis.qtdBensRecolhidos += qtdBens;
        }

        // Normaliza rótulo para o gráfico de tipos
        let rotuloTipo = tipoMovRaw;
        if (tipoNorm === "RECOLHIMENTO") rotuloTipo = "Recolhimento";
        else if (tipoNorm.includes("TRANSFER")) rotuloTipo = "Transferência";
        else if (tipoNorm.includes("REAPROVEIT")) rotuloTipo = "Reaproveitamento";
        else if (tipoNorm.includes("DISTRIB")) rotuloTipo = "Distribuição de Bens";

        if (!movPorTipo[rotuloTipo]) movPorTipo[rotuloTipo] = { tipo: rotuloTipo, docs: 0, bens: 0, valor: 0 };
        movPorTipo[rotuloTipo].docs += 1;
        movPorTipo[rotuloTipo].bens += qtdBens;
        movPorTipo[rotuloTipo].valor += valorMov;

        if (ugOrigem) garantirUgNoMapa(ugOrigem).movOrigemBens += qtdBens;
        if (ugDestino) garantirUgNoMapa(ugDestino).movDestinoBens += qtdBens;
      }
    }

    // ---------------------------------------------------------------------
    // 4. ORDENAÇÃO E RETORNO
    // ---------------------------------------------------------------------
    const listaTiposEntrada = Object.values(entradasPorTipo).sort((a, b) => b.valor - a.valor);
    const listaContas       = Object.values(entradasPorConta).sort((a, b) => b.valor - a.valor);
    const listaTiposMov     = Object.values(movPorTipo).sort((a, b) => b.bens - a.bens);
    const rankingUgs        = Object.values(mapaUgs).sort((a, b) => b.valorEntradas - a.valorEntradas);

    return {
      sucesso: true,
      filtrosAplicados: { ano: anoFiltro, mes: mesFiltro, ug: ugFiltro },
      listaUgs: listaUgs,
      kpis: kpis,
      evolucaoMensal: evolucaoMensal,
      entradasPorTipo: listaTiposEntrada,
      entradasPorConta: listaContas,
      movPorTipo: listaTiposMov,
      rankingUgs: rankingUgs
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao consolidar Dashboard: " + e.message };
  }
}