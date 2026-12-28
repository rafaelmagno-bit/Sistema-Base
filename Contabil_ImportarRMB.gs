/**
 * Grava os dados extraídos do(s) PDF(s) do RMB na aba "RMB_UG" para uma ou várias UGs,
 * substituindo automaticamente qualquer importação anterior das mesmas UGs no período.
 */
function processarERegistrarRmbUg(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (!payload || !payload.referencia || !Array.isArray(payload.lotes) || payload.lotes.length === 0) {
      throw new Error("Dados inválidos enviados para importação do RMB.");
    }

    const referencia = String(payload.referencia).trim();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const nomeAba = "RMB_UG";

    let aba = ss.getSheetByName(nomeAba);
    const cabecalho = [
      "PERIODO DE REFERENCIA",
      "UG",
      "CONTA",
      "CONTA DEPRECIACAO",
      "INFORMACAO",
      "VALOR LANCADO",
      "DEPRECIACAO ACUMULADA",
      "DATA IMPORTACAO"
    ];

    if (!aba) {
      aba = ss.insertSheet(nomeAba);
      aba.appendRow(cabecalho);
      aba.getRange(1, 1, 1, cabecalho.length)
        .setFontWeight("bold")
        .setBackground("#1F4E78")
        .setFontColor("#FFFFFF");
      aba.setFrozenRows(1);
    }

    const EVENTOS_ORDENADOS = [
      "SALDO ANTERIOR",
      "ENTRADA ORCAMENTARIA",
      "ENTRADA EXTRA ORCAMENTARIA",
      "ENTRADA ALTERACAO DE CONTA",
      "SAIDA",
      "SAIDA ALTERACAO DE CONTA",
      "DEPRECIACAO",
      "SALDO ATUAL"
    ];

    const tz = Session.getScriptTimeZone();
    const dataImportacao = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm");

    const novasLinhas = [];
    const ugsImportadasSet = new Set();
    const mapaDetalhesUg = {};

    payload.lotes.forEach(lote => {
      const ug = String(lote.ug || "").trim();
      const contas = Array.isArray(lote.contas) ? lote.contas : [];
      if (!ug || contas.length === 0) return;

      ugsImportadasSet.add(ug);
      if (!mapaDetalhesUg[ug]) {
        mapaDetalhesUg[ug] = {
          ug: ug,
          contasImportadas: 0,
          linhasGravadas: 0,
          substituiuAnterior: false
        };
      }

      contas.forEach(bloco => {
        const conta = String(bloco.conta || "").replace(/\./g, "").trim();
        const contaDep = String(bloco.contaDepreciacao || "123810100").replace(/\./g, "").trim();
        const eventos = bloco.eventos || {};

        mapaDetalhesUg[ug].contasImportadas += 1;

        EVENTOS_ORDENADOS.forEach(nomeEvento => {
          const valores = eventos[nomeEvento] || { lancado: 0, depreciado: 0 };
          novasLinhas.push([
            referencia,
            ug,
            conta,
            contaDep,
            nomeEvento,
            Number(valores.lancado) || 0,
            Number(valores.depreciado) || 0,
            dataImportacao
          ]);
          mapaDetalhesUg[ug].linhasGravadas += 1;
        });
      });
    });

    if (novasLinhas.length === 0) {
      throw new Error("Nenhuma linha válida foi gerada a partir do(s) PDF(s).");
    }

    // Remove registros anteriores das mesmas UGs no mesmo Período de Referência
    const ultimaLinha = aba.getLastRow();
    const linhasMantidas = [];

    if (ultimaLinha > 1) {
      const dadosExistentes = aba.getRange(2, 1, ultimaLinha - 1, cabecalho.length).getDisplayValues();
      const valoresReais = aba.getRange(2, 1, ultimaLinha - 1, cabecalho.length).getValues();

      for (let i = 0; i < dadosExistentes.length; i++) {
        const refLinha = String(dadosExistentes[i][0] || "").trim();
        const ugLinha = String(dadosExistentes[i][1] || "").trim();

        if (refLinha === referencia && ugsImportadasSet.has(ugLinha)) {
          if (mapaDetalhesUg[ugLinha]) {
            mapaDetalhesUg[ugLinha].substituiuAnterior = true;
          }
          continue;
        }

        linhasMantidas.push([
          refLinha,
          ugLinha,
          String(dadosExistentes[i][2] || "").trim(),
          String(dadosExistentes[i][3] || "").trim(),
          String(dadosExistentes[i][4] || "").trim(),
          Number(valoresReais[i][5]) || 0,
          Number(valoresReais[i][6]) || 0,
          String(dadosExistentes[i][7] || "").trim()
        ]);
      }
    }

    const totalFinal = linhasMantidas.concat(novasLinhas);

    if (ultimaLinha > 1) {
      aba.getRange(2, 1, ultimaLinha - 1, cabecalho.length).clearContent();
    }

    const rangeDestino = aba.getRange(2, 1, totalFinal.length, cabecalho.length);
    aba.getRange(2, 1, totalFinal.length, 4).setNumberFormat("@");
    aba.getRange(2, 6, totalFinal.length, 2).setNumberFormat("#,##0.00");
    rangeDestino.setValues(totalFinal);

    const detalhesUgs = Object.values(mapaDetalhesUg);
    const totalContas = detalhesUgs.reduce((acc, d) => acc + d.contasImportadas, 0);

    return {
      sucesso: true,
      referencia: referencia,
      ugsProcessadas: detalhesUgs.length,
      totalContasImportadas: totalContas,
      totalLinhasGravadas: novasLinhas.length,
      detalhesUgs: detalhesUgs
    };
  } catch (e) {
    console.error("Erro em processarERegistrarRmbUg:", e);
    throw new Error(e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Retorna a lista completa de UGs cadastradas na aba "UG",
 * indicando quais já possuem registros na aba "RMB_UG" para a referência informada.
 */
function consultarStatusImportacaoRmbUg(referencia) {
  try {
    const refBusca = String(referencia || "").trim();
    if (!refBusca) {
      throw new Error("Período de referência não informado.");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const abaUg = ss.getSheetByName("UG");
    if (!abaUg) {
      throw new Error("Aba 'UG' não encontrada na planilha.");
    }

    // 1. Lê todas as UGs cadastradas (Coluna A: UG, Coluna B: Descrição, Coluna C: Sigla)
    const mapaUgs = {};
    if (abaUg.getLastRow() > 1) {
      const dadosUg = abaUg.getRange(2, 1, abaUg.getLastRow() - 1, 3).getDisplayValues();
      for (let i = 0; i < dadosUg.length; i++) {
        const cod = String(dadosUg[i][0] || "").trim();
        if (!cod) continue;
        mapaUgs[cod] = {
          ug: cod,
          descricao: String(dadosUg[i][1] || "").trim(),
          sigla: String(dadosUg[i][2] || "").trim(),
          importada: false,
          qtdContas: 0,
          dataImportacao: ""
        };
      }
    }

    // 2. Verifica na aba "RMB_UG" quais UGs já possuem dados para a referência
    const abaRmbUg = ss.getSheetByName("RMB_UG");
    const contasPorUg = {};

    if (abaRmbUg && abaRmbUg.getLastRow() > 1) {
      const numCols = Math.min(8, abaRmbUg.getLastColumn());
      const dadosRmb = abaRmbUg.getRange(2, 1, abaRmbUg.getLastRow() - 1, numCols).getDisplayValues();

      for (let i = 0; i < dadosRmb.length; i++) {
        const refLinha = String(dadosRmb[i][0] || "").trim();
        if (refLinha !== refBusca) continue;

        const ugLinha = String(dadosRmb[i][1] || "").trim();
        const contaLinha = String(dadosRmb[i][2] || "").trim();
        const dataImpLinha = numCols >= 8 ? String(dadosRmb[i][7] || "").trim() : "";

        if (!ugLinha) continue;

        if (!mapaUgs[ugLinha]) {
          mapaUgs[ugLinha] = {
            ug: ugLinha,
            descricao: "",
            sigla: "",
            importada: false,
            qtdContas: 0,
            dataImportacao: ""
          };
        }

        if (!contasPorUg[ugLinha]) {
          contasPorUg[ugLinha] = new Set();
        }
        if (contaLinha) {
          contasPorUg[ugLinha].add(contaLinha);
        }

        mapaUgs[ugLinha].importada = true;
        if (dataImpLinha) {
          mapaUgs[ugLinha].dataImportacao = dataImpLinha;
        }
      }
    }

    Object.keys(contasPorUg).forEach(codUg => {
      if (mapaUgs[codUg]) {
        mapaUgs[codUg].qtdContas = contasPorUg[codUg].size;
      }
    });

    const listaOrdenada = Object.values(mapaUgs).sort((a, b) =>
      String(a.ug).localeCompare(String(b.ug), undefined, { numeric: true })
    );

    return {
      sucesso: true,
      referencia: refBusca,
      ugs: listaOrdenada
    };
  } catch (e) {
    console.error("Erro em consultarStatusImportacaoRmbUg:", e);
    return {
      sucesso: false,
      message: e.message
    };
  }
}