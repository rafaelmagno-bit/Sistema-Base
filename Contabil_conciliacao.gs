/**
 * Consolida os saldos atuais por conta contábil de todas as UGs na aba "RMB_UG"
 * e concilia com os saldos atuais da aba "MAPA_RMB" para o período informado ("MM/AAAA").
 */
function gerarConciliacaoRmbSiadsMapa(referencia) {
  try {
    const refNormalizada = normalizarPeriodoConciliacao_(referencia);
    if (!refNormalizada) {
      throw new Error("Período de referência inválido. Informe no formato MM/AAAA.");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Mapeia as UGs cadastradas (para exibir sigla/descrição e checar cobertura)
    const mapaUgsCadastradas = {};
    const abaUg = ss.getSheetByName("UG");
    if (abaUg && abaUg.getLastRow() > 1) {
      const dadosUg = abaUg.getRange(2, 1, abaUg.getLastRow() - 1, 3).getDisplayValues();
      for (let i = 0; i < dadosUg.length; i++) {
        const cod = String(dadosUg[i][0] || "").trim();
        if (!cod) continue;
        mapaUgsCadastradas[cod] = {
          descricao: String(dadosUg[i][1] || "").trim(),
          sigla: String(dadosUg[i][2] || "").trim()
        };
      }
    }
    const totalUgsCadastradas = Object.keys(mapaUgsCadastradas).length;

    // 2. Soma os valores de "SALDO ATUAL" por conta de todas as UGs em "RMB_UG"
    const consolidadoSiads = {}; // { conta: { total: number, porUg: { ug: number } } }
    const ugsEncontradasSet = new Set();
    const abaRmbUg = ss.getSheetByName("RMB_UG");

    if (abaRmbUg && abaRmbUg.getLastRow() > 1) {
      const ultLinhaRmb = abaRmbUg.getLastRow();
      const rangeRmb = abaRmbUg.getRange(2, 1, ultLinhaRmb - 1, 7);
      const textoRmb = rangeRmb.getDisplayValues();
      const valoresRmb = rangeRmb.getValues();

      for (let i = 0; i < textoRmb.length; i++) {
        const refLinha = normalizarPeriodoConciliacao_(textoRmb[i][0]);
        if (refLinha !== refNormalizada) continue;

        const informacao = normalizarTextoConcil_(textoRmb[i][4]);
        if (informacao !== "SALDO ATUAL") continue;

        const ug = String(textoRmb[i][1] || "").trim();
        const conta = String(textoRmb[i][2] || "").replace(/\./g, "").trim();
        if (!conta) continue;

        const valorLancado = parseNumeroConcil_(valoresRmb[i][5]);

        if (ug) ugsEncontradasSet.add(ug);

        if (!consolidadoSiads[conta]) {
          consolidadoSiads[conta] = { total: 0, porUg: {} };
        }

        consolidadoSiads[conta].total += valorLancado;
        if (ug) {
          consolidadoSiads[conta].porUg[ug] = (consolidadoSiads[conta].porUg[ug] || 0) + valorLancado;
        }
      }
    }

    // 3. Busca os saldos atuais gravados na aba "MAPA_RMB" para o período
    const saldosMapa = {}; // { conta: number }
    let mapaSalvo = false;
    const abaMapa = ss.getSheetByName("MAPA_RMB");

    if (abaMapa && abaMapa.getLastRow() > 1) {
      const ultLinhaMapa = abaMapa.getLastRow();
      const rangeMapa = abaMapa.getRange(2, 1, ultLinhaMapa - 1, 4);
      const textoMapa = rangeMapa.getDisplayValues();
      const valoresMapa = rangeMapa.getValues();

      for (let i = 0; i < textoMapa.length; i++) {
        const refMapa = normalizarPeriodoConciliacao_(textoMapa[i][0]);
        if (refMapa !== refNormalizada) continue;

        const contaMapa = String(textoMapa[i][1] || "").replace(/\./g, "").trim();
        if (!contaMapa) continue;

        mapaSalvo = true;
        saldosMapa[contaMapa] = (saldosMapa[contaMapa] || 0) + parseNumeroConcil_(valoresMapa[i][3]);
      }
    }

    // Fallback: se o fechamento ainda não foi salvo em MAPA_RMB, calcula dinamicamente
    if (!mapaSalvo && typeof gerarDadosMapaRMB === "function") {
      const partes = refNormalizada.split("/");
      const resMapaDinamico = gerarDadosMapaRMB({ mes: partes[0], ano: partes[1] });
      if (resMapaDinamico && resMapaDinamico.sucesso && Array.isArray(resMapaDinamico.dados)) {
        resMapaDinamico.dados.forEach(item => {
          const c = String(item.conta || "").replace(/\./g, "").trim();
          if (c) saldosMapa[c] = Number(item.saldoAtual) || 0;
        });
      }
    }

    // 4. Consolida todas as contas presentes em qualquer uma das duas bases
    const todasAsContas = Array.from(
      new Set([...Object.keys(consolidadoSiads), ...Object.keys(saldosMapa)])
    ).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

    let totalSiads = 0;
    let totalMapa = 0;
    let qtdConciliadas = 0;
    let qtdDivergentes = 0;

    const itens = todasAsContas.map(conta => {
      const blocoSiads = consolidadoSiads[conta] || { total: 0, porUg: {} };
      const saldoSiads = Math.round(blocoSiads.total * 100) / 100;
      const saldoMapa = Math.round((saldosMapa[conta] || 0) * 100) / 100;
      const diferenca = Math.round((saldoSiads - saldoMapa) * 100) / 100;
      const conciliado = Math.abs(diferenca) < 0.01;

      totalSiads += saldoSiads;
      totalMapa += saldoMapa;
      if (conciliado) qtdConciliadas++;
      else qtdDivergentes++;

      const detalhesUg = Object.keys(blocoSiads.porUg)
        .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
        .map(codUg => ({
          ug: codUg,
          sigla: mapaUgsCadastradas[codUg]?.sigla || "",
          descricao: mapaUgsCadastradas[codUg]?.descricao || "",
          valor: Math.round(blocoSiads.porUg[codUg] * 100) / 100
        }));

      return {
        conta: conta,
        saldoSiads: saldoSiads,
        saldoMapa: saldoMapa,
        diferenca: diferenca,
        conciliado: conciliado,
        detalhesUg: detalhesUg
      };
    });

    totalSiads = Math.round(totalSiads * 100) / 100;
    totalMapa = Math.round(totalMapa * 100) / 100;
    const totalDiferenca = Math.round((totalSiads - totalMapa) * 100) / 100;

    return {
      sucesso: true,
      referencia: refNormalizada,
      mapaSalvo: mapaSalvo,
      ugsImportadas: ugsEncontradasSet.size,
      totalUgsCadastradas: totalUgsCadastradas,
      resumo: {
        totalSiads: totalSiads,
        totalMapa: totalMapa,
        totalDiferenca: totalDiferenca,
        qtdConciliadas: qtdConciliadas,
        qtdDivergentes: qtdDivergentes
      },
      itens: itens
    };
  } catch (e) {
    console.error("Erro em gerarConciliacaoRmbSiadsMapa:", e);
    return {
      sucesso: false,
      message: "Erro ao gerar conciliação: " + e.message
    };
  }
}

function normalizarPeriodoConciliacao_(valor) {
  const s = String(valor || "").trim();
  if (!s) return "";
  if (/^\d{2}\/\d{4}$/.test(s)) return s;
  const iso = s.match(/^(\d{4})-(\d{2})/);
  if (iso) return `${iso[2]}/${iso[1]}`;
  return s;
}

function normalizarTextoConcil_(texto) {
  return String(texto || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toUpperCase();
}

function parseNumeroConcil_(val) {
  if (typeof val === "number") return isNaN(val) ? 0 : val;
  const str = String(val || "0").replace(/[R$\s]/g, "").trim();
  if (!str) return 0;
  if (str.includes(",") && str.includes(".")) {
    return parseFloat(str.replace(/\./g, "").replace(",", ".")) || 0;
  }
  if (str.includes(",")) {
    return parseFloat(str.replace(",", ".")) || 0;
  }
  return parseFloat(str) || 0;
}

/**
 * Consolida todas as UGs importadas na aba "RMB_UG" para o período informado ("MM/AAAA"),
 * somando por conta contábil: Saldo Inicial, Entradas, Saídas, Saldo Atual e Depreciação.
 */
function gerarSomatorioRmbSiads(referencia) {
  try {
    const refNormalizada = normalizarPeriodoConciliacao_(referencia);
    if (!refNormalizada) {
      throw new Error("Período de referência inválido. Informe no formato MM/AAAA.");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Mapeia as UGs cadastradas para exibir sigla/descrição e conferir cobertura
    const mapaUgsCadastradas = {};
    const abaUg = ss.getSheetByName("UG");
    if (abaUg && abaUg.getLastRow() > 1) {
      const dadosUg = abaUg.getRange(2, 1, abaUg.getLastRow() - 1, 3).getDisplayValues();
      for (let i = 0; i < dadosUg.length; i++) {
        const cod = String(dadosUg[i][0] || "").trim();
        if (!cod) continue;
        mapaUgsCadastradas[cod] = {
          descricao: String(dadosUg[i][1] || "").trim(),
          sigla: String(dadosUg[i][2] || "").trim()
        };
      }
    }
    const totalUgsCadastradas = Object.keys(mapaUgsCadastradas).length;

    // 2. Lê e agrupa os eventos da aba "RMB_UG" por Conta Contábil e por UG
    const mapaContas = {};
    const ugsEncontradasSet = new Set();
    const abaRmbUg = ss.getSheetByName("RMB_UG");

    const criarBlocoZerado = () => ({
      saldoInicial: 0,
      entOrcamentaria: 0,
      entExtra: 0,
      entAltConta: 0,
      entradas: 0,
      saidaNormal: 0,
      saidaAltConta: 0,
      saidas: 0,
      saldoAtual: 0,
      depreciacaoMes: 0,
      depreciacaoAcumulada: 0
    });

    if (abaRmbUg && abaRmbUg.getLastRow() > 1) {
      const ultLinha = abaRmbUg.getLastRow();
      const rangeRmb = abaRmbUg.getRange(2, 1, ultLinha - 1, 7);
      const textoRmb = rangeRmb.getDisplayValues();
      const valoresRmb = rangeRmb.getValues();

      for (let i = 0; i < textoRmb.length; i++) {
        const refLinha = normalizarPeriodoConciliacao_(textoRmb[i][0]);
        if (refLinha !== refNormalizada) continue;

        const ug = String(textoRmb[i][1] || "").trim();
        const conta = String(textoRmb[i][2] || "").replace(/\./g, "").trim();
        const contaDep = String(textoRmb[i][3] || "").replace(/\./g, "").trim();
        const evento = normalizarTextoConcil_(textoRmb[i][4]);

        if (!conta || !evento) continue;

        const valorLancado = parseNumeroConcil_(valoresRmb[i][5]);
        const valorDepreciado = parseNumeroConcil_(valoresRmb[i][6]);

        if (ug) ugsEncontradasSet.add(ug);

        if (!mapaContas[conta]) {
          mapaContas[conta] = {
            conta: conta,
            contaDepreciacao: contaDep,
            ...criarBlocoZerado(),
            porUg: {}
          };
        }
        if (!mapaContas[conta].contaDepreciacao && contaDep) {
          mapaContas[conta].contaDepreciacao = contaDep;
        }

        if (ug && !mapaContas[conta].porUg[ug]) {
          mapaContas[conta].porUg[ug] = criarBlocoZerado();
        }

        const alvoConta = mapaContas[conta];
        const alvoUg = ug ? mapaContas[conta].porUg[ug] : null;

        const acumular = (campo, valor) => {
          alvoConta[campo] += valor;
          if (alvoUg) alvoUg[campo] += valor;
        };

        if (evento === "SALDO ANTERIOR") {
          acumular("saldoInicial", valorLancado);
        } else if (evento === "ENTRADA ORCAMENTARIA") {
          acumular("entOrcamentaria", valorLancado);
          acumular("entradas", valorLancado);
        } else if (evento === "ENTRADA EXTRA ORCAMENTARIA") {
          acumular("entExtra", valorLancado);
          acumular("entradas", valorLancado);
        } else if (evento === "ENTRADA ALTERACAO DE CONTA") {
          acumular("entAltConta", valorLancado);
          acumular("entradas", valorLancado);
        } else if (evento === "SAIDA") {
          acumular("saidaNormal", valorLancado);
          acumular("saidas", valorLancado);
        } else if (evento === "SAIDA ALTERACAO DE CONTA") {
          acumular("saidaAltConta", valorLancado);
          acumular("saidas", valorLancado);
        } else if (evento === "DEPRECIACAO") {
          // No RMB do SIADS, a depreciação do mês vem na coluna de depreciação (ou lançada)
          const depLinha = valorDepreciado !== 0 ? valorDepreciado : valorLancado;
          acumular("depreciacaoMes", depLinha);
        } else if (evento === "SALDO ATUAL") {
          acumular("saldoAtual", valorLancado);
          acumular("depreciacaoAcumulada", valorDepreciado);
        }
      }
    }

    const arred = (n) => Math.round((Number(n) || 0) * 100) / 100;

    const resumo = criarBlocoZerado();
    const contasOrdenadas = Object.keys(mapaContas).sort((a, b) =>
      a.localeCompare(b, undefined, { numeric: true })
    );

    const itens = contasOrdenadas.map(conta => {
      const c = mapaContas[conta];

      const itemFormatado = {
        conta: c.conta,
        contaDepreciacao: c.contaDepreciacao,
        saldoInicial: arred(c.saldoInicial),
        entOrcamentaria: arred(c.entOrcamentaria),
        entExtra: arred(c.entExtra),
        entAltConta: arred(c.entAltConta),
        entradas: arred(c.entradas),
        saidaNormal: arred(c.saidaNormal),
        saidaAltConta: arred(c.saidaAltConta),
        saidas: arred(c.saidas),
        saldoAtual: arred(c.saldoAtual),
        depreciacaoMes: arred(c.depreciacaoMes),
        depreciacaoAcumulada: arred(c.depreciacaoAcumulada),
        detalhesUg: Object.keys(c.porUg)
          .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
          .map(codUg => {
            const u = c.porUg[codUg];
            return {
              ug: codUg,
              sigla: mapaUgsCadastradas[codUg]?.sigla || "",
              descricao: mapaUgsCadastradas[codUg]?.descricao || "",
              saldoInicial: arred(u.saldoInicial),
              entradas: arred(u.entradas),
              saidas: arred(u.saidas),
              saldoAtual: arred(u.saldoAtual),
              depreciacaoMes: arred(u.depreciacaoMes),
              depreciacaoAcumulada: arred(u.depreciacaoAcumulada)
            };
          })
      };

      Object.keys(resumo).forEach(k => {
        resumo[k] = arred(resumo[k] + itemFormatado[k]);
      });

      return itemFormatado;
    });

    return {
      sucesso: true,
      referencia: refNormalizada,
      ugsImportadas: ugsEncontradasSet.size,
      totalUgsCadastradas: totalUgsCadastradas,
      resumo: resumo,
      itens: itens
    };
  } catch (e) {
    console.error("Erro em gerarSomatorioRmbSiads:", e);
    return {
      sucesso: false,
      message: "Erro ao consolidar o RMB SIADS: " + e.message
    };
  }
}