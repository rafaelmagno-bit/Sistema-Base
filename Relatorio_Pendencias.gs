/**
 * =========================================================================
 * 🚨 PAINEL DE PENDÊNCIAS DE FECHAMENTO (SEM NL / SEM TOMBO)
 * Lê as abas: ENTRADA, DOCUMENTO_MOVIMENTO e UG
 * =========================================================================
 */

function obterPendenciasFechamento(filtros) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const hoje = new Date();
    hoje.setHours(23, 59, 59, 999);

    const anoFiltro = filtros && filtros.ano ? String(filtros.ano).trim() : "TODOS";
    const mesFiltro = filtros && filtros.mes ? String(filtros.mes).trim() : "TODOS";
    const ugFiltro  = filtros && filtros.ug  ? String(filtros.ug).trim()  : "TODAS";

    // ---------------------------------------------------------------------
    // 1. DICIONÁRIO DE UGs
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
        dicioUg[cod] = sigla ? `${cod} - ${sigla}` : `${cod} - ${desc.substring(0, 26)}`;
        listaUgs.push({
          codigo: cod,
          label: sigla ? `${cod} - ${sigla} (${desc})` : `${cod} - ${desc}`
        });
      }
      listaUgs.sort((a, b) => a.label.localeCompare(b.label));
    }

    const formatarUg = (cod) => {
      const c = String(cod || "").replace(/\s+/g, "").trim();
      if (!c) return "-";
      return dicioUg[c] || c;
    };

    const parseData = (raw) => {
      if (!raw) return null;
      if (raw instanceof Date && !isNaN(raw.getTime())) return raw;
      const s = String(raw).trim();
      const mBr = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
      if (mBr) return new Date(Number(mBr[3]), Number(mBr[2]) - 1, Number(mBr[1]), 12, 0, 0);
      const mIso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (mIso) return new Date(Number(mIso[1]), Number(mIso[2]) - 1, Number(mIso[3]), 12, 0, 0);
      const d = new Date(s);
      return isNaN(d.getTime()) ? null : d;
    };

    const parseValor = (val) => {
      if (typeof val === "number") return isNaN(val) ? 0 : val;
      if (!val) return 0;
      let s = String(val).replace(/R\$/g, "").replace(/\s/g, "").trim();
      if (!s) return 0;
      if (s.includes(",") && s.includes(".")) s = s.replace(/\./g, "").replace(",", ".");
      else if (s.includes(",")) s = s.replace(",", ".");
      const n = parseFloat(s);
      return isNaN(n) ? 0 : n;
    };

    const calcularDiasAberto = (dataRef) => {
      if (!dataRef) return 0;
      const diffMs = hoje.getTime() - dataRef.getTime();
      return Math.max(0, Math.floor(diffMs / (1000 * 60 * 60 * 24)));
    };

    const passaFiltroData = (dataRef) => {
      if (anoFiltro === "TODOS" && mesFiltro === "TODOS") return true;
      if (!dataRef) return false;
      if (anoFiltro !== "TODOS" && String(dataRef.getFullYear()) !== anoFiltro) return false;
      if (mesFiltro !== "TODOS" && String(dataRef.getMonth() + 1).padStart(2, "0") !== mesFiltro) return false;
      return true;
    };

    // ---------------------------------------------------------------------
    // 2. VARREDURA DA ABA ENTRADA (SEM TOMBO / SEM NL)
    // Colunas: AE (30) = TOMBAMENTO | AF (31) = NL | AG (32) = STATUS
    // ---------------------------------------------------------------------
    const abaEntrada = ss.getSheetByName("ENTRADA");
    const agrupadoEntrada = {};

    if (abaEntrada && abaEntrada.getLastRow() > 1) {
      const rangeEnt = abaEntrada.getDataRange();
      const dadosEnt = rangeEnt.getValues();
      const textoEnt = rangeEnt.getDisplayValues();

      for (let i = 1; i < dadosEnt.length; i++) {
        const r = dadosEnt[i];
        const rTxt = textoEnt[i];

        const seq = String(rTxt[COL.SEQUENCIAL] || "").trim();
        if (!seq || seq.toUpperCase().includes("SEQUENCIAL")) continue;

        // Ignora registros anulados (Coluna AG / índice 32)
        const status = String(r[32] || "ATIVO").trim().toUpperCase();
        if (status.startsWith("ANULAD")) continue;

        const dataReg = parseData(r[COL.DATA_REGISTRO]);
        if (!passaFiltroData(dataReg)) continue;

        const ugCod = String(rTxt[COL.UG] || "").replace(/\s+/g, "").trim();
        if (ugFiltro !== "TODAS" && ugCod !== ugFiltro) continue;

        const tombo = String(rTxt[30] || "").trim();
        const nl    = String(rTxt[31] || "").trim();
        const valor = parseValor(r[COL.TOTAL_ITEM_COM_FRETE]);
        const qtd   = parseInt(r[COL.QUANTIDADE], 10) || 1;
        const nf    = String(rTxt[COL.NF_NUMERO] || "").trim();

        if (!agrupadoEntrada[seq]) {
          agrupadoEntrada[seq] = {
            sequencial: seq,
            dataRegistro: dataReg ? Utilities.formatDate(dataReg, tz, "dd/MM/yyyy") : "-",
            diasAberto: calcularDiasAberto(dataReg),
            usuario: String(rTxt[COL.USUARIO] || "-").trim(),
            tipo: String(rTxt[COL.TIPO] || "-").trim(),
            processo: String(rTxt[COL.PROCESSO] || "-").trim(),
            ugCodigo: ugCod,
            ugNome: formatarUg(ugCod),
            nfs: new Set(),
            totalItensLinhas: 0,
            itensSemTombo: 0,
            itensSemNL: 0,
            qtdBens: 0,
            valorTotal: 0,
            valorSemNL: 0
          };
        }

        const item = agrupadoEntrada[seq];
        item.totalItensLinhas += 1;
        item.qtdBens += qtd;
        item.valorTotal += valor;
        if (nf) item.nfs.add(nf);

        if (!tombo || tombo === "-") {
          item.itensSemTombo += 1;
        }
        if (!nl || nl === "-") {
          item.itensSemNL += 1;
          item.valorSemNL += valor;
        }
      }
    }

    const pendenciasEntrada = [];
    let qtdEntradasSemTombo = 0;
    let qtdEntradasSemNL = 0;
    let valorPendenteNLEntrada = 0;

    Object.values(agrupadoEntrada).forEach(e => {
      const faltaTombo = e.itensSemTombo > 0;
      const faltaNL    = e.itensSemNL > 0;
      if (!faltaTombo && !faltaNL) return;

      if (faltaTombo) qtdEntradasSemTombo++;
      if (faltaNL) {
        qtdEntradasSemNL++;
        valorPendenteNLEntrada += e.valorSemNL;
      }

      pendenciasEntrada.push({
        sequencial: e.sequencial,
        dataRegistro: e.dataRegistro,
        diasAberto: e.diasAberto,
        usuario: e.usuario,
        tipo: e.tipo,
        processo: e.processo,
        ugCodigo: e.ugCodigo,
        ugNome: e.ugNome,
        nfs: Array.from(e.nfs).join(", ") || "-",
        totalItensLinhas: e.totalItensLinhas,
        itensSemTombo: e.itensSemTombo,
        itensSemNL: e.itensSemNL,
        qtdBens: e.qtdBens,
        valorTotal: e.valorTotal,
        faltaTombo: faltaTombo,
        faltaNL: faltaNL
      });
    });

    // Ordena das mais antigas (mais dias em aberto) para as mais recentes
    pendenciasEntrada.sort((a, b) => b.diasAberto - a.diasAberto);

    // ---------------------------------------------------------------------
    // 3. VARREDURA DA ABA DOCUMENTO_MOVIMENTO (TRANSFERÊNCIAS ENTRE UGs SEM NL)
    // Coluna C (2) = TIPO SIADS | M (12) = DATA | N (13) = NL SAÍDA | Q (16) = NL ENTRADA
    // ---------------------------------------------------------------------
    const abaMov = ss.getSheetByName("DOCUMENTO_MOVIMENTO");
    const pendenciasMovimento = [];

    if (abaMov && abaMov.getLastRow() > 1) {
      const dadosMov = abaMov.getDataRange().getValues();

      for (let i = 1; i < dadosMov.length; i++) {
        const r = dadosMov[i];
        const seq = String(r[0] || "").trim();
        if (!seq) continue;

        let tipoSiads = String(r[2] || "").trim().toUpperCase();
        tipoSiads = tipoSiads
          .replace(/[ÁÀÂÃ]/g, "A")
          .replace(/[ÉÈÊ]/g, "E")
          .replace(/[ÍÌÎ]/g, "I")
          .replace(/[ÓÒÔÕ]/g, "O")
          .replace(/[ÚÙÛ]/g, "U");

        if (tipoSiads.indexOf("TRANSFERENCIA ENTRE UG") === -1) continue;

        const dataMov = parseData(r[12]);
        if (!passaFiltroData(dataMov)) continue;

        const ugOrigem  = String(r[6] || "").replace(/\s+/g, "").trim();
        const ugDestino = String(r[7] || "").replace(/\s+/g, "").trim();
        if (ugFiltro !== "TODAS" && ugOrigem !== ugFiltro && ugDestino !== ugFiltro) continue;

        const nlSaida   = String(r[13] || "").trim();
        const nlEntrada = String(r[16] || "").trim();

        const faltaNLSaida   = !nlSaida || nlSaida === "-";
        const faltaNLEntrada = !nlEntrada || nlEntrada === "-";

        if (!faltaNLSaida && !faltaNLEntrada) continue;

        let qtdBens = parseInt(r[4], 10);
        if (isNaN(qtdBens) || qtdBens <= 0) {
          const tombosTxt = String(r[5] || "").trim();
          qtdBens = tombosTxt ? tombosTxt.split(";").map(t => t.trim()).filter(Boolean).length : 0;
        }

        pendenciasMovimento.push({
          sequencial: seq,
          dataMov: dataMov ? Utilities.formatDate(dataMov, tz, "dd/MM/yyyy") : "-",
          mesMov: dataMov ? String(dataMov.getMonth() + 1).padStart(2, "0") : "",
          anoMov: dataMov ? String(dataMov.getFullYear()) : "",
          diasAberto: calcularDiasAberto(dataMov),
          usuario: String(r[11] || "").trim() || "Não informado",
          processo: String(r[3] || "-").trim(),
          ugOrigemCodigo: ugOrigem,
          ugOrigemNome: formatarUg(ugOrigem),
          ugDestinoCodigo: ugDestino,
          ugDestinoNome: formatarUg(ugDestino),
          qtdBens: qtdBens,
          faltaNLSaida: faltaNLSaida,
          faltaNLEntrada: faltaNLEntrada
        });
      }
    }

    pendenciasMovimento.sort((a, b) => b.diasAberto - a.diasAberto);

    // ---------------------------------------------------------------------
    // 4. RETORNO CONSOLIDADO
    // ---------------------------------------------------------------------
    return {
      sucesso: true,
      listaUgs: listaUgs,
      kpis: {
        totalPendenciasGeral: pendenciasEntrada.length + pendenciasMovimento.length,
        entradasSemTombo: qtdEntradasSemTombo,
        entradasSemNL: qtdEntradasSemNL,
        movimentosSemNL: pendenciasMovimento.length,
        valorPendenteNLEntrada: valorPendenteNLEntrada
      },
      pendenciasEntrada: pendenciasEntrada,
      pendenciasMovimento: pendenciasMovimento
    };
  } catch (e) {
    return { sucesso: false, message: "Erro ao apurar pendências: " + e.message };
  }
}