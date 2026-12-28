// =============================
// 🧰 UTILITÁRIOS
// =============================

function getSpreadsheet() {
  return SpreadsheetApp.openById(CONFIG.ID_PLANILHA);
}

function getAba(nome) {
  return getSpreadsheet().getSheetByName(nome);
}

function formatarData(data) {
  return Utilities.formatDate(
    new Date(data),
    Session.getScriptTimeZone(),
    "dd/MM/yyyy"
  );
}

function getUsuario() {
  let email = "";

  try {
    email = Session.getActiveUser().getEmail();
  } catch (e) {}

  if (!email) {
    try {
      email = Session.getEffectiveUser().getEmail();
    } catch (e) {}
  }

  return email || "Usuário não identificado";
}

// ============================================================================
// 📚 DICIONÁRIO OFICIAL DE CONTAS CONTÁBEIS (PCASP - BENS MÓVEIS E SOFTWARES)
// ============================================================================
const DICIONARIO_CONTAS_PCASP = {
  "123100000": "BENS MÓVEIS",
  "123110000": "BENS MÓVEIS - CONSOLIDAÇÃO",
  "123110100": "MÁQUINAS, APARELHOS, EQUIPAMENTOS E FERRAMENTAS",
  "123110101": "APARELHOS DE MEDIÇÃO E ORIENTAÇÃO",
  "123110102": "APARELHOS E EQUIPAMENTOS DE COMUNICAÇÃO",
  "123110103": "APARELHOS, EQUIPAMENTOS E UTENSÍLIOS MÉDICOS, ODONTOLÓGICOS, LABORATORIAIS E HOSPITALARES",
  "123110104": "APARELHOS E EQUIPAMENTOS PARA ESPORTES E DIVERSÕES",
  "123110105": "EQUIPAMENTO DE PROTEÇÃO, SEGURANÇA E SOCORRO",
  "123110106": "MÁQUINAS E EQUIPAMENTOS INDUSTRIAIS",
  "123110107": "MÁQUINAS E EQUIPAMENTOS ENERGÉTICOS",
  "123110108": "MÁQUINAS E EQUIPAMENTOS GRÁFICOS",
  "123110109": "MÁQUINAS, FERRAMENTAS E UTENSÍLIOS DE OFICINA",
  "123110110": "EQUIPAMENTOS DE MONTARIA",
  "123110111": "EQUIPAMENTOS E MATERIAL SIGILOSO E RESERVADO",
  "123110112": "EQUIPAMENTOS, PEÇAS E ACESSÓRIOS PARA AUTOMÓVEIS",
  "123110113": "EQUIPAMENTOS, PEÇAS E ACESSÓRIOS MARÍTIMOS",
  "123110114": "EQUIPAMENTOS, PEÇAS E ACESSÓRIOS AERONÁUTICOS",
  "123110115": "EQUIPAMENTOS, PEÇAS E ACESSÓRIOS DE PROTEÇÃO AO VOO",
  "123110116": "EQUIPAMENTOS DE MERGULHO E SALVAMENTO",
  "123110117": "EQUIPAMENTOS DE MANOBRAS E PATRULHAMENTO",
  "123110118": "EQUIPAMENTOS DE PROTEÇÃO E VIGILÂNCIA AMBIENTAL",
  "123110119": "MÁQUINAS, EQUIPAMENTOS E UTENSÍLIOS AGROPECUÁRIOS",
  "123110120": "MÁQUINAS, EQUIPAMENTOS E UTENSÍLIOS RODOVIÁRIOS",
  "123110121": "EQUIPAMENTOS HIDRÁULICOS E ELÉTRICOS",
  "123110125": "MÁQUINAS, UTENSÍLIOS E EQUIPAMENTOS DIVERSOS",
  "123110199": "OUTRAS MÁQUINAS, APARELHOS, EQUIPAMENTOS E FERRAMENTAS",
  "123110200": "BENS DE INFORMÁTICA",
  "123110201": "EQUIPAMENTOS DE PROCESSAMENTO DE DADOS",
  "123110202": "EQUIPAMENTOS DE TECNOLOGIA DA INFORMAÇÃO",
  "123110300": "MÓVEIS E UTENSÍLIOS",
  "123110301": "APARELHOS E UTENSÍLIOS DOMÉSTICOS",
  "123110302": "MÁQUINAS E UTENSÍLIOS DE ESCRITÓRIO",
  "123110303": "MOBILIÁRIO EM GERAL",
  "123110304": "UTENSÍLIOS EM GERAL",
  "123110400": "MATERIAIS CULTURAIS, EDUCACIONAIS E DE COMUNICAÇÃO",
  "123110401": "BANDEIRAS, FLÂMULAS E INSÍGNIAS",
  "123110402": "COLEÇÕES E MATERIAIS BIBLIOGRÁFICOS",
  "123110403": "DISCOTECAS E FILMOTECAS",
  "123110404": "INSTRUMENTOS MUSICAIS E ARTÍSTICOS",
  "123110405": "EQUIPAMENTOS PARA ÁUDIO, VÍDEO E FOTO",
  "123110406": "OBRAS DE ARTE E PEÇAS PARA EXPOSIÇÃO",
  "123110499": "OUTROS MATERIAIS CULTURAIS, EDUCACIONAIS E DE COMUNICAÇÃO",
  "123110500": "VEÍCULOS",
  "123110501": "VEÍCULOS EM GERAL",
  "123110502": "VEÍCULOS FERROVIÁRIOS",
  "123110503": "VEÍCULOS DE TRAÇÃO MECÂNICA",
  "123110504": "CARROS DE COMBATE",
  "123110505": "AERONAVES",
  "123110506": "EMBARCAÇÕES",
  "123110600": "PEÇAS E CONJUNTOS DE REPOSIÇÃO",
  "123110700": "BENS MÓVEIS EM ANDAMENTO",
  "123110701": "BENS MÓVEIS EM ELABORAÇÃO",
  "123110702": "IMPORTAÇÕES EM ANDAMENTO",
  "123110704": "ALMOXARIFADO DE MATERIAIS A SEREM APLICADOS EM BENS EM ANDAMENTO",
  "123110800": "BENS MÓVEIS EM ALMOXARIFADO",
  "123110801": "ESTOQUE INTERNO",
  "123110803": "BENS MÓVEIS A REPARAR",
  "123110805": "BENS MÓVEIS INSERVÍVEIS",
  "123110900": "ARMAMENTOS",
  "123111000": "SEMOVENTES",
  "123111100": "BENS MÓVEIS - ATIVOS DE CONCESSÃO",
  "123119900": "DEMAIS BENS MÓVEIS",
  "123119901": "BENS MÓVEIS A ALIENAR",
  "123119902": "BENS EM PODER DE OUTRA UNIDADE OU TERCEIROS",
  "123119908": "BENS MÓVEIS A CLASSIFICAR",
  "123119909": "PEÇAS NÃO INCORPORÁVEIS A IMÓVEIS",
  "123119999": "OUTROS BENS MÓVEIS",
  "124110100": "SOFTWARES"
};

/**
 * Normaliza qualquer variação de conta contábil (ex.: "01.01", "0101", "101",
 * "1.2.3.1.1.01.25", "123119909" ou "1.2.4.1.1.01.00") para o padrão completo.
 */
function resolverContaContabilPCASP_(valorBruto) {
  const original = String(valorBruto || "").trim();
  if (!original) {
    return { codigo: "", formatada: "", descricao: "", rotulo: "" };
  }

  const parteCodigo = original.split(/\s*[-–]\s*/)[0];
  let digitos = parteCodigo.replace(/\D/g, "");

  // Caso a planilha tenha removido o zero à esquerda (ex.: "01.01" virou "1.01" -> "101")
  if (digitos.length === 3) {
    digitos = "0" + digitos;
  }

  // Caso tenha apenas os 4 dígitos finais (ex.: "0125", "9909") ou 8 dígitos sem o "1" inicial
  if (digitos.length === 4) {
    digitos = "12311" + digitos;
  } else if (digitos.length === 8 && /^(231[01]|2411)/.test(digitos)) {
    digitos = "1" + digitos;
  }

  // Suporta contas PCASP de 9 dígitos dos grupos 1.2.3.1.x (Móveis) e 1.2.4.1.x (Softwares/Intangíveis)
  if (/^12[34]1\d{5}$/.test(digitos)) {
    const formatada = `${digitos[0]}.${digitos[1]}.${digitos[2]}.${digitos[3]}.${digitos[4]}.${digitos.slice(5, 7)}.${digitos.slice(7, 9)}`;
    const descricao = DICIONARIO_CONTAS_PCASP[digitos] || "CONTA NÃO CATALOGADA";
    return {
      codigo: digitos,
      formatada: formatada,
      descricao: descricao,
      rotulo: `${formatada} - ${descricao}`
    };
  }

  return {
    codigo: digitos || original,
    formatada: original,
    descricao: DICIONARIO_CONTAS_PCASP[digitos] || "",
    rotulo: original
  };
}