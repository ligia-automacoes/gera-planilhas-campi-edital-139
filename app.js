/**
 * Script único que converte (se necessário) o arquivo Relatorio.xls,
 * lê a aba Planilha1 e gera uma planilha por campus conforme especificado.
 *
 * Requer: Servicos Avancados -> Drive API ativado (Drive).
 */
function geraPlanilhasEdital139() {
  const folderId = " "; // sua pasta
  const fileName = "Relatorio.xlsx";
  const sheetNameToRead = "Planilha1";
  const folder = DriveApp.getFolderById(folderId);

  // Procurar arquivo
  const files = folder.getFilesByName(fileName);
  if (!files.hasNext()) throw new Error("Arquivo '" + fileName + "' não encontrado na pasta " + folderId);
  const file = files.next();
  const originalFileId = file.getId();
  const originalMime = file.getMimeType();

  // Se for Excel, converte para Google Sheets usando Drive Advanced Service
  let sheetFileId = originalFileId;
  let createdTempCopy = false;
  if (originalMime !== "application/vnd.google-apps.spreadsheet") {
    const resource = {
      title: file.getName() + " (convertido para GoogleSheets)",
      mimeType: "application/vnd.google-apps.spreadsheet"
    };
    const copied = Drive.Files.copy(resource, originalFileId); // requer Drive Advanced Service
    sheetFileId = copied.id;
    createdTempCopy = true;
  }

  // Abrir a planilha (agora com certeza é Google Sheet)
  const ss = SpreadsheetApp.openById(sheetFileId);
  const dataSheet = ss.getSheetByName(sheetNameToRead);
  if (!dataSheet) {
    if (createdTempCopy) DriveApp.getFileById(sheetFileId).setTrashed(true);
    throw new Error("Aba '" + sheetNameToRead + "' não encontrada na planilha.");
  }

  const values = dataSheet.getDataRange().getValues();
  if (values.length < 2) {
    if (createdTempCopy) DriveApp.getFileById(sheetFileId).setTrashed(true);
    throw new Error("A planilha não contém dados suficientes (somente cabeçalho?).");
  }

  // Cabeçalho (normalizar: trim + uppercase)
  const header = values[0].map(h => (h === null || h === undefined) ? "" : String(h).trim());

  // Função utilitária para localizar coluna por várias variações possíveis
  function findCol(possibleNames) {
    for (let i = 0; i < header.length; i++) {
      const h = header[i].replace(/\s+/g, " ").trim();
      for (let name of possibleNames) {
        if (h.localeCompare(name, undefined, { sensitivity: 'accent' }) === 0) return i;
        // comparar sem diferenciar maiúsc/minúsc e espaços
        if (h.toLowerCase() === name.toLowerCase()) return i;
      }
    }
    return -1;
  }

  // Coluna NOME – corrigido para não confundir com MATRÍCULA
  const colNome = findCol(["NOME", "Nome", "nome"]);
  if (colNome === -1) {
    throw new Error("Coluna 'NOME' não encontrada. Verifique se há espaços extras ou diferenças de acentuação.");
  }

  // Mapear outras colunas (adapte se necessário)
  const colCursoCampus = findCol(["CURSO CAMPUS", "CURSO_CAMPUS", "Curso Campus", "curso campus"]);
  const colPolo = findCol(["POLO", "Polo", "POLO "]);
  const colRG = findCol(["RG"]);
  const colCPF = findCol(["CPF"]);
  const colBancoCodigo = findCol(["GET DADOS BANCARIOS CODIGO BANCO", "GET DADOS BANCARIOS CODIGO BANCO "]);
  const colBancoNome = findCol(["GET DADOS BANCARIOS", "GET DADOS BANCARIOS "]);
  const colAgencia = findCol(["GET DADOS BANCARIOS NUMERO AGENCIA", "GET DADOS BANCARIOS NUMERO AGENCIA "]);
  const colConta = findCol(["GET DADOS BANCARIOS NUMERO CONTA", "GET DADOS BANCARIOS NUMERO CONTA "]);
  const colTipoConta = findCol(["GET DADOS BANCARIOS TIPO CONTA", "GET DADOS BANCARIOS TIPO CONTA "]);
  const colValorCodigo = findCol(["GET TIPO DEFERIMENTO INCRICOES AE", "GET TIPO DEFERIMENTO INCRICOES AE "]);

  // Verificar colunas essenciais
  const missing = [];
  if (colNome === -1) missing.push("NOME");
  if (colPolo === -1) missing.push("POLO");
  if (colCPF === -1) missing.push("CPF");
  if (colBancoCodigo === -1 && colBancoNome === -1) missing.push("GET DADOS BANCARIOS CODIGO BANCO or GET DADOS BANCARIOS");
  if (colAgencia === -1) missing.push("GET DADOS BANCARIOS NUMERO AGENCIA");
  if (colConta === -1) missing.push("GET DADOS BANCARIOS NUMERO CONTA");
  if (colTipoConta === -1) missing.push("GET DADOS BANCARIOS TIPO CONTA");
  if (colValorCodigo === -1) missing.push("GET TIPO DEFERIMENTO INCRICOES AE");

  if (missing.length > 0) {
    if (createdTempCopy) DriveApp.getFileById(sheetFileId).setTrashed(true);
    throw new Error("Colunas obrigatórias não encontradas: " + missing.join(", "));
  }

  // Tabela de conversão de códigos para valores
  const mapaValores = { "A1":100, "A2":200, "A3":350, "A4":600, "A5":450 };

  // Configurações dos campi
  const campusConfig = [
    { nome: "Campus Carmo de Minas", filtros: ["Presencial CDM"], extraCurso: false },
    { nome: "Campus Três Corações", filtros: ["PRESENCIAL - TCO"], extraCurso: false },
    { nome: "Campus Inconfidentes", filtros: ["IFS - Inconfidentes", "Presencial IFS - Fazenda", "Presencial IFS - Praça"], extraCurso: false },
    { nome: "Campus Machado", filtros: ["MCH - Presencial", "Lavras - MCH - Presencial"], extraCurso: false },
    { nome: "Campus Pouso Alegre", filtros: ["POA - Presencial"], extraCurso: false },
    { nome: "Campus Poços de Caldas", filtros: ["Presencial PCS"], extraCurso: false },
    { nome: "Campus Passos", filtros: ["Presencial PAS"], extraCurso: true },
    { nome: "Campus Muzambinho", filtros: ["MUZ - Presencial Canaã", "MUZ - Presencial Fazenda"], extraCurso: true }
  ];

  // Função para normalizar valor de POLO (trim)
  function normalize(val) {
    return (val === null || val === undefined) ? "" : String(val).trim();
  }

  // Para cada campus, filtrar e criar a planilha
  campusConfig.forEach(cfg => {
    const rows = [];
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const poloVal = normalize(row[colPolo]);
      // comparar com qualquer filtro (exato), mas tolerante a espaços
      const match = cfg.filtros.some(f => poloVal === f);
      if (match) {
        const nome = row[colNome];
        const cpf = row[colCPF];
        const cursoCampusVal = (colCursoCampus !== -1) ? row[colCursoCampus] : "";
        // Preferir código de banco se existir, senão usar campo banco nome
        const banco = (colBancoCodigo !== -1) ? row[colBancoCodigo] : (colBancoNome !== -1 ? row[colBancoNome] : "");
        const agencia = row[colAgencia];
        const conta = row[colConta];
        const tipoConta = row[colTipoConta];
        const codigoValor = normalize(row[colValorCodigo]).toUpperCase();
        const valor = mapaValores[codigoValor] || 0;
        // Montar linha conforme se precisa da coluna CURSO extra
        if (cfg.extraCurso) {
          // Ordem desejada: NOME, CPF, CURSO, BANCO, AGÊNCIA, CONTA, TIPO CONTA, VALOR
          rows.push([nome, cpf, cursoCampusVal, banco, agencia, conta, tipoConta, valor]);
        } else {
          // NOME, CPF, BANCO, AGÊNCIA, CONTA, TIPO CONTA, VALOR
          rows.push([nome, cpf, banco, agencia, conta, tipoConta, valor]);
        }
      }
    }

    // Se não houve linhas, pular criação de planilha para este campus
    if (rows.length === 0) return;

    // Criar nova planilha
    const newTitle = `${cfg.nome} - Edital 139/2025 -`;
    const newSS = SpreadsheetApp.create(newTitle);
    const newSh = newSS.getActiveSheet();

    // Textos fixos em A2, A3, A4
    newSh.getRange("A2").setValue("Edital 139/2025 -");
    newSh.getRange("A3").setValue("Quantidade de auxílios pagos:");
    newSh.getRange("A4").setValue("Valor total de auxílios pagos: R$");

    // Cabeçalhos (linha 6)
    const headerRow = cfg.extraCurso
      ? ["NOME", "CPF", "CURSO", "BANCO", "AGÊNCIA", "CONTA", "TIPO CONTA", "VALOR"]
      : ["NOME", "CPF", "BANCO", "AGÊNCIA", "CONTA", "TIPO CONTA", "VALOR"];
    newSh.getRange(6, 1, 1, headerRow.length).setValues([headerRow]);

    // Inserir dados a partir da linha 7
    newSh.getRange(7, 1, rows.length, rows[0].length).setValues(rows);

    // Calcular quantidade e soma
    const qtd = rows.length;
    let soma = 0;
    rows.forEach(r => { soma += Number(r[r.length - 1]) || 0; });

    // Preencher A3 e A4 (formatando soma com 2 casas e vírgula)
    newSh.getRange("A3").setValue("Quantidade de auxílios pagos: " + qtd);
    newSh.getRange("A4").setValue("Valor total de auxílios pagos: R$ " + soma.toFixed(2).replace(".", ","));

    // Formatar coluna VALOR como moeda pt-BR (assumindo VALOR é última coluna)
    const valorColIndex = headerRow.length; // número da coluna onde está VALOR
    newSh.getRange(7, valorColIndex, rows.length, 1).setNumberFormat('"R$"#,##0.00');

    // Mover planilha criada para a pasta desejada (por padrão create() coloca na raiz do Drive)
    const newFile = DriveApp.getFileById(newSS.getId());
    folder.addFile(newFile);
    DriveApp.getRootFolder().removeFile(newFile);
  });

  // Remover cópia temporária se criada
  if (createdTempCopy) {
    try {
      DriveApp.getFileById(sheetFileId).setTrashed(true);
    } catch (e) {
      Logger.log("Não foi possível remover o arquivo temporário convertido: " + e);
    }
  }

  Logger.log("Geracao concluida.");
}
