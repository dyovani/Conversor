let rowsData = [];
let workbookData = null;
let sheetHeaders = [];
let columnMapping = new Map();
let loadId = 0;
const BATCH_SIZE = 200;

const fileInput = document.getElementById("fileInput");
const sheetSelect = document.getElementById("sheetSelect");
const mappingSection = document.getElementById("mappingSection");
const mappingContainer = document.getElementById("columnMapping");
const previewSection = document.getElementById("previewSection");
const validationSummary = document.getElementById("validationSummary");
const previewTable = document.getElementById("dataPreview");
const previewFootnote = document.getElementById("previewFootnote");
const btnGenerate = document.getElementById("btnGenerate");
const btnUpsert = document.getElementById("btnUpsert");
const btnDownload = document.getElementById("btnDownload");
const themeToggle = document.getElementById("themeToggle");
const btnTogglePrefixSettings = document.getElementById("btnTogglePrefixSettings");
const prefixSettings = document.getElementById("prefixSettings");
const balancePrefixChar = document.getElementById("balancePrefixChar");
const balanceDigitsAfter = document.getElementById("balanceDigitsAfter");
const statusEl = document.getElementById("status");
const sqlOutput = document.getElementById("sqlOutput");

const productFieldNames = [
  "UNIDADE",
  "DESCRICAO",
  "PR_VENDA",
  "PRODUTO_PESADO",
  "ATIVO",
  "PREFIXO_BALANCA",
  "TIPO",
  "GRUPO",
  "NCM",
  "EMPRESA"
];

const productColumns = [
  "UNIDADE",
  "DESCRICAO",
  "PR VENDA",
  "PRODUTO PESADO",
  "ATIVO",
  "PREFIXO BALANCA",
  "TIPO",
  "GRUPO",
  "NCM",
  "EMPRESA"
];

const productFieldLabels = {
  "UNIDADE": "Unidade",
  "DESCRICAO": "Descrição",
  "PR VENDA": "Preço de venda",
  "PRODUTO PESADO": "Produto pesado",
  "ATIVO": "Ativo",
  "PREFIXO BALANCA": "Prefixo da balança",
  "TIPO": "Tipo",
  "GRUPO": "Grupo",
  "NCM": "NCM",
  "EMPRESA": "Empresa"
};

const productFieldAliases = {
  "UNIDADE": ["UNIDADE", "UN", "UND", "UNID", "UNIDADE MEDIDA"],
  "DESCRICAO": ["DESCRICAO", "DESCRICAO PRODUTO", "DESCRICAO DO PRODUTO", "NOME", "NOME PRODUTO", "NOME DO ITEM", "NOME ITEM", "PRODUTO"],
  "PR VENDA": ["PR VENDA", "PRECO", "PRECO VENDA", "PRECO DE VENDA", "VALOR VENDA", "VL VENDA"],
  "PRODUTO PESADO": ["PRODUTO PESADO", "PESADO", "PESAVEL"],
  "ATIVO": ["ATIVO", "STATUS", "SITUACAO"],
  "PREFIXO BALANCA": ["PREFIXO BALANCA", "PREFIXO", "CODIGO BALANCA", "COD BALANCA"],
  "TIPO": ["TIPO"],
  "GRUPO": ["GRUPO"],
  "NCM": ["NCM"],
  "EMPRESA": ["EMPRESA"]
};

function normalizeHeader(value) {
  return String(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toUpperCase()
    .replace(/_/g, " ")
    .replace(/\s+/g, " ");
}

function escapeSqlString(value) {
  if (value === null || value === undefined) return "NULL";
  const text = String(value).replace(/\r?\n/g, " ").trim();
  if (text === "") return "NULL";
  return `'${text.replace(/'/g, "''")}'`;
}

function getBalanceSettings() {
  const firstDigit = balancePrefixChar.value.trim();
  const digitsAfter = Number(balanceDigitsAfter.value);

  if (!/^\d$/.test(firstDigit)) {
    throw new Error("O dígito inicial do prefixo deve ser um único número de 0 a 9.");
  }
  if (!Number.isInteger(digitsAfter) || digitsAfter < 1 || digitsAfter > 12) {
    throw new Error("A quantidade de dígitos após o inicial deve ser um inteiro entre 1 e 12.");
  }

  return { firstDigit, digitsAfter };
}

function normalizeBalancePrefix(value, settings, rowNumber) {
  const text = String(value);
  if (!/^\d+$/.test(text) || text[0] !== settings.firstDigit) return text;

  const suffixLength = text.length - 1;
  if (suffixLength > settings.digitsAfter) {
    throw new Error(
      `Linha ${rowNumber}: PREFIXO_BALANCA "${text}" tem ${suffixLength} dígitos após ${settings.firstDigit}; o máximo configurado é ${settings.digitsAfter}.`
    );
  }

  return `${text[0]}${"0".repeat(settings.digitsAfter - suffixLength)}${text.slice(1)}`;
}

function getNumericValue(value, defaultValue, rowNumber, column, decimals) {
  if (value === null || value === undefined || String(value).trim() === "") {
    return defaultValue.toFixed(decimals);
  }

  let text = String(value).trim();
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(text)) {
    text = text.replace(/\./g, "").replace(",", ".");
  } else if (/^-?\d+,\d+$/.test(text)) {
    text = text.replace(",", ".");
  }

  const number = Number(text);
  if (!Number.isFinite(number) || (decimals === 0 && !Number.isSafeInteger(number))) {
    throw new Error(`Linha ${rowNumber}: valor inválido na coluna ${column} ("${value}").`);
  }

  return decimals > 0 ? number.toFixed(decimals) : String(number);
}

function getColumnValue(row, column) {
  const sourceColumn = columnMapping.get(normalizeHeader(column));
  return sourceColumn ? row[sourceColumn] : undefined;
}

function validateIdentifier(value, label) {
  if (!/^[A-Z][A-Z0-9_$]*$/.test(value)) {
    throw new Error(`${label} inválido. Use letras, números, "_" ou "$" e comece com uma letra.`);
  }
}

function wrapExecuteBlocks(blocks) {
  const scripts = blocks.map((sql) => sql.replace(/\nEND;$/, "\nEND^"));
  return `SET TERM ^ ;\n\n${scripts.join("\n\n")}\n\nSET TERM ; ^`;
}

function chunkRows(rows) {
  const chunks = [];
  for (let offset = 0; offset < rows.length; offset += BATCH_SIZE) {
    chunks.push({ rows: rows.slice(offset, offset + BATCH_SIZE), offset });
  }
  return chunks;
}

function getProductValues(row, rowNumber, balanceSettings) {
  const originalPrefix = getNumericValue(
    getColumnValue(row, "PREFIXO BALANCA"),
    0,
    rowNumber,
    "PREFIXO_BALANCA",
    0
  );
  const normalizedPrefix = normalizeBalancePrefix(originalPrefix, balanceSettings, rowNumber);

  return [
    escapeSqlString(getColumnValue(row, "UNIDADE")),
    escapeSqlString(getColumnValue(row, "DESCRICAO")),
    getNumericValue(getColumnValue(row, "PR VENDA"), 0, rowNumber, "PR_VENDA", 2),
    escapeSqlString(getColumnValue(row, "PRODUTO PESADO")),
    escapeSqlString(getColumnValue(row, "ATIVO")),
    normalizedPrefix,
    escapeSqlString(getColumnValue(row, "TIPO")),
    getNumericValue(getColumnValue(row, "GRUPO"), 0, rowNumber, "GRUPO", 0),
    getNumericValue(getColumnValue(row, "NCM"), 0, rowNumber, "NCM", 0),
    getNumericValue(getColumnValue(row, "EMPRESA"), 1, rowNumber, "EMPRESA", 0)
  ];
}

function clearGeneratedSql() {
  sqlOutput.value = "";
  btnDownload.disabled = true;
}

function renderColumnMappings() {
  mappingContainer.replaceChildren();

  for (const field of productColumns) {
    const label = document.createElement("label");
    const select = document.createElement("select");
    const emptyOption = document.createElement("option");
    emptyOption.value = "";
    emptyOption.textContent = "— Não mapear —";
    select.appendChild(emptyOption);

    for (const header of sheetHeaders) {
      const option = document.createElement("option");
      option.value = header;
      option.textContent = header;
      select.appendChild(option);
    }

    select.value = columnMapping.get(field) || "";
    select.addEventListener("change", () => {
      if (select.value) {
        columnMapping.set(field, select.value);
      } else {
        columnMapping.delete(field);
      }
      clearGeneratedSql();
      validateLoadedData();
    });

    const title = document.createElement("span");
    title.textContent = productFieldLabels[field];
    label.append(title, select);
    mappingContainer.appendChild(label);
  }
}

function renderDataPreview() {
  previewTable.replaceChildren();
  const head = document.createElement("thead");
  const headerRow = document.createElement("tr");

  for (const header of sheetHeaders) {
    const cell = document.createElement("th");
    cell.textContent = header;
    headerRow.appendChild(cell);
  }
  head.appendChild(headerRow);
  previewTable.appendChild(head);

  const body = document.createElement("tbody");
  for (const row of rowsData.slice(0, 10)) {
    const tableRow = document.createElement("tr");
    for (const header of sheetHeaders) {
      const cell = document.createElement("td");
      const value = row[header];
      cell.textContent = value === null || value === undefined ? "" : String(value);
      tableRow.appendChild(cell);
    }
    body.appendChild(tableRow);
  }
  previewTable.appendChild(body);

  previewFootnote.textContent = rowsData.length > 10
    ? `Exibindo 10 de ${rowsData.length} linhas.`
    : `${rowsData.length} linha(s) exibida(s).`;
}

function validateLoadedData() {
  const errors = [];
  const unmapped = productColumns.filter((field) => !columnMapping.has(field));
  const descriptionMapped = columnMapping.has("DESCRICAO");
  let balanceSettings = null;
  let normalizedPrefixCount = 0;

  try {
    balanceSettings = getBalanceSettings();
  } catch (error) {
    errors.push(error instanceof Error ? error.message : "Configuração inválida do prefixo da balança.");
  }

  rowsData.forEach((row, index) => {
    if (!balanceSettings) return;

    try {
      const description = getColumnValue(row, "DESCRICAO");
      if (descriptionMapped && (description === null || description === undefined || String(description).trim() === "")) {
        throw new Error(`Linha ${index + 2}: descrição vazia.`);
      }
      const values = getProductValues(row, index + 2, balanceSettings);
      const originalPrefix = getNumericValue(
        getColumnValue(row, "PREFIXO BALANCA"),
        0,
        index + 2,
        "PREFIXO_BALANCA",
        0
      );
      if (values[5] !== originalPrefix) normalizedPrefixCount += 1;
    } catch (error) {
      errors.push(error instanceof Error ? error.message : `Linha ${index + 2}: valor inválido.`);
    }
  });

  const messages = [`${rowsData.length} registro(s) carregado(s) da aba "${sheetSelect.value}".`];
  if (!descriptionMapped) {
    messages.push("Associe uma coluna ao campo Descrição para habilitar a geração.");
  }
  if (unmapped.length > 0) {
    const labels = unmapped.map((field) => productFieldLabels[field]);
    messages.push(`Campos sem associação: ${labels.join(", ")}. Textos serão NULL; números usarão o padrão (0 ou 1).`);
  }
  if (balanceSettings) {
    const normalizationMessage = normalizedPrefixCount === 0
      ? "Nenhum prefixo precisou de preenchimento."
      : normalizedPrefixCount === 1
        ? "1 prefixo será completado com zeros."
        : `${normalizedPrefixCount} prefixos serão completados com zeros.`;
    messages.push(
      `Regra da balança: ${balanceSettings.firstDigit} + ${balanceSettings.digitsAfter} dígitos. ${normalizationMessage}`
    );
  }
  if (errors.length > 0) {
    messages.push(`Encontrados ${errors.length} erro(s) de valor:`);
    messages.push(...errors.slice(0, 5));
    if (errors.length > 5) messages.push(`... e mais ${errors.length - 5} erro(s).`);
  } else if (descriptionMapped && unmapped.length === 0) {
    messages.push("Mapeamento completo e valores válidos.");
  }

  validationSummary.className = errors.length > 0 || !descriptionMapped
    ? "validation-summary error"
    : unmapped.length > 0
      ? "validation-summary warning"
      : "validation-summary";
  validationSummary.textContent = messages.join("\n");
  btnGenerate.disabled = rowsData.length === 0 || errors.length > 0 || !descriptionMapped;
  btnUpsert.disabled = btnGenerate.disabled;
}

function mapSuggestedColumns() {
  columnMapping = new Map();
  for (const field of productColumns) {
    const aliases = productFieldAliases[field].map(normalizeHeader);
    const match = sheetHeaders.find((header) => aliases.includes(normalizeHeader(header)));
    if (match) columnMapping.set(field, match);
  }
}

function buildInserts(table, colCod, mode, startAfter) {
  const balanceSettings = getBalanceSettings();
  const blocks = chunkRows(rowsData).map(({ rows, offset }) => {
    const inserts = rows.map((row, index) => {
      const rowNumber = offset + index + 2;
      const values = getProductValues(row, rowNumber, balanceSettings);
      const columns = `${colCod}, ${productFieldNames.join(", ")}`;
      return `  v_cod = v_cod + 1;
  INSERT INTO ${table} (${columns})
  VALUES (:v_cod, ${values.join(", ")});`;
    });
    const initialCode = mode === "max_block"
      ? `  SELECT COALESCE(MAX(${colCod}), 0) FROM ${table} INTO :v_cod;`
      : `  v_cod = ${startAfter + offset};`;

    return `EXECUTE BLOCK
AS
  DECLARE VARIABLE v_cod INTEGER;
BEGIN
${initialCode}

${inserts.join("\n\n")}
END;`;
  });

  return wrapExecuteBlocks(blocks);
}

function buildUpserts(table, colCod, mode, startAfter) {
  const balanceSettings = getBalanceSettings();
  const blocks = chunkRows(rowsData).map(({ rows, offset }) => {
    const statements = rows.map((row, index) => {
      const rowNumber = offset + index + 2;
      const values = getProductValues(row, rowNumber, balanceSettings);
      const assignments = productFieldNames.map((column, valueIndex) =>
        `${column} = ${values[valueIndex]}`
      ).join(", ");
      const conditions = [];

      if (values[5] !== "0") {
        conditions.push(`PREFIXO_BALANCA = ${values[5]}`);
      }

      const originalPrefix = getNumericValue(
        getColumnValue(row, "PREFIXO BALANCA"),
        0,
        rowNumber,
        "PREFIXO_BALANCA",
        0
      );
      if (originalPrefix !== "0" && originalPrefix !== values[5]) {
        conditions.push(`PREFIXO_BALANCA = ${originalPrefix}`);
      }

      const description = getColumnValue(row, "DESCRICAO");
      if (description !== null && description !== undefined && String(description).trim() !== "") {
        conditions.push(`DESCRICAO = ${escapeSqlString(description)}`);
      }

      let updateStatements = "";
      conditions.forEach((condition, conditionIndex) => {
        const update = `UPDATE ${table} SET ${assignments} WHERE ${condition};`;
        if (conditionIndex === 0) {
          updateStatements = `  ${update}`;
        } else {
          updateStatements += `
  IF (ROW_COUNT = 0) THEN
  BEGIN
    ${update}
  END;`;
        }
      });

      const insert = `v_cod = v_cod + 1;
INSERT INTO ${table} (${colCod}, ${productFieldNames.join(", ")})
VALUES (:v_cod, ${values.join(", ")});`;
      const insertStatement = conditions.length > 0
        ? `  IF (ROW_COUNT = 0) THEN
  BEGIN
${insert.split("\n").map((line) => `    ${line}`).join("\n")}
  END;`
        : insert.split("\n").map((line) => `  ${line}`).join("\n");

      return [updateStatements, insertStatement].filter(Boolean).join("\n");
    });

    const initializeCode = mode === "max_block"
      ? `  SELECT COALESCE(MAX(${colCod}), 0) FROM ${table} INTO :v_cod;`
      : `  SELECT COALESCE(MAX(${colCod}), 0) FROM ${table} INTO :v_cod;
  IF (v_cod < ${startAfter}) THEN
    v_cod = ${startAfter};`;

    return `EXECUTE BLOCK
AS
  DECLARE VARIABLE v_cod INTEGER;
BEGIN
${initializeCode}

${statements.join("\n\n")}
END;`;
  });

  return wrapExecuteBlocks(blocks);
}

function resetConversion(message) {
  rowsData = [];
  workbookData = null;
  sheetHeaders = [];
  columnMapping = new Map();
  sheetSelect.replaceChildren();
  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = "Carregue um arquivo para selecionar uma aba";
  sheetSelect.appendChild(placeholder);
  sheetSelect.disabled = true;
  mappingSection.hidden = true;
  previewSection.hidden = true;
  mappingContainer.replaceChildren();
  previewTable.replaceChildren();
  btnGenerate.disabled = true;
  btnUpsert.disabled = true;
  clearGeneratedSql();
  statusEl.textContent = message;
}

function loadSelectedSheet() {
  rowsData = [];
  sheetHeaders = [];
  columnMapping = new Map();
  clearGeneratedSql();

  if (!workbookData || !sheetSelect.value) return;

  try {
    const data = XLSX.utils.sheet_to_json(workbookData.Sheets[sheetSelect.value], { defval: null });
    if (data.length === 0) {
      throw new Error("A aba está vazia ou não possui linhas de dados.");
    }

    sheetHeaders = Object.keys(data[0]);
    if (sheetHeaders.length === 0) {
      throw new Error("Não foram encontrados cabeçalhos na primeira linha da aba.");
    }

    const normalizedHeaders = new Set();
    for (const header of sheetHeaders) {
      const normalized = normalizeHeader(header);
      if (normalizedHeaders.has(normalized)) {
        throw new Error(`A aba possui cabeçalhos duplicados: ${header}.`);
      }
      normalizedHeaders.add(normalized);
    }

    rowsData = data.filter((row) =>
      Object.values(row).some((value) => value !== null && value !== undefined && String(value).trim() !== "")
    );
    if (rowsData.length === 0) {
      throw new Error("A aba não contém registros para converter.");
    }

    mapSuggestedColumns();
    mappingSection.hidden = false;
    previewSection.hidden = false;
    renderColumnMappings();
    renderDataPreview();
    validateLoadedData();
    statusEl.textContent = `Aba "${sheetSelect.value}" lida. Confira a prévia e o mapeamento antes de gerar o SQL.`;
  } catch (error) {
    rowsData = [];
    mappingSection.hidden = true;
    previewSection.hidden = false;
    validationSummary.className = "validation-summary error";
    validationSummary.textContent = error instanceof Error ? error.message : "Não foi possível ler esta aba.";
    previewTable.replaceChildren();
    previewFootnote.textContent = "";
    btnGenerate.disabled = true;
    btnUpsert.disabled = true;
    statusEl.textContent = "A aba não pôde ser preparada para conversão.";
  }
}

btnTogglePrefixSettings.addEventListener("click", () => {
  const isOpening = prefixSettings.hidden;
  prefixSettings.hidden = !isOpening;
  btnTogglePrefixSettings.setAttribute("aria-expanded", String(isOpening));
  btnTogglePrefixSettings.textContent = isOpening ? "Fechar personalização" : "Personalizar";
});

function handleBalanceSettingsChange() {
  clearGeneratedSql();
  if (rowsData.length > 0) validateLoadedData();
}

balancePrefixChar.addEventListener("input", handleBalanceSettingsChange);
balanceDigitsAfter.addEventListener("input", handleBalanceSettingsChange);
sheetSelect.addEventListener("change", loadSelectedSheet);

fileInput.addEventListener("change", async (event) => {
  const currentLoadId = ++loadId;
  const file = event.target.files[0];
  if (!file) {
    resetConversion("Selecione o arquivo XLSX ou XLS para começar.");
    return;
  }

  resetConversion("Lendo a planilha...");

  try {
    const buffer = await file.arrayBuffer();
    if (currentLoadId !== loadId) return;
    const workbook = XLSX.read(buffer, { type: "array" });
    if (workbook.SheetNames.length === 0) {
      throw new Error("O arquivo não contém nenhuma aba.");
    }

    workbookData = workbook;
    sheetSelect.replaceChildren();
    for (const sheetName of workbook.SheetNames) {
      const option = document.createElement("option");
      option.value = sheetName;
      option.textContent = sheetName;
      sheetSelect.appendChild(option);
    }
    sheetSelect.disabled = false;
    sheetSelect.value = workbook.SheetNames[0];
    loadSelectedSheet();
  } catch (error) {
    if (currentLoadId !== loadId) return;
    console.error(error);
    resetConversion(error instanceof Error ? error.message : "Erro ao ler a planilha.");
  }
});

btnGenerate.addEventListener("click", () => {
  try {
    const table = document.getElementById("tableName").value.trim().toUpperCase();
    const colCod = document.getElementById("colCodigo").value.trim().toUpperCase();
    const mode = document.getElementById("codMode").value;
    const lastCodeValue = document.getElementById("lastCode").value.trim();
    const lastCode = mode === "start_num" ? (lastCodeValue === "" ? 0 : Number(lastCodeValue)) : 0;

    validateIdentifier(table, "Nome da tabela");
    validateIdentifier(colCod, "Nome da coluna de código");
    if (!Number.isSafeInteger(lastCode) || lastCode < 0) {
      throw new Error("O último código deve ser um número inteiro igual ou maior que zero.");
    }
    if (mode === "start_num" && lastCode + rowsData.length > Number.MAX_SAFE_INTEGER) {
      throw new Error("A sequência de códigos excede o limite de inteiros seguros.");
    }

    sqlOutput.value = buildInserts(table, colCod, mode, lastCode);
    btnDownload.disabled = false;
    const batchCount = Math.ceil(rowsData.length / BATCH_SIZE);
    statusEl.textContent = `SQL gerado em ${batchCount} lote(s) de até ${BATCH_SIZE} produtos para a tabela ${table}.`;
  } catch (error) {
    console.error(error);
    sqlOutput.value = "";
    btnDownload.disabled = true;
    statusEl.textContent = error instanceof Error ? error.message : "Não foi possível gerar o SQL.";
  }
});

btnUpsert.addEventListener("click", () => {
  try {
    const table = document.getElementById("tableName").value.trim().toUpperCase();
    const colCod = document.getElementById("colCodigo").value.trim().toUpperCase();
    const mode = document.getElementById("codMode").value;
    const lastCodeValue = document.getElementById("lastCode").value.trim();
    const lastCode = mode === "start_num" ? (lastCodeValue === "" ? 0 : Number(lastCodeValue)) : 0;

    validateIdentifier(table, "Nome da tabela");
    validateIdentifier(colCod, "Nome da coluna de código");
    if (!Number.isSafeInteger(lastCode) || lastCode < 0) {
      throw new Error("O último código deve ser um número inteiro igual ou maior que zero.");
    }
    if (mode === "start_num" && lastCode + rowsData.length > Number.MAX_SAFE_INTEGER) {
      throw new Error("A sequência de códigos excede o limite de inteiros seguros.");
    }

    sqlOutput.value = buildUpserts(table, colCod, mode, lastCode);
    btnDownload.disabled = false;
    const batchCount = Math.ceil(rowsData.length / BATCH_SIZE);
    statusEl.textContent = `SQL de atualização/inserção gerado em ${batchCount} lote(s) de até ${BATCH_SIZE} produtos para a tabela ${table}.`;
  } catch (error) {
    console.error(error);
    sqlOutput.value = "";
    btnDownload.disabled = true;
    statusEl.textContent = error instanceof Error ? error.message : "Não foi possível gerar o SQL.";
  }
});

btnDownload.addEventListener("click", () => {
  const blob = new Blob([sqlOutput.value], { type: "text/sql;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = "importacao_firebird.sql";
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});

themeToggle.addEventListener("click", () => {
  const isDark = document.body.classList.toggle("dark-theme");
  themeToggle.setAttribute("aria-pressed", String(isDark));
  themeToggle.textContent = isDark ? "Modo claro" : "Modo escuro";
});
