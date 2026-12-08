let rowsData = [];
let sourceRowsData = [];
let sourceRowIndexes = [];
let duplicateClusters = [];
let duplicateResolutionMode = null;
let allowValidationOverride = false;
let validationErrorsPresent = false;
let descriptionMappedForGeneration = false;
let workbookData = null;
let sheetHeaders = [];
let columnMapping = new Map();
let loadId = 0;
const BATCH_SIZE = 200;
const MAX_UPSERT_ROWS_PER_BLOCK = 50;

const fileInput = document.getElementById("fileInput");
const sheetSelect = document.getElementById("sheetSelect");
const mappingSection = document.getElementById("mappingSection");
const mappingContainer = document.getElementById("columnMapping");
const previewSection = document.getElementById("previewSection");
const validationSummary = document.getElementById("validationSummary");
const validationActions = document.getElementById("validationActions");
const validationActionHint = document.getElementById("validationActionHint");
const btnManualValidation = document.getElementById("btnManualValidation");
const btnAutoValidation = document.getElementById("btnAutoValidation");
const btnContinueAnyway = document.getElementById("btnContinueAnyway");
const duplicateSection = document.getElementById("duplicateSection");
const duplicateBarcodeColumn = document.getElementById("duplicateBarcodeColumn");
const duplicateStatus = document.getElementById("duplicateStatus");
const duplicateGroupsContainer = document.getElementById("duplicateGroups");
const duplicateDetails = document.getElementById("duplicateDetails");
const btnToggleDuplicateDetails = document.getElementById("btnToggleDuplicateDetails");
const btnRestoreDuplicates = document.getElementById("btnRestoreDuplicates");
const duplicateManualSelection = document.getElementById("duplicateManualSelection");
const duplicateManualGroups = document.getElementById("duplicateManualGroups");
const btnApplyManualDuplicates = document.getElementById("btnApplyManualDuplicates");
const btnCancelManualSelection = document.getElementById("btnCancelManualSelection");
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
const sqlBatches = document.getElementById("sqlBatches");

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

const barcodeHeaderAliases = [
  "CODIGO DE BARRAS",
  "CODIGO BARRAS",
  "CODIGO DE BARRA",
  "CODIGO BARRA",
  "COD BARRAS",
  "COD BARRA",
  "CODIGO EAN",
  "EAN",
  "EAN 8",
  "EAN 13",
  "EAN8",
  "EAN13",
  "GTIN",
  "GTIN 8",
  "GTIN 12",
  "GTIN 13",
  "GTIN 14"
];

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

function getBalanceSettingsForGeneration(allowInvalidData) {
  if (!allowInvalidData) return getBalanceSettings();

  const firstDigit = balancePrefixChar.value.trim();
  const digitsAfter = Number(balanceDigitsAfter.value);
  if (
    /^\d$/.test(firstDigit) &&
    Number.isInteger(digitsAfter) &&
    digitsAfter >= 1 &&
    digitsAfter <= 12
  ) {
    return { firstDigit, digitsAfter };
  }
  return null;
}

function normalizeBalancePrefix(value, settings, rowNumber, allowInvalidData = false) {
  const text = String(value);
  if (!settings) {
    if (allowInvalidData) return text;
    throw new Error("Configuração do prefixo da balança inválida.");
  }
  if (!/^\d+$/.test(text) || text[0] !== settings.firstDigit) return text;

  const suffixLength = text.length - 1;
  if (suffixLength > settings.digitsAfter) {
    if (allowInvalidData) return text;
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

function getSourceRowNumber(index) {
  const sourceIndex = sourceRowIndexes[index];
  return sourceIndex === undefined ? index + 2 : sourceIndex + 2;
}

function isBarcodeHeader(header) {
  const normalized = normalizeHeader(header);
  return barcodeHeaderAliases.includes(normalized) ||
    normalized.startsWith("CODIGO DE BARRAS ") ||
    normalized.startsWith("CODIGO BARRAS ") ||
    normalized.startsWith("COD BARRAS ") ||
    /^EAN \d+/.test(normalized) ||
    /^GTIN \d+/.test(normalized);
}

function renderDuplicateBarcodeOptions() {
  duplicateBarcodeColumn.replaceChildren();

  const emptyOption = document.createElement("option");
  emptyOption.value = "";
  emptyOption.textContent = "— Não encontrada —";
  duplicateBarcodeColumn.appendChild(emptyOption);

  for (const header of sheetHeaders) {
    const option = document.createElement("option");
    option.value = header;
    option.textContent = header;
    duplicateBarcodeColumn.appendChild(option);
  }

  duplicateBarcodeColumn.value = sheetHeaders.find(isBarcodeHeader) || "";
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

function chunkRows(rows, batchSize = BATCH_SIZE) {
  const chunks = [];
  for (let offset = 0; offset < rows.length; offset += batchSize) {
    chunks.push({ rows: rows.slice(offset, offset + batchSize), offset });
  }
  return chunks;
}

function groupSqlBlocks(blocks) {
  const groupedBlocks = [];
  for (const block of blocks) {
    let group = groupedBlocks[groupedBlocks.length - 1];
    if (!group || group.productCount + block.productCount > BATCH_SIZE) {
      group = { blocks: [], productCount: 0 };
      groupedBlocks.push(group);
    }
    group.blocks.push(block.sql);
    group.productCount += block.productCount;
  }

  return groupedBlocks.map((group) => ({
    sql: wrapExecuteBlocks(group.blocks),
    productCount: group.productCount
  }));
}

function getProductValues(row, rowNumber, balanceSettings, allowInvalidData = false) {
  const originalPrefix = getNumericValue(
    getColumnValue(row, "PREFIXO BALANCA"),
    0,
    rowNumber,
    "PREFIXO_BALANCA",
    0
  );
  const normalizedPrefix = normalizeBalancePrefix(
    originalPrefix,
    balanceSettings,
    rowNumber,
    allowInvalidData
  );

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
  sqlBatches.replaceChildren();
  sqlBatches.hidden = true;
  btnDownload.disabled = true;
  statusEl.textContent = "";
}

async function copySqlText(text) {
  let clipboardError = null;
  if (navigator.clipboard && navigator.clipboard.writeText) {
    try {
      await navigator.clipboard.writeText(text);
      return;
    } catch (error) {
      clipboardError = error;
    }
  }

  const temporaryInput = document.createElement("textarea");
  temporaryInput.value = text;
  temporaryInput.setAttribute("readonly", "");
  temporaryInput.style.position = "fixed";
  temporaryInput.style.opacity = "0";
  document.body.appendChild(temporaryInput);
  temporaryInput.select();
  let copied = false;
  try {
    copied = document.execCommand("copy");
  } finally {
    temporaryInput.remove();
  }

  if (!copied) {
    const reason = clipboardError instanceof Error ? ` ${clipboardError.message}` : "";
    throw new Error(`A área de transferência recusou a cópia.${reason}`);
  }
}

function renderSqlBatches(batches) {
  sqlBatches.replaceChildren();
  let firstProduct = 1;
  batches.forEach(({ sql, productCount }, index) => {
    const lastProduct = firstProduct + productCount - 1;
    const batch = document.createElement("section");
    batch.className = "sql-batch";

    const header = document.createElement("div");
    header.className = "sql-batch-header";
    const details = document.createElement("div");
    const title = document.createElement("h3");
    title.textContent = `Lote ${index + 1}`;
    const range = document.createElement("p");
    range.textContent = `Produtos ${firstProduct} a ${lastProduct} (${productCount})`;
    details.append(title, range);

    const copyButton = document.createElement("button");
    copyButton.type = "button";
    copyButton.className = "setting-toggle sql-batch-copy";
    copyButton.textContent = "Copiar SQL";
    copyButton.addEventListener("click", async () => {
      try {
        await copySqlText(sql);
        statusEl.textContent = `SQL do lote ${index + 1} copiado para a área de transferência.`;
      } catch (error) {
        console.error(error);
        statusEl.textContent = error instanceof Error
          ? `Não foi possível copiar o lote ${index + 1}: ${error.message}`
          : `Não foi possível copiar o lote ${index + 1}.`;
      }
    });

    header.append(details, copyButton);
    const output = document.createElement("textarea");
    output.className = "sql-batch-output";
    output.readOnly = true;
    output.rows = 10;
    output.setAttribute("aria-label", `SQL do lote ${index + 1}`);
    output.value = sql;
    batch.append(header, output);
    sqlBatches.appendChild(batch);
    firstProduct = lastProduct + 1;
  });
  sqlBatches.hidden = batches.length === 0;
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
      resetDuplicateResolutionForDataChange();
      clearGeneratedSql();
      validateLoadedData();
      renderDuplicateAnalysis();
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
  const excludedCount = sourceRowsData.length - rowsData.length;
  if (excludedCount > 0) {
    previewFootnote.textContent += ` ${excludedCount} produto(s) duplicado(s) excluído(s) da geração do SQL.`;
  }
}

function getDuplicateKey(kind, value, rowNumber, balanceSettings) {
  if (value === null || value === undefined || String(value).trim() === "") return "";

  if (kind === "barcode") {
    return String(value).trim().replace(/\s+/g, "").toUpperCase();
  }
  if (kind === "description") {
    return normalizeHeader(value);
  }

  const text = String(value).trim();
  if (!/^\d+$/.test(text)) return normalizeHeader(text);

  const numericPrefix = Number(text);
  if (!Number.isSafeInteger(numericPrefix) || numericPrefix === 0) return text;
  const normalizedPrefix = String(numericPrefix);
  if (!balanceSettings) return normalizedPrefix;

  const suffixLength = normalizedPrefix.length - 1;
  if (
    normalizedPrefix[0] === balanceSettings.firstDigit &&
    suffixLength <= balanceSettings.digitsAfter
  ) {
    return normalizeBalancePrefix(normalizedPrefix, balanceSettings, rowNumber);
  }
  return normalizedPrefix;
}

function findDuplicateGroups(kind, label, header, valueForRow, balanceSettings) {
  if (!header) return [];

  const groupedValues = new Map();
  sourceRowsData.forEach((row, index) => {
    const rowNumber = index + 2;
    const value = valueForRow(row);
    const key = getDuplicateKey(kind, value, rowNumber, balanceSettings);
    if (!key) return;

    if (!groupedValues.has(key)) {
      groupedValues.set(key, {
        kind,
        label,
        header,
        key,
        displayValue: kind === "prefix" ? key : String(value).trim(),
        rows: []
      });
    }
    groupedValues.get(key).rows.push({ row, rowNumber, rowIndex: index });
  });

  return Array.from(groupedValues.values()).filter((group) => group.rows.length > 1);
}

function buildDuplicateClusters(groups) {
  const parents = sourceRowsData.map((_, index) => index);
  const duplicateIndexes = new Set();

  function find(index) {
    if (parents[index] !== index) parents[index] = find(parents[index]);
    return parents[index];
  }

  function unite(left, right) {
    const leftRoot = find(left);
    const rightRoot = find(right);
    if (leftRoot !== rightRoot) parents[rightRoot] = leftRoot;
  }

  for (const group of groups) {
    const indexes = group.rows.map((item) => item.rowIndex);
    for (const index of indexes) duplicateIndexes.add(index);
    for (let index = 1; index < indexes.length; index += 1) {
      unite(indexes[0], indexes[index]);
    }
  }

  const clustersByRoot = new Map();
  for (const index of duplicateIndexes) {
    const root = find(index);
    if (!clustersByRoot.has(root)) clustersByRoot.set(root, []);
    clustersByRoot.get(root).push(index);
  }

  return Array.from(clustersByRoot.values())
    .map((cluster) => cluster.sort((left, right) => left - right))
    .filter((cluster) => cluster.length > 1)
    .sort((left, right) => left[0] - right[0]);
}

function displayDuplicateValue(value) {
  if (value === null || value === undefined || String(value).trim() === "") return "—";
  return String(value).trim();
}

function renderDuplicateAnalysis() {
  duplicateGroupsContainer.replaceChildren();
  duplicateManualSelection.hidden = true;
  if (rowsData.length === 0) {
    duplicateSection.hidden = true;
    duplicateStatus.textContent = "";
    duplicateClusters = [];
    btnRestoreDuplicates.hidden = true;
    updateGenerationControls();
    return;
  }

  duplicateSection.hidden = false;
  const firstDigit = balancePrefixChar.value.trim();
  const digitsAfter = Number(balanceDigitsAfter.value);
  const balanceSettings = /^\d$/.test(firstDigit) &&
    Number.isInteger(digitsAfter) &&
    digitsAfter >= 1 &&
    digitsAfter <= 12
    ? { firstDigit, digitsAfter }
    : null;
  const groups = [
    ...findDuplicateGroups(
      "barcode",
      "Código de barras",
      duplicateBarcodeColumn.value,
      (row) => row[duplicateBarcodeColumn.value],
      balanceSettings
    ),
    ...findDuplicateGroups(
      "description",
      "Descrição",
      columnMapping.get("DESCRICAO"),
      (row) => getColumnValue(row, "DESCRICAO"),
      balanceSettings
    ),
    ...findDuplicateGroups(
      "prefix",
      "Prefixo da balança",
      columnMapping.get("PREFIXO BALANCA"),
      (row) => getColumnValue(row, "PREFIXO BALANCA"),
      balanceSettings
    )
  ];

  duplicateClusters = buildDuplicateClusters(groups);
  const involvedRows = new Set();
  for (const group of groups) {
    for (const item of group.rows) involvedRows.add(item.rowIndex);
  }
  const excludedCount = sourceRowsData.length - rowsData.length;
  btnRestoreDuplicates.hidden = excludedCount === 0;

  const uncheckedFields = [];
  if (!duplicateBarcodeColumn.value) uncheckedFields.push("código de barras (coluna não detectada)");
  if (!columnMapping.has("DESCRICAO")) uncheckedFields.push("descrição (não mapeada)");
  if (!columnMapping.has("PREFIXO BALANCA")) uncheckedFields.push("prefixo da balança (não mapeado)");
  else if (!balanceSettings) uncheckedFields.push("normalização do prefixo (configuração inválida)");

  duplicateStatus.className = groups.length > 0
    ? "duplicate-status has-duplicates"
    : "duplicate-status no-duplicates";
  duplicateStatus.textContent = groups.length > 0
    ? `${involvedRows.size} produto(s) com duplicidade em ${groups.length} grupo(s).`
    : "Nenhum produto duplicado encontrado nos campos analisados.";
  if (excludedCount > 0) {
    duplicateStatus.textContent += ` ${excludedCount} produto(s) excluído(s) da geração do SQL; ${rowsData.length} mantido(s).`;
  }
  if (uncheckedFields.length > 0) {
    duplicateStatus.textContent += ` Não verificado: ${uncheckedFields.join(", ")}.`;
  }

  for (const group of groups) {
    const article = document.createElement("article");
    article.className = "duplicate-group";

    const heading = document.createElement("h4");
    heading.textContent = `${group.label}: ${group.displayValue}`;
    const count = document.createElement("span");
    count.textContent = `${group.rows.length} produtos`;

    const groupHeading = document.createElement("div");
    groupHeading.className = "duplicate-group-heading";
    groupHeading.append(heading, count);
    article.appendChild(groupHeading);

    const list = document.createElement("ul");
    for (const item of group.rows) {
      const description = getColumnValue(item.row, "DESCRICAO");
      const barcode = duplicateBarcodeColumn.value
        ? item.row[duplicateBarcodeColumn.value]
        : null;
      const prefix = getColumnValue(item.row, "PREFIXO BALANCA");
      const listItem = document.createElement("li");
      listItem.textContent =
        `Linha ${item.rowNumber} — ${displayDuplicateValue(description)}; ` +
        `código de barras: ${displayDuplicateValue(barcode)}; ` +
        `prefixo: ${displayDuplicateValue(prefix)}.`;
      list.appendChild(listItem);
    }
    article.appendChild(list);
    duplicateGroupsContainer.appendChild(article);
  }
  updateGenerationControls();
}

function renderManualDuplicateOptions() {
  duplicateManualGroups.replaceChildren();

  duplicateClusters.forEach((cluster, clusterIndex) => {
    const fieldset = document.createElement("fieldset");
    fieldset.className = "duplicate-manual-group";
    const legend = document.createElement("legend");
    legend.textContent = `Grupo ${clusterIndex + 1} — escolha um produto para manter`;
    fieldset.appendChild(legend);

    cluster.forEach((sourceIndex, optionIndex) => {
      const row = sourceRowsData[sourceIndex];
      const label = document.createElement("label");
      label.className = "duplicate-manual-option";
      const radio = document.createElement("input");
      radio.type = "radio";
      radio.name = `duplicate-cluster-${clusterIndex}`;
      radio.value = String(sourceIndex);
      radio.checked = optionIndex === 0;

      const description = getColumnValue(row, "DESCRICAO");
      const barcode = duplicateBarcodeColumn.value
        ? row[duplicateBarcodeColumn.value]
        : null;
      const prefix = getColumnValue(row, "PREFIXO BALANCA");
      const details = document.createElement("span");
      details.textContent =
        `Linha ${sourceIndex + 2} — ${displayDuplicateValue(description)}; ` +
        `código de barras: ${displayDuplicateValue(barcode)}; ` +
        `prefixo: ${displayDuplicateValue(prefix)}.`;
      label.append(radio, details);
      fieldset.appendChild(label);
    });

    duplicateManualGroups.appendChild(fieldset);
  });

  duplicateManualSelection.hidden = false;
}

function getUnmatchedSourceIndexes() {
  const duplicateIndexes = new Set(duplicateClusters.flat());
  return sourceRowsData.reduce((indexes, _row, index) => {
    if (!duplicateIndexes.has(index)) indexes.add(index);
    return indexes;
  }, new Set());
}

function resetDuplicateResolutionForDataChange() {
  if (rowsData.length !== sourceRowsData.length) {
    rowsData = sourceRowsData.slice();
    sourceRowIndexes = sourceRowsData.map((_row, index) => index);
    renderDataPreview();
  }
  duplicateResolutionMode = null;
  allowValidationOverride = false;
  duplicateManualSelection.hidden = true;
}

function applyDuplicateKeepIndexes(keepIndexes, action, resolutionMode) {
  rowsData = [];
  sourceRowIndexes = [];
  sourceRowsData.forEach((row, sourceIndex) => {
    if (keepIndexes.has(sourceIndex)) {
      rowsData.push(row);
      sourceRowIndexes.push(sourceIndex);
    }
  });

  duplicateResolutionMode = resolutionMode;
  allowValidationOverride = false;
  clearGeneratedSql();
  renderDataPreview();
  validateLoadedData();
  renderDuplicateAnalysis();
  const removedCount = sourceRowsData.length - rowsData.length;
  statusEl.textContent = `${action}: ${removedCount} produto(s) duplicado(s) removido(s) da geração do SQL; ${rowsData.length} produto(s) mantido(s). O XLSX original e o banco Firebird não foram alterados.`;
}

function removeDuplicatesAutomatically() {
  if (duplicateClusters.length === 0) return;
  const keepIndexes = getUnmatchedSourceIndexes();
  for (const cluster of duplicateClusters) keepIndexes.add(cluster[0]);
  applyDuplicateKeepIndexes(keepIndexes, "Limpeza automática concluída", "automatic");
  if (btnGenerate.disabled) {
    statusEl.textContent = "Duplicados removidos, mas ainda há erros de validação. Corrija-os ou escolha “Continuar assim mesmo” para tentar gerar.";
    return;
  }
  generateSql("insert");
}

function restoreAllProducts() {
  rowsData = sourceRowsData.slice();
  sourceRowIndexes = sourceRowsData.map((_row, index) => index);
  duplicateResolutionMode = null;
  allowValidationOverride = false;
  duplicateManualSelection.hidden = true;
  clearGeneratedSql();
  renderDataPreview();
  validateLoadedData();
  renderDuplicateAnalysis();
  statusEl.textContent = "Todos os produtos da planilha foram restaurados para a geração do SQL.";
}

function validateLoadedData() {
  const errors = [];
  const unmapped = productColumns.filter((field) => !columnMapping.has(field));
  const descriptionMapped = columnMapping.has("DESCRICAO");
  descriptionMappedForGeneration = descriptionMapped;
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
        throw new Error(`Linha ${getSourceRowNumber(index)}: descrição vazia.`);
      }
      const rowNumber = getSourceRowNumber(index);
      const values = getProductValues(row, rowNumber, balanceSettings);
      const originalPrefix = getNumericValue(
        getColumnValue(row, "PREFIXO BALANCA"),
        0,
        rowNumber,
        "PREFIXO_BALANCA",
        0
      );
      if (values[5] !== originalPrefix) normalizedPrefixCount += 1;
    } catch (error) {
      errors.push(error instanceof Error ? error.message : `Linha ${getSourceRowNumber(index)}: valor inválido.`);
    }
  });

  const messages = [`${rowsData.length} registro(s) carregado(s) da aba "${sheetSelect.value}".`];
  const excludedCount = sourceRowsData.length - rowsData.length;
  if (excludedCount > 0) {
    messages.push(`${excludedCount} produto(s) duplicado(s) excluído(s) da geração do SQL.`);
  }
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

  validationErrorsPresent = errors.length > 0;
  if (duplicateResolutionMode === "continue" && duplicateClusters.length > 0) {
    messages.push("Continuar com duplicados selecionado: todos os produtos foram mantidos na geração do SQL.");
  }
  if (allowValidationOverride && (validationErrorsPresent || !descriptionMapped)) {
    messages.push("Continuar assim mesmo selecionado: prefixos fora do tamanho configurado serão mantidos como estão. Confira o SQL antes de executar.");
  }

  validationSummary.className = allowValidationOverride && (errors.length > 0 || !descriptionMapped)
    ? "validation-summary warning"
    : errors.length > 0 || !descriptionMapped
      ? "validation-summary error"
      : unmapped.length > 0
        ? "validation-summary warning"
        : "validation-summary";
  validationSummary.textContent = messages.join("\n");
  updateGenerationControls();
}

function updateGenerationControls() {
  const hasDuplicates = duplicateClusters.length > 0;
  const unresolvedDuplicates = hasDuplicates && duplicateResolutionMode === null;
  const validationBlocked = (validationErrorsPresent || !descriptionMappedForGeneration) &&
    !allowValidationOverride;
  const generationBlocked = rowsData.length === 0 || unresolvedDuplicates || validationBlocked;
  const showActions = rowsData.length > 0 &&
    (hasDuplicates || validationErrorsPresent || !descriptionMappedForGeneration);
  const canReconsiderDuplicates = hasDuplicates &&
    (duplicateResolutionMode === null || duplicateResolutionMode === "continue");

  btnGenerate.disabled = generationBlocked;
  btnUpsert.disabled = generationBlocked;
  validationActions.hidden = !showActions;
  btnManualValidation.hidden = !canReconsiderDuplicates;
  btnAutoValidation.hidden = !canReconsiderDuplicates;
  btnContinueAnyway.hidden = !showActions;
  validationActionHint.hidden = !showActions;

  if (!showActions) return;
  if (unresolvedDuplicates) {
    validationActionHint.textContent = "Há duplicados. Escolha uma opção antes de gerar o SQL: resolver manualmente, remover automaticamente ou continuar com eles.";
  } else if (validationBlocked) {
    validationActionHint.textContent = "A validação encontrou erros. Corrija-os ou escolha “Continuar assim mesmo” para tentar gerar com os valores atuais.";
  } else if (allowValidationOverride && (validationErrorsPresent || !descriptionMappedForGeneration)) {
    validationActionHint.textContent = "Geração liberada com avisos. Prefixos fora do tamanho configurado serão mantidos como estão; valores que não possam ser convertidos ainda impedirão a geração.";
  } else if (duplicateResolutionMode === "automatic" || duplicateResolutionMode === "manual") {
    validationActionHint.textContent = "Duplicados tratados. Você pode revisar o SQL gerado ou continuar com a seleção atual apesar dos avisos.";
  } else {
    validationActionHint.textContent = "A geração está liberada; revise os avisos antes de executar o SQL.";
  }
}

function mapSuggestedColumns() {
  columnMapping = new Map();
  for (const field of productColumns) {
    const aliases = productFieldAliases[field].map(normalizeHeader);
    const match = sheetHeaders.find((header) => aliases.includes(normalizeHeader(header)));
    if (match) columnMapping.set(field, match);
  }
}

function buildInserts(table, colCod, mode, startAfter, allowInvalidData = false) {
  const balanceSettings = getBalanceSettingsForGeneration(allowInvalidData);
  const blocks = chunkRows(rowsData).map(({ rows, offset }) => {
    const inserts = rows.map((row, index) => {
      const rowNumber = getSourceRowNumber(offset + index);
      const values = getProductValues(row, rowNumber, balanceSettings, allowInvalidData);
      const columns = `${colCod}, ${productFieldNames.join(", ")}`;
      return `  v_cod = v_cod + 1;
  INSERT INTO ${table} (${columns})
  VALUES (:v_cod, ${values.join(", ")});`;
    });
    const initialCode = mode === "max_block"
      ? `  SELECT COALESCE(MAX(${colCod}), 0) FROM ${table} INTO :v_cod;`
      : `  v_cod = ${startAfter + offset};`;

    const sql = `EXECUTE BLOCK
AS
  DECLARE VARIABLE v_cod INTEGER;
BEGIN
${initialCode}

${inserts.join("\n\n")}
END;`;
    return { sql, productCount: rows.length };
  });

  return blocks;
}

function buildUpserts(table, colCod, mode, startAfter, allowInvalidData = false) {
  const balanceSettings = getBalanceSettingsForGeneration(allowInvalidData);
  const blocks = chunkRows(rowsData, MAX_UPSERT_ROWS_PER_BLOCK).map(({ rows, offset }) => {
    const statements = rows.map((row, index) => {
      const rowNumber = getSourceRowNumber(offset + index);
      const values = getProductValues(row, rowNumber, balanceSettings, allowInvalidData);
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
  END`;
        }
      });

      const insert = `v_cod = v_cod + 1;
INSERT INTO ${table} (${colCod}, ${productFieldNames.join(", ")})
VALUES (:v_cod, ${values.join(", ")});`;
      const insertStatement = conditions.length > 0
        ? `  IF (ROW_COUNT = 0) THEN
  BEGIN
${insert.split("\n").map((line) => `    ${line}`).join("\n")}
  END`
        : insert.split("\n").map((line) => `  ${line}`).join("\n");

      return [updateStatements, insertStatement].filter(Boolean).join("\n");
    });

    const initializeCode = mode === "max_block"
      ? `  SELECT COALESCE(MAX(${colCod}), 0) FROM ${table} INTO :v_cod;`
      : `  SELECT COALESCE(MAX(${colCod}), 0) FROM ${table} INTO :v_cod;
  IF (v_cod < ${startAfter}) THEN
    v_cod = ${startAfter};`;

    const sql = `EXECUTE BLOCK
AS
  DECLARE VARIABLE v_cod INTEGER;
BEGIN
${initializeCode}

${statements.join("\n\n")}
END;`;
    return { sql, productCount: rows.length };
  });

  return blocks;
}

function resetConversion(message) {
  rowsData = [];
  sourceRowsData = [];
  sourceRowIndexes = [];
  duplicateClusters = [];
  duplicateResolutionMode = null;
  allowValidationOverride = false;
  validationErrorsPresent = false;
  descriptionMappedForGeneration = false;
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
  duplicateSection.hidden = true;
  duplicateDetails.hidden = true;
  btnToggleDuplicateDetails.setAttribute("aria-expanded", "false");
  btnToggleDuplicateDetails.textContent = "Mostrar detalhes";
  duplicateManualSelection.hidden = true;
  duplicateManualGroups.replaceChildren();
  btnRestoreDuplicates.hidden = true;
  validationActions.hidden = true;
  validationActionHint.hidden = true;
  mappingContainer.replaceChildren();
  duplicateGroupsContainer.replaceChildren();
  duplicateStatus.textContent = "";
  previewTable.replaceChildren();
  btnGenerate.disabled = true;
  btnUpsert.disabled = true;
  clearGeneratedSql();
  statusEl.textContent = message;
}

function loadSelectedSheet() {
  rowsData = [];
  sourceRowsData = [];
  sourceRowIndexes = [];
  duplicateClusters = [];
  duplicateResolutionMode = null;
  allowValidationOverride = false;
  validationErrorsPresent = false;
  descriptionMappedForGeneration = false;
  sheetHeaders = [];
  columnMapping = new Map();
  duplicateDetails.hidden = true;
  btnToggleDuplicateDetails.setAttribute("aria-expanded", "false");
  btnToggleDuplicateDetails.textContent = "Mostrar detalhes";
  validationActions.hidden = true;
  validationActionHint.hidden = true;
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

    sourceRowsData = rowsData.slice();
    sourceRowIndexes = sourceRowsData.map((_row, index) => index);
    mapSuggestedColumns();
    mappingSection.hidden = false;
    previewSection.hidden = false;
    renderDuplicateBarcodeOptions();
    renderColumnMappings();
    renderDataPreview();
    validateLoadedData();
    renderDuplicateAnalysis();
    statusEl.textContent = `Aba "${sheetSelect.value}" lida. Confira a prévia e o mapeamento antes de gerar o SQL.`;
  } catch (error) {
    rowsData = [];
    sourceRowsData = [];
    sourceRowIndexes = [];
    duplicateClusters = [];
    duplicateResolutionMode = null;
    allowValidationOverride = false;
    mappingSection.hidden = true;
    previewSection.hidden = false;
    duplicateSection.hidden = true;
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
  resetDuplicateResolutionForDataChange();
  clearGeneratedSql();
  if (rowsData.length > 0) {
    validateLoadedData();
    renderDuplicateAnalysis();
  }
}

function beginManualDuplicateResolution() {
  if (duplicateClusters.length === 0) return;
  resetDuplicateResolutionForDataChange();
  clearGeneratedSql();
  validateLoadedData();
  renderDuplicateAnalysis();
  duplicateDetails.hidden = false;
  btnToggleDuplicateDetails.setAttribute("aria-expanded", "true");
  btnToggleDuplicateDetails.textContent = "Ocultar detalhes";
  renderManualDuplicateOptions();
}

function continueWithCurrentData() {
  if (duplicateResolutionMode === null) {
    rowsData = sourceRowsData.slice();
    sourceRowIndexes = sourceRowsData.map((_row, index) => index);
    duplicateResolutionMode = "continue";
  }
  allowValidationOverride = true;
  duplicateManualSelection.hidden = true;
  clearGeneratedSql();
  renderDataPreview();
  validateLoadedData();
  renderDuplicateAnalysis();
  generateSql("insert");
}

function generateSql(kind) {
  try {
    if (rowsData.length === 0) {
      throw new Error("Não há produtos para gerar o SQL.");
    }
    if (duplicateClusters.length > 0 && duplicateResolutionMode === null) {
      throw new Error("Resolva os produtos duplicados ou escolha continuar com eles.");
    }
    if ((validationErrorsPresent || !descriptionMappedForGeneration) && !allowValidationOverride) {
      throw new Error("A validação ainda possui erros. Corrija-os ou escolha continuar assim mesmo.");
    }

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

    const blocks = kind === "upsert"
      ? buildUpserts(table, colCod, mode, lastCode, allowValidationOverride)
      : buildInserts(table, colCod, mode, lastCode, allowValidationOverride);
    const batches = groupSqlBlocks(blocks);
    sqlOutput.value = wrapExecuteBlocks(blocks.map((block) => block.sql));
    renderSqlBatches(batches);
    btnDownload.disabled = false;
    const batchCount = batches.length;
    const action = kind === "upsert" ? "SQL de atualização/inserção" : "SQL";
    const warning = validationErrorsPresent || !descriptionMappedForGeneration
      ? " com avisos de validação"
      : duplicateResolutionMode === "continue" && duplicateClusters.length > 0
        ? " com duplicados"
        : "";
    statusEl.textContent = `${action} gerado${warning} em ${batchCount} lote(s) de até ${BATCH_SIZE} produtos para a tabela ${table}.`;
  } catch (error) {
    console.error(error);
    sqlOutput.value = "";
    sqlBatches.replaceChildren();
    sqlBatches.hidden = true;
    btnDownload.disabled = true;
    statusEl.textContent = error instanceof Error
      ? `SQL não gerado: ${error.message}`
      : "Não foi possível gerar o SQL.";
  }
}

balancePrefixChar.addEventListener("input", handleBalanceSettingsChange);
balanceDigitsAfter.addEventListener("input", handleBalanceSettingsChange);
sheetSelect.addEventListener("change", loadSelectedSheet);
duplicateBarcodeColumn.addEventListener("change", () => {
  resetDuplicateResolutionForDataChange();
  clearGeneratedSql();
  validateLoadedData();
  renderDuplicateAnalysis();
});
btnToggleDuplicateDetails.addEventListener("click", () => {
  const isOpening = duplicateDetails.hidden;
  duplicateDetails.hidden = !isOpening;
  btnToggleDuplicateDetails.setAttribute("aria-expanded", String(isOpening));
  btnToggleDuplicateDetails.textContent = isOpening ? "Ocultar detalhes" : "Mostrar detalhes";
});
btnManualValidation.addEventListener("click", beginManualDuplicateResolution);
btnAutoValidation.addEventListener("click", removeDuplicatesAutomatically);
btnContinueAnyway.addEventListener("click", continueWithCurrentData);
btnCancelManualSelection.addEventListener("click", () => {
  duplicateManualSelection.hidden = true;
  updateGenerationControls();
});
btnApplyManualDuplicates.addEventListener("click", () => {
  const keepIndexes = getUnmatchedSourceIndexes();
  for (let clusterIndex = 0; clusterIndex < duplicateClusters.length; clusterIndex += 1) {
    const selected = duplicateManualGroups.querySelector(
      `input[name="duplicate-cluster-${clusterIndex}"]:checked`
    );
    if (!selected) {
      statusEl.textContent = `Escolha um produto para manter no grupo ${clusterIndex + 1}.`;
      return;
    }
    keepIndexes.add(Number(selected.value));
  }
  applyDuplicateKeepIndexes(keepIndexes, "Seleção manual aplicada", "manual");
});
btnRestoreDuplicates.addEventListener("click", restoreAllProducts);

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

btnGenerate.addEventListener("click", () => generateSql("insert"));
btnUpsert.addEventListener("click", () => generateSql("upsert"));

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
