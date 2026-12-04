// @ts-nocheck
import { readSheet } from 'read-excel-file/browser'
import { getNormalisedRows } from './Data.Functions.js'
import { formatIsoDate, requireMaxLength } from './String.Functions.js';
import { FIELD_LIMITS } from './Constants.js';

const DEFAULT_PAIN_FORMAT = "pain.008.001.08";
const MIN_COLLECTION_DATE_OFFSET_DAYS = 14;
const COLLECTION_DATE_WARNING =
  "Incassodatum moet bij veel banken minimaal 2 week in de toekomst liggen.";
const MS_PER_DAY = 24 * 60 * 60 * 1000;

const PAIN_FORMATS = {
  "pain.008.001.08": {
    id: "pain.008.001.08",
    namespace: "urn:iso:std:iso:20022:tech:xsd:pain.008.001.08",
    bicTag: "BICFI",
  },
  "pain.008.001.02": {
    id: "pain.008.001.02",
    namespace: "urn:iso:std:iso:20022:tech:xsd:pain.008.001.02",
    bicTag: "BIC",
  },
};

const els = {
  inputCard: document.getElementById("inputCard"),
  previewCard: document.getElementById("previewCard"),
  previewTableWrap: document.getElementById("previewTableWrap"),
  fileInput: document.getElementById("fileInput"),
  uploadTrigger: document.getElementById("uploadTrigger"),
  selectedFileName: document.getElementById("selectedFileName"),
  collectionDate: document.getElementById("collectionDate"),
  fileNamePrefix: document.getElementById("fileNamePrefix"),
  painFormat: document.getElementById("painFormat"),
  generateBtn: document.getElementById("generateBtn"),
  downloadBtn: document.getElementById("downloadBtn"),
  downloadLink: document.getElementById("downloadLink"),
  previewBody: document.getElementById("previewBody"),
  status: document.getElementById("status"),
  txCount: document.getElementById("txCount"),
  ctrlSum: document.getElementById("ctrlSum"),
};

const state = {
  rows: [],
  transactions: [],
  creditor: null,
  xml: "",
  fileName: "",
};

const resizeObserver = new ResizeObserver(() => {
  syncPreviewHeight();
});

resizeObserver.observe(els.inputCard);
window.addEventListener("resize", syncPreviewHeight);
requestAnimationFrame(syncPreviewHeight);

els.fileInput.addEventListener("change", async (event) => {
  const [file] = event.target.files;
  if (!file) {
    resetState();
    event.target.value = "";
    return;
  }
  await handleSelectedFile(file);
  event.target.value = "";
});

for (const eventName of ["dragenter", "dragover"]) {
  els.uploadTrigger.addEventListener(eventName, (event) => {
    event.preventDefault();
    els.uploadTrigger.classList.add("is-dragover");
  });
}

for (const eventName of ["dragleave", "dragend", "drop"]) {
  els.uploadTrigger.addEventListener(eventName, (event) => {
    event.preventDefault();
    if (eventName === "dragleave" && els.uploadTrigger.contains(event.relatedTarget)) {
      return;
    }
    els.uploadTrigger.classList.remove("is-dragover");
  });
}

els.uploadTrigger.addEventListener("drop", async (event) => {
  const [file] = event.dataTransfer?.files || [];
  if (!file) {
    return;
  }
  await handleSelectedFile(file);
});

els.generateBtn.addEventListener("click", () => {
  state.xml = "";
  state.fileName = "";
  resetDownload();

  try {
    const createdAt = new Date();
    const xml = buildXml(createdAt);
    const batchDate = formatIsoDate(createdAt);
    const batchTime = formatTimeForFileName(createdAt);
    const prefix = (els.fileNamePrefix.value || "SEPA-DD").trim() || "SEPA-DD";
    const painFormat = getPainFormat();
    state.xml = xml;
    state.fileName = `${prefix}${batchDate}-${batchTime}.xml`;
    const blob = new Blob([xml], { type: "application/xml;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    els.downloadLink.href = url;
    els.downloadLink.download = state.fileName;
    els.downloadLink.hidden = false;
    els.downloadLink.textContent = "";
    els.downloadBtn.disabled = false;
    const warnings = getExportWarnings(createdAt);
    const successMessage = `XML succesvol gegenereerd.\nFormaat: ${painFormat.id}\nBestandsnaam: ${state.fileName}`;
    setStatus(
      warnings.length
        ? `${warnings.join("\n")}\n${successMessage}`
        : successMessage,
      warnings.length ? "warn" : "ok",
    );
  } catch (error) {
    const dateStatus = getCollectionDateStatus(els.collectionDate.value);
    if (dateStatus.kind === "error") {
      els.generateBtn.disabled = true;
    }
    setStatus(error.message || "Het genereren van XML is mislukt.", "error");
  }
});

els.downloadBtn.addEventListener("click", () => {
  if (!state.xml || !els.downloadLink.href) {
    return;
  }
  els.downloadLink.click();
});

for (const eventName of ["input", "change"]) {
  els.collectionDate.addEventListener(eventName, handleCollectionDateChange);
}

function handleCollectionDateChange() {
  if (!state.transactions.length) {
    return;
  }
  state.xml = "";
  state.fileName = "";
  resetDownload();
  updateExportReadiness();
}

/**
 * Laat de rijen uit het Excel-bestand zien
 * @param {unknown[][]} rows  The rows extracted from the Excel sheet.
 */
function hydrateFromRows(rows) {
  if (!rows.length) {
    throw new Error("Het werkboek bevat geen gegevensregels.");
  }

  const normalisedRows = getNormalisedRows(rows);
  const invalidRows = normalisedRows.filter((tx) => tx.error);
  if (invalidRows.length) {
    throw new Error(
      invalidRows.map((tx) => `Row ${tx.rowNumber}: ${tx.error}`).join("\n"),
    );
  }

  state.transactions = normalisedRows.filter((tx) => tx.include);

  if (!state.transactions.length) {
    throw new Error("Er zijn na het filteren geen incassoregels gevonden.");
  }

  state.creditor = {
    iban: state.transactions[0].creditorIban,
    bic: state.transactions[0].creditorBic,
    name: state.transactions[0].creditorName,
    schemeId: state.transactions[0].creditorSchemeId,
  };

  els.collectionDate.value = state.transactions[0].dueDate;

  renderPreview();
  updateExportReadiness();
  syncPreviewHeight();
}

function resetState() {
  state.rows = [];
  state.transactions = [];
  state.creditor = null;
  state.xml = "";
  state.fileName = "";
  els.generateBtn.disabled = true;
  els.downloadBtn.disabled = true;
  els.previewBody.innerHTML =
    '<tr><td colspan="4">Geen bestand geladen.</td></tr>';
  els.txCount.textContent = "0";
  els.ctrlSum.textContent = "EUR 0.00";
  setSelectedFileName("");
  resetDownload();
  setStatus("Selecteer een Excel-bestand om te beginnen.", "ok");
  syncPreviewHeight();
}

function resetDownload() {
  if (els.downloadLink.href) {
    URL.revokeObjectURL(els.downloadLink.href);
  }
  els.downloadLink.hidden = true;
  els.downloadLink.textContent = "";
  els.downloadLink.removeAttribute("href");
  els.downloadLink.removeAttribute("download");
  els.downloadBtn.disabled = true;
}




function renderPreview() {
  els.txCount.textContent = String(state.transactions.length);
  els.ctrlSum.textContent = `EUR ${formatAmount(sumAmounts(state.transactions))}`;

  const previewRows = state.transactions
    .map(
      (tx) => `
    <tr>
      <td>${escapeHtml(tx.debtorName)}</td>
      <td>${escapeHtml(tx.debtorIban)}</td>
      <td>${escapeHtml(formatAmount(tx.amount))}</td>
      <td>${escapeHtml(tx.description)}</td>
    </tr>
  `,
    )
    .join("");

  els.previewBody.innerHTML = previewRows;
  syncPreviewHeight();
}

function buildXml(createdAt = new Date()) {
  if (!state.transactions.length || !state.creditor) {
    throw new Error("Laad een werkboek voordat je XML genereert.");
  }

  const collectionDate = validateCollectionDateInput(
    els.collectionDate.value,
    "Incassodatum",
    createdAt,
  );
  const localInstrument = "CORE";
  const creditorName = requireMaxLength(
    state.creditor.name,
    "Naam crediteur",
    FIELD_LIMITS.name,
  );
  const initiatingParty = requireMaxLength(
    state.creditor.name,
    "Naam initiërende partij",
    FIELD_LIMITS.name,
  );
  const messageId = requireMaxLength(
    formatCompactMessageId(createdAt),
    "MsgId",
    FIELD_LIMITS.messageId,
  );
  const painFormat = getPainFormat();

  const transactions = state.transactions.map((tx) => ({
    ...tx,
    creditorName,
    creditorBic: state.creditor.bic,
    localInstrument,
  }));

  const ctrlSum = formatAmount(sumAmounts(transactions));
  const txCount = String(transactions.length);

  const pmtInfXml = buildPaymentInfoXml({
    messageId,
    collectionDate,
    creditorName,
    localInstrument,
    transactions,
    painFormat,
  });

  return `<?xml version="1.0" encoding="UTF-8" ?>\n<Document xmlns="${xml(painFormat.namespace)}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n  <CstmrDrctDbtInitn>\n    <GrpHdr>\n      <MsgId>${xml(messageId)}</MsgId>\n      <CreDtTm>${xml(formatIsoDateTime(createdAt))}</CreDtTm>\n      <NbOfTxs>${xml(txCount)}</NbOfTxs>\n      <CtrlSum>${xml(ctrlSum)}</CtrlSum>\n      <InitgPty>\n        <Nm>${xml(initiatingParty)}</Nm>\n      </InitgPty>\n    </GrpHdr>\n${pmtInfXml}\n  </CstmrDrctDbtInitn>\n</Document>\n`;
}

function buildPaymentInfoXml({
  messageId,
  collectionDate,
  creditorName,
  localInstrument,
  transactions,
  painFormat,
}) {
  const ctrlSum = formatAmount(sumAmounts(transactions));
  const pmtInfId = requireMaxLength(
    `BATCH-${collectionDate}`,
    "PmtInfId",
    FIELD_LIMITS.paymentInfoId,
  );
  const txXml = transactions
    .map((tx) => {
      const dbtrAgt = tx.debtorBic
        ? `        <DbtrAgt>\n          <FinInstnId>\n${buildFinancialInstitutionIdXml(tx.debtorBic, painFormat, 12)}\n          </FinInstnId>\n        </DbtrAgt>\n`
        : "";

      return `      <DrctDbtTxInf>\n        <PmtId>\n          <EndToEndId>${xml(tx.invoiceNumber)}</EndToEndId>\n        </PmtId>\n        <InstdAmt Ccy="EUR">${xml(formatAmount(tx.amount))}</InstdAmt>\n        <DrctDbtTx>\n          <MndtRltdInf>\n            <MndtId>${xml(tx.mandateId)}</MndtId>\n            <DtOfSgntr>${xml(tx.mandateDate)}</DtOfSgntr>\n          </MndtRltdInf>\n        </DrctDbtTx>\n${dbtrAgt}        <Dbtr>\n          <Nm>${xml(tx.debtorName)}</Nm>\n        </Dbtr>\n        <DbtrAcct>\n          <Id>\n            <IBAN>${xml(tx.debtorIban)}</IBAN>\n          </Id>\n        </DbtrAcct>\n        <RmtInf>\n          <Ustrd>${xml(tx.description || tx.invoiceNumber)}</Ustrd>\n        </RmtInf>\n      </DrctDbtTxInf>`;
    })
    .join("\n");

  const creditorBicXml = state.creditor.bic
    ? `      <CdtrAgt>\n        <FinInstnId>\n${buildFinancialInstitutionIdXml(state.creditor.bic, painFormat, 10)}\n        </FinInstnId>\n      </CdtrAgt>\n`
    : "";

  return `    <PmtInf>\n      <PmtInfId>${xml(pmtInfId)}</PmtInfId>\n      <PmtMtd>DD</PmtMtd>\n      <NbOfTxs>${xml(String(transactions.length))}</NbOfTxs>\n      <CtrlSum>${xml(ctrlSum)}</CtrlSum>\n      <PmtTpInf>\n        <SvcLvl>\n          <Cd>SEPA</Cd>\n        </SvcLvl>\n        <LclInstrm>\n          <Cd>${xml(localInstrument)}</Cd>\n        </LclInstrm>\n        <SeqTp>RCUR</SeqTp>\n      </PmtTpInf>\n      <ReqdColltnDt>${xml(collectionDate)}</ReqdColltnDt>\n      <Cdtr>\n        <Nm>${xml(creditorName)}</Nm>\n      </Cdtr>\n      <CdtrAcct>\n        <Id>\n          <IBAN>${xml(state.creditor.iban)}</IBAN>\n        </Id>\n      </CdtrAcct>\n${creditorBicXml}      <ChrgBr>SLEV</ChrgBr>\n      <CdtrSchmeId>\n        <Id>\n          <PrvtId>\n            <Othr>\n              <Id>${xml(state.creditor.schemeId)}</Id>\n              <SchmeNm>\n                <Prtry>SEPA</Prtry>\n              </SchmeNm>\n            </Othr>\n          </PrvtId>\n        </Id>\n      </CdtrSchmeId>\n${txXml}\n    </PmtInf>`;
}

function getPainFormat() {
  const selectedFormat = els.painFormat?.value || DEFAULT_PAIN_FORMAT;
  return PAIN_FORMATS[selectedFormat] || PAIN_FORMATS[DEFAULT_PAIN_FORMAT];
}

function buildFinancialInstitutionIdXml(bic, painFormat, indentation) {
  const indent = " ".repeat(indentation);
  if (bic === "NOTPROVIDED") {
    return `${indent}<Othr><Id>NOTPROVIDED</Id></Othr>`;
  }

  return `${indent}<${painFormat.bicTag}>${xml(bic)}</${painFormat.bicTag}>`;
}






function validateDateInput(value, label) {
  if (!parseDateInput(value)) {
    throw new Error(`${label} is verplicht.`);
  }
  return value;
}

function validateCollectionDateInput(value, label, referenceDate = new Date()) {
  validateDateInput(value, label);
  const status = getCollectionDateStatus(value, referenceDate);
  if (status.kind === "error") {
    throw new Error(status.message);
  }
  return value;
}

function getCollectionDateStatus(value, referenceDate = new Date()) {
  const collectionDate = parseDateInput(value);
  if (!collectionDate) {
    return {
      kind: "error",
      message: "Incassodatum is verplicht.",
    };
  }

  const today = startOfLocalDay(referenceDate);
  const daysUntilCollection = Math.round(
    (collectionDate.getTime() - today.getTime()) / MS_PER_DAY,
  );

  if (daysUntilCollection <= 0) {
    return {
      kind: "error",
      message: "Incassodatum moet in de toekomst liggen.",
    };
  }

  if (daysUntilCollection < MIN_COLLECTION_DATE_OFFSET_DAYS) {
    return {
      kind: "warn",
      message: COLLECTION_DATE_WARNING,
    };
  }

  return { kind: "ok" };
}

function parseDateInput(value) {
  const match = String(value || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) {
    return null;
  }

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(year, month - 1, day);

  if (
    date.getFullYear() !== year ||
    date.getMonth() !== month - 1 ||
    date.getDate() !== day
  ) {
    return null;
  }

  return date;
}

function startOfLocalDay(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}



function formatIsoDateTime(date) {
  return `${formatIsoDate(date)}T${String(date.getHours()).padStart(2, "0")}:${String(date.getMinutes()).padStart(2, "0")}:${String(date.getSeconds()).padStart(2, "0")}`;
}

function formatTimeForFileName(date) {
  return `${String(date.getHours()).padStart(2, "0")}-${String(date.getMinutes()).padStart(2, "0")}`;
}

function formatCompactTimestamp(date) {
  return `${date.getFullYear()}${String(date.getMonth() + 1).padStart(2, "0")}${String(date.getDate()).padStart(2, "0")}-${String(date.getHours()).padStart(2, "0")}${String(date.getMinutes()).padStart(2, "0")}${String(date.getSeconds()).padStart(2, "0")}`;
}

function formatAmount(value) {
  return value.toFixed(2);
}

function sumAmounts(transactions) {
  return transactions.reduce((sum, tx) => sum + tx.amount, 0);
}

function formatCompactMessageId(date) {
  return `DD${date.getFullYear()}${String(date.getMonth() + 1).padStart(2, "0")}${String(date.getDate()).padStart(2, "0")}${String(date.getHours()).padStart(2, "0")}${String(date.getMinutes()).padStart(2, "0")}${String(date.getSeconds()).padStart(2, "0")}`;
}

function xml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function escapeHtml(value) {
  return xml(value);
}

function setStatus(message, kind) {
  els.status.textContent = message;
  els.status.className = `message${kind === "error" ? " error" : kind === "warn" ? " warn" : ""}`;
  syncPreviewHeight();
}

function updateExportReadiness() {
  if (!state.transactions.length) {
    els.generateBtn.disabled = true;
    return;
  }

  const dateStatus = getCollectionDateStatus(els.collectionDate.value);
  if (dateStatus.kind === "error") {
    els.generateBtn.disabled = true;
    setStatus(dateStatus.message, "error");
    return;
  }

  els.generateBtn.disabled = false;
  const warnings = getExportWarnings();

  setStatus(
    warnings.length
      ? warnings.join("\n")
      : `${state.transactions.length} transacties geladen uit het werkboek.`,
    warnings.length ? "warn" : "ok",
  );
}

function getWorkbookWarnings() {
  const warnings = [];
  const bicFallbackCount = state.transactions.filter(
    (tx) => tx.debtorBicSource === "fallback",
  ).length;

  if (bicFallbackCount > 0) {
    warnings.push(
      `${bicFallbackCount} debiteur-BIC-waarde(n) zijn niet gevonden en krijgen NOTPROVIDED.`,
    );
  }

  return warnings;
}

function getExportWarnings(referenceDate = new Date()) {
  const warnings = getWorkbookWarnings();
  const dateStatus = getCollectionDateStatus(
    els.collectionDate.value,
    referenceDate,
  );

  if (dateStatus.kind === "warn") {
    warnings.unshift(dateStatus.message);
  }

  return warnings;
}

function setSelectedFileName(name) {
  if (!els.selectedFileName) {
    return;
  }
  if (!name) {
    els.selectedFileName.textContent = "Geen bestand geselecteerd.";
    return;
  }
  els.selectedFileName.textContent = name;
}

/**
 * handle the selected file and process its contents
 * @param {File} file The selected file to be processed.
 */
async function handleSelectedFile(file) {
  resetDownload();
  setSelectedFileName(file.name);

  try {
    const rows = await readSheet(file, { dateFormat: 'dd-mm-yyyy' })
    hydrateFromRows(rows);
  } catch (error) {
    resetState();
    setStatus(
      error.message || "Het werkboek kon niet worden gelezen.",
      "error",
    );
  }
}

function syncPreviewHeight() {
  if (!els.inputCard || !els.previewCard || !els.previewTableWrap) {
    return;
  }

  const inputHeight = els.inputCard.offsetHeight;
  if (!inputHeight) {
    return;
  }

  els.previewCard.style.height = `${inputHeight}px`;

  const cardRect = els.previewCard.getBoundingClientRect();
  const tableRect = els.previewTableWrap.getBoundingClientRect();
  const cardStyles = getComputedStyle(els.previewCard);
  const bottomPadding = Number.parseFloat(cardStyles.paddingBottom) || 0;
  const availableHeight =
    inputHeight - (tableRect.top - cardRect.top) - bottomPadding;

  if (availableHeight > 0) {
    els.previewTableWrap.style.height = `${availableHeight}px`;
  }
}
