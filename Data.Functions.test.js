import * as assert from "node:assert"
import { test } from "node:test"
import { normaliseCreditorBic, getRowValue, shouldParseRow, normaliseRow, getNormalisedRows } from "./Data.Functions.js"
import { REQUIRED_FIELDS } from "./Constants.js"

test("het moet mogelijk zijn om een kolomwaarde uit een rij te halen", () => {
    const header = ["paymentMethod", "debtorName", "debtorIban", "mandateId", "invoiceNumber", "amount"]
    const row = ["incasso", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100"]
    assert.strictEqual(getRowValue("paymentMethod", header, row), "incasso")
    assert.strictEqual(getRowValue("debtorName", header, row), "John Doe")
    assert.strictEqual(getRowValue("debtorIban", header, row), "NL12ABNA3456789012")
    assert.strictEqual(getRowValue("mandateId", header, row), "MID123")
    assert.strictEqual(getRowValue("invoiceNumber", header, row), "INV123")
    assert.strictEqual(getRowValue("amount", header, row), "100")
    assert.strictEqual(getRowValue("nonexistent", header, row), undefined)
})

test("het moet mogelijk zijn om te controleren of een rij verwerkt moet worden", () => {
    const header = [REQUIRED_FIELDS.paymentMethod, REQUIRED_FIELDS.debtorName, REQUIRED_FIELDS.debtorIban, REQUIRED_FIELDS.mandateId, REQUIRED_FIELDS.invoiceNumber, REQUIRED_FIELDS.amount]
    const row1 = ["incasso", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100"]
    assert.strictEqual(shouldParseRow(header, row1), true)

    const row2 = ["incasso", "", "", "", "", ""]
    assert.strictEqual(shouldParseRow(header, row2), true)

    const row3 = ["factuur", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100"]
    assert.strictEqual(shouldParseRow(header, row3), true)

    const row4 = ["factuur", "John Doe", "NL12ABNA3456789012", "", "", ""]
    assert.strictEqual(shouldParseRow(header, row4), false)

    assert.throws(() => shouldParseRow(undefined, []), new Error("Header row ontbreekt"))
})

test("normaliseRow geeft error bij ontbreken header", () => {
    const actual = normaliseRow(undefined, [], 1)
    assert.strictEqual(actual.include, false)
    assert.strictEqual(actual.error, "Header row ontbreekt")
})

test("normaliseRow geeft error bij ontbreken of ongeldige paymentMethod", () => {
    const header = [REQUIRED_FIELDS.paymentMethod, REQUIRED_FIELDS.debtorName, REQUIRED_FIELDS.debtorIban, REQUIRED_FIELDS.mandateId, REQUIRED_FIELDS.invoiceNumber, REQUIRED_FIELDS.amount]
    const row1 = ["", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100"]
    const result1 = normaliseRow(header, row1, 1)
    assert.strictEqual(result1.include, false)
    assert.strictEqual(result1.error, `"${REQUIRED_FIELDS.paymentMethod}" ontbreekt`)

    const row2 = ["factuure", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100"]
    const result2 = normaliseRow(header, row2, 1)
    assert.strictEqual(result2.include, false)
})

test("normaliseRow geeft correcte waarde terug", () => {
    const header = [
        REQUIRED_FIELDS.paymentMethod,
        REQUIRED_FIELDS.debtorName,
        REQUIRED_FIELDS.debtorIban,
        REQUIRED_FIELDS.mandateId,
        REQUIRED_FIELDS.invoiceNumber,
        REQUIRED_FIELDS.amount,
        REQUIRED_FIELDS.dueDate,
        REQUIRED_FIELDS.creditorIban,
        REQUIRED_FIELDS.creditorBic,
        REQUIRED_FIELDS.creditorName,
        REQUIRED_FIELDS.creditorSchemeId,
        REQUIRED_FIELDS.mandateDate
    ]
    const row = ["incasso", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100", "2024-06-30", "NL12ABNA3456789012", "ABNANL2A", "John Doe Houder", "SCHEME123", "2024-06-01"]
    const result = normaliseRow(header, row, 1)
    assert.strictEqual(result.include, true)
    if (result.include == true) {
        assert.deepStrictEqual(result["include"], true)
        assert.strictEqual(result["rowNumber"], 1)
        assert.strictEqual(result["creditorIban"], "NL12ABNA3456789012")
        assert.strictEqual(result["creditorBic"], "ABNANL2A")
        assert.strictEqual(result["creditorName"], "John Doe Houder")
        assert.strictEqual(result["creditorSchemeId"], "SCHEME123")
        assert.strictEqual(result["debtorIban"], "NL12ABNA3456789012")
        assert.strictEqual(result["debtorBic"], "ABNANL2A")
        assert.strictEqual(result["debtorBicSource"], "iban")
        assert.strictEqual(result["debtorName"], "John Doe")
        assert.strictEqual(result["amount"], 100)
        assert.strictEqual(result["description"], "")
        assert.strictEqual(result["mandateId"], "MID123")
        assert.strictEqual(result["mandateDate"], "2024-06-01")
        assert.strictEqual(result["dueDate"], "2024-06-30")
        assert.strictEqual(result["invoiceNumber"], "INV123")
    } else {
        assert.fail("Expected row to be included, but it was not")
    }
})

test("normaliseRow geeft validatie errors", () => {
    const header = [
        REQUIRED_FIELDS.paymentMethod,
        REQUIRED_FIELDS.debtorName,
        REQUIRED_FIELDS.debtorIban,
        REQUIRED_FIELDS.mandateId,
        REQUIRED_FIELDS.invoiceNumber,
        REQUIRED_FIELDS.amount,
        REQUIRED_FIELDS.dueDate,
        REQUIRED_FIELDS.creditorIban,
        REQUIRED_FIELDS.creditorBic,
        REQUIRED_FIELDS.creditorName,
        REQUIRED_FIELDS.creditorSchemeId,
        REQUIRED_FIELDS.mandateDate,
        REQUIRED_FIELDS.debtorBic
    ]
    const row = ["incasso", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "-100", "2024-06-30", "NL12ABNA3456789012", "ABNANL2A", "John Doe Houder", "SCHEME123", "2024-06-01", ""]
    const value = normaliseRow(header, row, 1)

    assert.strictEqual(value.include, false)
    assert.strictEqual(value.rowNumber, 1)
    assert.strictEqual(value.error, `"${REQUIRED_FIELDS.amount}" moet groter zijn dan 0`)
})

test("debitorBicSource moet correct worden ingesteld", () => {
    const header = [
        REQUIRED_FIELDS.paymentMethod,
        REQUIRED_FIELDS.debtorName,
        REQUIRED_FIELDS.debtorIban,
        REQUIRED_FIELDS.mandateId,
        REQUIRED_FIELDS.invoiceNumber,
        REQUIRED_FIELDS.amount,
        REQUIRED_FIELDS.dueDate,
        REQUIRED_FIELDS.creditorIban,
        REQUIRED_FIELDS.creditorBic,
        REQUIRED_FIELDS.creditorName,
        REQUIRED_FIELDS.creditorSchemeId,
        REQUIRED_FIELDS.mandateDate,
        REQUIRED_FIELDS.debtorBic
    ]
    const row1 = ["incasso", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100", "2024-06-30", "NL12ABNA3456789012", "ABNANL2A", "John Doe Houder", "SCHEME123", "2024-06-01", ""]
    const value1 = normaliseRow(header, row1, 1)
    assert.strictEqual(value1.include, true)
    assert.strictEqual(value1.debtorBicSource, "iban")

    const row2 = ["incasso", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100", "2024-06-30", "NL12ABNA3456789012", "ABNANL2A", "John Doe Houder", "SCHEME123", "2024-06-01", "ABNANL2A"]
    const value2 = normaliseRow(header, row2, 1)
    assert.strictEqual(value2.include, true)
    assert.strictEqual(value2.rowNumber, 1)
    assert.strictEqual(value2.debtorBicSource, "sheet")

    const row3 = ["incasso", "John Doe", "NL12XXXX3456789012", "MID123", "INV123", "100", "2024-06-30", "NL12ABNA3456789012", "ABNANL2A", "John Doe Houder", "SCHEME123", "2024-06-01", "NONE"]
    const value3 = normaliseRow(header, row3, 1)
    assert.strictEqual(value3.include, true)
    assert.strictEqual(value3.rowNumber, 1)
    assert.strictEqual(value3.debtorBicSource, "fallback")
})

test("normaliseCreditorBic moet de BIC normaliseren", () => {
    const header = [REQUIRED_FIELDS.creditorIban, REQUIRED_FIELDS.creditorBic]
    const row1 = ["NL12ABNA3456789012", "ABNANL2A"]
    const result1 = normaliseCreditorBic(header, row1)
    assert.strictEqual(result1, "ABNANL2A")

    const row2 = ["NL12ABNA3456789012", ""]
    const result2 = normaliseCreditorBic(header, row2)
    assert.strictEqual(result2, "ABNANL2A")
})

test("getNormalisedRows moet de rijen normaliseren", () => {
    const header = [
        REQUIRED_FIELDS.paymentMethod,
        REQUIRED_FIELDS.debtorName,
        REQUIRED_FIELDS.debtorIban,
        REQUIRED_FIELDS.mandateId,
        REQUIRED_FIELDS.invoiceNumber,
        REQUIRED_FIELDS.amount,
        REQUIRED_FIELDS.dueDate,
        REQUIRED_FIELDS.creditorIban,
        REQUIRED_FIELDS.creditorBic,
        REQUIRED_FIELDS.creditorName,
        REQUIRED_FIELDS.creditorSchemeId,
        REQUIRED_FIELDS.mandateDate,
        REQUIRED_FIELDS.debtorBic,
        REQUIRED_FIELDS.description,
        REQUIRED_FIELDS.sequenceType,
        REQUIRED_FIELDS.status
    ]
    const row1 = ["incasso", "John Doe", "NL12ABNA3456789012", "MID123", "INV123", "100", "2024-06-30", "NL12ABNA3456789012", "ABNANL2A", "John Doe Houder", "SCHEME123", "2024-06-01", "", "Description", "RCUR", "PENDING"]
    const normalisedRows = getNormalisedRows([header, row1])
    const normalisedRow = normalisedRows[0]
    assert.strictEqual(normalisedRows.length, 1)
    if (normalisedRow) {
        assert.strictEqual(typeof (normalisedRow), "object")
        assert.strictEqual(normalisedRow.include, true)
        assert.strictEqual(normalisedRow.rowNumber, 2)
    } else {
        assert.fail("Normalised rows should not be empty")
    }

})