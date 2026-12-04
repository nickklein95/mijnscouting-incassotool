import { test } from "node:test"
import * as assert from "node:assert"
import {requireName, requireBicMatchesIban, getBicInstitutionCode, requireBicLength, deriveBicFromIban, enforceMaxLength, cleanName, requireText, cleanText, cleanIban, parseEuroAmount, requireMaxLength, normaliseMandateId, formatIsoDate, parseFlexibleDate, getIbanBankCode } from "./String.Functions.js"

test("cleanText moet meerdere spaties vervangen door één spatie en de tekst trimmen", () => {
    assert.strictEqual(cleanText("  test   tekst  "), "test tekst")
    assert.strictEqual(cleanText("test tekst"), "test tekst")
})

test("cleanText ondersteunt null en undefined en getallen", () => {
    assert.strictEqual(cleanText(null), "")
    assert.strictEqual(cleanText(undefined), "")
    assert.strictEqual(cleanText(123), "123")
})

test("cleanIban moet spaties verwijderen en hoofdletters zetten", () => {
    assert.strictEqual(cleanIban(" NL12 ABNA 3456 7890 12 "), "NL12ABNA3456789012")
    assert.strictEqual(cleanIban("nl12abna3456789012"), "NL12ABNA3456789012")
})

test("parseEuroAmount moet bedragen correct retourneren", () => {
    assert.strictEqual(parseEuroAmount("EUR 1.234,56"), 1234.56)
    assert.strictEqual(parseEuroAmount("EUR 1,234.56"), 1234.56)
    assert.strictEqual(parseEuroAmount("1234,56"), 1234.56)
    assert.strictEqual(parseEuroAmount("1234.56"), 1234.56)
    assert.strictEqual(parseEuroAmount(1234.56), 1234.56)
    assert.strictEqual(parseEuroAmount("1.234"), 1.23)
    assert.strictEqual(parseEuroAmount("1,234"), 1.23)
    assert.throws(() => parseEuroAmount("", "FieldLabel"), new Error(`"FieldLabel" ontbreekt`))
})

test("requireMaxLength moet tekst valideren op maximale lengte", () => {
    assert.strictEqual(requireMaxLength("test", "FieldLabel", 10), "test")
    assert.throws(() => requireMaxLength("", "FieldLabel", 10), new Error(`"FieldLabel" ontbreekt`))
    assert.throws(() => requireMaxLength("12345678901", "FieldLabel", 10), new Error(`"FieldLabel" is langer dan 10 tekens`))
})

test("requireText moet een error geven als de tekst leeg is", () => {
    assert.throws(() => requireText("", "FieldLabel"), new Error(`"FieldLabel" ontbreekt`))
    assert.doesNotThrow(() => requireText("valid text", "FieldLabel"))
})

test("normaliseMandateId moet mandaat-ID's correct normaliseren", () => {
    assert.strictEqual(normaliseMandateId("  test_mandate  ", "FieldLabel"), "test-mandate")
})

test("formatIsoDate moet datums correct formatteren", () => {
    const date = new Date(2024, 5, 7)
    assert.strictEqual(formatIsoDate(date), "2024-06-07")
})

test("parseFlexibleDate moet flexibele datuminput correct parsen", () => {
    assert.strictEqual(parseFlexibleDate("2024-06-07"), "2024-06-07")
    assert.strictEqual(parseFlexibleDate("2024-JUN-07"), "2024-06-07")
    assert.strictEqual(parseFlexibleDate("07-06-2024"), "2024-06-07")
    assert.strictEqual(parseFlexibleDate(new Date(2024, 5, 7)), "2024-06-07")
    assert.throws(() => parseFlexibleDate("invalid date", "FieldLabel"), new Error(`Ongeldige waarde voor "FieldLabel": invalid date`))
    assert.throws(() => parseFlexibleDate("", "FieldLabel"), new Error(`"${"FieldLabel"}" ontbreekt`))
})
test("getIbanBankCode moet de bankcode correct afleiden uit een IBAN", () => {
    assert.strictEqual(getIbanBankCode("NL12ABNA3456789012"), "ABNA")
    assert.strictEqual(getIbanBankCode(" nl12 abna 3456 7890 12 "), "ABNA")
})

test("cleanName moet namen correct opschonen", () => {
    assert.strictEqual(cleanName("  John   Doe  "), "John Doe")
    assert.strictEqual(cleanName("Jöhn Döé"), "John Doe")
})

test("enforceMaxLength moet tekst valideren op maximale lengte", () => {
    assert.strictEqual(enforceMaxLength("test", "FieldLabel", 10), "test")
    assert.throws(() => enforceMaxLength("12345678901", "FieldLabel", 10), new Error(`"FieldLabel" is langer dan 10 tekens`))
})

test("deriveBicFromIban moet de BIC correct afleiden uit een IBAN", () => {
    assert.strictEqual(deriveBicFromIban("NL12ABNA3456789012"), "ABNANL2A")
    assert.strictEqual(deriveBicFromIban(" nl12 abna 3456 7890 12 "), "ABNANL2A")
    assert.strictEqual(deriveBicFromIban("NO12 abna 3456 7890 12 "), "")
    assert.strictEqual(deriveBicFromIban("NL12 CDEF 3456 7890 12 "), "")
})

test("requireBicLength moet BIC's valideren op lengte", () => {
    assert.strictEqual(requireBicLength("ABNANL2A", "FieldLabel"), "ABNANL2A")
    assert.throws(() => requireBicLength("ABNANL", "FieldLabel"), new Error(`"FieldLabel" moet 8 of 11 tekens bevatten`))
    assert.throws(() => requireBicLength("ABNANL2A1234", "FieldLabel"), new Error(`"FieldLabel" is langer dan 11 tekens`))
})

test("getBicInstitutionCode moet de institution code correct afleiden uit een BIC", () => {
    assert.strictEqual(getBicInstitutionCode("ABNANL2A"), "ABNANL2A")
    assert.strictEqual(getBicInstitutionCode("ABNANL2A123"), "ABNANL2A")
    assert.strictEqual(getBicInstitutionCode(""), "")
})  

test("requireBicMatchesIban moet controleren of de BIC overeenkomt met de afgeleide BIC van de IBAN", () => {
    assert.doesNotThrow(() => requireBicMatchesIban("ABNANL2A", "ABNANL2A", "NL12ABNA3456789012", "FieldLabel"))
    assert.throws(() => requireBicMatchesIban("ABNANL2A", "DEUTNL2A", "NL12ABNA3456789012", "FieldLabel"), new Error(`"FieldLabel" (ABNANL2A) komt niet overeen met DEUTNL2A, afgeleid uit bankcode ABNA in IBAN NL12ABNA3456789012`))      
    assert.strictEqual(requireBicMatchesIban("NOTPROVIDED", "ABNANL2A", "NL12ABNA3456789012", "FieldLabel"), undefined)
})

test("requireName moet de naam valideren en niet leeg laten", () => {
    assert.strictEqual(requireName("John Doe", "FieldLabel"), "John Doe")
    assert.throws(() => requireName("", "FieldLabel"), new Error(`"FieldLabel" ontbreekt`))
})