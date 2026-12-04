import fs from "node:fs"
import { readSheet } from 'read-excel-file/node'
import { validateHeaders } from './Excel.Functions.js'
import { REQUIRED_FIELDS } from './Constants.js'
import { test } from "node:test"
import * as assert from "node:assert"

test("ValidateHeaders moet een error geven als headers ontbreken", () => {
    assert.throws(() => validateHeaders(undefined), Error)
})

test("ValidateHeaders moet een error geven als vereiste headers ontbreken", () => {
    // remove one required header to simulate missing
    const headers = Object.values(REQUIRED_FIELDS).slice(1)
    assert.throws(() => validateHeaders(headers), Error)
})

test("ValidateHeaders  moet geen error geven als vereiste headers zijn opgegeven", () => {
    // include all required headers
    const headers = Object.values(REQUIRED_FIELDS)
    assert.doesNotThrow(() => validateHeaders(headers))
})

test("Een excel met ontbrekende headers moet een error geven", async () => {
    const invalid = fs.readFileSync("./test-data/invalid.xlsx")
    const data = await readSheet(invalid,{ dateFormat: 'dd-mm-yyyy'})
    assert.throws(() => validateHeaders(data[0]), Error)
})

test("Een geldige excel met alle vereiste headers moet geen error geven", async () => {
    const valid = fs.readFileSync("./test-data/valid.xlsx")
    const data = await readSheet(valid,{ dateFormat: 'dd-mm-yyyy'})
    assert.doesNotThrow(() => validateHeaders(data[0]))
})