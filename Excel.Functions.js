import { REQUIRED_FIELDS } from './Constants.js'

/**
 * Controleert of de vereiste kolommen aanwezig zijn in de rij.
 * @param {unknown[]|undefined} row - De header rij van het Excel-bestand.
 * @throws {Error} Als een vereiste kolom ontbreekt.
 * @returns {void}}
 */
export function validateHeaders(row) {
    if (typeof (row) === "undefined" || row === null) {
        throw new Error("Header row ontbreekt")
    }

    const missing = Object.values(REQUIRED_FIELDS).filter((header) => row.indexOf(header) === -1)
    if (missing.length) {
        throw new Error(`Ontbrekende verwachte kolom(men): ${missing.join(", ")}`)
    }
}