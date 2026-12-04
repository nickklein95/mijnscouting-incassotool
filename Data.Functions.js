import { cleanIban, cleanText, parseEuroAmount, requireMaxLength, normaliseMandateId, cleanName, parseFlexibleDate, deriveBicFromIban, requireBicLength, requireBicMatchesIban, requireText, requireName, enforceMaxLength } from "./String.Functions.js"
import { FIELD_LIMITS, REQUIRED_FIELDS } from "./Constants.js"
import { validateHeaders } from "./Excel.Functions.js"

/**
 * Retourneer een kolomwaarde uit de rij op basis van de header.
 * @param {string} field - De naam van de kolom.
 * @param {unknown[]} header - De header rij van het Excel-blad.
 * @param {unknown[]} row - De rij waaruit de waarde moet worden gehaald.
 * @returns {unknown} De waarde van de kolom in de rij, of undefined als de kolom niet bestaat.
 */
export function getRowValue(field, header, row) {
    const index = header.indexOf(field)
    return index !== -1 ? row[index] : undefined
}

/**
 * Controleer of the row moet worden verwerkt op basis van de aanwezigheid van vereiste velden.
 * @param {unknown[]|undefined} header The header row from the Excel sheet.
 * @param {unknown[]} row The rij
 * @returns true als de betaalmethode op incasso staat an van de velden debtorName, debtorIban, mandateId, invoiceNumber en amount er 3 zijn.
 */
export function shouldParseRow(header, row) {
    if (typeof (header) === "undefined" || header === null) {
        throw new Error("Header row ontbreekt")
    }
    const paymentMethod = cleanText(getRowValue(REQUIRED_FIELDS.paymentMethod, header, row)).toLowerCase()
    const debtorName = cleanText(getRowValue(REQUIRED_FIELDS.debtorName, header, row))
    const debtorIban = cleanIban(getRowValue(REQUIRED_FIELDS.debtorIban, header, row))
    const mandateId = cleanText(getRowValue(REQUIRED_FIELDS.mandateId, header, row))
    const invoiceNumber = cleanText(getRowValue(REQUIRED_FIELDS.invoiceNumber, header, row))
    const amountRaw = cleanText(getRowValue(REQUIRED_FIELDS.amount, header, row))

    if (paymentMethod === "incasso") {
        return true
    }

    const signals = [
        debtorName,
        debtorIban,
        mandateId,
        invoiceNumber,
        amountRaw,
    ].filter(Boolean).length

    return signals >= 3
}

/**
 * Normaliseer de BIC van de crediteur.
 * @param {unknown[]} header De header rij van het Excel-blad.
 * @param {unknown[]} row De rij met gegevens.
 * @returns {string} De genormaliseerde BIC van de crediteur.
 */
export function normaliseCreditorBic(header, row) {
    const creditorIban = cleanIban(getRowValue(REQUIRED_FIELDS.creditorIban, header, row))
    const creditorBicValue = cleanText(
        getRowValue(REQUIRED_FIELDS.creditorBic, header, row),
    ).toUpperCase()
    const derivedBic = deriveBicFromIban(creditorIban)
    if (creditorBicValue) {
        const creditorBic = requireBicLength(
            creditorBicValue,
            REQUIRED_FIELDS.creditorBic,
        )
        requireBicMatchesIban(
            creditorBic,
            derivedBic,
            creditorIban,
            REQUIRED_FIELDS.creditorBic,
        )
        return creditorBic
    }

    return derivedBic
        ? requireBicLength(derivedBic, `${REQUIRED_FIELDS.creditorBic} (afgeleid)`)
        : ""
}

/**
 * Maak een object met genormaliseerde waarden uit de rij.
 * @param {unknown[]|undefined} header - De header rij van het Excel-blad.
 * @param {unknown[]} row - De rij met gegevens.
 * @param {number} rowNumber - Het rijnummer in het Excel-blad.
 * @returns {({include:false,rowNumber:number,error?:string}|({include:true,rowNumber:number,amount:number,debtorIban:string,mandateId:string,invoiceNumber:string,dueDate:string,creditorIban:string,creditorBic:string, creditorName:string,creditorSchemeId:string,debtorBic:string,debtorName:string,debtorBicSource:string,description:string,mandateDate:string,error?:string}))} Een object met genormaliseerde waarden en een include-flag.
 */
export function normaliseRow(header, row, rowNumber) {
    try {
        if (typeof (header) === "undefined" || header === null) {
            throw new Error("Header row ontbreekt")
        }

        const paymentMethod = String(getRowValue(REQUIRED_FIELDS.paymentMethod, header, row) || "")
            .trim()
            .toLowerCase()
        if (!paymentMethod) {
            throw new Error(`"${REQUIRED_FIELDS.paymentMethod}" ontbreekt`)
        }
        if (paymentMethod !== "incasso") {
            return {
                include: false,
                rowNumber,
            }
        }

        const amount = parseEuroAmount(
            getRowValue(REQUIRED_FIELDS.amount, header, row),
            REQUIRED_FIELDS.amount,
        )
        const debtorIban = requireMaxLength(
            cleanIban(getRowValue(REQUIRED_FIELDS.debtorIban, header, row)),
            REQUIRED_FIELDS.debtorIban,
            FIELD_LIMITS.iban,
        )
        const debtorName = requireMaxLength(
            cleanName(getRowValue(REQUIRED_FIELDS.debtorName, header, row)),
            REQUIRED_FIELDS.debtorName,
            FIELD_LIMITS.name,
        )
        const mandateId = normaliseMandateId(
            getRowValue(REQUIRED_FIELDS.mandateId, header, row),
            REQUIRED_FIELDS.mandateId,
        )
        const invoiceNumber = requireMaxLength(
            cleanText(getRowValue(REQUIRED_FIELDS.invoiceNumber, header, row)),
            REQUIRED_FIELDS.invoiceNumber,
            FIELD_LIMITS.endToEndId,
        )
        const dueDate = parseFlexibleDate(
            getRowValue(REQUIRED_FIELDS.dueDate, header, row),
            REQUIRED_FIELDS.dueDate,
        )

        // can't reach
        /* node:coverage ignore next 3 */
        if (!debtorIban) {
            throw new Error(`"${REQUIRED_FIELDS.debtorIban}" ontbreekt`)
        }

        /* node:coverage ignore next 3 */
        if (!debtorName) {
            throw new Error(`"${REQUIRED_FIELDS.debtorName}" ontbreekt`)
        }

        /* node:coverage ignore next 3 */
        if (!mandateId) {
            throw new Error(`"${REQUIRED_FIELDS.mandateId}" ontbreekt`)
        }

        /* node:coverage ignore next 3 */
        if (!invoiceNumber) {
            throw new Error(`"${REQUIRED_FIELDS.invoiceNumber}" ontbreekt`)
        }
        if (amount <= 0) {
            throw new Error(`"${REQUIRED_FIELDS.amount}" moet groter zijn dan 0`)
        }

        const debtorBicValue = cleanText(
            getRowValue(REQUIRED_FIELDS.debtorBic, header, row),
        ).toUpperCase()
        const derivedBic = deriveBicFromIban(debtorIban)

        let debtorBic = ""
        let debtorBicSource = "missing"
        if (debtorBicValue && debtorBicValue !== "NONE") {
            debtorBic = requireBicLength(debtorBicValue, REQUIRED_FIELDS.debtorBic)
            requireBicMatchesIban(
                debtorBic,
                derivedBic,
                debtorIban,
                REQUIRED_FIELDS.debtorBic,
            )
            debtorBicSource = "sheet"
        } else if (derivedBic) {
            debtorBic = requireBicLength(
                derivedBic,
                `${REQUIRED_FIELDS.debtorBic} (afgeleid)`,
            )
            debtorBicSource = "iban"
        } else {
            debtorBic = "NOTPROVIDED"
            debtorBicSource = "fallback"
        }

        return {
            include: true,
            rowNumber,
            creditorIban: requireMaxLength(
                cleanIban(
                    requireText(
                        getRowValue(REQUIRED_FIELDS.creditorIban, header, row),
                        REQUIRED_FIELDS.creditorIban,
                    ),
                ),
                REQUIRED_FIELDS.creditorIban,
                FIELD_LIMITS.iban,
            ),
            creditorBic: normaliseCreditorBic(header, row),
            creditorName: requireMaxLength(
                requireName(
                    getRowValue(REQUIRED_FIELDS.creditorName, header, row),
                    REQUIRED_FIELDS.creditorName,
                ),
                REQUIRED_FIELDS.creditorName,
                FIELD_LIMITS.name,
            ),
            creditorSchemeId: requireMaxLength(
                requireText(
                    getRowValue(REQUIRED_FIELDS.creditorSchemeId, header, row),
                    REQUIRED_FIELDS.creditorSchemeId,
                ).toUpperCase(),
                REQUIRED_FIELDS.creditorSchemeId,
                FIELD_LIMITS.creditorSchemeId,
            ),
            debtorIban,
            debtorBic,
            debtorBicSource,
            debtorName,
            amount,
            description: enforceMaxLength(
                cleanText(getRowValue(REQUIRED_FIELDS.description, header, row)),
                REQUIRED_FIELDS.description,
                FIELD_LIMITS.remittance,
            ),
            mandateId,
            mandateDate: parseFlexibleDate(
                getRowValue(REQUIRED_FIELDS.mandateDate, header, row),
                REQUIRED_FIELDS.mandateDate,
            ),
            dueDate,
            invoiceNumber,
        }
    } catch (error) {
        return {
            include: false,
            rowNumber,
            error: error instanceof Error ? error.message || "Ongeldige gegevens" : "Ongeldige gegevens",
        }
    }
}

/**
 * Normaliseer de rijden naar objecten
 * @param {unknown[][]} rows - de rijen van het Excel-blad, inclusief de header als eerste rij
 * @returns 
 */
export function getNormalisedRows(rows) {
    const header = rows[0]
    validateHeaders(header)
    const candidateRows = rows
        .filter((_, index) => index > 0)    // skip de header
        .map((row, index) => ({ row, rowNumber: index + 2 })) // worksheet rows are one-based and include the header
        .filter(({ row }) => shouldParseRow(header, row))   // filter alleen de rijen die verwerkt moeten worden

    const normalisedRows = candidateRows.map(({ row, rowNumber }) =>
        normaliseRow(header, row, rowNumber),
    )
    return normalisedRows
}