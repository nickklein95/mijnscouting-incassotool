
/**
 * Reguliere expressies voor het valideren en opschonen van namen.
 */
export const DISALLOWED_NAME_CHARS = /[^A-Za-z0-9/\-?:().,'+ ]/g

/**
 * Reguliere expressie voor het verwijderen van combinaties van diakritische tekens.
 */
export const COMBINING_MARKS = /[\u0300-\u036f]/g

/**
 * De verplichte velden voor het incassobestand.
 * De sleutels komen overeen met de kolomnamen in het Excel-bestand.
 */
export const REQUIRED_FIELDS = {
    creditorIban: "IBAN Scouting Groep",
    creditorBic: "BIC Scouting Groep",
    creditorName: "Houdernaam Scouting Groep",
    debtorIban: "IBAN Debiteur",
    debtorBic: "BIC Debiteur",
    debtorName: "Naam debiteur",
    amount: "Openstaand bedrag",
    description: "Beschrijving bankafschrift",
    mandateId: "Mandaat Id",
    mandateDate: "Datum mandaat getekend",
    sequenceType: "Type reeks",
    dueDate: "Vervaldatum",
    invoiceNumber: "Factuurnummer",
    paymentMethod: "Betaal methode",
    status: "Status",
    creditorSchemeId: "IncassantenId"
}

/**
 * De maximale lengte van de verschillende velden in het incassobestand.
 */
export const FIELD_LIMITS = {
    messageId: 35,
    paymentInfoId: 35,
    name: 70,
    endToEndId: 35,
    mandateId: 35,
    remittance: 140,
    iban: 34,
    bic: 11,
    creditorSchemeId: 35
}