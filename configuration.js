/* =========================================================
   PROJECT C
   Configuration Reader
   Version 0.3.1
   ========================================================= */


/* =========================================================
   ACCOMMODATION CONFIGURATION SCHEMA
   ========================================================= */

const PC_ACCOMMODATION_CONFIG = {

    CONFIG: {

        tblRoomTypes: [
            "RoomCode",
            "RoomName",
            "Inventory",
            "SGL",
            "DBL",
            "TRPL",
            "QUAD",
            "ExtraBedRequiredForTriple",
            "Active"
        ],

        tblRateBasis: [
            "RateBasisCode",
            "RateBasisName",
            "BreakfastIncluded",
            "Active"
        ],

        tblFinancialSettings: [
            "SettingCode",
            "SettingName",
            "Value",
            "Unit"
        ],

        tblVATRates: [
            "VATCode",
            "VATName",
            "VATRate",
            "Active"
        ],

        tblSystemSettings: [
            "SettingCode",
            "SettingName",
            "Value",
            "Unit"
        ]
    },

    RATES: {

        tblRoomSupplements: [
            "RateYear",
            "SupplementCode",
            "SupplementName",
            "Price",
            "PricingUnit",
            "Active"
        ],

        tblSeasons: [
            "RateYear",
            "SeasonCode",
            "StartMonth",
            "StartDay",
            "EndMonth",
            "EndDay"
        ],

        tblRateBrackets: [
            "RateYear",
            "BracketCode",
            "BracketName",
            "MinRoomNights",
            "MaxRoomNights"
        ],

        tblRoomRates: [
            "RateYear",
            "RoomCode",
            "SeasonCode",
            "RN1",
            "RN2",
            "RN3"
        ]
    }
};


/* =========================================================
   CONFIGURATION HELPERS
   ========================================================= */

function pcConfigText(value) {

    return String(value ?? "").trim();
}


function pcConfigCode(value) {

    return pcConfigText(value).toUpperCase();
}


function pcConfigIsBlank(value) {

    return pcConfigText(value) === "";
}


function pcConfigIsActive(value) {

    return pcConfigCode(value) === "YES";
}


function pcConfigReadRecords(headers, rows) {

    return rows

        .filter(row =>
            row.some(value =>
                !pcConfigIsBlank(value)
            )
        )

        .map(row => {

            const record = {};

            headers.forEach((header, index) => {

                record[header] = row[index];
            });

            return record;
        });
}


/* =========================================================
   SETTING LOOKUP
   ========================================================= */

function pcConfigGetSetting(records, settingCode) {

    const code = pcConfigCode(settingCode);

    const matches = records.filter(record =>

        pcConfigCode(record.SettingCode) === code
    );

    if (matches.length !== 1) {

        throw new Error(
            "Expected exactly one setting: " + code
        );
    }

    const value = matches[0].Value;

    if (pcConfigIsBlank(value)) {

        throw new Error(
            "Configuration setting is empty: " + code
        );
    }

    return value;
}


/* =========================================================
   NUMERIC CONFIGURATION VALIDATION
   ========================================================= */

function pcConfigNumber(value, label, min = 0, max = Infinity) {

    if (
        typeof value !== "number" ||
        !Number.isFinite(value) ||
        value < min ||
        value > max
    ) {

        throw new Error(
            "Invalid numeric configuration: " + label
        );
    }

    return value;
}


/* =========================================================
   READ CONFIGURATION TABLES
   ========================================================= */

async function readProjectCAccommodationConfig(context) {

    const worksheets = context.workbook.worksheets;

    const sheetReferences = {};

    const tableReferences = [];

    const data = {};


    /* Locate required worksheets */

    for (
        const sheetName of
        Object.keys(PC_ACCOMMODATION_CONFIG)
    ) {

        sheetReferences[sheetName] =
            worksheets.getItemOrNullObject(sheetName);
    }

    await context.sync();


    /* Locate required tables */

    for (
        const [sheetName, tables] of
        Object.entries(PC_ACCOMMODATION_CONFIG)
    ) {

        const sheet = sheetReferences[sheetName];

        if (sheet.isNullObject) {

            throw new Error(
                "Configuration worksheet not found: " +
                sheetName
            );
        }

        for (
            const [tableName, requiredHeaders] of
            Object.entries(tables)
        ) {

            tableReferences.push({

                tableName,

                requiredHeaders,

                table:
                    sheet.tables.getItemOrNullObject(
                        tableName
                    )
            });
        }
    }

    await context.sync();


    /* Load table headers and values */

    for (const reference of tableReferences) {

        if (reference.table.isNullObject) {

            throw new Error(
                "Configuration table not found: " +
                reference.tableName
            );
        }

        reference.headers =
            reference.table.getHeaderRowRange();

        reference.range =
            reference.table.getRange();

        reference.headers.load("values");

        reference.range.load("values");

        reference.table.load("showTotals");
    }

    await context.sync();


    /* Validate headers and convert rows to records */

    for (const reference of tableReferences) {

        const headers =
            reference.headers.values[0]
                .map(pcConfigText);

        for (
            const requiredHeader of
            reference.requiredHeaders
        ) {

            if (!headers.includes(requiredHeader)) {

                throw new Error(
                    reference.tableName +
                    ": missing column " +
                    requiredHeader
                );
            }
        }

        if (new Set(headers).size !== headers.length) {

            throw new Error(
                "Duplicate configuration headers: " +
                reference.tableName
            );
        }

        const rows =
            reference.range.values.slice(
                1,
                reference.table.showTotals
                    ? -1
                    : undefined
            );

        data[reference.tableName] =
            pcConfigReadRecords(headers, rows);
    }


    /* Verify workbook identity */

    const systemId = pcConfigCode(
        pcConfigGetSetting(
            data.tblSystemSettings,
            "SYSTEM_ID"
        )
    );

    const environment = pcConfigCode(
        pcConfigGetSetting(
            data.tblSystemSettings,
            "ENVIRONMENT"
        )
    );

    const schemaVersion = pcConfigGetSetting(
        data.tblSystemSettings,
        "SCHEMA_VERSION"
    );

    if (
        systemId !== "PROJECT_C" ||
        environment !== "DEVELOPMENT" ||
        schemaVersion !== 1
    ) {

        throw new Error(
            "Unexpected Project C workbook identity, " +
            "environment or schema version."
        );
    }


    /* Read active room types */

    const roomTypes =
        data.tblRoomTypes.filter(record =>
            pcConfigIsActive(record.Active)
        );

    if (roomTypes.length === 0) {

        throw new Error(
            "No active room types found."
        );
    }

    const roomCodes = new Set();

    const roomNames = new Set();

    let totalInventory = 0;

    for (const room of roomTypes) {

        const code = pcConfigCode(room.RoomCode);

        const name = pcConfigCode(room.RoomName);

        if (
            !code ||
            !name ||
            roomCodes.has(code) ||
            roomNames.has(name)
        ) {

            throw new Error(
                "Missing or duplicate active room identity."
            );
        }

        roomCodes.add(code);

        roomNames.add(name);

        const inventory = pcConfigNumber(
            room.Inventory,
            room.RoomName + " inventory"
        );

        if (!Number.isSafeInteger(inventory)) {

            throw new Error(
                "Room inventory must be an integer."
            );
        }

        totalInventory += inventory;

        for (const field of [
            "SGL",
            "DBL",
            "TRPL",
            "QUAD",
            "ExtraBedRequiredForTriple"
        ]) {

            if (
                !["YES", "NO"].includes(
                    pcConfigCode(room[field])
                )
            ) {

                throw new Error(
                    room.RoomName +
                    ": invalid " + field
                );
            }
        }
    }


    /* Read financial settings */

    const currency = pcConfigCode(
        pcConfigGetSetting(
            data.tblFinancialSettings,
            "CURRENCY"
        )
    );

    const breakfastPrice = pcConfigNumber(
        pcConfigGetSetting(
            data.tblFinancialSettings,
            "BREAKFAST_PRICE"
        ),
        "BREAKFAST_PRICE"
    );

    const cityTaxEUR = pcConfigNumber(
        pcConfigGetSetting(
            data.tblFinancialSettings,
            "CITY_TAX_EUR"
        ),
        "CITY_TAX_EUR"
    );

    const cityTaxRON = pcConfigNumber(
        pcConfigGetSetting(
            data.tblFinancialSettings,
            "CITY_TAX_RON"
        ),
        "CITY_TAX_RON"
    );

    const priceDecimals = pcConfigNumber(
        pcConfigGetSetting(
            data.tblFinancialSettings,
            "PRICE_DECIMALS"
        ),
        "PRICE_DECIMALS",
        0,
        6
    );

    if (!Number.isInteger(priceDecimals)) {

        throw new Error(
            "PRICE_DECIMALS must be an integer."
        );
    }

    const pricesIncludeVAT = pcConfigCode(
        pcConfigGetSetting(
            data.tblFinancialSettings,
            "PRICES_INCLUDE_VAT"
        )
    );

    if (
        !["YES", "NO"].includes(pricesIncludeVAT)
    ) {

        throw new Error(
            "Invalid PRICES_INCLUDE_VAT setting."
        );
    }


    /* Read active VAT rates */

    const vatRates = {};

    for (const record of data.tblVATRates) {

        if (!pcConfigIsActive(record.Active)) {

            continue;
        }

        const code = pcConfigCode(record.VATCode);

        if (
            !code ||
            Object.prototype.hasOwnProperty.call(
                vatRates,
                code
            )
        ) {

            throw new Error(
                "Missing or duplicate active VAT code."
            );
        }

        vatRates[code] = pcConfigNumber(
            record.VATRate,
            "VAT " + code,
            0,
            1
        );
    }

    for (const code of ["REDUCED", "STANDARD"]) {

        if (
            !Object.prototype.hasOwnProperty.call(
                vatRates,
                code
            )
        ) {

            throw new Error(
                "Required VAT code not found: " + code
            );
        }
    }


    /* Read operational settings */

    const extraBedInventory = pcConfigNumber(
        pcConfigGetSetting(
            data.tblSystemSettings,
            "EXTRA_BED_INVENTORY"
        ),
        "EXTRA_BED_INVENTORY"
    );

    if (!Number.isSafeInteger(extraBedInventory)) {

        throw new Error(
            "Extra bed inventory must be an integer."
        );
    }

    const startYear = pcConfigNumber(
        pcConfigGetSetting(
            data.tblSystemSettings,
            "START_YEAR"
        ),
        "START_YEAR",
        1900,
        9999
    );

    if (!Number.isInteger(startYear)) {

        throw new Error(
            "START_YEAR must be an integer."
        );
    }

    const twinConversion = pcConfigCode(
        pcConfigGetSetting(
            data.tblSystemSettings,
            "TWC_CONVERSION"
        )
    );

    if (!["YES", "NO"].includes(twinConversion)) {

        throw new Error(
            "Invalid TWC_CONVERSION setting."
        );
    }

    const seasonBasis = pcConfigCode(
        pcConfigGetSetting(
            data.tblSystemSettings,
            "SEASON_BASIS"
        )
    );

    const manualRateOverride = pcConfigCode(
        pcConfigGetSetting(
            data.tblSystemSettings,
            "MANUAL_RATE_OVERRIDE"
        )
    );

    if (!["YES", "NO"].includes(manualRateOverride)) {

        throw new Error(
            "Invalid MANUAL_RATE_OVERRIDE setting."
        );
    }


    /* Return structured configuration */

    return {

        systemId,

        environment,

        schemaVersion,

        startYear,

        roomTypes,

        totalInventory,

        rateBasis:
            data.tblRateBasis.filter(record =>
                pcConfigIsActive(record.Active)
            ),

        financial: {

            currency,

            breakfastPrice,

            cityTaxEUR,

            cityTaxRON,

            priceDecimals,

            pricesIncludeVAT:
                pricesIncludeVAT === "YES"
        },

        vatRates,

        operational: {

            extraBedInventory,

            twinConversion:
                twinConversion === "YES",

            seasonBasis,

            manualRateOverride:
                manualRateOverride === "YES"
        },

        roomSupplements:
            data.tblRoomSupplements.filter(record =>
                pcConfigIsActive(record.Active)
            ),

        seasons: data.tblSeasons,

        rateBrackets: data.tblRateBrackets,

        roomRates: data.tblRoomRates,

        tablesRead: tableReferences.length
    };
}


/* =========================================================
   CONFIGURATION TEST REPORT
   ========================================================= */

function formatProjectCAccommodationConfig(config) {

    const financial = config.financial;

    const operational = config.operational;

    const lines = [

        "ACCOMMODATION CONFIGURATION",

        "",

        "Configuration loaded successfully.",

        "",

        "SYSTEM INFORMATION",

        "System: " + config.systemId,

        "Environment: " + config.environment,

        "Schema version: " + config.schemaVersion,

        "Start year: " + config.startYear,

        "Tables read: " + config.tablesRead,

        "",

        "ROOM INVENTORY"
    ];

    for (const room of config.roomTypes) {

        const occupancies = [
            "SGL",
            "DBL",
            "TRPL",
            "QUAD"
        ].filter(code =>
            pcConfigCode(room[code]) === "YES"
        );

        lines.push(

            room.RoomName +
            ": " + room.Inventory,

            "  Occupancy: " +
            occupancies.join(", ")
        );
    }

    lines.push(

        "",

        "Active room types: " +
        config.roomTypes.length,

        "Total room inventory: " +
        config.totalInventory,

        "Extra bed inventory: " +
        operational.extraBedInventory,

        "",

        "FINANCIAL SETTINGS",

        "Currency: " + financial.currency,

        "Breakfast: " +
        financial.breakfastPrice.toFixed(2) +
        " EUR",

        "City tax: " +
        financial.cityTaxEUR.toFixed(2) +
        " EUR",

        "City tax: " +
        financial.cityTaxRON.toFixed(2) +
        " RON",

        "Reduced VAT: " +
        (config.vatRates.REDUCED * 100).toFixed(2) +
        "%",

        "Standard VAT: " +
        (config.vatRates.STANDARD * 100).toFixed(2) +
        "%",

        "Price decimals: " +
        financial.priceDecimals,

        "Prices include VAT: " +
        (financial.pricesIncludeVAT ? "YES" : "NO"),

        "",

        "OPERATIONAL SETTINGS",

        "Twin conversion: " +
        (operational.twinConversion ? "YES" : "NO"),

        "Season basis: " +
        operational.seasonBasis,

        "Manual rate override: " +
        (operational.manualRateOverride ? "YES" : "NO"),

        "",

        "RATE CONFIGURATION",

        "Active rate bases: " +
        config.rateBasis.length,

        "Active room supplements: " +
        config.roomSupplements.length,

        "Season periods: " +
        config.seasons.length,

        "Rate brackets: " +
        config.rateBrackets.length,

        "Room rate records: " +
        config.roomRates.length
    );

    for (const supplement of config.roomSupplements) {

        lines.push(

            supplement.SupplementName +
            " (" + supplement.RateYear + "): " +
            supplement.Price + " " +
            financial.currency +
            " / " + supplement.PricingUnit
        );
    }

    lines.push(

        "",

        "Read-only operation.",

        "No workbook data was modified."
    );

    return lines.join("\n");
}
