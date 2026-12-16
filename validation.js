/* =========================================================
   PROJECT C
   Database Validation Engine
   Version 0.2
   Read-only validation
   ========================================================= */

const PROJECT_C_SCHEMA = {

    CONFIG: {

        tblRoomTypes:
            "RoomCode RoomName Inventory SGL DBL TRPL QUAD ExtraBedRequiredForTriple Active",

        tblVenues:
            "VenueCode VenueName AreaSQM AVEquipment Active Notes",

        tblVenueCapacities:
            "VenueCode Layout MinCapacity MaxCapacity Verified",

        tblSalespeople:
            "SalespersonCode SalespersonName LastIssuedNumber Active",

        tblClientTypes:
            "ClientTypeCode ClientTypeName Active",

        tblRequestTypes:
            "RequestTypeCode RequestTypeName Active",

        tblStatuses:
            "StatusCode StatusName HexColor Active",

        tblLostReasons:
            "LostReasonCode LostReasonName Active",

        tblPackages:
            "PackageCode PackageName BreakfastIncluded LunchIncluded DinnerIncluded Active",

        tblRateBasis:
            "RateBasisCode RateBasisName BreakfastIncluded Active",

        tblRevenueCategories:
            "RevenueCategoryCode RevenueCategoryName Active",

        tblServices:
            "ServiceCode ServiceName RevenueCategoryCode DefaultPricingUnit Active",

        tblVATRates:
            "VATCode VATName VATRate Active",

        tblFinancialSettings:
            "SettingCode SettingName Value Unit",

        tblSystemSettings:
            "SettingCode SettingName Value Unit"
    },

    RATES: {

        tblSeasons:
            "RateYear SeasonCode StartMonth StartDay EndMonth EndDay",

        tblRateBrackets:
            "RateYear BracketCode BracketName MinRoomNights MaxRoomNights",

        tblRoomRates:
            "RateYear RoomCode SeasonCode RN1 RN2 RN3",

        tblRoomSupplements:
            "RateYear SupplementCode SupplementName Price PricingUnit Active"
    },

    DB_REQUESTS: {

        tblRequests:
            "RequestKey RequestID SalespersonCode ClientName ClientTypeCode GroupName ContactName ContactEmail ContactPhone Country RequestTypeCode StatusCode LostReasonCode StatusDetails RequestDate OfferDate ConfirmationDate LostDate CancellationDate GeneralNotes CreatedAt UpdatedAt"
    },

    DB_ALTERNATIVES: {

        tblScenarios:
            "ScenarioKey RequestKey ScenarioNumber ScenarioName ScenarioState IsPrimary RequestedStartDate RequestedEndDate DateFlexibility ScenarioNotes CreatedAt UpdatedAt"
    },

    DB_ROOMS: {

        tblRoomLines:
            "RoomLineKey ScenarioKey LineNumber RecordStage LineStatus RoomCode BedConfiguration Occupancy ArrivalDate DepartureDate DateFlexibility RoomQuantity QuantityType AdultsPerRoom ChildrenPerRoom RateBasis ExtraBedsPerRoom BreakfastPayingGuestsPerRoom ComplimentaryRooms RateYear SeasonCode BracketCode SuggestedRORate QuotedRORate ExtraBedRate BreakfastRate AccommodationVATRate BreakfastVATRate CityTaxRate TaxableGuestsPerRoom RoomNotes CreatedAt UpdatedAt ComponentKey MinRoomQuantity MaxRoomQuantity ComplimentaryBreakfastRooms ComplimentaryExtraBedRooms ConfirmationDate LostDate LostReasonCode CancellationDate StatusDetails"
    },

    DB_EVENTS: {

        tblEventLines:
            "EventLineKey ScenarioKey LineNumber RecordStage LineStatus EventName EventType VenueCode Layout StartDate EndDate StartTime EndTime DateFlexibility ParticipantQuantity ParticipantQuantityType MinParticipants MaxParticipants SetupNotes EventNotes CreatedAt UpdatedAt ComponentKey ConfirmationDate LostDate LostReasonCode CancellationDate StatusDetails"
    },

    DB_SERVICES: {

        tblServiceLines:
            "ServiceLineKey ScenarioKey EventLineKey LineNumber RecordStage LineStatus ServiceCode ServiceName RevenueCategoryCode VenueCode ServiceStartDate ServiceEndDate ServiceTime DateFlexibility PricingUnit Quantity QuantityType MinQuantity MaxQuantity Occurrences ComplimentaryQuantity UnitPrice VATRate ServiceNotes CreatedAt UpdatedAt ComponentKey ConfirmationDate LostDate LostReasonCode CancellationDate StatusDetails ScheduleType ServiceDates"
    },

    DB_HISTORY: {

        tblChangeHistory:
            "HistoryKey RequestKey ScenarioKey EntityType EntityKey ChangeType FieldName PreviousValue NewValue EffectiveDate ChangeNotes ChangedBy ChangedAt"
    }
};


/* =========================================================
   VALIDATION HELPERS
   ========================================================= */

function pcText(value) {
    return String(value ?? "").trim();
}

function pcNormalize(value) {
    return pcText(value).toUpperCase();
}

function pcIsBlank(value) {
    return pcText(value) === "";
}

function pcReadRecords(headers, values) {

    return values
        .filter(row => row.some(value => !pcIsBlank(value)))
        .map(row => Object.fromEntries(
            headers.map((header, index) => [
                header,
                row[index]
            ])
        ));
}

function pcCheckUnique(records, field, tableName, errors) {

    const seen = new Set();

    for (const record of records) {

        const value = pcNormalize(record[field]);

        if (!value) {
            errors.push(
                tableName + ": missing " + field
            );
            continue;
        }

        if (seen.has(value)) {
            errors.push(
                tableName + ": duplicate " + field +
                " [" + value + "]"
            );
        }

        seen.add(value);
    }

    return seen;
}

function pcCheckReference(
    records,
    field,
    validValues,
    tableName,
    errors,
    optional = false
) {

    for (const record of records) {

        const value = pcNormalize(record[field]);

        if (!value && optional) {
            continue;
        }

        if (!value || !validValues.has(value)) {

            errors.push(
                tableName + ": invalid " + field +
                " [" + (value || "blank") + "]"
            );
        }
    }
}


/* =========================================================
   MAIN VALIDATION ENGINE
   ========================================================= */

async function validateProjectCDatabase() {

    const result = {
        valid: false,
        errors: [],
        warnings: [],
        worksheetsChecked: 0,
        tablesChecked: 0,
        columnsChecked: 0,
        databaseRecords: 0
    };

    await Excel.run(async (context) => {

        const workbook = context.workbook;
        const worksheets = workbook.worksheets;

        worksheets.load("items/name");

        await context.sync();

        const availableSheets = new Set(
            worksheets.items.map(sheet => sheet.name)
        );

        const tableObjects = {};
        const tableHeaders = {};
        const tableRecords = {};

        /* ---------------------------------------------
           CHECK REQUIRED WORKSHEETS
           --------------------------------------------- */

        for (const sheetName of Object.keys(PROJECT_C_SCHEMA)) {

            if (!availableSheets.has(sheetName)) {

                result.errors.push(
                    "Missing worksheet: " + sheetName
                );

            } else {

                result.worksheetsChecked++;
            }
        }

        if (result.errors.length > 0) {
            return;
        }

        /* ---------------------------------------------
           CHECK REQUIRED TABLES
           --------------------------------------------- */

        for (const [sheetName, tables] of
            Object.entries(PROJECT_C_SCHEMA)) {

            const sheet = worksheets.getItem(sheetName);

            for (const tableName of Object.keys(tables)) {

                const table =
                    sheet.tables.getItemOrNullObject(tableName);

                tableObjects[tableName] = table;
            }
        }

        await context.sync();

        for (const [tableName, table] of
            Object.entries(tableObjects)) {

            if (table.isNullObject) {

                result.errors.push(
                    "Missing table or incorrect worksheet: " +
                    tableName
                );

            } else {

                result.tablesChecked++;

                const headerRange = table.getHeaderRowRange();

                headerRange.load("values");

                tableHeaders[tableName] = headerRange;
            }
        }

        await context.sync();

        /* ---------------------------------------------
           CHECK REQUIRED COLUMN NAMES
           --------------------------------------------- */

        for (const tables of Object.values(PROJECT_C_SCHEMA)) {

            for (const [tableName, definition] of
                Object.entries(tables)) {

                if (!tableHeaders[tableName]) {
                    continue;
                }

                const actualHeaders =
                    tableHeaders[tableName].values[0];

                const expectedHeaders =
                    definition.split(/\s+/);

                for (const header of expectedHeaders) {

                    if (!actualHeaders.includes(header)) {

                        result.errors.push(
                            tableName +
                            ": missing column " + header
                        );

                    } else {

                        result.columnsChecked++;
                    }
                }
            }
        }

        if (result.errors.length > 0) {
            return;
        }

        /* ---------------------------------------------
           READ WORKBOOK IDENTITY
           --------------------------------------------- */

        const settingsRange =
            tableObjects.tblSystemSettings.getRange();

        settingsRange.load("values");

        await context.sync();

        const settingsValues = settingsRange.values;

        const settingsRecords = pcReadRecords(
            settingsValues[0],
            settingsValues.slice(1)
        );

        const settingsKeys = pcCheckUnique(
            settingsRecords,
            "SettingCode",
            "tblSystemSettings",
            result.errors
        );

        const settings = Object.fromEntries(
            settingsRecords.map(record => [
                pcNormalize(record.SettingCode),
                pcText(record.Value)
            ])
        );

        if (settings.SYSTEM_ID !== "PROJECT_C") {

            result.errors.push(
                "Invalid Project C system identifier."
            );
        }

        if (settings.ENVIRONMENT !== "DEVELOPMENT") {

            result.errors.push(
                "Unsupported operating environment."
            );
        }

        if (settings.SCHEMA_VERSION !== "1") {

            result.errors.push(
                "Unsupported database schema version."
            );
        }

        if (settings.START_YEAR !== "2027") {

            result.errors.push(
                "Unexpected first operating year."
            );
        }

        if (result.errors.length > 0) {
            return;
        }

        /* ---------------------------------------------
           READ TABLE RECORDS
           --------------------------------------------- */

        const dataRanges = {};

        for (const [tableName, table] of
            Object.entries(tableObjects)) {

            const range = table.getRange();

            range.load("values");

            dataRanges[tableName] = range;
        }

        await context.sync();

        for (const [tableName, range] of
            Object.entries(dataRanges)) {

            const values = range.values;

            tableRecords[tableName] = pcReadRecords(
                values[0],
                values.slice(1)
            );
        }

        /* ---------------------------------------------
           CHECK CONFIGURATION IDENTIFIERS
           --------------------------------------------- */

        const configIdentifiers = {

            tblRoomTypes: "RoomCode",
            tblVenues: "VenueCode",
            tblSalespeople: "SalespersonCode",
            tblClientTypes: "ClientTypeCode",
            tblRequestTypes: "RequestTypeCode",
            tblStatuses: "StatusCode",
            tblLostReasons: "LostReasonCode",
            tblPackages: "PackageCode",
            tblRateBasis: "RateBasisCode",
            tblRevenueCategories: "RevenueCategoryCode",
            tblServices: "ServiceCode",
            tblVATRates: "VATCode",
            tblFinancialSettings: "SettingCode"
        };

        const configKeys = {};

        for (const [tableName, field] of
            Object.entries(configIdentifiers)) {

            configKeys[tableName] = pcCheckUnique(
                tableRecords[tableName],
                field,
                tableName,
                result.errors
            );
        }

        /* ---------------------------------------------
           CHECK CONFIGURATION RELATIONSHIPS
           --------------------------------------------- */

        pcCheckReference(
            tableRecords.tblVenueCapacities,
            "VenueCode",
            configKeys.tblVenues,
            "tblVenueCapacities",
            result.errors
        );

        pcCheckReference(
            tableRecords.tblRoomRates,
            "RoomCode",
            configKeys.tblRoomTypes,
            "tblRoomRates",
            result.errors
        );

        pcCheckReference(
            tableRecords.tblServices,
            "RevenueCategoryCode",
            configKeys.tblRevenueCategories,
            "tblServices",
            result.errors
        );

        /* ---------------------------------------------
           CHECK CORE DATABASE IDENTIFIERS
           --------------------------------------------- */

        const requests = tableRecords.tblRequests;
        const scenarios = tableRecords.tblScenarios;
        const rooms = tableRecords.tblRoomLines;
        const events = tableRecords.tblEventLines;
        const services = tableRecords.tblServiceLines;
        const history = tableRecords.tblChangeHistory;

        const requestKeys = pcCheckUnique(
            requests,
            "RequestKey",
            "tblRequests",
            result.errors
        );

        pcCheckUnique(
            requests,
            "RequestID",
            "tblRequests",
            result.errors
        );

        const scenarioKeys = pcCheckUnique(
            scenarios,
            "ScenarioKey",
            "tblScenarios",
            result.errors
        );

        pcCheckUnique(
            rooms,
            "RoomLineKey",
            "tblRoomLines",
            result.errors
        );

        const eventKeys = pcCheckUnique(
            events,
            "EventLineKey",
            "tblEventLines",
            result.errors
        );

        pcCheckUnique(
            services,
            "ServiceLineKey",
            "tblServiceLines",
            result.errors
        );

        pcCheckUnique(
            history,
            "HistoryKey",
            "tblChangeHistory",
            result.errors
        );

        /* ---------------------------------------------
           CHECK CORE DATABASE RELATIONSHIPS
           --------------------------------------------- */

        pcCheckReference(
            scenarios,
            "RequestKey",
            requestKeys,
            "tblScenarios",
            result.errors
        );

        const detailTables = {
            tblRoomLines: rooms,
            tblEventLines: events,
            tblServiceLines: services
        };

        for (const [tableName, records] of
            Object.entries(detailTables)) {

            pcCheckReference(
                records,
                "ScenarioKey",
                scenarioKeys,
                tableName,
                result.errors
            );
        }

        pcCheckReference(
            services,
            "EventLineKey",
            eventKeys,
            "tblServiceLines",
            result.errors,
            true
        );

        const eventsByKey = new Map(
            events.map(event => [
                pcNormalize(event.EventLineKey),
                event
            ])
        );

        for (const service of services) {

            const eventKey =
                pcNormalize(service.EventLineKey);

            if (!eventKey) {
                continue;
            }

            const event = eventsByKey.get(eventKey);

            if (
                event &&
                pcNormalize(event.ScenarioKey) !==
                pcNormalize(service.ScenarioKey)
            ) {

                result.errors.push(
                    "Service and linked event belong " +
                    "to different scenarios."
                );
            }
        }

        pcCheckReference(
            history,
            "RequestKey",
            requestKeys,
            "tblChangeHistory",
            result.errors
        );

        pcCheckReference(
            history,
            "ScenarioKey",
            scenarioKeys,
            "tblChangeHistory",
            result.errors,
            true
        );

        /* ---------------------------------------------
           CHECK SALESPERSON ID COUNTERS
           --------------------------------------------- */

        for (const person of tableRecords.tblSalespeople) {

            if (pcNormalize(person.Active) !== "YES") {
                continue;
            }

            if (pcIsBlank(person.LastIssuedNumber)) {

                result.warnings.push(
                    "ID counter not initialized: " +
                    pcText(person.SalespersonCode)
                );

            } else {

                const number =
                    Number(person.LastIssuedNumber);

                if (
                    !Number.isSafeInteger(number) ||
                    number < 0
                ) {

                    result.errors.push(
                        "Invalid ID counter: " +
                        pcText(person.SalespersonCode)
                    );
                }
            }
        }

        result.databaseRecords =
            requests.length +
            scenarios.length +
            rooms.length +
            events.length +
            services.length +
            history.length;
    });

    result.valid = result.errors.length === 0;

    return result;
}


/* =========================================================
   VALIDATION REPORT
   ========================================================= */

function formatProjectCValidation(result) {

    const lines = [];

    if (!result.valid) {

        lines.push("DATABASE VALIDATION FAILED");

    } else if (result.warnings.length > 0) {

        lines.push("DATABASE VALIDATED WITH WARNINGS");

    } else {

        lines.push("DATABASE VALIDATION SUCCESSFUL");
    }

    lines.push("");
    lines.push(
        "Worksheets checked: " + result.worksheetsChecked
    );
    lines.push(
        "Tables checked: " + result.tablesChecked
    );
    lines.push(
        "Required columns checked: " + result.columnsChecked
    );
    lines.push(
        "Database records checked: " + result.databaseRecords
    );
    lines.push(
        "Errors: " + result.errors.length
    );
    lines.push(
        "Warnings: " + result.warnings.length
    );

    if (result.errors.length > 0) {

        lines.push("");
        lines.push("ERRORS:");

        for (const error of result.errors) {
            lines.push("- " + error);
        }
    }

    if (result.warnings.length > 0) {

        lines.push("");
        lines.push("WARNINGS:");

        for (const warning of result.warnings) {
            lines.push("- " + warning);
        }
    }

    lines.push("");

    if (result.valid) {

        lines.push(
            "Initial database integrity checks passed."
        );

        if (result.warnings.length > 0) {

            lines.push(
                "Review warnings before production launch."
            );
        }

    } else {

        lines.push(
            "Database errors must be resolved."
        );
    }

    lines.push("");
    lines.push("Read-only validation completed.");
    lines.push("No workbook data was modified.");

    return lines.join("\n");
}
