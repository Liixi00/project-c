
/* =========================================================
   PROJECT C
   Accommodation Module
   Version 0.3.3
   ========================================================= */

const PC_ACCOMMODATION_STATE = {

    eventRegistration: null,

    eventProcessing: false,

    acceptingEvents: false,

    eventQueue: [],

    eventsReceived: 0,

    eventsDetected: 0,

    eventsIgnored: 0,

    processingErrors: 0,

    lastError: "",

    lastReconciledRows: []
};


/* =========================================================
   WORKBOOK WRITE SAFETY
   ========================================================= */

async function pcVerifyAccommodationWriteContext(context) {

    const config =
        await readProjectCAccommodationConfig(context);

    if (
        config.systemId !== "PROJECT_C" ||
        config.environment !== "DEVELOPMENT" ||
        config.schemaVersion !== 1 ||
        config.startYear !== 2027
    ) {

        throw new Error(
            "Workbook safety verification failed. " +
            "Accommodation modifications are blocked."
        );
    }

    const sheet =
        context.workbook.worksheets
            .getItemOrNullObject("OFFER INPUT");

    await context.sync();

    if (sheet.isNullObject) {

        throw new Error(
            "OFFER INPUT worksheet not found."
        );
    }

    const table =
        sheet.tables.getItemOrNullObject(
            "tblInputRooms"
        );

    await context.sync();

    if (table.isNullObject) {

        throw new Error(
            "Accommodation input table not found."
        );
    }

    const headers = table.getHeaderRowRange();

    headers.load("values");

    await context.sync();

    const requiredHeaders = [
        "Room type",
        "Bed configuration",
        "Occupancy"
    ];

    const actualHeaders = headers.values[0];

    for (const header of requiredHeaders) {

        const matches = actualHeaders.filter(
            value => value === header
        );

        if (matches.length !== 1) {

            throw new Error(
                "Missing or ambiguous accommodation column: " +
                header
            );
        }
    }

    return {
        config,
        sheet,
        table
    };
}


/* =========================================================
   RESET MONITORING SESSION
   ========================================================= */

function pcResetAccommodationSession() {

    const state = PC_ACCOMMODATION_STATE;

    state.eventQueue = [];

    state.eventsReceived = 0;

    state.eventsDetected = 0;

    state.eventsIgnored = 0;

    state.processingErrors = 0;

    state.lastError = "";

    state.lastReconciledRows = [];
}


/* =========================================================
   REGISTER WORKSHEET CHANGE EVENT
   ========================================================= */

async function startProjectCAccommodationEvents() {

    const state = PC_ACCOMMODATION_STATE;

    if (state.eventRegistration) {

        return;
    }

    pcResetAccommodationSession();

    state.acceptingEvents = true;

    try {

        await Excel.run(async (context) => {

            const verified =
                await pcVerifyAccommodationWriteContext(
                    context
                );

            const registration =
                verified.sheet.onChanged.add(
                    handleProjectCAccommodationChange
                );

            await context.sync();

            state.eventRegistration = registration;
        });

    } catch (error) {

        state.acceptingEvents = false;

        state.eventQueue = [];

        throw error;
    }
}


/* =========================================================
   REMOVE WORKSHEET CHANGE EVENT
   ========================================================= */

async function stopProjectCAccommodationEvents() {

    const state = PC_ACCOMMODATION_STATE;

    const registration = state.eventRegistration;

    if (!registration) {

        return;
    }

    if (state.eventProcessing) {

        throw new Error(
            "Accommodation events are still being processed."
        );
    }

    await Excel.run(
        registration.context,
        async (context) => {

            registration.remove();

            await context.sync();
        }
    );

    state.acceptingEvents = false;

    state.eventRegistration = null;

    // Process events received before registration removal.
    await pcProcessAccommodationQueue(true);
}


/* =========================================================
   WORKSHEET CHANGE EVENT CAPTURE
   ========================================================= */

function handleProjectCAccommodationChange(event) {

    const state = PC_ACCOMMODATION_STATE;

    if (!state.acceptingEvents) {

        return;
    }

    if (event.source !== "Local") {

        return;
    }

    state.eventsReceived++;

    // Store plain event data, not Office.js proxy objects.
    state.eventQueue.push({

        address: event.address,

        changeType: event.changeType
    });

    void pcProcessAccommodationQueue();
}


/* =========================================================
   SEQUENTIAL EVENT PROCESSING
   ========================================================= */

async function pcProcessAccommodationQueue(
    allowDuringShutdown = false
) {

    const state = PC_ACCOMMODATION_STATE;

    if (state.eventProcessing) {

        return;
    }

    if (
        PC_APP_STATE.busy &&
        !allowDuringShutdown
    ) {

        return;
    }

    if (state.eventQueue.length === 0) {

        return;
    }

    state.eventProcessing = true;

    updateButtonStates();

    try {

        while (state.eventQueue.length > 0) {

            const event = state.eventQueue.shift();

            try {

                await pcProcessAccommodationEvent(event);

            } catch (error) {

                state.processingErrors++;

                state.lastError =
                    error.message || String(error);

                setStatus(

                    "ACCOMMODATION EVENT ERROR\n\n" +

                    "Changed address: " +
                    event.address + "\n\n" +

                    state.lastError + "\n\n" +

                    "Processing errors: " +
                    state.processingErrors + "\n\n" +

                    "No automatic cell modifications.",

                    "error"
                );
            }
        }

    } finally {

        state.eventProcessing = false;

        updateButtonStates();
    }
}


/* =========================================================
   PROCESS INDIVIDUAL WORKSHEET EVENT
   ========================================================= */

async function pcProcessAccommodationEvent(event) {

    const state = PC_ACCOMMODATION_STATE;

    const result = await Excel.run(async (context) => {

        const verified =
            await pcVerifyAccommodationWriteContext(
                context
            );

        const table = verified.table;

        const sheet = verified.sheet;

        const changedRange =
            sheet.getRange(event.address);

        const fieldNames = [
            "Room type",
            "Bed configuration",
            "Occupancy"
        ];

        const fieldRanges = fieldNames.map(
            field => table.columns
                .getItem(field)
                .getDataBodyRange()
        );

        const intersections = fieldRanges.map(
            range => changedRange
                .getIntersectionOrNullObject(range)
        );

        await context.sync();

        const affectedFields = [];

        const affectedIntersections = [];

        intersections.forEach((intersection, index) => {

            if (!intersection.isNullObject) {

                affectedFields.push(
                    fieldNames[index]
                );

                affectedIntersections.push(
                    intersection
                );

                intersection.load(
                    "rowIndex,rowCount"
                );
            }
        });

        if (affectedFields.length === 0) {

            return null;
        }

        await context.sync();

        const affectedRowIndexes = new Set();

        for (const intersection of affectedIntersections) {

            for (
                let offset = 0;
                offset < intersection.rowCount;
                offset++
            ) {

                affectedRowIndexes.add(
                    intersection.rowIndex + offset
                );
            }
        }

        // Read the latest worksheet values.
        // Do not rely on historical event values.

        for (const range of fieldRanges) {

            range.load(
                "values,rowIndex,rowCount"
            );
        }

        await context.sync();

        const reconciledRows = [];

        const sortedRowIndexes =
            Array.from(affectedRowIndexes)
                .sort((a, b) => a - b);

        for (const rowIndex of sortedRowIndexes) {

            const rowValues = {};

            fieldRanges.forEach((range, index) => {

                const offset =
                    rowIndex - range.rowIndex;

                if (
                    offset < 0 ||
                    offset >= range.rowCount
                ) {

                    throw new Error(
                        "Accommodation row alignment failed."
                    );
                }

                rowValues[fieldNames[index]] =
                    range.values[offset][0];
            });

            reconciledRows.push({

                worksheetRow: rowIndex + 1,

                roomType:
                    rowValues["Room type"],

                bedConfiguration:
                    rowValues["Bed configuration"],

                occupancy:
                    rowValues["Occupancy"]
            });
        }

        return {
            affectedFields,
            reconciledRows
        };
    });

    if (!result) {

        state.eventsIgnored++;

        return;
    }

    state.eventsDetected++;

    state.lastReconciledRows =
        result.reconciledRows;

    const rowReport =
        result.reconciledRows.map(row => {

            return (

                "Row " + row.worksheetRow + "\n" +

                "Room type: " +
                pcAccommodationDisplayValue(
                    row.roomType
                ) + "\n" +

                "Bed configuration: " +
                pcAccommodationDisplayValue(
                    row.bedConfiguration
                ) + "\n" +

                "Occupancy: " +
                pcAccommodationDisplayValue(
                    row.occupancy
                )
            );

        }).join("\n\n");

    const errorReport =
        state.processingErrors > 0

            ? "\n\nLast processing error:\n" +
              state.lastError

            : "";

    setStatus(

        "ACCOMMODATION CHANGE DETECTED\n\n" +

        "Workbook safety verification: PASSED\n\n" +

        "Changed address: " +
        event.address + "\n\n" +

        "Affected fields: " +
        result.affectedFields.join(", ") + "\n\n" +

        "Change type: " +
        event.changeType + "\n\n" +

        "Events received: " +
        state.eventsReceived + "\n" +

        "Events detected: " +
        state.eventsDetected + "\n" +

        "Unrelated events ignored: " +
        state.eventsIgnored + "\n" +

        "Pending events: " +
        state.eventQueue.length + "\n" +

        "Processing errors: " +
        state.processingErrors + "\n\n" +

        "LATEST WORKSHEET VALUES\n\n" +

        rowReport +

        errorReport +

        "\n\nMonitoring mode only." +

        "\nNo automatic cell modifications.",

        state.processingErrors > 0
            ? "error"
            : "success"
    );
}


/* =========================================================
   DISPLAY HELPERS
   ========================================================= */

function pcAccommodationDisplayValue(value) {

    if (
        value === null ||
        value === undefined ||
        value === ""
    ) {

        return "(blank)";
    }

    return String(value);
}
