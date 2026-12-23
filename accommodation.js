
/* =========================================================
   PROJECT C
   Accommodation Module
   Version 0.3.5
   ========================================================= */

const PC_ACCOMMODATION_RETRY = {

    initialDelay: 300,

    retryDelays: [500, 1000, 2000],

    maxRetries: 10
};


const PC_ACCOMMODATION_STATE = {

    eventRegistration: null,

    eventProcessing: false,

    acceptingEvents: false,

    eventQueue: [],

    eventsReceived: 0,

    eventsDetected: 0,

    eventsIgnored: 0,

    processingErrors: 0,

    temporaryConflicts: 0,

    retryAttempts: 0,

    recoveredEvents: 0,

    lastError: "",

    lastReconciledRows: [],
    automaticWrites: 0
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

    state.temporaryConflicts = 0;

    state.retryAttempts = 0;

    state.recoveredEvents = 0;

    state.lastError = "";

    state.lastReconciledRows = [];
    state.automaticWrites = 0;
}


/* =========================================================
   RETRY HELPERS
   ========================================================= */

function pcAccommodationDelay(milliseconds) {

    return new Promise(resolve => {

        setTimeout(resolve, milliseconds);
    });
}


function pcIsTemporaryAccommodationError(error) {

    const code = String(
        error?.code || ""
    ).toLowerCase();

    const message = String(
        error?.message || error || ""
    ).toLowerCase();

    return (

        code === "invalidoperationincelleditmode" ||

        message.includes("cell-editing mode") ||

        message.includes("cell editing mode") ||

        message.includes("cell edit mode")
    );
}


function pcAccommodationRetryDelay(retryNumber) {

    const delays =
        PC_ACCOMMODATION_RETRY.retryDelays;

    const index = Math.min(
        retryNumber - 1,
        delays.length - 1
    );

    return delays[index];
}


/* =========================================================
   MONITORING DIAGNOSTICS
   ========================================================= */

function pcFormatAccommodationCounters(
    finalReport = false
) {

    const state = PC_ACCOMMODATION_STATE;

    const prefix = finalReport ? "Total " : "";

    return (

        prefix + "Events received: " +
        state.eventsReceived + "\n" +

        prefix + "Events detected: " +
        state.eventsDetected + "\n" +

        "Unrelated events ignored: " +
        state.eventsIgnored + "\n" +

        "Pending events: " +
        state.eventQueue.length + "\n" +

        "Processing errors: " +
        state.processingErrors + "\n\n" +

        "Temporary conflicts: " +
        state.temporaryConflicts + "\n" +

        "Retry attempts: " +
        state.retryAttempts + "\n" +

        "Recovered events: " +
        state.recoveredEvents + "\n" +
        "Completed write batches: " + state.automaticWrites
    );
}


function pcFormatAccommodationLastError() {

    const state = PC_ACCOMMODATION_STATE;

    if (state.processingErrors === 0) {

        return "";
    }

    return (

        "\n\nLast processing error:\n" +

        state.lastError
    );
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

            // Initialize all existing input rows before registering events.
            const body = verified.table.getDataBodyRange();
            body.load("address");
            await context.sync();
            await pcReconcileAccommodationRange(context, verified, body);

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

    state.eventQueue.push({

        address: event.address,

        changeType: event.changeType,

        sequence: state.eventsReceived,

        retries: 0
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

        await pcAccommodationDelay(
            PC_ACCOMMODATION_RETRY.initialDelay
        );

        while (state.eventQueue.length > 0) {

            // Keep the current event in the queue
            // until processing succeeds or fails permanently.

            const event = state.eventQueue[0];

            let result;

            try {

                result =
                    await pcReadAccommodationEvent(event);

            } catch (error) {

                const temporary =
                    pcIsTemporaryAccommodationError(error);

                if (temporary) {

                    state.temporaryConflicts++;
                }

                if (
                    temporary &&
                    event.retries <
                        PC_ACCOMMODATION_RETRY.maxRetries
                ) {

                    event.retries++;

                    const delay =
                        pcAccommodationRetryDelay(
                            event.retries
                        );

                    setStatus(

                        "ACCOMMODATION PROCESSING DEFERRED\n\n" +

                        "Excel is currently in cell-editing mode.\n\n" +

                        "You may finish entering your values normally.\n\n" +

                        "Changed address: " +
                        event.address + "\n\n" +

                        "Event sequence: " +
                        event.sequence + "\n\n" +

                        "Scheduled retry: " +
                        event.retries + " / " +
                        PC_ACCOMMODATION_RETRY.maxRetries +

                        "\n\n" +

                        pcFormatAccommodationCounters() +

                        pcFormatAccommodationLastError() +

                        "\n\nEarlier or partially completed writes may exist.",

                        state.processingErrors > 0
                            ? "error"
                            : ""
                    );

                    await pcAccommodationDelay(delay);

                    state.retryAttempts++;

                    continue;
                }

                // Permanent error or retry limit reached.

                state.eventQueue.shift();

                state.processingErrors++;

                state.lastError =

                    "Event " + event.sequence +

                    " (" + event.address + "): " +

                    (error.message || String(error)) +

                    (
                        temporary

                            ? "\nRetry limit reached."

                            : ""
                    );

                setStatus(

                    "ACCOMMODATION EVENT ERROR\n\n" +

                    pcFormatAccommodationCounters() +

                    pcFormatAccommodationLastError() +

                    "\n\nEarlier or partially completed writes may exist.",

                    "error"
                );

                continue;
            }

            // Successful processing.

            state.eventQueue.shift();

            if (event.retries > 0) {

                state.recoveredEvents++;
            }

            if (!result) {

                state.eventsIgnored++;
                setStatus("UNRELATED ACCOMMODATION EVENT IGNORED\n\n" +
                    pcFormatAccommodationCounters() + pcFormatAccommodationLastError(),
                    state.processingErrors ? "error" : "success");
                continue;
            }

            state.eventsDetected++;

            state.lastReconciledRows =
                result.reconciledRows;

            pcReportAccommodationEvent(
                event,
                result
            );
        }

    } finally {

        state.eventProcessing = false;

        updateButtonStates();
    }
}


/* =========================================================
   READ AND RECONCILE WORKSHEET EVENT
   ========================================================= */

async function pcReadAccommodationEvent(event) {

    return await Excel.run(async (context) => {

        const verified =
            await pcVerifyAccommodationWriteContext(
                context
            );

        return await pcReconcileAccommodationRange(context, verified,
            verified.sheet.getRange(event.address));
    });
}

// Idempotent reconciliation: self-generated events converge without further writes.
async function pcReconcileAccommodationRange(context, verified, changedRange) {
        const table = verified.table;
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

        for (const range of fieldRanges) {

            range.load(
                "values,formulas,rowIndex,rowCount"
            );
        }

        await context.sync();

        const reconciledRows = [];
        const plans = [];
        const roomChecks = [];
        for (const rowIndex of [...affectedRowIndexes].sort((a,b)=>a-b)) {
            const offsets = fieldRanges.map(r => rowIndex - r.rowIndex);
            if (offsets.some((o,i)=>o<0 || o>=fieldRanges[i].rowCount)) {
                throw new Error("Accommodation row alignment failed.");
            }
            const values = fieldRanges.map((r,i)=>r.values[offsets[i]][0]);
            if (fieldRanges.some((r,i)=>typeof r.formulas[offsets[i]][0] === "string" && r.formulas[offsets[i]][0].startsWith("="))) {
                throw new Error("Formula in accommodation input row " + (rowIndex+1) + "; automatic writes blocked.");
            }
            const roomCell = fieldRanges[0].getCell(offsets[0],0);
            roomCell.load("values,formulas");
            roomChecks.push({cell:roomCell,original:values[0]});
            const options = pcAccommodationOptions(verified.config, values[0]);
            const next = [pcAccommodationSelection(values[1], options.beds),
                          pcAccommodationSelection(values[2], options.occupancies)];
            for (let i=1;i<=2;i++) {
                const cell = fieldRanges[i].getCell(offsets[i],0);
                cell.load("address,values,formulas");
                cell.dataValidation.load("rule,errorAlert,ignoreBlanks");
                plans.push({cell, original:values[i], next:next[i-1], options:i===1?options.beds:options.occupancies});
            }
            reconciledRows.push({worksheetRow:rowIndex+1,roomType:values[0],bedConfiguration:next[0],occupancy:next[1]});
        }
        await context.sync();
        // Preflight every target before queuing any writes.
        for (const p of roomChecks) {
            if (p.cell.values[0][0] !== p.original || String(p.cell.formulas[0][0]).startsWith("=")) throw new Error("Room type changed during preflight; edit the row again.");
        }
        for (const p of plans) {
            if (p.cell.values[0][0] !== p.original || String(p.cell.formulas[0][0]).startsWith("=")) {
                throw new Error("Accommodation input changed during preflight; edit the row again to reconcile.");
            }
            const address = p.cell.address.split("!").pop().replace(/\$/g, "");
            p.rule = p.options.length ? {list:{inCellDropDown:true,source:p.options.join(",")}} :
                {custom:{formula:"=LEN("+address+")=0"}};
        }
        let changed = false;
        for (const p of plans) {
            const dv = p.cell.dataValidation;
            const old = dv.rule || {};
            const sameRule = p.options.length ? old.list?.source === p.rule.list.source && old.list?.inCellDropDown === true : old.custom?.formula === p.rule.custom.formula;
            if (!sameRule) { dv.rule = p.rule; changed = true; }
            if (dv.ignoreBlanks !== true) { dv.ignoreBlanks = true; changed = true; }
            if (!dv.errorAlert?.showAlert || String(dv.errorAlert.style).toLowerCase() !== "stop") {
                dv.errorAlert = {showAlert:true,style:"Stop",title:"Invalid accommodation entry",message:"Select a permitted option after choosing a room type."};
                changed = true;
            }
            if (p.original !== p.next) { p.cell.values = [[p.next]]; changed = true; }
        }
        if (changed) {
            await context.sync();
            PC_ACCOMMODATION_STATE.automaticWrites++;
        }
        return {affectedFields,reconciledRows};
}

function pcAccommodationOptions(config, roomName) {
    if (roomName === "" || roomName == null) return {beds:[],occupancies:[]};
    const room = config.roomTypes.find(r=>pcConfigCode(r.RoomName)===pcConfigCode(roomName));
    if (!room) throw new Error("Unknown or inactive room type: " + roomName);
    const map = {SGC:["Single"],QEC:["Queen"],TWC:config.operational.twinConversion?["Twin","Queen"]:["Twin"],QECH:["Queen"],KGBBC:["King"],SKA:["King"]};
    const beds = map[pcConfigCode(room.RoomCode)];
    const occupancies = ["SGL","DBL","TRPL","QUAD"].filter(k=>pcConfigCode(room[k])==="YES");
    if (!Array.isArray(beds) || !occupancies.length) throw new Error("Missing dependent options for " + roomName);
    return {beds,occupancies};
}

function pcAccommodationSelection(value, options) {
    if (options.length===1) return options[0];
    return options.includes(value)?value:"";
}

/* =========================================================
   EVENT REPORT
   ========================================================= */

function pcReportAccommodationEvent(event, result) {

    const state = PC_ACCOMMODATION_STATE;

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

    setStatus(

        "ACCOMMODATION CHANGE DETECTED\n\n" +

        "Workbook safety verification: PASSED\n\n" +

        "Changed address: " +
        event.address + "\n\n" +

        "Affected fields: " +
        result.affectedFields.join(", ") + "\n\n" +

        "Change type: " +
        event.changeType + "\n\n" +

        "Event sequence: " +
        event.sequence + "\n\n" +

        pcFormatAccommodationCounters() +

        "\n\nLATEST WORKSHEET VALUES\n\n" +

        rowReport +

        pcFormatAccommodationLastError() +

        "\n\nDependent dropdown reconciliation completed.",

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