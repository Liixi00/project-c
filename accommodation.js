
/* =========================================================
   PROJECT C
   Accommodation Module
   Version 0.3.9
   ========================================================= */

const PC_ACCOMMODATION_RETRY = {

    initialDelay: 300,

    retryDelays: [500, 1000, 2000],

    maxRetries: 10
};


const PC_ACCOMMODATION_STATE = {

    eventRegistration: null,
    workspace: "OFFER INPUT",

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

    const requiredHeaders = [...new Set([...PC_MONITORED_FIELDS,...PC_PRICING_FIELDS])];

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

        code === "pc_input_changed" ||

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

async function pcVerifyAccommodationMonitorContext(context){
    if(PC_ACCOMMODATION_STATE.workspace==="CHANGE INPUT"){
        if(typeof pcRevisionDraftContext!=="function")throw Error("Revision module unavailable.");
        return await pcRevisionDraftContext(context);
    }
    return await pcVerifyAccommodationWriteContext(context);
}
async function startProjectCAccommodationEvents(workspace="OFFER INPUT") {

    const state = PC_ACCOMMODATION_STATE;

    if (state.eventRegistration) {

        return;
    }

    if(!["OFFER INPUT","CHANGE INPUT"].includes(workspace))throw Error("Unknown monitoring worksheet.");
    state.workspace=workspace;
    pcResetAccommodationSession();

    state.acceptingEvents = true;

    try {

        await Excel.run(async (context) => {

            const verified =
                await pcVerifyAccommodationMonitorContext(
                    context
                );

            if(verified.changeDraft&&typeof pcOutcomeVerifyMonitoringAllowed==="function")await pcOutcomeVerifyMonitoringAllowed(context,verified);
            // Initialize all existing input rows before registering events.
            const body = verified.table.getDataBodyRange();
            body.load("address");
            await context.sync();
            if(verified.changeDraft) await pcReconcileChangeDraft(context,verified,body);
            else await pcReconcileAccommodationAndPricing(context, verified, body);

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
        state.workspace="OFFER INPUT";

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
    state.workspace="OFFER INPUT";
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

                        "Excel is busy editing or the input changed during verification.\n\n" +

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
            await pcVerifyAccommodationMonitorContext(
                context
            );

        if(verified.changeDraft)return await pcReconcileChangeDraft(context,verified,verified.sheet.getRange(event.address));
        return await pcReconcileAccommodationAndPricing(context, verified,
            verified.sheet.getRange(event.address));
    });
}

// Fields which may receive suggestions. Their ownership travels with the table row.
const PC_QUANTITY_FIELDS = [
    "Adults per room", "Children per room", "Extra beds per room",
    "Paying BF guests per room", "Complimentary rooms",
    "Complimentary BF rooms", "Complimentary extra bed rooms",
    "Taxable guests per room"
];
const PC_DEFAULT_TRACKING = "Default tracking";
const PC_MONITORED_FIELDS = [
    "Room type", "Bed configuration", "Occupancy", "Room quantity", "Rate basis",
    ...PC_QUANTITY_FIELDS, PC_DEFAULT_TRACKING
];

function pcBlank(value) {
    return value === "" || value == null;
}

function pcValidQuantity(value) {
    return typeof value === "number" && Number.isSafeInteger(value) && value >= 0;
}

// A blank tracking cell is a new/untracked row. Existing nonblank inputs
// are conservatively considered manual. Never interpret corrupt metadata as a reset.
function pcReadDefaultTracking(raw) {
    if (pcBlank(raw)) return null;
    let data;
    try { data = JSON.parse(raw); } catch (_) {
        throw new Error("Invalid Default tracking value. Automatic writes blocked.");
    }
    if (!data || data.v !== 1 || !Array.isArray(data.fields) ||
        data.fields.length !== PC_QUANTITY_FIELDS.length ||
        data.fields.some(f => !f || typeof f.manual !== "boolean" ||
            !Object.prototype.hasOwnProperty.call(f, "last") ||
            !["string", "number", "boolean"].includes(typeof f.last))) {
        throw new Error("Unrecognized Default tracking format. Automatic writes blocked.");
    }
    return data.fields;
}

// Pure default engine: reconcile currently observed values before suggesting new ones.
// Comparing against persisted last suggestions also protects edits made with monitoring off.
function pcResolveRoomQuantities(config, input, reset = false) {
    const current = PC_QUANTITY_FIELDS.map(name => input[name] ?? "");
    const previous = pcReadDefaultTracking(input[PC_DEFAULT_TRACKING]);
    const manual = current.map((value, i) => reset ? false : previous
        ? previous[i].manual || value !== previous[i].last
        : !pcBlank(value));

    const room = config.roomTypes.find(r =>
        pcConfigCode(r.RoomName) === pcConfigCode(input["Room type"]));
    const occupancy = input["Occupancy"];
    const capacity = {SGL:1, DBL:2, TRPL:3, QUAD:4}[occupancy];
    const validOccupancy = Boolean(room && capacity &&
        pcConfigCode(room[occupancy]) === "YES");
    const rate = config.rateBasis.find(r =>
        pcConfigCode(r.RateBasisName) === pcConfigCode(input["Rate basis"]) ||
        pcConfigCode(r.RateBasisCode) === pcConfigCode(input["Rate basis"]));
    const basis = rate ? pcConfigCode(rate.RateBasisCode) : "";
    const next = current.slice();
    const auto = (index, suggestion) => {
        if (!manual[index]) next[index] = suggestion;
    };

    auto(0, validOccupancy ? capacity : "");
    auto(1, validOccupancy ? 0 : "");
    auto(2, validOccupancy ?
        (occupancy === "TRPL" && pcConfigCode(room.ExtraBedRequiredForTriple) === "YES" ? 1 : 0)
        : "");
    const guests = pcValidQuantity(next[0]) && pcValidQuantity(next[1]) &&
        Number.isSafeInteger(next[0] + next[1]) ? next[0] + next[1] : "";
    auto(3, basis === "RO" ? 0 : basis === "BB" ? guests : "");
    auto(4, room ? 0 : "");
    auto(5, room ? 0 : "");
    auto(6, room ? 0 : "");
    auto(7, guests);

    // Clearing every monitored input and quantity returns the row to its initial state.
    // Clearing just one auto-filled cell, on the other hand, is a manual blank.
    const emptyRow = ["Room type", "Bed configuration", "Occupancy", "Room quantity", "Rate basis"]
        .every(name => pcBlank(input[name])) && current.every(pcBlank);
    const tracking = emptyRow ? "" : JSON.stringify({
        v:1, fields: next.map((value, i) => ({manual:manual[i],last:value}))
    });
    if (emptyRow) manual.fill(false);
    return {next, tracking, manual};
}

// The original v0.3.5 dropdown logic remains in use. All writes are
// planned and checked before any modifications are queued.
async function pcReconcileAccommodationRange(context, verified, changedRange, reset = false) {
    const fieldNames = PC_MONITORED_FIELDS;
    const fieldRanges = fieldNames.map(name =>
        verified.table.columns.getItem(name).getDataBodyRange());
    const intersections = fieldRanges.map(range =>
        changedRange.getIntersectionOrNullObject(range));
    await context.sync();

    const affectedFields = [];
    const affectedIntersections = [];
    intersections.forEach((intersection, i) => {
        if (!intersection.isNullObject) {
            affectedFields.push(fieldNames[i]);
            affectedIntersections.push(intersection);
            intersection.load("rowIndex,rowCount");
        }
    });
    if (!affectedFields.length) return null;
    await context.sync();

    const rowIndexes = new Set();
    for (const intersection of affectedIntersections) {
        for (let i=0; i<intersection.rowCount; i++) rowIndexes.add(intersection.rowIndex+i);
    }
    for (const range of fieldRanges) range.load("values,formulas,rowIndex,rowCount");
    await context.sync();

    const checks = [], plans = [], reconciledRows = [];
    for (const rowIndex of [...rowIndexes].sort((a,b)=>a-b)) {
        const offsets = fieldRanges.map(r=>rowIndex-r.rowIndex);
        if (offsets.some((o,i)=>o<0 || o>=fieldRanges[i].rowCount)) {
            throw new Error("Accommodation row alignment failed.");
        }
        const values = fieldRanges.map((r,i)=>r.values[offsets[i]][0]);
        if (fieldRanges.some((r,i)=>String(r.formulas[offsets[i]][0]).startsWith("="))) {
            throw new Error("Formula in accommodation input row "+(rowIndex+1)+"; automatic writes blocked.");
        }
        const input = Object.fromEntries(fieldNames.map((name,i)=>[name,values[i]]));
        const options = pcAccommodationOptions(verified.config,input["Room type"]);
        const bed = pcAccommodationSelection(input["Bed configuration"],options.beds);
        const occupancy = pcAccommodationSelection(input["Occupancy"],options.occupancies);
        const quantities = pcResolveRoomQuantities(verified.config,{
            ...input, "Bed configuration":bed, "Occupancy":occupancy
        },reset);
        const desired = {
            "Bed configuration":bed, "Occupancy":occupancy,
            ...Object.fromEntries(PC_QUANTITY_FIELDS.map((name,i)=>[name,quantities.next[i]])),
            [PC_DEFAULT_TRACKING]:quantities.tracking
        };
        fieldNames.forEach((name,i)=>{
            const cell = fieldRanges[i].getCell(offsets[i],0);
            cell.load("address,values,formulas");
            checks.push({cell, original:values[i]});
            if (!Object.prototype.hasOwnProperty.call(desired,name)) return;
            const dependentOptions = name==="Bed configuration" ? options.beds :
                name==="Occupancy" ? options.occupancies : null;
            if (dependentOptions) cell.dataValidation.load("rule,errorAlert,ignoreBlanks");
            plans.push({cell, original:values[i], next:desired[name], options:dependentOptions});
        });
        reconciledRows.push({
            worksheetRow:rowIndex+1, roomType:input["Room type"],
            bedConfiguration:bed, occupancy,
            quantities:quantities.next, manual:quantities.manual
        });
    }
    await context.sync();
    for (const p of checks) {
        if (p.cell.values[0][0] !== p.original || String(p.cell.formulas[0][0]).startsWith("=")) {
            const error = new Error("Accommodation input changed during preflight; retrying the latest values.");
            error.code = "PC_INPUT_CHANGED";
            throw error;
        }
    }
    for (const p of plans.filter(p=>p.options!==null)) {
        const address = p.cell.address.split("!").pop().replace(/\$/g,"");
        p.rule = p.options.length ? {list:{inCellDropDown:true,source:p.options.join(",")}} :
            {custom:{formula:"=LEN("+address+")=0"}};
    }
    let changed = false;
    for (const p of plans) {
        if (p.options!==null) {
            const dv = p.cell.dataValidation;
            const old = dv.rule || {};
            const sameRule = p.options.length ?
                old.list?.source===p.rule.list.source && old.list?.inCellDropDown===true :
                old.custom?.formula===p.rule.custom.formula;
            if (!sameRule) { dv.rule=p.rule; changed=true; }
            if (dv.ignoreBlanks!==true) { dv.ignoreBlanks=true; changed=true; }
            if (!dv.errorAlert?.showAlert || String(dv.errorAlert.style).toLowerCase()!=="stop") {
                dv.errorAlert={showAlert:true,style:"Stop",title:"Invalid accommodation entry",
                    message:"Select a permitted option after choosing a room type."};
                changed=true;
            }
        }
        if (p.original!==p.next) {
            p.cell.values=[[p.next]];
            changed=true;
        }
    }
    if (changed) {
        await context.sync();
        PC_ACCOMMODATION_STATE.automaticWrites++;
    }
    return {affectedFields,reconciledRows};
}

// Only reset a single explicitly selected data row; never an entire table.
async function pcResetSelectedRoomDefaults() {
    return await Excel.run(async context=>{
        const verified = await pcVerifyAccommodationMonitorContext(context);
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const selected = context.workbook.getSelectedRange();
        sheet.load("name");
        selected.load("rowCount");
        await context.sync();
        if (sheet.name!==PC_ACCOMMODATION_STATE.workspace || selected.rowCount!==1) {
            throw new Error("Select a cell in one accommodation data row on the monitored worksheet.");
        }
        const body = verified.table.getDataBodyRange();
        const intersection = selected.getIntersectionOrNullObject(body);
        await context.sync();
        if (intersection.isNullObject) throw new Error("Select a cell in one accommodation data row.");
        intersection.load("rowIndex");
        body.load("rowIndex");
        await context.sync();
        if(verified.changeDraft) await pcRevisionAssertQuotedSelected(context,verified,selected);
        // Reconcile the full selected row, even if the selected cell is a formula column.
        const row = body.getRow(intersection.rowIndex-body.rowIndex);
        const result = await pcReconcileAccommodationRange(context,verified,row,true);
        await pcReconcileRoomPricing(context,verified,row,false,true);
        return result;
    });
}

function pcFormatQuantityRows(rows) {
    return rows.map(row=> "Row "+row.worksheetRow+"\n"+
        PC_QUANTITY_FIELDS.map((name,i)=>name+": "+
            pcAccommodationDisplayValue(row.quantities[i])+
            (row.manual[i] ? " (manual)" : " (auto)")).join("\n")).join("\n\n");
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

        rowReport + "\n\nQUANTITY DEFAULTS\n\n" +
        pcFormatQuantityRows(result.reconciledRows) +
        (result.pricingRows?.length ? "\n\nPRICE DEFAULTS\n\n" + pcFormatPricingRows(result.pricingRows) : "") +

        pcFormatAccommodationLastError() +

        "\n\nDependent dropdown, quantity and pricing reconciliation completed.",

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

/* =========================================================
   PRICING DEFAULTS
   Existing calculated table columns are read-only.
   Separate ownership records keep quantity defaults unchanged.
   ========================================================= */

const PC_PRICE_FIELDS = [
    "Quoted RO rate", "Breakfast rate", "Extra bed rate",
    "Accommodation VAT", "Breakfast VAT", "City tax rate"
];
const PC_RATE_TRACKING = "Rate tracking";
const PC_PRICING_FORMULAS = [
    "Room nights", "Rate year", "Season", "Rate bracket", "Suggested RO rate"
];
const PC_PRICING_INPUTS = [
    "Room type", "Scenario", "Record stage", "Room quantity",
    "Arrival date", "Departure date", "Rate basis", "Occupancy",
    "Complimentary rooms", ...PC_PRICING_FORMULAS
];
const PC_PRICING_FIELDS = [...new Set([...PC_PRICING_INPUTS, ...PC_PRICE_FIELDS, PC_RATE_TRACKING])];

function pcValidMoney(value,max=Infinity) {
    return typeof value==="number" && Number.isFinite(value) && value>=0 && value<=max;
}
function pcPriceYear(value) {
    if (typeof value==="string" && /^\d{4}$/.test(value.trim())) value=Number(value);
    return Number.isInteger(value) && value>=1900 && value<=9999 ? value : null;
}
function pcPriceKey(value) {
    return pcConfigCode(value).replace(/[^A-Z0-9]/g,"");
}
function pcNonErrorText(value) {
    return typeof value==="string" && value.trim()!=="" && !value.startsWith("#")
        || typeof value==="number" && Number.isFinite(value);
}

function pcReadRateTracking(raw) {
    if (pcBlank(raw)) return null;
    let data;
    try { data=JSON.parse(raw); } catch (_) {
        throw new Error("Invalid Rate tracking value; price automation blocked.");
    }
    if (!data || data.v!==1 || !Array.isArray(data.fields) ||
        data.fields.length!==PC_PRICE_FIELDS.length ||
        data.fields.some(f=>!f || typeof f.manual!=="boolean" ||
            !Object.prototype.hasOwnProperty.call(f,"last") ||
            !["string","number","boolean"].includes(typeof f.last))) {
        throw new Error("Unrecognized Rate tracking format; price automation blocked.");
    }
    return data.fields;
}

// No extra-bed price is guessed for an unknown year or an ambiguous supplement.
function pcExtraBedPrice(config,year) {
    if (year===null) return {value:"",warning:""};
    const matches=config.roomSupplements.filter(r=>{
        const code=pcPriceKey(r.SupplementCode);
        const name=pcPriceKey(r.SupplementName);
        return pcPriceYear(r.RateYear)===year &&
            (["EXTRABED","EXB","EB"].includes(code) || name.startsWith("EXTRABED"));
    });
    if (matches.length!==1 || !pcValidMoney(matches[0].Price)) {
        return {value:"",warning:"Extra bed supplement for "+year+" is missing, ambiguous or invalid."};
    }
    return {value:matches[0].Price,warning:""};
}

function pcResolveRoomPrices(config,input,reset=false) {
    const current=PC_PRICE_FIELDS.map(name=>input[name]??"");
    const previous=pcReadRateTracking(input[PC_RATE_TRACKING]);
    const manual=current.map((value,i)=>reset ? false : previous
        ? previous[i].manual || value!==previous[i].last
        : !pcBlank(value));
    const room=config.roomTypes.find(r=>pcConfigCode(r.RoomName)===pcConfigCode(input["Room type"]));
    const year=pcPriceYear(input["Rate year"]);
    const start=input["Arrival date"], end=input["Departure date"];
    const quantity=input["Room quantity"], nights=input["Room nights"];
    const suggested=input["Suggested RO rate"];
    const validStay=Boolean(room && year!==null &&
        typeof start==="number" && Number.isFinite(start) && start>0 &&
        typeof end==="number" && Number.isFinite(end) && end>start &&
        Number.isSafeInteger(quantity) && quantity>0 &&
        Number.isSafeInteger(nights) && nights>0 &&
        pcNonErrorText(input["Season"]) && pcNonErrorText(input["Rate bracket"]));
    const extra=room ? pcExtraBedPrice(config,year) : {value:"",warning:""};
    const vat=config.vatRates.REDUCED;
    const financial=config.financial;
    const suggestions=[
        validStay && pcValidMoney(suggested) && suggested>0 ? suggested : "",
        room && pcValidMoney(financial.breakfastPrice) ? financial.breakfastPrice : "",
        extra.value,
        room && pcValidMoney(vat,1) ? vat : "",
        room && pcValidMoney(vat,1) ? vat : "",
        room && pcValidMoney(financial.cityTaxEUR) ? financial.cityTaxEUR : ""
    ];
    const next=current.map((value,i)=>manual[i]?value:suggestions[i]);
    const warnings=[];
    if (room && !manual[0] && validStay && (!pcValidMoney(suggested) || suggested===0))
        warnings.push("Suggested RO rate unavailable or invalid; review the tariff formula.");
    if (extra.warning && !manual[2]) warnings.push(extra.warning);
    if (manual.some((m,i)=>m && !pcBlank(next[i]) && !pcValidMoney(next[i],i===3||i===4?1:Infinity)))
        warnings.push("A manual price or VAT value is invalid. Review before using this quote.");
    const emptyRow=["Room type","Room quantity","Arrival date","Departure date","Rate basis","Occupancy"]
        .every(name=>pcBlank(input[name])) && next.every(pcBlank) && current.every(pcBlank);
    const tracking=emptyRow?"":JSON.stringify({
        v:1,fields:next.map((value,i)=>({manual:manual[i],last:value}))
    });
    if (emptyRow) manual.fill(false);
    return {next,manual,tracking,warnings};
}

function pcVerifyPricingPolicy(config) {
    if (pcConfigCode(config.financial.currency)!=="EUR" || !config.financial.pricesIncludeVAT) {
        throw new Error("Pricing currently requires EUR and VAT-inclusive tariffs. No automatic pricing changes made.");
    }
}

// Read the calculated results only after quantity/dropdown changes have synced.
// Because a room-night bracket can depend on other lines, a normal pricing
// reconciliation checks all existing accommodation table rows. Reset is limited
// to the explicitly selected row.
async function pcReconcileRoomPricing(context,verified,changedRange,reset=false,force=false) {
    const table=verified.table;
    const fields=PC_PRICING_FIELDS;
    const header=table.getHeaderRowRange();
    header.load("values");
    const ranges=fields.map(name=>table.columns.getItem(name).getDataBodyRange());
    const intersections=ranges.map(range=>changedRange.getIntersectionOrNullObject(range));
    await context.sync();
    const affectedFields=fields.filter((name,i)=>!intersections[i].isNullObject);
    if (!force && !affectedFields.length) return null;
    pcVerifyPricingPolicy(verified.config);
    const headers=header.values[0];
    const indexes=fields.map(name=>headers.indexOf(name));
    if (indexes.some(i=>i<0)) throw new Error("Pricing field alignment failed.");
    const body=table.getDataBodyRange();
    const selected=changedRange.getIntersectionOrNullObject(body);
    await context.sync();
    if (reset) {
        if (selected.isNullObject) throw new Error("Select an accommodation data row.");
        selected.load("rowIndex,rowCount");
    }
    // Dirty calculation only; does not change calculation mode or formulas.
    context.application.calculate("Recalculate");
    body.load("values,formulas,rowIndex,rowCount");
    await context.sync();
    if (reset && selected.rowCount!==1) throw new Error("Select exactly one accommodation data row.");
    const initialRowIndex=body.rowIndex, initialCount=body.rowCount;
    let rows=reset?[selected.rowIndex-initialRowIndex]:Array.from({length:initialCount},(_,i)=>i);
    if(verified.changeDraft){rows=rows.filter(i=>i>=0&&i<initialCount&&pcRevisionIsQuotedRow(headers,body.values[i]));if(reset&&!rows.length)throw Error("Select an existing Quoted room line. Original Requested lines are protected.");}
    if (rows.some(i=>i<0 || i>=initialCount)) throw new Error("Pricing row alignment failed.");
    const snapshots=[];
    const plans=[];
    const pricingRows=[];
    const writeFields=[...PC_PRICE_FIELDS,PC_RATE_TRACKING];
    for (const i of rows) {
        const input=Object.fromEntries(fields.map((name,j)=>[name,body.values[i][indexes[j]]]));
        const formulas=Object.fromEntries(fields.map((name,j)=>[name,body.formulas[i][indexes[j]]]));
        for (const name of PC_PRICING_FORMULAS) {
            if (typeof formulas[name]!=="string" || !formulas[name].startsWith("=")) {
                throw new Error("Missing required formula in "+name+" on row "+(initialRowIndex+i+1)+". Automatic pricing blocked.");
            }
        }
        for (const name of writeFields) {
            if (typeof formulas[name]==="string" && formulas[name].startsWith("=")) {
                throw new Error("Formula in editable price field "+name+" on row "+(initialRowIndex+i+1)+". Automatic pricing blocked.");
            }
        }
        snapshots.push({i,input,formulas});
        const priceInput=verified.changeDraft&&!reset?pcRevisionProtectPriceInput(input):input;
        const result=pcResolveRoomPrices(verified.config,priceInput,reset);
        const desired=[...result.next,result.tracking];
        writeFields.forEach((name,j)=>{
            if (desired[j]!==input[name]) plans.push({i,c:headers.indexOf(name),value:desired[j]});
        });
        pricingRows.push({worksheetRow:initialRowIndex+i+1,prices:result.next,
            manual:result.manual,warnings:result.warnings});
    }
    if (plans.length) {
        // Re-read every source and destination; never overwrite a detected
        // concurrent edit or use an out-of-date formula result.
        header.load("values");
        body.load("values,formulas,rowIndex,rowCount");
        await context.sync();
        const conflict=body.rowIndex!==initialRowIndex || body.rowCount!==initialCount ||
            JSON.stringify(header.values[0])!==JSON.stringify(headers) ||
            snapshots.some(({i,input,formulas})=>fields.some((name,j)=>
                body.values[i][indexes[j]]!==input[name] || body.formulas[i][indexes[j]]!==formulas[name]));
        if (conflict) {
            const error=new Error("Accommodation price inputs changed during preflight; retrying.");
            error.code="PC_INPUT_CHANGED";
            throw error;
        }
        for (const p of plans) body.getCell(p.i,p.c).values=[[p.value]];
        await context.sync();
        PC_ACCOMMODATION_STATE.automaticWrites++;
    }
    return {affectedFields,pricingRows};
}

async function pcReconcileAccommodationAndPricing(context,verified,changedRange) {
    const quantities=await pcReconcileAccommodationRange(context,verified,changedRange);
    const pricing=await pcReconcileRoomPricing(context,verified,changedRange,false,Boolean(quantities));
    if (!quantities && !pricing) return null;
    return {
        affectedFields:[...new Set([...(quantities?.affectedFields??[]),...(pricing?.affectedFields??[])])],
        reconciledRows:quantities?.reconciledRows??[],
        pricingRows:pricing?.pricingRows??[]
    };
}

async function pcResetSelectedPriceDefaults() {
    return await Excel.run(async context=>{
        const verified=await pcVerifyAccommodationMonitorContext(context);
        const sheet=context.workbook.worksheets.getActiveWorksheet();
        const selected=context.workbook.getSelectedRange();
        sheet.load("name");
        selected.load("rowCount");
        await context.sync();
        if (sheet.name!==PC_ACCOMMODATION_STATE.workspace || selected.rowCount!==1)
            throw new Error("Select one accommodation data row on the monitored worksheet.");
        if(verified.changeDraft) await pcRevisionAssertQuotedSelected(context,verified,selected);
        return await pcReconcileRoomPricing(context,verified,selected,true,true);
    });
}

function pcFormatPricingRows(rows) {
    return rows.map(row=>"Row "+row.worksheetRow+"\n"+
        PC_PRICE_FIELDS.map((name,i)=>{
            const value=row.prices[i];
            const display=pcBlank(value)?"(blank)":(i===3||i===4)&&pcValidMoney(value,1)
                ? (value*100).toFixed(2)+"%" : pcValidMoney(value)
                    ? value.toFixed(2)+" EUR" : String(value);
            return name+": "+display+(row.manual[i]?" (manual)":" (auto)");
        }).join("\n")+(row.warnings.length?"\nReview: "+row.warnings.join(" "):"")).join("\n\n");
}


/* =========================================================
   ADD ROOM LINE
   Expand only into an empty adjacent row. Never insert or
   shift existing sheet cells. Never copy old input values,
   commercial IDs, negotiated prices, or ownership records.
   ========================================================= */

const PC_LINE_INHERITED_FIELDS = [
    "Scenario", "Record stage", "Arrival date", "Departure date", "Rate basis"
];
const PC_LINE_REQUIRED_HEADERS = [
    "Line", "Component key", "Room line key", ...PC_LINE_INHERITED_FIELDS,
    ...PC_MONITORED_FIELDS, ...PC_PRICING_FIELDS
];
function pcIsFormula(value) {
    return typeof value==="string" && value.startsWith("=");
}
function pcIsBlankCell(value,formula) {
    return pcBlank(value) && pcBlank(formula);
}
function pcLineNumber(value) {
    if (typeof value==="string" && /^\d+$/.test(value.trim())) value=Number(value);
    return Number.isSafeInteger(value) && value>0 ? value : 0;
}

// Translate ordinary relative A1 row references in validation formulas.
// Quoted literals/sheet names and structured-reference brackets are preserved.
// List literals and numeric constants are never translated.
function pcShiftValidationFormula(formula,delta) {
    if (typeof formula!=="string" || delta===0) return formula;
    const tokens=formula.split(/("(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\])/g);
    return tokens.map((token,i)=>{
        if (i%2===1) return token;
        return token.replace(/(^|[^A-Za-z0-9_.$])((?:\$)?[A-Za-z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_.\[(])/g,
            (match,prefix,col,absolute,row)=>{
                let column=0;
                for (const ch of col.replace("$","").toUpperCase()) column=column*26+ch.charCodeAt(0)-64;
                const number=Number(row);
                if (column>16384 || number>1048576 || absolute) return match;
                const next=number+delta;
                if (next<1 || next>1048576) throw new Error("Cannot translate a validation reference into the new room row.");
                return prefix+col+next;
            });
    }).join("");
}
function pcCopyValidationRule(rule,delta) {
    if (!rule || typeof rule!=="object") return null;
    const allowed=["custom","date","decimal","list","textLength","time","wholeNumber"];
    const keys=allowed.filter(key=>rule[key] && typeof rule[key]==="object");
    if (!keys.length) return null;
    if (keys.length!==1) throw new Error("Ambiguous room-line validation rule.");
    const key=keys[0];
    const payload={...rule[key]};
    for (const name of ["formula","formula1","formula2"]) {
        if (typeof payload[name]==="string")
            payload[name]=pcShiftValidationFormula(payload[name],delta);
    }
    if (key==="list" && typeof payload.source==="string" &&
        (payload.source.startsWith("=") || (/[!:]/.test(payload.source) && !payload.source.includes(",")))) {
        payload.source=pcShiftValidationFormula(payload.source,delta);
    }
    return {[key]:payload};
}

// Build a pure plan before a structural edit, using the existing calculated
// columns as the authoritative template. Every existing row must agree.
function pcBuildRoomLinePlan(headers,values,formulas,sourceIndex) {
    if (!values.length || values.length!==formulas.length || sourceIndex<0 ||
        sourceIndex>=values.length || new Set(headers).size!==headers.length ||
        values.some(r=>r.length!==headers.length) || formulas.some(r=>r.length!==headers.length)) {
        throw new Error("Invalid accommodation table or row alignment.");
    }
    for (const name of new Set(PC_LINE_REQUIRED_HEADERS)) {
        if (!headers.includes(name)) throw new Error("Missing room-line column: "+name);
    }
    const source=values[sourceIndex], sourceFormula=formulas[sourceIndex];
    const template=sourceFormula.map(value=>pcIsFormula(value)?value:null);
    // The verified schema has 13 calculated columns. Line number can also be
    // calculated in a customized development workbook.
    if (template.filter(Boolean).length<13 ||
        PC_PRICING_FORMULAS.some(name=>!template[headers.indexOf(name)])) {
        throw new Error("The existing room line is missing required calculated formulas.");
    }
    const editable=new Set([
        ...PC_MONITORED_FIELDS,...PC_PRICING_INPUTS.filter(name=>!PC_PRICING_FORMULAS.includes(name)),
        ...PC_PRICE_FIELDS,PC_RATE_TRACKING,"Component key","Room line key"
    ]);
    for (let c=0;c<headers.length;c++) {
        if (template[c] && editable.has(headers[c])) {
            throw new Error("Unexpected formula in editable column: "+headers[c]);
        }
        for (const row of formulas) {
            if (template[c] ? row[c]!==template[c] : pcIsFormula(row[c])) {
                throw new Error("Existing room-line formulas are inconsistent in "+headers[c]+".");
            }
        }
    }
    const initial=Array(headers.length).fill("");
    for (const name of PC_LINE_INHERITED_FIELDS) {
        const c=headers.indexOf(name);
        if (!template[c]) initial[c]=source[c]??"";
    }
    if (pcBlank(initial[headers.indexOf("Scenario")])) initial[headers.indexOf("Scenario")]="S01";
    if (pcBlank(initial[headers.indexOf("Record stage")])) initial[headers.indexOf("Record stage")]="Quoted";
    const line=headers.indexOf("Line");
    if (!template[line]) {
        initial[line]=Math.max(values.length,...values.map(r=>pcLineNumber(r[line])))+1;
    }
    return {template,initial};
}

function pcSameRoomRows(values,formulas,originalValues,originalFormulas) {
    return originalValues.every((row,r)=>row.every((value,c)=>
        pcIsFormula(originalFormulas[r][c])
            ? formulas[r]?.[c]===originalFormulas[r][c]
            : !pcIsFormula(formulas[r]?.[c]) && values[r]?.[c]===value));
}

async function pcAddProjectCRoomLine() {
    if(PC_ACCOMMODATION_STATE.workspace==="CHANGE INPUT")throw Error("Adding room lines to a saved revision is not enabled yet.");
    if (!Office.context.requirements.isSetSupported("ExcelApi","1.13")) {
        throw new Error("Add Room Line requires ExcelApi 1.13 or later.");
    }
    let resized=false;
    try {
        return await Excel.run(async context=>{
            const verified=await pcVerifyAccommodationWriteContext(context);
            const {sheet,table}=verified;
            const activeSheet=context.workbook.worksheets.getActiveWorksheet();
            const selected=context.workbook.getSelectedRange();
            activeSheet.load("name");
            selected.load("rowCount");
            table.load("showTotals");
            const tableRange=table.getRange();
            tableRange.load("rowIndex,columnIndex,rowCount,columnCount");
            const body=table.getDataBodyRange();
            const header=table.getHeaderRowRange();
            header.load("values");
            body.load("rowIndex,columnIndex,rowCount,columnCount,values,formulas,formulasR1C1");
            await context.sync();
            if (activeSheet.name!=="OFFER INPUT" || selected.rowCount!==1)
                throw new Error("Select a cell in one existing accommodation data row on OFFER INPUT.");
            if (table.showTotals) throw new Error("The accommodation table totals row must be disabled before adding lines.");
            if (body.rowCount<1 || tableRange.rowCount!==body.rowCount+1 ||
                body.rowIndex!==tableRange.rowIndex+1 || body.columnIndex!==tableRange.columnIndex ||
                body.columnCount!==tableRange.columnCount) {
                throw new Error("Accommodation table geometry is not supported.");
            }
            const intersection=selected.getIntersectionOrNullObject(body);
            await context.sync();
            if (intersection.isNullObject) throw new Error("Select a cell in an existing accommodation data row.");
            intersection.load("rowIndex");
            await context.sync();
            const sourceIndex=intersection.rowIndex-body.rowIndex;
            const rowCount=body.rowCount, columnCount=body.columnCount;
            const originalRow=body.rowIndex, originalColumn=body.columnIndex;
            const headers=header.values[0].slice();
            const originalValues=body.values.map(row=>row.slice());
            const originalFormulas=body.formulasR1C1.map(row=>row.slice());
            const plan=pcBuildRoomLinePlan(headers,originalValues,originalFormulas,sourceIndex);
            const destination=sheet.getRangeByIndexes(originalRow+rowCount,originalColumn,1,columnCount);
            destination.load("values,formulas,address");
            const merged=destination.getMergedAreasOrNullObject();
            const sourceRow=body.getRow(sourceIndex);
            const validationSources=[];
            for (let c=0;c<columnCount;c++) {
                if (plan.template[c] || ["Bed configuration","Occupancy",PC_DEFAULT_TRACKING,PC_RATE_TRACKING,
                    "Component key","Room line key"].includes(headers[c])) continue;
                const dv=sourceRow.getCell(0,c).dataValidation;
                dv.load("rule,ignoreBlanks,errorAlert,prompt");
                validationSources.push({c,dv});
            }
            await context.sync();
            if (!merged.isNullObject || destination.values[0].some((v,c)=>!pcIsBlankCell(v,destination.formulas[0][c]))) {
                throw new Error("The row below tblInputRooms is not empty or contains merged cells. No row was inserted or shifted.");
            }
            const validationPlans=validationSources.map(({c,dv})=>({
                c,rule:pcCopyValidationRule(dv.rule,rowCount-sourceIndex),
                ignoreBlanks:dv.ignoreBlanks,errorAlert:dv.errorAlert,prompt:dv.prompt
            }));
            // One fresh preflight immediately before resize.
            header.load("values");
            body.load("values,formulasR1C1,rowIndex,columnIndex,rowCount,columnCount");
            destination.load("values,formulas");
            await context.sync();
            if (body.rowCount!==rowCount || body.columnCount!==columnCount ||
                body.rowIndex!==originalRow || body.columnIndex!==originalColumn ||
                JSON.stringify(header.values[0])!==JSON.stringify(headers) ||
                !pcSameRoomRows(body.values,body.formulasR1C1,originalValues,originalFormulas) ||
                destination.values[0].some((v,c)=>!pcIsBlankCell(v,destination.formulas[0][c]))) {
                throw new Error("The accommodation table changed during verification. Please retry.");
            }
            // Resize into a verified empty row. No worksheet row insertion.
            const expanded=sheet.getRangeByIndexes(tableRange.rowIndex,originalColumn,tableRange.rowCount+1,columnCount);
            resized=true;
            table.resize(expanded);
            await context.sync();
            const newBody=table.getDataBodyRange();
            newBody.load("values,formulasR1C1,rowCount,rowIndex,columnIndex,columnCount");
            await context.sync();
            if (newBody.rowCount!==rowCount+1 || newBody.rowIndex!==originalRow ||
                newBody.columnIndex!==originalColumn || newBody.columnCount!==columnCount ||
                !pcSameRoomRows(newBody.values,newBody.formulasR1C1,originalValues,originalFormulas)) {
                throw new Error("Table expansion could not be verified; review existing rows before retrying.");
            }
            const newRow=newBody.getRow(rowCount);
            // Do not write over any unexpected data Excel populated during resize.
            for (let c=0;c<columnCount;c++) {
                const f=newBody.formulasR1C1[rowCount][c],v=newBody.values[rowCount][c];
                if (pcIsFormula(f)) {
                    if (!plan.template[c] || f!==plan.template[c])
                        throw new Error("Unexpected formula in new room-line column "+headers[c]+".");
                } else if (!pcIsBlankCell(v,f)) {
                    throw new Error("Unexpected value in the new room line: "+headers[c]+".");
                }
            }
            // Native formats only, never copy the source row's values.
            newRow.copyFrom(newBody.getRow(sourceIndex),"Formats");
            for (let c=0;c<columnCount;c++) {
                const cell=newRow.getCell(0,c);
                if (plan.template[c]) {
                    if (newBody.formulasR1C1[rowCount][c]!==plan.template[c])
                        cell.formulasR1C1=[[plan.template[c]]];
                } else if (!pcBlank(plan.initial[c])) {
                    cell.values=[[plan.initial[c]]];
                }
            }
            for (const p of validationPlans) {
                const dv=newRow.getCell(0,p.c).dataValidation;
                // Ensure that the actual source validation is preserved, rather than
                // trusting automatic Excel table propagation.
                if (p.rule) {
                    dv.rule=p.rule;
                    if (typeof p.ignoreBlanks==="boolean") dv.ignoreBlanks=p.ignoreBlanks;
                    if (p.errorAlert) dv.errorAlert=p.errorAlert;
                    if (p.prompt) dv.prompt=p.prompt;
                } else {
                    dv.clear();
                }
            }
            await context.sync();
            newBody.load("values,formulasR1C1,rowCount");
            await context.sync();
            if (newBody.rowCount!==rowCount+1 ||
                !pcSameRoomRows(newBody.values,newBody.formulasR1C1,originalValues,originalFormulas)) {
                throw new Error("Existing room lines changed unexpectedly; review the workbook.");
            }
            for (let c=0;c<columnCount;c++) {
                const value=newBody.values[rowCount][c],formula=newBody.formulasR1C1[rowCount][c];
                if (plan.template[c] ? formula!==plan.template[c] : pcIsFormula(formula) || value!==plan.initial[c]) {
                    throw new Error("New room line failed verification in "+headers[c]+".");
                }
            }
            // Normal automation initializes dependent dropdowns and independent
            // tracking records; existing rows keep their manual overrides.
            await pcReconcileAccommodationAndPricing(context,verified,newRow);
            newRow.getCell(0,headers.indexOf("Room type")).select();
            await context.sync();
            return {worksheetRow:originalRow+rowCount+1,rows:rowCount+1,
                line:plan.initial[headers.indexOf("Line")],
                scenario:plan.initial[headers.indexOf("Scenario")],
                stage:plan.initial[headers.indexOf("Record stage")]};
        });
    } catch (error) {
        if (resized) {
            throw new Error((error.message||String(error))+
                "\n\nTable expansion may already have occurred. Inspect the new row before pressing Add Room Line again.");
        }
        throw error;
    }
}


/* =========================================================
   ACCOMMODATION VALIDATION — READ ONLY
   Readiness is distinct from validity. Unknown request facts
   are not fabricated, and negotiated values are never changed.
   ========================================================= */

const PC_VALIDATION_FORMULAS = [
    ...PC_PRICING_FORMULAS, "Nights","Total guests","Accommodation revenue",
    "Breakfast revenue","Extra bed revenue","Total gross revenue","Total net revenue","Total city tax"
];
const PC_VALIDATION_QUANTITY_FIELDS = ["Room quantity","Min. room quantity","Max. room quantity",...PC_QUANTITY_FIELDS];
const PC_VALIDATION_ERRORS = /^(#N\/A|#VALUE!|#REF!|#DIV\/0!|#NAME\?|#NUM!|#NULL!|#SPILL!|#CALC!|#GETTING_DATA|#BLOCKED!|#FIELD!|#CONNECT!|#UNKNOWN!|#BUSY!|#PYTHON!)$/i;

function pcValidStayDate(value) {
    return typeof value==="number" && Number.isSafeInteger(value) && value>0 && value<=2958465;
}
function pcValidationRoom(config,name) {
    return config.roomTypes.find(room=>pcConfigCode(room.RoomName)===pcConfigCode(name));
}
function pcValidationRateBasis(config,name) {
    if (pcBlank(name)) return null;
    return config.rateBasis.find(r=>pcConfigCode(r.RateBasisName)===pcConfigCode(name) ||
        pcConfigCode(r.RateBasisCode)===pcConfigCode(name));
}
function pcValidationIsManual(value,tracking,index) {
    return tracking ? tracking[index].manual || tracking[index].last!==value : !pcBlank(value);
}

// A newly added room line can already have inherited dates/scenario/stage.
// It is not a quoteable line until accommodation-specific details are entered.
function pcIsMeaningfulRoomInput(input,qTracking,pTracking) {
    const decisive=["Room type","Bed configuration","Occupancy","Room quantity",
        "Quantity type","Min. room quantity","Max. room quantity","Date flexibility","Room notes"];
    if (decisive.some(name=>!pcBlank(input[name]))) return true;
    if (PC_QUANTITY_FIELDS.some((name,i)=>!pcBlank(input[name]) &&
        (input[name]!==0 || pcValidationIsManual(input[name],qTracking,i)))) return true;
    return PC_PRICE_FIELDS.some((name,i)=>!pcBlank(input[name]) &&
        pcValidationIsManual(input[name],pTracking,i));
}

// Peak concurrent use per scenario and commercial stage, NOT a total of
// nonconcurrent stays, mutually exclusive scenarios, or requested+quoted stages.
function pcAccommodationInventoryReview(config,allocations) {
    const groups=new Map();
    function add(resource,scenario,stage,limit,start,end,amount,row) {
        if (!Number.isSafeInteger(limit) || limit<0 || !Number.isSafeInteger(amount) || amount<=0) return;
        const key=JSON.stringify([resource,scenario,stage]);
        if (!groups.has(key)) groups.set(key,{resource,scenario,stage,limit,days:new Map(),rows:new Set()});
        const group=groups.get(key);
        group.days.set(start,(group.days.get(start)||0)+amount);
        // Departure day is not an occupied night.
        group.days.set(end,(group.days.get(end)||0)-amount);
        group.rows.add(row);
    }
    for (const a of allocations) {
        add(a.roomName,a.scenario,a.stage,a.roomLimit,a.start,a.end,a.quantity,a.row);
        if (pcValidQuantity(a.extraBeds) && Number.isSafeInteger(a.extraBeds*a.quantity))
            add("Extra beds",a.scenario,a.stage,config.operational.extraBedInventory,
                a.start,a.end,a.quantity*a.extraBeds,a.row);
    }
    const warnings=[];
    for (const g of groups.values()) {
        let used=0,peak=0,peakDay=null;
        for (const [day,delta] of [...g.days].sort((a,b)=>a[0]-b[0])) {
            used+=delta;
            if (used>peak) {peak=used;peakDay=day;}
        }
        if (peak>g.limit) {
            warnings.push({
                severity:"review",row:null,field:"Physical inventory",
                message:g.scenario+" / "+g.stage+" — "+g.resource+
                    ": peak simultaneous use "+peak+" exceeds configured stock "+g.limit+
                    " (rows "+[...g.rows].sort((a,b)=>a-b).join(", ")+"). Check availability manually."
            });
        }
    }
    return warnings;
}

function pcValidateAccommodationSnapshot(config,headers,values,formulas,firstRow) {
    if (!Array.isArray(headers) || new Set(headers).size!==headers.length ||
        values.length!==formulas.length || values.some(r=>r.length!==headers.length) ||
        formulas.some(r=>r.length!==headers.length)) {
        throw new Error("Accommodation table alignment failed.");
    }
    const issues=[], allocations=[], lines=[];
    const issue=(severity,row,field,message)=>issues.push({severity,row,field,message});
    const required=[...new Set([...PC_LINE_REQUIRED_HEADERS,"Quantity type","Min. room quantity",
        "Max. room quantity","Date flexibility","Room notes"])];
    const missing=required.filter(name=>!headers.includes(name));
    if (missing.length) {
        for (const field of missing) issue("error",null,field,"Required accommodation table column missing.");
        return {issues,lines,rows:values.length,used:0,unused:0,allocations:[]};
    }
    const mutableFields=new Set([
        ...PC_MONITORED_FIELDS,...PC_PRICING_INPUTS.filter(name=>!PC_PRICING_FORMULAS.includes(name)),
        ...PC_PRICE_FIELDS,PC_RATE_TRACKING,"Component key","Room line key",
        "Quantity type","Min. room quantity","Max. room quantity","Date flexibility","Room notes","Line status"
    ]);
    const expectedFormulas=new Set([
        ...PC_VALIDATION_FORMULAS.filter(name=>headers.includes(name)),
        ...headers.filter((name,c)=>!mutableFields.has(name)&&formulas.some(r=>pcIsFormula(r[c])))
    ]);
    if (expectedFormulas.size<13) issue("error",null,"Calculated columns",
        "Fewer than 13 expected formula columns were found. Review the accommodation table structure.");

    let unused=0,used=0;
    for (let r=0;r<values.length;r++) {
        const row=firstRow+r;
        const input=Object.fromEntries(headers.map((h,c)=>[h,values[r][c]]));
        const f=Object.fromEntries(headers.map((h,c)=>[h,formulas[r][c]]));
        const err=(field,message)=>issue("error",row,field,message);
        const incomplete=(field,message)=>issue("incomplete",row,field,message);
        const review=(field,message)=>issue("review",row,field,message);
        const countStart=issues.length;
        let qTracking=null,pTracking=null;
        try {qTracking=pcReadDefaultTracking(input[PC_DEFAULT_TRACKING]);}
        catch(error){err(PC_DEFAULT_TRACKING,error.message);}
        try {pTracking=pcReadRateTracking(input[PC_RATE_TRACKING]);}
        catch(error){err(PC_RATE_TRACKING,error.message);}
        const meaningful=pcIsMeaningfulRoomInput(input,qTracking,pTracking);

        // Formula integrity matters even on an unused template row.
        for (const name of expectedFormulas) {
            if (!pcIsFormula(f[name])) err(name,"Calculated formula is missing.");
            else if (typeof input[name]==="string" && PC_VALIDATION_ERRORS.test(input[name]))
                err(name,"Formula returns "+input[name]+".");
        }
        for (const name of mutableFields) {
            if (pcIsFormula(f[name])) err(name,"Unexpected formula in an editable accommodation field.");
        }
        if (!meaningful) {
            unused++;
            lines.push({row,used:false,issueCount:issues.length-countStart});
            continue;
        }
        used++;
        const room=pcValidationRoom(config,input["Room type"]);
        if (pcBlank(input["Room type"])) incomplete("Room type","No working physical room type selected.");
        else if (!room) err("Room type","Room type is unknown or inactive.");
        const occupancy=input["Occupancy"];
        const capacity={SGL:1,DBL:2,TRPL:3,QUAD:4}[occupancy];
        if (pcBlank(occupancy)) incomplete("Occupancy","Choose a working occupancy for this room line.");
        else if (!capacity || (room && pcConfigCode(room[occupancy])!=="YES"))
            err("Occupancy","Occupancy is not permitted for the chosen room type.");
        if (pcBlank(input["Bed configuration"])) incomplete("Bed configuration","Choose a working bed configuration.");
        else if (room) {
            try {
                const options=pcAccommodationOptions(config,input["Room type"]);
                if (!options.beds.includes(input["Bed configuration"]))
                    err("Bed configuration","Bed configuration is not permitted for the chosen room type.");
            } catch(error) {
                err("Bed configuration",error.message);
            }
        }

        for (const field of ["Scenario","Record stage"]) {
            if (pcBlank(input[field])) incomplete(field,"Needed to calculate an isolated pricing bracket.");
        }
        const stage=pcConfigCode(input["Record stage"]);
        if (stage && !["REQUESTED","QUOTED","CONFIRMED"].includes(stage))
            review("Record stage","Unrecognized stage; verify the intended commercial scope.");
        const rate=pcValidationRateBasis(config,input["Rate basis"]);
        if (pcBlank(input["Rate basis"])) incomplete("Rate basis","Choose RO or BB when preparing a priced accommodation solution.");
        else if (!rate) err("Rate basis","Unknown or inactive rate basis.");

        for (const field of PC_VALIDATION_QUANTITY_FIELDS) {
            if (!pcBlank(input[field]) && !pcValidQuantity(input[field]))
                err(field,"Enter a nonnegative whole number.");
        }
        const qty=input["Room quantity"],min=input["Min. room quantity"],max=input["Max. room quantity"];
        if (pcBlank(qty) || qty===0) incomplete("Room quantity","No positive working room quantity; flexible requests can remain incomplete.");
        if (pcValidQuantity(min) && pcValidQuantity(max) && min>max)
            err("Room quantity range","Minimum room quantity exceeds the maximum.");
        const qtyType=pcConfigCode(input["Quantity type"]);
        if (qtyType==="RANGE" && (pcBlank(min) || pcBlank(max)))
            incomplete("Room quantity range","A range requires both its minimum and maximum.");
        if (pcValidQuantity(qty) && qty>0 &&
            ((pcValidQuantity(min) && qty<min)||(pcValidQuantity(max) && qty>max)))
            review("Room quantity","Working quantity lies outside the recorded range; verify the commercial deviation.");

        const start=input["Arrival date"],end=input["Departure date"];
        if (pcBlank(start)) incomplete("Arrival date","Exact arrival is not set; a flexible or unknown date can remain incomplete.");
        else if (!pcValidStayDate(start)) err("Arrival date","Enter a valid calendar date (not a time or text value).");
        if (pcBlank(end)) incomplete("Departure date","Exact departure is not set.");
        else if (!pcValidStayDate(end)) err("Departure date","Enter a valid calendar date (not a time or text value).");
        const validDates=pcValidStayDate(start)&&pcValidStayDate(end)&&end>start;
        if (pcValidStayDate(start)&&pcValidStayDate(end)&&end<=start)
            err("Stay dates","Overnight departure must be after arrival. Day-use requires its separate future workflow.");
        if (validDates && pcValidQuantity(qty) && qty>0 &&
            Number.isSafeInteger(qty*(end-start)) && input["Room nights"]!==qty*(end-start))
            review("Room nights","Calculated room nights do not match quantity × occupied nights. Review the formula.");

        const a=input["Adults per room"],children=input["Children per room"],
            beds=input["Extra beds per room"],bf=input["Paying BF guests per room"],
            tax=input["Taxable guests per room"];
        const validGuests=pcValidQuantity(a)&&pcValidQuantity(children)&&Number.isSafeInteger(a+children);
        const guests=validGuests?a+children:null;
        for (const field of PC_QUANTITY_FIELDS) {
            if (pcBlank(input[field])) incomplete(field,"Quantity is not resolved.");
        }
        if (validGuests && guests===0) incomplete("Guest composition","No guests have been allocated.");
        if (validGuests && capacity && guests!==capacity)
            review("Guest composition","Adults plus children differs from selected occupancy. Verify family/infant or other negotiated requirements.");
        if (room && capacity && pcValidQuantity(beds)) {
            const expected=occupancy==="TRPL"&&pcConfigCode(room.ExtraBedRequiredForTriple)==="YES"?1:0;
            if (beds!==expected) review("Extra beds per room","Differs from standard room configuration; verify the physical setup.");
        }
        for (const name of ["Complimentary rooms","Complimentary BF rooms","Complimentary extra bed rooms"]) {
            if (pcValidQuantity(qty) && qty>0 && pcValidQuantity(input[name]) && input[name]>qty)
                err(name,"Complimentary room count exceeds the booked room quantity.");
        }
        if (pcValidQuantity(input["Complimentary extra bed rooms"]) && input["Complimentary extra bed rooms"]>0 && beds===0)
            review("Complimentary extra bed rooms","Complimentary extra beds entered, but no extra beds are currently allocated.");
        if (validGuests && pcValidQuantity(bf) && bf>guests)
            review("Paying BF guests per room","Paying breakfast quantity exceeds the recorded guest composition.");
        if (rate && pcConfigCode(rate.RateBasisCode)==="RO" && pcValidQuantity(bf) && bf>0)
            review("Paying BF guests per room","RO rate basis includes a manually entered breakfast quantity; verify the commercial arrangement.");
        if (validGuests && pcValidQuantity(tax) && tax!==guests)
            review("Taxable guests per room","Taxable guests differ from recorded guests, including children. Verify before quoting.");

        for (let i=0;i<PC_PRICE_FIELDS.length;i++) {
            const name=PC_PRICE_FIELDS[i],val=input[name];
            if (!pcBlank(val) && !pcValidMoney(val,i===3||i===4?1:Infinity))
                err(name,i===3||i===4?"Enter a VAT fraction between 0% and 100%.":"Enter a nonnegative numeric price.");
        }
        if (pcBlank(input["Quoted RO rate"])) incomplete("Quoted RO rate","No working accommodation selling price.");
        if (pcValidQuantity(bf) && bf>0 && pcBlank(input["Breakfast rate"]))
            incomplete("Breakfast rate","A paying breakfast quantity requires a unit price.");
        if (pcValidQuantity(beds) && beds>0 && pcBlank(input["Extra bed rate"]))
            incomplete("Extra bed rate","An allocated extra bed requires a unit price.");
        if (pcBlank(input["Accommodation VAT"])) incomplete("Accommodation VAT","VAT basis is not resolved.");
        if (pcValidQuantity(bf) && bf>0 && pcBlank(input["Breakfast VAT"]))
            incomplete("Breakfast VAT","VAT basis for paying breakfast is not resolved.");
        if (pcValidQuantity(tax) && tax>0 && pcBlank(input["City tax rate"]))
            incomplete("City tax rate","A taxable guest quantity requires a configured or manually reviewed rate.");
        for (const name of ["Accommodation VAT","Breakfast VAT"]) {
            if (pcValidMoney(input[name],1) && input[name]!==config.vatRates.REDUCED)
                review(name,"Differs from the configured reduced VAT rate; verify this entry.");
        }
        if (pcValidMoney(input["City tax rate"]) && input["City tax rate"]!==config.financial.cityTaxEUR)
            review("City tax rate","Differs from the configured EUR city tax; verify this entry.");

        if (room && validDates && pcValidQuantity(qty) && qty>0 &&
            !pcBlank(input["Scenario"]) && !pcBlank(input["Record stage"])) {
            const autoInputs=["Rate year","Season","Rate bracket","Suggested RO rate"];
            const missingAuto=autoInputs.filter(name=>pcBlank(input[name]));
            if (missingAuto.length) {
                if (pcValidMoney(input["Quoted RO rate"]))
                    review("Suggested pricing","Unavailable: "+missingAuto.join(", ")+". The existing quote needs commercial review.");
                else incomplete("Suggested pricing","Unavailable: "+missingAuto.join(", ")+".");
            }
        }
        if (pcValidMoney(input["Suggested RO rate"]) && input["Suggested RO rate"]>0 &&
            pcValidMoney(input["Quoted RO rate"]) &&
            !pcValidationIsManual(input["Quoted RO rate"],pTracking,0) &&
            input["Quoted RO rate"]!==input["Suggested RO rate"])
            review("Quoted RO rate","Automatic rate differs from the current suggestion; check monitoring or reset the selected price defaults.");

        // Do not infer availability or combine incomplete scopes.
        if (room && validDates && pcValidQuantity(qty) && qty>0 &&
            !pcBlank(input["Scenario"]) && !pcBlank(input["Record stage"])) {
            allocations.push({row,scenario:pcConfigCode(input["Scenario"]),stage,
                roomName:room.RoomName,roomLimit:Number(room.Inventory),
                start,end,quantity:qty,extraBeds:beds});
        }
        lines.push({row,used:true,issueCount:issues.length-countStart});
    }
    issues.push(...pcAccommodationInventoryReview(config,allocations));
    return {issues,lines,rows:values.length,used,unused,allocations};
}

async function validateProjectCAccommodation() {
    return await Excel.run(async context=>{
        // Fresh workbook identity, schema and config check. Read-only thereafter.
        const verified=await pcVerifyAccommodationWriteContext(context);
        const header=verified.table.getHeaderRowRange();
        const body=verified.table.getDataBodyRange();
        header.load("values");
        body.load("values,formulas,rowIndex");
        await context.sync();
        return pcValidateAccommodationSnapshot(verified.config,header.values[0],
            body.values,body.formulas,body.rowIndex+1);
    });
}

function pcAccommodationValidationCounts(result) {
    return {
        error:result.issues.filter(i=>i.severity==="error").length,
        incomplete:result.issues.filter(i=>i.severity==="incomplete").length,
        review:result.issues.filter(i=>i.severity==="review").length
    };
}
function pcFormatAccommodationValidation(result) {
    const counts=pcAccommodationValidationCounts(result);
    const headline=counts.error?"INVALID ENTRIES FOUND":counts.incomplete?
        "INCOMPLETE WORKING ACCOMMODATION":counts.review?
        "READY FOR COMMERCIAL REVIEW":result.used?"WORKING ACCOMMODATION CHECK PASSED":"NO ACTIVE ROOM LINES";
    const lines=["ACCOMMODATION VALIDATION — "+headline,"",
        "Accommodation rows: "+result.rows,
        "Active room lines: "+result.used,
        "Unused template rows: "+result.unused,"",
        "Invalid entries: "+counts.error,
        "Incomplete items: "+counts.incomplete,
        "Review warnings: "+counts.review];
    for (const [severity,label] of [["error","INVALID ENTRIES"],["incomplete","INCOMPLETE INFORMATION"],["review","COMMERCIAL / INVENTORY REVIEW"]]) {
        const items=result.issues.filter(i=>i.severity===severity);
        if (!items.length) continue;
        lines.push("","--- "+label+" ---");
        for (const i of items.slice(0,100)) lines.push(
            (i.row===null?"Table / group":"Row "+i.row)+" | "+i.field+": "+i.message);
        if (items.length>100) lines.push("... "+(items.length-100)+" further items.");
    }
    lines.push("","Physical inventory is not live Opera availability. Check actual availability manually.",
        "Incomplete information is not a rejected enquiry; this check assesses the working quote.",
        "No worksheet values, formulas or saved records were modified.");
    return lines.join("\n");
}
