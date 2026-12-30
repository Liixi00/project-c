
/* =========================================================
   PROJECT C
   Accommodation Module
   Version 0.3.8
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
            await pcReconcileAccommodationAndPricing(context, verified, body);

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
            await pcVerifyAccommodationWriteContext(
                context
            );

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
        const verified = await pcVerifyAccommodationWriteContext(context);
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const selected = context.workbook.getSelectedRange();
        sheet.load("name");
        selected.load("rowCount");
        await context.sync();
        if (sheet.name!=="OFFER INPUT" || selected.rowCount!==1) {
            throw new Error("Select a cell in one accommodation data row on OFFER INPUT.");
        }
        const body = verified.table.getDataBodyRange();
        const intersection = selected.getIntersectionOrNullObject(body);
        await context.sync();
        if (intersection.isNullObject) throw new Error("Select a cell in one accommodation data row.");
        intersection.load("rowIndex");
        body.load("rowIndex");
        await context.sync();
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
    const rows=reset?[selected.rowIndex-initialRowIndex]:Array.from({length:initialCount},(_,i)=>i);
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
        const result=pcResolveRoomPrices(verified.config,input,reset);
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
        const verified=await pcVerifyAccommodationWriteContext(context);
        const sheet=context.workbook.worksheets.getActiveWorksheet();
        const selected=context.workbook.getSelectedRange();
        sheet.load("name");
        selected.load("rowCount");
        await context.sync();
        if (sheet.name!=="OFFER INPUT" || selected.rowCount!==1)
            throw new Error("Select one accommodation data row on OFFER INPUT.");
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
