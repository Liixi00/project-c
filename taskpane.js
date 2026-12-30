
/* =========================================================
   PROJECT C
   Task Pane Controller
   Version 0.4.3
   ========================================================= */

const PC_APP_STATE = {

    excelReady: false,

    validationAvailable: false,

    configurationAvailable: false,

    accommodationAvailable: false,

    requestDatabaseAvailable: false,
    draftWorkspaceAvailable: false,
    revisionAvailable: false,
    outcomeAvailable: false,
    busy: false
};


/* =========================================================
   INITIALIZATION
   ========================================================= */

Office.onReady((info) => {

    if (info.host !== Office.HostType.Excel) {

        setStatus(
            "Project C must be opened inside Microsoft Excel.",
            "error"
        );

        updateButtonStates();

        return;
    }

    PC_APP_STATE.excelReady = true;

    PC_APP_STATE.validationAvailable =
        typeof validateProjectCDatabase === "function" &&
        typeof formatProjectCValidation === "function";

    PC_APP_STATE.configurationAvailable =
        typeof readProjectCAccommodationConfig === "function" &&
        typeof formatProjectCAccommodationConfig === "function";

    PC_APP_STATE.accommodationAvailable =
        typeof PC_ACCOMMODATION_STATE !== "undefined" &&
        typeof PC_ACCOMMODATION_RETRY !== "undefined" &&
        typeof startProjectCAccommodationEvents === "function" &&
        typeof stopProjectCAccommodationEvents === "function" &&
        typeof pcVerifyAccommodationWriteContext === "function" &&
        typeof handleProjectCAccommodationChange === "function" &&
        typeof pcProcessAccommodationQueue === "function" &&
        typeof pcFormatAccommodationCounters === "function" &&
        typeof pcFormatAccommodationLastError === "function" &&
        typeof pcResetSelectedRoomDefaults === "function" &&
        typeof pcResetSelectedPriceDefaults === "function" &&
        typeof pcAddProjectCRoomLine === "function" &&
        typeof validateProjectCAccommodation === "function" &&
        typeof pcFormatAccommodationValidation === "function";


    PC_APP_STATE.requestDatabaseAvailable =
        typeof pcPrepareProjectCRequestDB === "function" &&
        typeof pcSaveProjectCNewRequest === "function" &&
        typeof pcResumeProjectCRequestSave === "function" &&
        typeof pcFindProjectCSavedRequest === "function";
    PC_APP_STATE.draftWorkspaceAvailable =
        typeof pcStartProjectCNewDraft === "function" &&
        typeof pcOpenProjectCChangeDraft === "function" &&
        typeof pcActivateProjectCChangeDraft === "function" &&
        typeof pcShowProjectCIDCounters === "function" &&
        typeof pcUpdateProjectCIDCounter === "function";
    PC_APP_STATE.revisionAvailable=typeof pcSaveProjectCOfferRevision==="function" && typeof pcViewProjectCOfferHistory==="function" && typeof pcRevisionDraftContext==="function";
    PC_APP_STATE.outcomeAvailable=typeof pcApplyProjectCOutcome==="function"&&typeof pcShowProjectCLostReasons==="function"&&typeof pcOutcomeExecutePlan==="function";
    document.getElementById("applyOutcome").addEventListener("click",applyCommercialOutcome);
    document.getElementById("showLostReasons").addEventListener("click",showLostReasons);
    document.getElementById("confirmOutcome").addEventListener("change",updateButtonStates);
    for(const id of ["lookupRequestID","outcomeAction","outcomeScenario","outcomeDate","outcomeReason","outcomeNotes"])document.getElementById(id).addEventListener("change",()=>{document.getElementById("confirmOutcome").checked=false;updateButtonStates();});
    document.getElementById("saveOfferRevision").addEventListener("click", saveOfferRevision);
    document.getElementById("viewOfferHistory").addEventListener("click", ()=>viewOfferHistory(false));
    document.getElementById("viewHistoricalOffer").addEventListener("click", ()=>viewOfferHistory(true));
    document.getElementById("startChangeMonitoring").addEventListener("click", ()=>startAccommodationMonitoring("CHANGE INPUT"));
    document.getElementById("newRequestDraft").addEventListener("click", startNewRequestDraft);
    document.getElementById("loadChangeDraft").addEventListener("click", loadSavedChangeDraft);
    document.getElementById("changeInput").addEventListener("click", navigateToChangeInput);
    document.getElementById("showIdCounters").addEventListener("click", showIdCounters);
    document.getElementById("updateIdCounter").addEventListener("click", updateIdCounter);
    document.getElementById("confirmDiscardOffer").addEventListener("change", updateButtonStates);
    document.getElementById("confirmReplaceChange").addEventListener("change", updateButtonStates);
    document.getElementById("prepareRequestDatabase")
        .addEventListener("click", prepareRequestDatabase);
    document.getElementById("saveNewRequest")
        .addEventListener("click", saveNewRequest);
    document.getElementById("resumeRequestSave")
        .addEventListener("click", resumeRequestSave);
    document.getElementById("findSavedRequest")
        .addEventListener("click", findSavedRequest);

    document.getElementById("testConnection")
        .addEventListener("click", testConnection);

    document.getElementById("validateDatabase")
        .addEventListener("click", runDatabaseValidation);

    document.getElementById("testAccommodationConfig")
        .addEventListener("click", testAccommodationConfiguration);

    document.getElementById("offerInput")
        .addEventListener("click", openOfferInput);

    document.getElementById("navClient")
        .addEventListener("click", navigateToClient);

    document.getElementById("navAccommodation")
        .addEventListener("click", navigateToAccommodation);

    document.getElementById("startAccommodationMonitoring")
        .addEventListener("click", ()=>startAccommodationMonitoring("OFFER INPUT"));

    document.getElementById("stopAccommodationMonitoring")
        .addEventListener("click", stopAccommodationMonitoring);


    document.getElementById("validateAccommodation")
        .addEventListener("click", runAccommodationValidation);
    document.getElementById("addRoomLine")
        .addEventListener("click", addRoomLine);
    document.getElementById("applyRoomDefaults")
        .addEventListener("click", resetSelectedRoomDefaults);
    document.getElementById("resetPriceDefaults")
        .addEventListener("click", resetSelectedPriceDefaults);

    updateButtonStates();


    if (!PC_APP_STATE.validationAvailable) {

        setStatus(
            "Project C initialized.\n\n" +
            "Database validation module could not be loaded.",
            "error"
        );

        return;
    }

    if (!PC_APP_STATE.configurationAvailable) {

        setStatus(
            "Project C initialized.\n\n" +
            "Accommodation configuration module " +
            "could not be loaded.",
            "error"
        );

        return;
    }

    if (!PC_APP_STATE.accommodationAvailable) {

        setStatus(
            "Project C initialized.\n\n" +
            "Accommodation module could not be loaded.",
            "error"
        );

        return;
    }

    setStatus(

        "Project C initialized.\n\n" +

        "Development version 0.4.3\n\n" +

        "Workspace navigation is available.\n" +

        "Accommodation configuration reader is ready.\n" +

        "Accommodation module is ready.\n" +

        "Sequential event processing is ready.\n" +

        "Automatic event retry is ready.\n\n" +

        "Draft workspace: " + (PC_APP_STATE.draftWorkspaceAvailable ? "ready" : "unavailable") + "\n" +
        "Offer revision module: " + (PC_APP_STATE.revisionAvailable ? "ready" : "unavailable") + "\n" +
        "Commercial outcome module: " + (PC_APP_STATE.outcomeAvailable ? "ready" : "unavailable") + "\n" +
        "Accommodation monitoring: OFF",

        "success"
    );
});


/* =========================================================
   BUTTON STATE MANAGEMENT
   ========================================================= */

function updateButtonStates() {

    const eventProcessing =
        PC_APP_STATE.accommodationAvailable &&
        PC_ACCOMMODATION_STATE.eventProcessing;

    const available =
        PC_APP_STATE.excelReady &&
        !PC_APP_STATE.busy &&
        !eventProcessing;

    const workspaceAvailable =
        available &&
        PC_APP_STATE.validationAvailable;

    const accommodationAvailable =
        workspaceAvailable &&
        PC_APP_STATE.configurationAvailable &&
        PC_APP_STATE.accommodationAvailable;

    const monitoringActive =
        PC_APP_STATE.accommodationAvailable &&
        Boolean(
            PC_ACCOMMODATION_STATE.eventRegistration
        );

    const draftReady=accommodationAvailable && PC_APP_STATE.requestDatabaseAvailable && PC_APP_STATE.draftWorkspaceAvailable;
    const draftWritable=draftReady && !monitoringActive;
    const revisionReady=draftReady&&PC_APP_STATE.revisionAvailable;
    const onChange=monitoringActive&&PC_ACCOMMODATION_STATE.workspace==="CHANGE INPUT";
    const discard=document.getElementById("confirmDiscardOffer");
    const replace=document.getElementById("confirmReplaceChange");
    if(discard) discard.disabled=!draftWritable;
    if(replace) replace.disabled=!draftWritable;
    const outcomeReady=revisionReady&&PC_APP_STATE.outcomeAvailable;
    const outcomeConsent=document.getElementById("confirmOutcome");
    if(outcomeConsent)outcomeConsent.disabled=!outcomeReady||monitoringActive;
    const enabledButtons = {
        showLostReasons: outcomeReady,
        applyOutcome: outcomeReady&&!monitoringActive&&!!outcomeConsent?.checked,
        saveOfferRevision: revisionReady && !monitoringActive,
        viewOfferHistory: revisionReady,
        viewHistoricalOffer: revisionReady,
        startChangeMonitoring: revisionReady && !monitoringActive,
        newRequestDraft: draftWritable && !!discard?.checked,
        loadChangeDraft: revisionReady && !monitoringActive && !!replace?.checked,
        changeInput: draftReady,
        showIdCounters: draftReady,
        updateIdCounter: draftWritable,

        offerInput: workspaceAvailable,

        navClient: workspaceAvailable,

        navAccommodation: workspaceAvailable,

        testConnection: available,

        validateDatabase:
            available &&
            PC_APP_STATE.validationAvailable,

        testAccommodationConfig:
            workspaceAvailable &&
            PC_APP_STATE.configurationAvailable,

        prepareRequestDatabase: accommodationAvailable && PC_APP_STATE.requestDatabaseAvailable && !monitoringActive,
        saveNewRequest: accommodationAvailable && PC_APP_STATE.requestDatabaseAvailable && !monitoringActive,
        resumeRequestSave: accommodationAvailable && PC_APP_STATE.requestDatabaseAvailable && !monitoringActive,
        findSavedRequest: accommodationAvailable && PC_APP_STATE.requestDatabaseAvailable,
        validateAccommodation: accommodationAvailable,
        addRoomLine: accommodationAvailable && monitoringActive && !onChange,
        applyRoomDefaults: accommodationAvailable && monitoringActive,
        resetPriceDefaults: accommodationAvailable && monitoringActive,

        startAccommodationMonitoring:
            accommodationAvailable &&
            !monitoringActive,

        stopAccommodationMonitoring:
            available &&
            monitoringActive
    };

    Object.entries(enabledButtons)
        .forEach(([id, enabled]) => {

            const button =
                document.getElementById(id);

            if (button) {

                button.disabled = !enabled;
            }
        });

    const pendingButtons = [

        "offerCalculator",
        "refreshCalendars",
        "generateReports",
        "navScenarios",
        "navEvents",
        "navServices",
        "navSummary"
    ];

    pendingButtons.forEach((id) => {

        const button =
            document.getElementById(id);

        if (button) {

            button.disabled = true;
        }
    });
}


/* =========================================================
   STATUS DISPLAY
   ========================================================= */

function setStatus(message, type = "") {

    const status =
        document.getElementById("status");

    status.textContent = message;

    status.className = type;
}


/* =========================================================
   OPERATION MANAGEMENT
   ========================================================= */

function beginOperation(message) {

    if (
        !PC_APP_STATE.excelReady ||
        PC_APP_STATE.busy
    ) {

        return false;
    }

    if (
        PC_APP_STATE.accommodationAvailable &&
        PC_ACCOMMODATION_STATE.eventProcessing
    ) {

        return false;
    }

    PC_APP_STATE.busy = true;

    updateButtonStates();

    setStatus(message);

    return true;
}


function endOperation() {

    PC_APP_STATE.busy = false;

    updateButtonStates();

    if (PC_APP_STATE.accommodationAvailable) {

        void pcProcessAccommodationQueue();
    }
}


/* =========================================================
   EXCEL CONNECTION TEST
   ========================================================= */

async function testConnection() {

    if (!beginOperation("Testing Excel connection...")) {

        return;
    }

    try {

        await Excel.run(async (context) => {

            const worksheets =
                context.workbook.worksheets;

            const activeSheet =
                worksheets.getActiveWorksheet();

            worksheets.load("items/name");

            activeSheet.load("name");

            await context.sync();

            const sheetCount =
                worksheets.items.length;

            const richTextSupported =
                Office.context.requirements.isSetSupported(
                    "ExcelApi",
                    "1.18"
                );

            setStatus(
                "Excel connection successful!\n\n" +
                "Worksheets detected: " +
                sheetCount + "\n" +
                "Active worksheet: " +
                activeSheet.name + "\n" +
                "ExcelApi 1.18: " +
                (
                    richTextSupported
                        ? "Supported"
                        : "Not supported"
                ) +
                "\n\nProject C is ready for validation.",
                "success"
            );
        });

    } catch (error) {

        setStatus(
            "Connection failed.\n\n" +
            error.message,
            "error"
        );

    } finally {

        endOperation();
    }
}


/* =========================================================
   DATABASE VALIDATION
   ========================================================= */

async function runDatabaseValidation() {

    if (!PC_APP_STATE.validationAvailable) {

        setStatus(
            "Database validation module is unavailable.",
            "error"
        );

        return;
    }

    if (!beginOperation(
        "Validating Project C database...\n\n" +
        "Please wait."
    )) {

        return;
    }

    try {

        const result =
            await validateProjectCDatabase();

        const report =
            formatProjectCValidation(result);

        let statusType = "";

        if (!result.valid) {

            statusType = "error";

        } else if (result.warnings.length === 0) {

            statusType = "success";
        }

        setStatus(report, statusType);

    } catch (error) {

        setStatus(
            "DATABASE VALIDATION INTERRUPTED\n\n" +
            error.message +
            "\n\nValidation could not be completed." +
            "\nNo workbook data was modified.",
            "error"
        );

    } finally {

        endOperation();
    }
}


/* =========================================================
   OFFER INPUT NAVIGATION
   ========================================================= */

async function openOfferInput() {

    await navigateOfferInputSection("offer");
}


async function navigateToClient() {

    await navigateOfferInputSection("client");
}


async function navigateToAccommodation() {

    await navigateOfferInputSection("accommodation");
}


async function navigateOfferInputSection(section) {

    if (!PC_APP_STATE.validationAvailable) {

        return;
    }

    if (!beginOperation(
        "Opening OFFER INPUT..."
    )) {

        return;
    }

    try {

        await Excel.run(async (context) => {

            const sheet =
                context.workbook.worksheets
                    .getItemOrNullObject("OFFER INPUT");

            await context.sync();

            if (sheet.isNullObject) {

                throw new Error(
                    "The OFFER INPUT worksheet was not found."
                );
            }

            let target;

            let sectionName;

            switch (section) {

                case "offer":

                    target = sheet.getRange("B2");

                    sectionName = "Offer Input";

                    break;

                case "client":

                    target = sheet.getRange("B6");

                    sectionName =
                        "Client & Request Information";

                    break;

                case "accommodation":

                    const roomsTable =
                        sheet.tables.getItemOrNullObject(
                            "tblInputRooms"
                        );

                    await context.sync();

                    if (roomsTable.isNullObject) {

                        throw new Error(
                            "The accommodation table " +
                            "tblInputRooms was not found."
                        );
                    }

                    target = roomsTable
                        .getHeaderRowRange()
                        .getCell(0, 0);

                    sectionName = "Accommodation";

                    break;

                default:

                    throw new Error(
                        "Unknown navigation section."
                    );
            }

            sheet.activate();

            target.select();

            await context.sync();

            setStatus(
                "OFFER INPUT opened successfully.\n\n" +
                "Section: " + sectionName,
                "success"
            );
        });

    } catch (error) {

        setStatus(
            "NAVIGATION FAILED\n\n" +
            error.message +
            "\n\nNo workbook data was modified.",
            "error"
        );

    } finally {

        endOperation();
    }
}


/* =========================================================
   ACCOMMODATION CONFIGURATION TEST
   ========================================================= */

async function testAccommodationConfiguration() {

    if (
        !PC_APP_STATE.validationAvailable ||
        !PC_APP_STATE.configurationAvailable
    ) {

        setStatus(
            "Required Project C modules are unavailable.",
            "error"
        );

        return;
    }

    if (!beginOperation(
        "Reading accommodation configuration...\n\n" +
        "Please wait."
    )) {

        return;
    }

    try {

        await Excel.run(async (context) => {

            const config =
                await readProjectCAccommodationConfig(
                    context
                );

            const report =
                formatProjectCAccommodationConfig(
                    config
                );

            setStatus(report, "success");
        });

    } catch (error) {

        setStatus(
            "CONFIGURATION TEST FAILED\n\n" +
            error.message +
            "\n\nNo workbook data was modified.",
            "error"
        );

    } finally {

        endOperation();
    }
}


/* =========================================================
   START ACCOMMODATION MONITORING
   ========================================================= */

async function startAccommodationMonitoring(workspace="OFFER INPUT") {

    if (
        !PC_APP_STATE.validationAvailable ||
        !PC_APP_STATE.configurationAvailable ||
        !PC_APP_STATE.accommodationAvailable
    ) {

        setStatus(
            "Required accommodation modules are unavailable.",
            "error"
        );

        return;
    }

    if (
        PC_ACCOMMODATION_STATE.eventRegistration
    ) {

        return;
    }

    if (!beginOperation(
        "Starting accommodation monitoring...\n\n" +
        "Verifying workbook safety."
    )) {

        return;
    }

    try {

        await startProjectCAccommodationEvents(workspace);

        setStatus(

            "ACCOMMODATION MONITORING STARTED\n\n" +

            "Workbook safety verification: PASSED\n\n" +
            "Worksheet: " + workspace + "\n\n" +
            "Monitoring accommodation input fields:\n" +

            "- Room type\n" +

            "- Bed configuration\n" +

            "- Occupancy, room quantity and rate basis\n" +
            "- Eight editable quantity defaults\n" +
            "- Dates and six editable pricing defaults\n\n" +

            "Accommodation monitoring: ON\n\n" +

            "Event processing: SEQUENTIAL\n" +

            "Automatic retry: ENABLED\n\n" +

            pcFormatAccommodationCounters() +

            (workspace==="CHANGE INPUT"?"\n\nExisting Quoted lines only. Saved selling prices remain locked unless explicitly reset.":"\n\nDependent dropdown, quantity and price automation: ENABLED"),

            "success"
        );

    } catch (error) {

        setStatus(

            "ACCOMMODATION MONITORING FAILED\n\n" +

            error.message +

            "\n\nMonitoring could not be started." +

            "\nStartup may have partially modified dropdown, quantity or pricing defaults.",

            "error"
        );

    } finally {

        endOperation();
    }
}


/* =========================================================
   STOP ACCOMMODATION MONITORING
   ========================================================= */

async function stopAccommodationMonitoring() {

    if (
        !PC_APP_STATE.accommodationAvailable ||
        !PC_ACCOMMODATION_STATE.eventRegistration
    ) {

        return;
    }

    if (!beginOperation(
        "Stopping accommodation monitoring...\n\n" +
        "Completing pending event processing."
    )) {

        return;
    }

    try {

        await stopProjectCAccommodationEvents();

        const state = PC_ACCOMMODATION_STATE;

        setStatus(

            "ACCOMMODATION MONITORING STOPPED\n\n" +

            "Accommodation monitoring: OFF\n\n" +

            pcFormatAccommodationCounters(true) +

            pcFormatAccommodationLastError() +

            "\n\nDependent dropdown changes remain in the worksheet.",

            state.processingErrors > 0
                ? "error"
                : "success"
        );

    } catch (error) {

        setStatus(

            "STOP MONITORING FAILED\n\n" +

            error.message +

            "\n\nMonitoring may still be active." +

            "\nPlease retry.",

            "error"
        );

    } finally {

        endOperation();
    }
}

// Explicitly discard manual quantity overrides for the one selected room line.
async function resetSelectedRoomDefaults() {
    if (!PC_ACCOMMODATION_STATE.eventRegistration ||
        !beginOperation("Resetting quantity defaults for the selected room line...")) return;
    try {
        const result = await pcResetSelectedRoomDefaults();
        if (!result) throw new Error("No accommodation row selected.");
        setStatus("ROOM DEFAULTS RESET\n\n"+pcFormatQuantityRows(result.reconciledRows)+
            "\n\nSelected row only. All eight quantity fields are now automatic.","success");
    } catch (error) {
        setStatus("RESET FAILED\n\n"+error.message+
            "\n\nIf a write was interrupted, review the selected row before retrying.","error");
    } finally { endOperation(); }
}


async function resetSelectedPriceDefaults() {
    if (!PC_ACCOMMODATION_STATE.eventRegistration ||
        !beginOperation("Resetting pricing defaults for the selected room line...")) return;
    try {
        const result=await pcResetSelectedPriceDefaults();
        if (!result) throw new Error("No accommodation row selected.");
        setStatus("PRICE DEFAULTS RESET\n\n"+pcFormatPricingRows(result.pricingRows)+
            (PC_ACCOMMODATION_STATE.workspace==="CHANGE INPUT"?"\n\nSelected quoted row refreshed from current prices. Selling prices will be protected on subsequent edits.":"\n\nSelected row only. All six price fields are now automatic. Quantity overrides preserved."),
            result.pricingRows.some(r=>r.warnings.length)?"":"success");
    } catch (error) {
        setStatus("PRICE RESET FAILED\n\n"+error.message+
            "\n\nIf a write was interrupted, review the selected row before retrying.","error");
    } finally { endOperation(); }
}


async function addRoomLine() {
    if (!PC_ACCOMMODATION_STATE.eventRegistration ||
        !beginOperation("Adding a room line...\n\nChecking the next worksheet row and existing formulas.")) return;
    try {
        const result=await pcAddProjectCRoomLine();
        setStatus("ROOM LINE ADDED\n\n"+
            "Worksheet row: "+result.worksheetRow+"\n"+
            "Room input rows: "+result.rows+"\n"+
            "Scenario: "+result.scenario+"\n"+
            "Record stage: "+result.stage+
            "\n\nExisting formulas and room lines verified. New room type selected for input.","success");
    } catch (error) {
        setStatus("ADD ROOM LINE FAILED\n\n"+(error.message||String(error)),"error");
    } finally { endOperation(); }
}


async function runAccommodationValidation() {
    if (!beginOperation("Validating accommodation input...\n\nRead-only checks; please wait.")) return;
    try {
        const result=await Excel.run(async context=>{const active=context.workbook.worksheets.getActiveWorksheet();active.load("name");await context.sync();const verified=active.name==="CHANGE INPUT"?await pcRevisionDraftContext(context):await pcVerifyAccommodationWriteContext(context);const header=verified.table.getHeaderRowRange(),body=verified.table.getDataBodyRange();header.load("values");body.load("values,formulas,rowIndex");await context.sync();return pcValidateAccommodationSnapshot(verified.config,header.values[0],body.values,body.formulas,body.rowIndex+1);});
        const counts=pcAccommodationValidationCounts(result);
        setStatus(pcFormatAccommodationValidation(result),
            counts.error?"error":counts.incomplete||counts.review||!result.used?"":"success");
    } catch (error) {
        setStatus("ACCOMMODATION VALIDATION COULD NOT COMPLETE\n\n"+
            (error.message||String(error))+"\n\nNo workbook data was modified.","error");
    } finally { endOperation(); }
}


async function prepareRequestDatabase() {
    if (PC_ACCOMMODATION_STATE.eventRegistration ||
        !beginOperation("Preparing the request database...\n\nChecking the development workbook and existing database tables.")) return;
    try {
        const r=await pcPrepareProjectCRequestDB();
        setStatus("REQUEST DATABASE READY\n\n"+
            "Created sheets: "+(r.created.join(", ")||"Already prepared")+"\n"+
            "Added relationship/tracking columns: "+r.extended.length+"\n"+
            "Seeded ID counters: "+(r.seeded.join(", ")||"Already current")+"\n\n"+
            "All nine request database tables verified. Old calendar records unchanged. New pending requests can now be saved.","success");
    } catch(error) {
        setStatus("DATABASE PREPARATION INTERRUPTED\n\n"+error.message+
            "\n\nPreparation is additive. Inspect any reported issue; do not delete existing records.","error");
    } finally {endOperation();}
}
async function saveNewRequest() {
    if (PC_ACCOMMODATION_STATE.eventRegistration ||
        !beginOperation("Saving new pending request...\n\nPreparing and verifying the recovery journal.")) return;
    try {
        const result=await pcSaveProjectCNewRequest();
        setStatus(pcFormatRequestSave(result),"success");
    } catch(error) {setStatus("REQUEST SAVE NOT COMPLETED\n\n"+error.message,"error");}
    finally {endOperation();}
}
async function resumeRequestSave() {
    if (PC_ACCOMMODATION_STATE.eventRegistration ||
        !beginOperation("Checking for an interrupted request save...")) return;
    try {
        const result=await pcResumeProjectCRequestSave();
        setStatus(result?pcFormatRequestSave(result):"No interrupted request save found.","success");
    } catch(error) {setStatus("RECOVERY INTERRUPTED\n\n"+error.message,"error");}
    finally {endOperation();}
}
async function findSavedRequest() {
    if (!beginOperation("Looking up saved request...")) return;
    try {
        const id=document.getElementById("lookupRequestID").value;
        const result=await pcFindProjectCSavedRequest(id);
        setStatus(pcFormatSavedRequest(result),"success");
    } catch(error) {setStatus("REQUEST LOOKUP\n\n"+error.message,"error");}
    finally {endOperation();}
}

/* =========================================================
   DRAFT WORKSPACE v0.4.3
   ========================================================= */
async function startNewRequestDraft(){
 const consent=document.getElementById("confirmDiscardOffer");
 if(!consent.checked || PC_ACCOMMODATION_STATE.eventRegistration || !beginOperation("Preparing a fresh OFFER INPUT draft..."))return;
 consent.checked=false;
 try{
  const result=await pcStartProjectCNewDraft();
  setStatus("NEW REQUEST DRAFT READY\n\n"+"Request ID: (not assigned)\nStatus: Offer/Pending\n"+"Empty accommodation rows: "+result.rows+"\n\nExisting saved requests and ID counters unchanged. Restart monitoring to enter accommodation details.","success");
 }catch(error){setStatus("NEW DRAFT NOT COMPLETED\n\n"+error.message+"\n\nInspect OFFER INPUT; no database records were changed.","error");}
 finally{endOperation();}
}
async function loadSavedChangeDraft(){
 const consent=document.getElementById("confirmReplaceChange");
 if(!consent.checked || PC_ACCOMMODATION_STATE.eventRegistration || !beginOperation("Loading the verified saved request into CHANGE INPUT..."))return;
 consent.checked=false;
 try{
  const id=document.getElementById("lookupRequestID").value;
  const r=await pcOpenProjectCChangeDraft(id);
  const report="CHANGE INPUT DRAFT LOADED AND VERIFIED\n\nRequest ID: "+r.id+"\nLoaded revision: R"+String(r.revisionNumber).padStart(2,"0")+"\nAccommodation lines: "+r.rooms+"\nWorksheet: "+(r.created?"Created":"Refreshed")+"\n\nSaved database records and OFFER INPUT unchanged. Quoted prices and manual benefits retained. Calculated suggestions use current tariffs.";
  const guidance=r.status==="PENDING"&&r.arrangementStatus==="PENDING"?"Pending offer revisions can be saved after stopping accommodation monitoring.":"Reload or reopen the saved arrangement before editing if it is confirmed or lost.";
  try{await pcActivateProjectCChangeDraft();setStatus(report+"\n\nNavigation: CHANGE INPUT activated.\n\n"+guidance,"success");}
  catch(navigationError){setStatus(report+"\n\nNavigation could not be verified. Select the CHANGE INPUT tab manually.\n"+navigationError.message+"\n\n"+guidance,"");}
 }catch(error){setStatus("CHANGE INPUT LOAD NOT COMPLETED\n\n"+error.message+"\n\nInspect the draft worksheet before retrying. No saved records were modified.","error");}
 finally{endOperation();}
}
async function navigateToChangeInput(){
 if(!beginOperation("Opening CHANGE INPUT..."))return;
 try{await pcActivateProjectCChangeDraft();setStatus("CHANGE INPUT opened.\n\nEdit quoted room lines, then stop monitoring before saving the revision.","success");}
 catch(error){setStatus(error.message,"error");}finally{endOperation();}
}
async function showIdCounters(){
 if(!beginOperation("Reading ID counters..."))return;
 try{const rows=await pcShowProjectCIDCounters();setStatus("COMMERCIAL ID COUNTERS\n\n"+rows.map(r=>r.code+" — "+r.name+(r.active?"":" (inactive)")+"\nConfigured: "+r.configured+" | Effective last: "+r.minimum+"\nNext: "+r.next).join("\n\n")+"\n\nNo IDs were issued.","success");}catch(error){setStatus("ID COUNTERS UNAVAILABLE\n\n"+error.message,"error");}finally{endOperation();}
}
async function updateIdCounter(){
 if(PC_ACCOMMODATION_STATE.eventRegistration||!beginOperation("Verifying and updating ID counter..."))return;
 try{const p=await pcUpdateProjectCIDCounter(document.getElementById("counterCode").value,document.getElementById("counterNumber").value);
  setStatus("ID COUNTER VERIFIED\n\nSalesperson: "+p.code+"\nPrevious configured counter: "+p.old+"\nLast issued: "+p.number+"\nNext ID: "+p.next+"\n\nNo commercial ID issued.","success");
 }catch(error){setStatus("ID COUNTER UPDATE NOT COMPLETED\n\n"+error.message,"error");}finally{endOperation();}
}

async function saveOfferRevision(){
 if(!PC_APP_STATE.revisionAvailable||PC_ACCOMMODATION_STATE.eventRegistration||!beginOperation("Saving the pending offer revision...\n\nVerifying the previous version and preparing recovery journal."))return;
 try{const r=await pcSaveProjectCOfferRevision();setStatus(pcFormatOfferRevisionSave(r),"success");}
 catch(error){setStatus("OFFER REVISION NOT COMPLETED\n\n"+error.message,"error");}finally{endOperation();}
}
async function viewOfferHistory(historical){
 if(!PC_APP_STATE.revisionAvailable||!beginOperation("Reading verified offer history..."))return;
 try{const id=document.getElementById("lookupRequestID").value,revision=historical?document.getElementById("historicalRevision").value:"";if(historical&&!revision.trim())throw Error("Enter a historical revision reference such as R01.");setStatus(await pcViewProjectCOfferHistory(id,revision),"success");}
 catch(error){setStatus("OFFER HISTORY UNAVAILABLE\n\n"+error.message,"error");}finally{endOperation();}
}

async function showLostReasons(){
 if(!PC_APP_STATE.outcomeAvailable||!beginOperation("Reading active lost reasons..."))return;
 try{const reasons=await pcShowProjectCLostReasons();setStatus("ACTIVE LOST REASONS\n\n"+reasons.map(r=>r.code+" — "+r.name).join("\n"),"success");}
 catch(error){setStatus("LOST REASONS UNAVAILABLE\n\n"+error.message,"error");}finally{endOperation();}
}
async function applyCommercialOutcome(){
 const consent=document.getElementById("confirmOutcome");
 if(!PC_APP_STATE.outcomeAvailable||!consent.checked||PC_ACCOMMODATION_STATE.eventRegistration||!beginOperation("Verifying saved request and preparing commercial outcome..."))return;
 consent.checked=false;
 try{
  const args={id:document.getElementById("lookupRequestID").value,action:document.getElementById("outcomeAction").value,date:document.getElementById("outcomeDate").value,reason:document.getElementById("outcomeReason").value,notes:document.getElementById("outcomeNotes").value,scenario:document.getElementById("outcomeScenario").value};
  const result=await pcApplyProjectCOutcome(args);setStatus(pcFormatOutcomeSave(result),"success");
 }catch(error){setStatus("COMMERCIAL OUTCOME NOT COMPLETED\n\n"+error.message,"error");}finally{endOperation();}
}
