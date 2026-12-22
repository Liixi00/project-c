/* =========================================================
   PROJECT C
   Accommodation Module
   Version 0.3.2
   ========================================================= */


/* =========================================================
   ACCOMMODATION MODULE STATE
   ========================================================= */

const PC_ACCOMMODATION_STATE = {

    eventRegistration: null,

    eventProcessing: false,

    eventsDetected: 0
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

        if (!actualHeaders.includes(header)) {

            throw new Error(
                "Missing accommodation column: " +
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
   REGISTER WORKSHEET CHANGE EVENT
   ========================================================= */

async function startProjectCAccommodationEvents() {

    if (
        PC_ACCOMMODATION_STATE.eventRegistration
    ) {

        return;
    }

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

        PC_ACCOMMODATION_STATE.eventRegistration =
            registration;

        PC_ACCOMMODATION_STATE.eventsDetected = 0;
    });
}


/* =========================================================
   REMOVE WORKSHEET CHANGE EVENT
   ========================================================= */

async function stopProjectCAccommodationEvents() {

    const registration =
        PC_ACCOMMODATION_STATE.eventRegistration;

    if (!registration) {

        return;
    }

    await Excel.run(
        registration.context,
        async (context) => {

            registration.remove();

            await context.sync();
        }
    );

    PC_ACCOMMODATION_STATE.eventRegistration = null;
}


/* =========================================================
   WORKSHEET CHANGE EVENT HANDLER
   ========================================================= */

async function handleProjectCAccommodationChange(event) {

    if (
        PC_ACCOMMODATION_STATE.eventProcessing ||
        PC_APP_STATE.busy
    ) {

        return;
    }

    if (event.source !== "Local") {

        return;
    }

    PC_ACCOMMODATION_STATE.eventProcessing = true;

    try {

        await Excel.run(async (context) => {

            const verified =
                await pcVerifyAccommodationWriteContext(
                    context
                );

            const table = verified.table;

            const sheet = verified.sheet;

            const changedRange =
                sheet.getRange(event.address);

            const roomTypeRange =
                table.columns
                    .getItem("Room type")
                    .getDataBodyRange();

            const bedRange =
                table.columns
                    .getItem("Bed configuration")
                    .getDataBodyRange();

            const occupancyRange =
                table.columns
                    .getItem("Occupancy")
                    .getDataBodyRange();

            const roomIntersection =
                changedRange.getIntersectionOrNullObject(
                    roomTypeRange
                );

            const bedIntersection =
                changedRange.getIntersectionOrNullObject(
                    bedRange
                );

            const occupancyIntersection =
                changedRange.getIntersectionOrNullObject(
                    occupancyRange
                );

            await context.sync();

            const affectedFields = [];

            if (!roomIntersection.isNullObject) {

                affectedFields.push("Room type");
            }

            if (!bedIntersection.isNullObject) {

                affectedFields.push("Bed configuration");
            }

            if (!occupancyIntersection.isNullObject) {

                affectedFields.push("Occupancy");
            }

            if (affectedFields.length === 0) {

                return;
            }

            PC_ACCOMMODATION_STATE.eventsDetected++;

            setStatus(

                "ACCOMMODATION CHANGE DETECTED\n\n" +

                "Workbook safety verification: PASSED\n\n" +

                "Changed address: " +
                event.address + "\n\n" +

                "Affected fields: " +
                affectedFields.join(", ") + "\n\n" +

                "Change type: " +
                event.changeType + "\n\n" +

                "Events detected: " +
                PC_ACCOMMODATION_STATE.eventsDetected +

                "\n\nMonitoring mode only." +

                "\nNo automatic cell modifications.",

                "success"
            );
        });

    } catch (error) {

        setStatus(

            "ACCOMMODATION EVENT ERROR\n\n" +

            error.message +

            "\n\nNo automatic cell modifications.",

            "error"
        );

    } finally {

        PC_ACCOMMODATION_STATE.eventProcessing = false;
    }
}
