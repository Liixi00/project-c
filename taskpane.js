/* =========================================================
   PROJECT C
   Task Pane Controller
   Version 0.2
   ========================================================= */

Office.onReady((info) => {

    const connectionButton =
        document.getElementById("testConnection");

    const validationButton =
        document.getElementById("validateDatabase");

    if (info.host !== Office.HostType.Excel) {

        connectionButton.disabled = true;
        validationButton.disabled = true;

        setStatus(
            "Project C must be opened inside Microsoft Excel.",
            "error"
        );

        return;
    }

    connectionButton.addEventListener(
        "click",
        testConnection
    );

    if (
        typeof validateProjectCDatabase !== "function" ||
        typeof formatProjectCValidation !== "function"
    ) {

        validationButton.disabled = true;

        setStatus(
            "Project C initialized.\n\n" +
            "Database validation module could not be loaded.",
            "error"
        );

        return;
    }

    validationButton.addEventListener(
        "click",
        runDatabaseValidation
    );

    validationButton.disabled = false;

    setStatus(
        "Project C initialized.\n\n" +
        "Ready to test Excel connection " +
        "or validate the database.",
        "success"
    );
});


/* =========================================================
   STATUS DISPLAY
   ========================================================= */

function setStatus(message, type = "") {

    const status = document.getElementById("status");

    status.textContent = message;
    status.className = type;
}


/* =========================================================
   EXCEL CONNECTION TEST
   ========================================================= */

async function testConnection() {

    const connectionButton =
        document.getElementById("testConnection");

    const validationButton =
        document.getElementById("validateDatabase");

    const validationWasDisabled =
        validationButton.disabled;

    connectionButton.disabled = true;
    validationButton.disabled = true;

    setStatus("Testing Excel connection...");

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

        connectionButton.disabled = false;

        validationButton.disabled =
            validationWasDisabled;
    }
}


/* =========================================================
   DATABASE VALIDATION
   ========================================================= */

async function runDatabaseValidation() {

    const connectionButton =
        document.getElementById("testConnection");

    const validationButton =
        document.getElementById("validateDatabase");

    connectionButton.disabled = true;
    validationButton.disabled = true;

    setStatus(
        "Validating Project C database...\n\n" +
        "Please wait."
    );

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

        connectionButton.disabled = false;
        validationButton.disabled = false;
    }
}
