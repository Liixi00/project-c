
Office.onReady((info) => {

    if (info.host !== Office.HostType.Excel) {
        setStatus(
            "Project C must be opened inside Microsoft Excel.",
            "error"
        );

        document.getElementById("testConnection").disabled = true;
        return;
    }

    document.getElementById("testConnection")
        .addEventListener("click", testConnection);

    setStatus(
        "Project C initialized.\nReady to test Excel connection.",
        "success"
    );

});

function setStatus(message, type = "") {

    const status = document.getElementById("status");

    status.textContent = message;
    status.className = type;

}

async function testConnection() {

    const button = document.getElementById("testConnection");

    button.disabled = true;

    setStatus("Testing Excel connection...");

    try {

        await Excel.run(async (context) => {

            const worksheets = context.workbook.worksheets;
            const activeSheet = worksheets.getActiveWorksheet();

            worksheets.load("items/name");
            activeSheet.load("name");

            await context.sync();

            const sheetCount = worksheets.items.length;

            const richTextSupported =
                Office.context.requirements.isSetSupported(
                    "ExcelApi", "1.18"
                );

            setStatus(
                "Excel connection successful!\n\n" +
                "Worksheets detected: " + sheetCount + "\n" +
                "Active worksheet: " + activeSheet.name + "\n" +
                "ExcelApi 1.18: " +
                (richTextSupported ? "Supported" : "Not supported") +
                "\n\nProject C is ready for development.",
                "success"
            );

        });

    } catch (error) {

        setStatus(
            "Connection failed.\n\n" + error.message,
            "error"
        );

    } finally {

        button.disabled = false;

    }

}
