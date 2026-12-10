Office.onReady(() => {
  const button = document.getElementById("formatButton");
  button.textContent = "Refresh Calendar";
  button.addEventListener("click", refreshCalendar);

  refreshCalendar();
});

function setStatus(message) {
  document.getElementById("status").textContent = message;
}

function makeTextRuns(value) {
  const lines = String(value ?? "").split("\n");
  const runs = [];

  lines.forEach((line, index) => {
    let color = "#000000";

    if (line.endsWith(" - Confirmed")) {
      color = "#008000";
    }

    if (line.endsWith(" - Lost")) {
      color = "#C00000";
    }

    if (line.length > 0) {
      runs.push({ text: line, font: { color } });
    }

    if (index < lines.length - 1) {
      runs.push({
        text: "\n",
        font: { color: "#000000" }
      });
    }
  });

  return runs;
}

async function refreshCalendar() {
  try {
    setStatus("Refreshing calendar...");

    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets
        .getItem("WON-LOST Calendar");

      const source = sheet.getRange("BF6:BL15");
      const target = sheet.getRange("B6:H15");

      source.load("text");
      await context.sync();

      const properties = source.text.map(row =>
        row.map(value =>
          value === ""
            ? {}
            : { textRuns: makeTextRuns(value) }
        )
      );

      target.clear(Excel.ClearApplyTo.contents);
      target.setCellProperties(properties);
      target.format.wrapText = true;

      await context.sync();
    });

    setStatus(
      "Calendar updated successfully.\n" +
      new Date().toLocaleString()
    );

  } catch (error) {
    setStatus("Error: " + error.message);
  }
}
