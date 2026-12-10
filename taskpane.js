Office.onReady(() => {
  document.getElementById("formatButton").addEventListener("click", formatSampleCells);
});

function setStatus(message) {
  document.getElementById("status").textContent = message;
}

function makeTextRuns(value) {
  const lines = String(value ?? "").split("\n");
  const runs = [];

  lines.forEach((line, index) => {
    let color = "#000000"; // date/default text stays black
    if (/\bConfirmed\b/i.test(line)) color = "#008000";
    if (/\bLost\b/i.test(line)) color = "#C00000";

    if (line.length > 0) {
      runs.push({ text: line, font: { color } });
    }
    if (index < lines.length - 1) {
      runs.push({ text: "\n", font: { color: "#000000" } });
    }
  });

  if (runs.length === 0) runs.push({ text: "", font: { color: "#000000" } });
  return runs;
}

async function formatSampleCells() {
  try {
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.18")) {
      setStatus("This Excel environment does not report support for ExcelApi 1.18, which is required for partial text formatting.");
      return;
    }

    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const sampleRange = sheet.getRange("A1:A3");
      sampleRange.load("text");
      await context.sync();
      const texts = sampleRange.text;

      const properties = texts.map(row => [{
        textRuns: makeTextRuns(row[0])
      }]);

      sampleRange.setCellProperties(properties);
      await context.sync();
    });

    setStatus("Formatting applied to A1:A3. A1 should be black, A2 green, and A3 red.");
  } catch (error) {
    setStatus("The test could not be completed:\n" + (error && error.message ? error.message : String(error)));
  }
}
