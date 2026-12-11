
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

    let calendarYear;

    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(
        "WON-LOST Calendar"
      );

      const version = sheet.getRange("AL1:AM1");
      version.load("values");

      await context.sync();

      let blocks;

      if (
        version.values[0][0] === "Calendar Version" &&
        String(version.values[0][1]) === "2027"
      ) {
        calendarYear = "2027";

        blocks = [
          ["AL6:AR11", "B6:H11"],
          ["AL15:AR20", "B15:H20"],
          ["AL24:AR29", "B24:H29"],

          ["AT6:AZ11", "J6:P11"],
          ["AT15:AZ20", "J15:P20"],
          ["AT24:AZ29", "J24:P29"],

          ["BB6:BH11", "R6:X11"],
          ["BB15:BH20", "R15:X20"],
          ["BB24:BH29", "R24:X29"],

          ["BJ6:BP11", "Z6:AF11"],
          ["BJ15:BP20", "Z15:AF20"],
          ["BJ24:BP29", "Z24:AF29"]
        ];

      } else if (version.values[0][0] !== "Calendar Version") {
        calendarYear = "2026";

        blocks = [
          ["BF6:BL15", "B6:H15"]
        ];

      } else {
        throw new Error("Unrecognised calendar version.");
      }

      const calendarBlocks = blocks.map(([source, target]) => {
        const sourceRange = sheet.getRange(source);
        const targetRange = sheet.getRange(target);

        sourceRange.load("text,formulas");

        return {
          source: sourceRange,
          target: targetRange
        };
      });

      await context.sync();

      for (const block of calendarBlocks) {
        const hasFormulas = block.source.formulas.every(row =>
          row.every(value =>
            typeof value === "string" && value.startsWith("=")
          )
        );

        const hasDates = block.source.text.some(row =>
          row.some(value =>
            /^\d{1,2}\s+\S+/.test(value)
          )
        );

        const hasErrors = block.source.text.some(row =>
          row.some(value => value.startsWith("#"))
        );

        if (!hasFormulas || !hasDates || hasErrors) {
  throw new Error(
    "Year: " + calendarYear +
    " | Source: " + blocks[calendarBlocks.indexOf(block)][0] +
    " | Formulas: " + hasFormulas +
    " | Dates: " + hasDates +
    " | Errors: " + hasErrors
  );
}
      }

      for (const block of calendarBlocks) {
        const properties = block.source.text.map(row =>
          row.map(value =>
            value === ""
              ? {}
              : { textRuns: makeTextRuns(value) }
          )
        );

        block.target.clear(Excel.ClearApplyTo.contents);
        block.target.setCellProperties(properties);
        block.target.format.wrapText = true;
      }

      await context.sync();
    });

    setStatus(
      calendarYear +
      " calendar updated successfully.\n" +
      new Date().toLocaleString()
    );

  } catch (error) {
    setStatus("Error: " + error.message);
  }
}
