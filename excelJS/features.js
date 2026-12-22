// Runs on two pages: taskpane.html (the pane's buttons) and commands.html (the ribbon buttons, no pane)
const status = (m) => { const el = document.getElementById("status"); if (el) el.textContent = m || ""; };

Office.onReady(() => {
  const wire = (id, fn) => { const el = document.getElementById(id); if (el) el.onclick = () => fn(); };
  wire("btnArial8", setWorkbookArial8);
  wire("btnGridOff", hideGridlinesAll);
});

// Runs work on every sheet. A ribbon button passes its event, and Excel waits until completed() is called
async function onAllSheets(busy, event, work) {
  status(busy);
  try {
    await Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load("items");
      await ctx.sync();
      sheets.items.forEach(work);
      await ctx.sync();
    });
    status("Done ✓");
  } catch (e) {
    status(`Failed: ${e.message}`);
    console.error(e);
  } finally {
    if (event) event.completed();
  }
}

function setWorkbookArial8(event) {
  return onAllSheets("Applying Arial 8…", event, (ws) => {
    const font = ws.getUsedRange(true).format.font;
    font.name = "Arial";
    font.size = 8;
  });
}

function hideGridlinesAll(event) {
  return onAllSheets("Hiding gridlines…", event, (ws) => { ws.showGridlines = false; });
}
