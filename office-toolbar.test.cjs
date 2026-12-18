// Run with Node.js and Playwright installed in the test environment.
const {chromium} = require("playwright");
const assert = require("node:assert/strict");
const {join} = require("node:path");
const {pathToFileURL} = require("node:url");

async function check(page) {
  const errors = [];
  page.on("pageerror", error => errors.push(error.message));
  page.on("console", message => {
    if (message.type() === "error") errors.push(message.text());
  });
  const locate = selector => page.locator(selector);
  const tool = id => locate(".lo-bar [data-lo=" + id + "]");
  const arrow = id => locate(".lo-bar [data-lo=" + id + "] + .lo-arrow");
  const item = text => locate(".lo-popup").getByText(text, {exact:true});
  const table = locate("#word-editor table");
  const address = locate(".cell-address");
  const go = async range => {
    await address.fill(range);
    await address.press("Enter");
  };
  await page.goto(pathToFileURL(join(__dirname, "index.html")).href);
  await tool("adddirect").click();
  await locate("#word-editor [data-word-index]").first().click();
  await tool("inserttable").click();
  const tile = locate('.lo-grid-picker [data-cols="5"][data-rows="4"]');
  await tile.hover();
  assert.equal(await locate(".lo-grid-picker .chosen").count(), 20);
  assert.equal(await locate(".lo-picker-title output").innerText(), "5 × 4");
  await tile.click();
  await table.waitFor();
  assert.equal(await table.locator("tr").count(), 4);
  assert.equal(await table.locator("td").count(), 20);
  await tool("undo").click();
  await table.waitFor({state:"detached"});
  await arrow("inserttable").click();
  await locate(".lo-more").click();
  await locate(".word-command-panel").waitFor();
  await locate(".excel-panel-close").click();
  await arrow("adddirect").click();
  assert.equal(await locate(".lo-popup [role=menuitem] img").count(), 12);
  await item("Електронну таблицю").click();
  for (const [pos, value] of [["A1","Товар"],["B1","Ціна"],["A2","Папір"],["A3","Ручки"],["B3","25"]]) {
    await go(pos);
    const input = locate(".formula-input");
    await input.fill(value);
    await input.press("Enter");
  }
  await go("A1:B3");
  await tool("copy").click();
  await locate("[data-editor=word]").click();
  await locate("[data-word-index]").first().click();
  await tool("paste").click();
  await table.waitFor();
  const [file] = await Promise.all([page.waitForEvent("download"),tool("save").click()]);
  const fs = require("node:fs/promises");
  await locate("#file").setInputFiles({
    name:"Roundtrip.docx", mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer:await fs.readFile(await file.path())
  });
  await page.waitForFunction(() => document.getElementById("title").value === "Roundtrip");
  assert.deepEqual(await table.locator("td").evaluateAll(nodes=>nodes.map(el=>el.innerText.trim())),
    ["Товар","Ціна","Папір","","Ручки","25"]);
  await arrow("open").click();
  assert((await locate(".lo-popup").innerText()).includes("Roundtrip.docx"));
  await page.keyboard.press("Escape");
  await locate("[data-editor=sheet]").click();
  await go("A1:B3");
  for (const action of ["rowoperations","columnoperations"]) {
    await tool(action).click();
    assert.equal(await locate(".lo-popup [role=menuitem]").count(), 14);
    await page.keyboard.press("Escape");
  }
  await tool("datafilterautofilter").click();
  await locate(".lo-filter-button").first().click();
  await locate(".lo-filter-list").getByText("Папір",{exact:true}).click();
  await item("Гаразд").click();
  await locate('td[data-address="A2"]').waitFor({state:"detached"});
  await tool("undo").click();
  await locate('td[data-address="A2"]').waitFor();
  assert.deepEqual(errors,[]);
}

(async () => {
  const browser = await chromium.launch({executablePath:process.env.CHROMIUM_PATH});
  try {
    const page = await browser.newPage({locale:"uk-UA",permissions:["clipboard-read","clipboard-write"]});
    page.setDefaultTimeout(10000);
    await check(page);
    console.log("OK");
  } finally {
    await browser.close();
  }
})().catch(error => { console.error(error);process.exitCode=1; });
