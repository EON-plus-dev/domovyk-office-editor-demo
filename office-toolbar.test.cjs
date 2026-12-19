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
  await page.keyboard.press("Control+Shift+l");
  await locate(".lo-filter-button").first().waitFor({state:"detached"});
  await go("A1:B3");
  await locate(".lo-menu").getByText("Дані",{exact:true}).click();
  await item("Автофільтр").click();
  await locate(".lo-filter-button").first().waitFor();
  assert.equal(await locate("main > .lo-context").count(),0);
  // Primary insert commands must work without creating a dialog or covering the page.
  const row=locate("main > .lo-context");
  const noOverlay=async()=>{
    assert.equal(await locate('dialog[open],[role="dialog"],[aria-modal="true"]').count(),0);
    assert(await locate("#workspace").evaluate(el=>!el.inert));
    if(await row.count()){
      const bounds=await row.boundingBox(),work=await locate("#workspace").boundingBox();
      assert(bounds.y+bounds.height<=work.y+1);
    }
  };
  page.on("dialog",async dialog=>{
    if(dialog.type()!=="beforeunload")errors.push(dialog.type());
    await dialog.dismiss();
  });
  const image=await tool("insertgraphic").screenshot();
  const insertImage=async()=>{
    const [chooser]=await Promise.all([page.waitForEvent("filechooser"),tool("insertgraphic").click()]);
    assert.equal(await row.count(),0);
    await chooser.setFiles({name:"image.png",mimeType:"image/png",buffer:image});
  };
  await locate("[data-editor=word]").click();
  await tool("adddirect").click();
  await locate("#word-editor [data-word-index]").first().click();
  await insertImage();
  const picture=locate("#word-editor img[data-word-media]").first();
  await picture.click();
  await locate(".lo-format [data-object-wrap]").waitFor();
  await noOverlay();
  await page.keyboard.press("Escape");
  await tool("insertobjectchart").click();
  await locate("#word-editor [data-word-chart]").waitFor();
  assert.equal(await row.count(),0);
  await tool("insertfieldctrl").click();
  await item("Дата").click();
  await locate("#word-editor").getByText(new Date().toLocaleDateString("uk-UA"),{exact:false}).first().waitFor();
  await tool("insertannotation").click();
  const note=locate(".lo-notes textarea");
  await note.fill("Перевірити дату");
  await note.press("Enter");
  await locate(".lo-notes button.lo-note-card").filter({hasText:"Перевірити дату"}).first().waitFor();
  assert.equal(await row.count(),0);
  await tool("hyperlinkdialog").click();
  await row.locator("input").fill("https://example.com");
  await noOverlay();
  await tool("inserttable").click();
  await page.keyboard.press("Escape");
  assert(await locate(".lo-popup").isHidden());
  assert.equal(await row.locator("input").inputValue(),"https://example.com");
  await page.keyboard.press("Escape");
  await row.waitFor({state:"detached"});
  assert(await locate("#word-editor").evaluate(el=>el.contains(document.activeElement)));
  await locate("[data-editor=sheet]").click();
  await insertImage();
  await locate(".sheet-image").first().waitFor();
  await tool("insertannotation").click();
  await row.locator("textarea").fill("Примітка");
  await noOverlay();
  await row.locator("textarea").press("Enter");
  await row.waitFor({state:"detached"});
  await tool("insertannotation").click();
  assert.equal(await row.locator("textarea").inputValue(),"Примітка");
  await page.keyboard.press("Escape");
  await locate("#file").setInputFiles({name:"Тест.csv",mimeType:"text/csv",buffer:Buffer.from("Назва;Сума\nПапір;250")});
  await locate(".excel-csv-import").waitFor();
  await noOverlay();
  await locate(".excel-csv-import [data-cancel]").click();
  await row.waitFor({state:"detached"});

  // Guides must leave the document's own borders and cell geometry intact.
  await locate("#file").setInputFiles(join(__dirname,"samples","word-borders.docx"));
  await table.nth(2).waitFor();
  const cellAt=(t,r,c)=>table.nth(t).locator("tr").nth(r).locator("td").nth(c);
  const empty=cellAt(0,1,2), framed=cellAt(0,8,2);
  const guide=cell=>cell.evaluate(el=>getComputedStyle(el,"::before").content);
  const toggleGrid=async()=>{
    await locate(".lo-menu").getByText("Перегляд",{exact:true}).click();
    await item("Межі таблиць").click();
  };
  const border=cell=>cell.evaluate(el=>getComputedStyle(el).borderTop);
  const bounds=await framed.boundingBox();
  assert.equal(await empty.evaluate(el=>getComputedStyle(el,"::before").borderTop),"1px solid rgb(222, 222, 222)");
  assert.equal(await framed.evaluate(el=>getComputedStyle(el).outlineStyle),"none");
  assert.equal(await guide(framed),"none");
  assert.equal(await border(framed),"1px solid rgb(0, 0, 0)");
  assert.equal(await border(cellAt(1,0,3)),"4px double rgb(26, 88, 149)");
  assert.equal(await guide(cellAt(1,1,2)),"none"); // neighbours supply both edges
  assert.equal(await guide(cellAt(1,2,0)),"none"); // vertical merge
  assert.equal(await cellAt(2,1,2).getAttribute("data-word-guides"),"bottom"); // explicit nil
  await toggleGrid();
  assert.equal(await guide(empty),"none");
  assert.deepEqual(await framed.boundingBox(),bounds);
  await toggleGrid();
  assert.notEqual(await guide(empty),"none");
  await page.emulateMedia({media:"print"});
  assert.equal(await guide(empty),"none");
  assert.equal(await border(framed),"1px solid rgb(0, 0, 0)");
  await page.emulateMedia({media:"screen"});
  await locate("[data-editor=sheet]").click();
  await tool("adddirect").click();
  await locate(".sheet-tab").first().dblclick();
  await noOverlay();
  assert.equal(await row.locator("input,select,textarea").count(),1);
  await row.locator("[name=newName]").fill("Витрати");
  await row.locator("[name=newName]").press("Enter");
  await locate(".sheet-tab").filter({hasText:"Витрати"}).first().waitFor();
  await row.waitFor({state:"detached"});
  await go("D2:E2");
  await locate(".lo-menu").getByText("Формат",{exact:true}).click();
  await item("Об’єднати або роз’єднати").click();
  await locate('td[data-address="D2"][colspan="2"]').waitFor();
  await tool("splitcell").click();
  await locate('td[data-address="E2"]').waitFor();
  await go("A1:B3");
  await tool("defineprintarea").click();
  await locate('td[data-address="B3"].print-bottom.print-right').waitFor();
  assert.equal(await row.count(),0);
  await page.pdf();
  assert.equal(await locate(".printing-area").count(),0);
  assert.equal(await locate(".grid td.in-print-area").count(),6);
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
