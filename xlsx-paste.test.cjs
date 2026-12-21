// Check formatted clipboard paste from wide Calc columns into narrower, populated sheets.
const {chromium} = require("playwright");
const assert = require("node:assert/strict");
const {join} = require("node:path");
const {pathToFileURL} = require("node:url");

async function check(page) {
  const errors = [];
  page.on("pageerror",error=>errors.push(error.message));
  const cell = address=>page.locator('td[data-address="'+address+'"]');
  const notes = page.locator(".sheet-tabs").getByText("Примітки",{exact:true});
  const save = async name=>{
    const [download] = await Promise.all([page.waitForEvent("download"),page.locator(".lo-bar [data-lo=save]").click()]);
    await page.locator("#file").setInputFiles({name:name+".xlsx",
      mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      buffer:await require("node:fs/promises").readFile(await download.path())});
    await page.waitForFunction(title=>document.querySelector("#title").value===title,name);
  };
  await page.goto(process.env.TEST_URL || pathToFileURL(join(__dirname,"index.html")).href);
  await page.locator("[data-editor=sheet]").click();
  // Exercise an existing XLSX package with default column widths and existing notes.
  await save("Original");
  await notes.click();
  const start = cell("C8");
  await start.click();
  const original = await start.boundingBox();
  const rows = Array.from({length:13},(_,i)=>[
    "Канал замовлень "+(i+1),"Опрацювання замовлень з інтернет-магазину","6",
    i===1 ? "ДовгийІдентифікаторКаналуБезПробілів" :
    i===2 ? "Перший рядок\nДругий рядок" : "Інструкція з підключення та контакти відповідальної особи"
  ]);
  const checkBounds = async ()=>{
    const failures = await page.evaluate(rows=>rows.flatMap((row,i)=>row.flatMap((value,j)=>{
      const address = "CDEF"[j]+(i+8);
      const td = document.querySelector('td[data-address="'+address+'"]');
      const box = td?.querySelector(".cell-content");
      return !box || box.textContent!==value || td.classList.contains("cell-spill") ||
        box.scrollHeight>box.clientHeight+1 || box.scrollWidth>box.clientWidth+1 ||
        box.getBoundingClientRect().right>td.getBoundingClientRect().right+1 ? [address] : [];
    })),rows);
    assert.deepEqual(failures,[]);
    const pasted = await start.boundingBox();
    assert.equal(pasted.width,original.width);
    assert(pasted.height>original.height);
    assert.equal(await cell("G8").innerText(),"");
    assert.equal(await cell("A1").innerText(),"Коментарі до бюджету");
  };
  await page.evaluate(rows=>{
    const html = '<meta name="generator" content="LibreOffice"><table><colgroup span="4" width="510"></colgroup>'+
      rows.map(row=>'<tr height="25">'+row.map((v,j)=>'<td valign="top"'+(j===2?' sdval="6"':'')+'>'+
        v.replaceAll("\n","<br>")+'</td>').join("")+'</tr>').join("")+'</table>';
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/html",html);
    document.activeElement.dispatchEvent(new ClipboardEvent("paste",{clipboardData,bubbles:true,cancelable:true}));
  },rows);
  await checkBounds();
  await page.keyboard.press("Control+z");
  assert.equal(await start.innerText(),"");
  assert.equal((await start.boundingBox()).height,original.height);
  await page.keyboard.press("Control+y");
  await checkBounds();
  await save("Wrapped");
  await notes.click();
  await checkBounds();
  assert.deepEqual(errors,[]);
}

(async()=>{
  const browser = await chromium.launch({executablePath:process.env.CHROMIUM_PATH});
  try {
    const page = await browser.newPage({locale:"uk-UA",viewport:{width:1540,height:940}});
    page.setDefaultTimeout(10000);
    page.setDefaultNavigationTimeout(40000);
    await check(page);
    console.log("OK");
  } finally { await browser.close(); }
})().catch(error=>{console.error(error);process.exitCode=1;});
