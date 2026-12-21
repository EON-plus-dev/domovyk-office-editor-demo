// Run with Node.js, Playwright and a TTF in DOCX_TEST_TTF. No document is uploaded.
const {chromium} = require("playwright");
const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const {join} = require("node:path");
const {pathToFileURL} = require("node:url");

async function check(page) {
  const errors = [];
  page.on("pageerror",error=>errors.push(error.message));
  const editor = page.locator("#word-editor");
  const block = editor.locator('[data-word-index="2"]');
  const menu = async (group,item)=>{
    await page.locator(".lo-menu").getByText(group,{exact:true}).click();
    await page.locator(".lo-popup").getByText(item,{exact:true}).click();
  };
  const button = page.locator(".word-command-panel button[type=submit]");
  const field = name=>page.locator('.word-command-panel [name="'+name+'"]');
  const start = async ()=>{
    await page.goto(process.env.EDITOR_URL || pathToFileURL(join(__dirname,"index.html")).href);
    await block.click();
    await page.keyboard.press("Control+Home");
  };
  const reopen = async name=>{
    const [download] = await Promise.all([
      page.waitForEvent("download"),page.locator(".lo-bar [data-lo=save]").click()
    ]);
    await page.locator("#file").setInputFiles({
      name:name+".docx",mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer:await fs.readFile(await download.path())
    });
    await page.waitForFunction(value=>document.getElementById("title").value===value,name);
  };
  const frames = ()=>page.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))));
  await start();
  await menu("Таблиця","Вставити таблицю");
  await field("rows").fill("6");
  await field("columns").fill("6");
  await button.click();
  await page.keyboard.type("A1");
  const cell = editor.locator("td").first();
  await cell.waitFor();
  assert.equal((await cell.textContent()).trim(),"A1");
  await reopen("Table");
  assert.equal((await cell.textContent()).trim(),"A1");
  await cell.locator("[data-word-index]").first().click();
  await frames();
  const top = (await cell.boundingBox()).y;
  for (let i=0;i<3;i++) {
    await menu("Перегляд","Масштаб перегляду");
    assert.equal(await field("scale").inputValue(),"100");
    await button.click();
    await frames();
    assert(Math.abs((await cell.boundingBox()).y-top)<1,"100% changed the scroll position");
  }
  await menu("Таблиця","Вставити таблицю");
  await button.click();
  await page.keyboard.type("B2");
  await editor.locator("table").nth(1).waitFor();
  assert.equal((await cell.textContent()).trim(),"A1");
  assert.equal((await editor.locator("table").nth(1).locator("td").first().textContent()).trim(),"B2");

  await start();
  const insert = page.locator(".lo-bar [data-lo=insertgraphic]");
  const png = await insert.screenshot();
  const [picker] = await Promise.all([page.waitForEvent("filechooser"),insert.click()]);
  await picker.setFiles({name:"sample.png",mimeType:"image/png",buffer:png});
  const image = editor.locator("img[data-word-media]").first();
  await image.click();
  await page.locator("[data-object-wrap]").selectOption("square");
  await editor.locator('img[data-word-wrap="square"][data-fixed-page]').waitFor();
  await reopen("Image");
  const pos = async ()=>{
    await editor.locator("[data-word-exclusion]").waitFor({state:"attached"});
    await frames();
    return (await image.boundingBox()).y-(await editor.boundingBox()).y;
  };
  const y = await pos();
  await editor.locator("[data-word-index]").first().click();
  await page.keyboard.press("End");
  const previous = await image.elementHandle();
  await page.keyboard.press("Enter");
  await page.waitForFunction(el=>!el.isConnected,previous);
  assert(Math.abs(await pos()-y)<1,"Wrapped picture moved after adding a paragraph");

  if (process.env.DOCX_TEST_TTF) {
    await start();
    await page.keyboard.press("Control+Shift+ArrowRight");
    await menu("Формат","Шрифт і ефекти");
    await field("font").fill("Document Test Font");
    await button.click();
    await button.waitFor({state:"detached"});
    await menu("Формат","Вбудувати шрифти");
    await field("name").fill("Document Test Font");
    await field("data").setInputFiles(process.env.DOCX_TEST_TTF);
    await button.click();
    await button.waitFor({state:"detached"});
    await reopen("Font");
    await page.waitForFunction(()=>[...document.fonts].some(face=>face.family.startsWith("docx-") && face.status==="loaded"));
    assert(await block.locator("span").first().evaluate(span=>{
      const name = getComputedStyle(span).fontFamily.split(",")[0];
      return [...document.fonts].some(face=>face.family===name && face.status==="loaded");
    }));
    await page.locator('[data-editor="sheet"]').click();
    assert(!await page.evaluate(()=>[...document.fonts].some(face=>face.family.startsWith("docx-"))));
  }

  await start();
  await page.keyboard.press("Control+Shift+ArrowRight");
  const format = ()=>block.evaluate(p=>{
    const css = getComputedStyle(p.querySelector("span")||p);
    return [css.fontWeight,css.fontStyle];
  });
  const sequence = [await format()];
  const press = async key=>{
    const before = await block.elementHandle();
    await page.keyboard.press("Control+"+key);
    await page.waitForFunction(p=>!p.isConnected,before);
    await before.dispose();
  };
  for (let i=0;i<55;i++) {
    await press(i%2?"i":"b");
    sequence.push(await format());
  }
  for (let i=54;i>=0;i--) {
    await press("z");
    assert.deepEqual(await format(),sequence[i]);
  }
  await press("y");
  assert.deepEqual(await format(),sequence[1]);
  assert.deepEqual(errors,[]);
}

(async()=>{
  const browser = await chromium.launch({executablePath:process.env.CHROMIUM_PATH});
  try {
    const page = await browser.newPage({locale:"uk-UA",viewport:{width:1440,height:840}});
    page.setDefaultTimeout(12000);
    await check(page);
    console.log("OK");
  } finally { await browser.close(); }
})().catch(error=>{console.error(error);process.exitCode=1;});
