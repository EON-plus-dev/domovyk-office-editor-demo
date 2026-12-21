// Real paste, mouse drag/rotate/resize, keyboard undo and DOCX round-trip in Chromium.
const {chromium} = require("playwright");
const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const {join} = require("node:path");
const {pathToFileURL} = require("node:url");

async function check(page) {
  const errors = [];
  page.on("pageerror",error=>errors.push(error.message));
  const output = process.env.OUTPUT;
  if (output) await fs.mkdir(output,{recursive:true});
  const shot = async name=>{ if (output) await page.screenshot({path:join(output,name+".png")}); };
  const editor = page.locator("#word-editor");
  const image = editor.locator("img[data-word-media]").first();
  const frame = page.locator(".word-picture-selection");
  const angle = page.locator("[data-picture-tools] input");
  const wait = ()=>page.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))));
  const center = async element=>{
    const rect = await element.boundingBox();
    return {x:rect.x+rect.width/2,y:rect.y+rect.height/2};
  };
  const close = (actual,expected,tolerance=2)=>{
    assert(Math.abs(actual.x-expected.x)<tolerance && Math.abs(actual.y-expected.y)<tolerance,
      JSON.stringify({actual,expected}));
  };
  const change = async action=>{
    const previous = await image.elementHandle();
    await action();
    await page.waitForFunction(el=>!el.isConnected,previous);
    await previous.dispose();
    await image.waitFor();
    await wait();
    assert.deepEqual(errors,[]);
  };
  const drag = async (control,to,shift=false)=>{
    const start = await center(control);
    await page.mouse.move(start.x,start.y);
    await page.mouse.down();
    if (shift) await page.keyboard.down("Shift");
    await page.mouse.move(to.x,to.y,{steps:10});
    if (shift) await page.keyboard.up("Shift");
    await page.mouse.up();
  };
  await page.context().grantPermissions(["clipboard-read","clipboard-write"]);
  await page.goto(process.env.EDITOR_URL || pathToFileURL(join(__dirname,"index.html")).href);
  await editor.locator('[data-word-index="2"]').click();
  await page.keyboard.press("End");
  await page.evaluate(async()=>{
    const canvas = document.createElement("canvas");
    canvas.width = 226;
    canvas.height = 122;
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#147483";
    ctx.fillRect(0,0,226,122);
    ctx.fillStyle = "white";
    ctx.font = "bold 22px Arial";
    ctx.fillText("РИСУНОК →",14,68);
    const png = await new Promise(resolve=>canvas.toBlob(resolve));
    await navigator.clipboard.write([new ClipboardItem({"image/png":png})]);
  });
  await page.keyboard.press("Control+v");
  await image.click();
  const sheet = await editor.boundingBox();
  assert.equal(await image.getAttribute("data-word-wrap"),null);
  const target = {x:sheet.x+sheet.width-121,y:sheet.y+502};
  await change(()=>drag(image,target));
  close(await center(image),target);
  assert.equal(await image.getAttribute("data-word-wrap"),"front");
  await shot("01-moved");
  console.log("Позиція після Ctrl+V",target,await center(image));
  const dest = {x:sheet.x+sheet.width-228,y:sheet.y+636};
  await change(()=>drag(image,dest));
  const handle = frame.locator(".word-rotate");
  await change(()=>drag(handle,{x:dest.x+70,y:dest.y-70},true));
  assert.equal(await angle.inputValue(),"45");
  close(await center(image),dest);
  const nw = frame.locator('[data-corner="nw"]');
  const se = frame.locator('[data-corner="se"]');
  const anchor = await center(nw), corner = await center(se);
  await change(()=>drag(se,{x:corner.x+0.25*(corner.x-anchor.x),y:corner.y+0.25*(corner.y-anchor.y)}));
  close(await center(nw),anchor);
  assert(Math.abs(await image.evaluate(el=>el.offsetWidth)-282.5)<2);
  assert(Math.abs(await image.evaluate(el=>el.offsetHeight)-152.5)<2);
  close(await center(frame),await center(image));
  await shot("02-rotated");
  console.log("Поворот 45°, масштаб 125%, нерухомий кут",anchor,await center(nw));
  for (const flip of ["flipH","flipV"]) {
    await change(()=>page.locator('[data-flip="'+flip+'"]').click());
    assert.equal(await image.getAttribute("data-flip-"+flip.slice(-1).toLowerCase()),"");
  }
  await change(()=>page.locator('[data-turn="90"]').click());
  assert.equal(await angle.inputValue(),"135");
  await change(()=>page.locator('[data-turn="-90"]').click());
  assert.equal(await angle.inputValue(),"45");
  await change(async()=>{ await angle.fill("27.5"); await angle.press("Enter"); });
  assert.equal(await angle.inputValue(),"27.5");
  await change(()=>page.keyboard.press("Control+z"));
  assert.equal(await image.getAttribute("data-rotation"),"45");
  await change(()=>page.keyboard.press("Control+y"));
  await image.click();
  assert.equal(await angle.inputValue(),"27.5");
  await shot("03-flip");
  const orientation = ()=>image.evaluate(el=>[el.offsetWidth,el.offsetHeight,el.dataset.rotation,
    el.dataset.flipH,el.dataset.flipV,getComputedStyle(el).transform,el.style.left,el.style.top]);
  const saved = await orientation();
  const [file] = await Promise.all([page.waitForEvent("download"),page.locator(".lo-bar [data-lo=save]").click()]);
  if (output) await file.saveAs(join(output,"picture.docx"));
  await page.locator("#file").setInputFiles({name:"Picture.docx",mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer:await fs.readFile(await file.path())});
  await page.waitForFunction(()=>document.getElementById("title").value==="Picture");
  await image.click();
  assert.deepEqual(await orientation(),saved);
  await shot("04-reopened");
  console.log("Кут, віддзеркалення, розмір та позиція після відкриття DOCX",saved);
  await change(()=>page.locator("[data-object-wrap]").selectOption("inline"));
  assert.equal(await image.getAttribute("data-word-wrap"),null);
  await change(()=>page.locator("[data-object-wrap]").selectOption("square"));
  assert.equal(await image.getAttribute("data-word-wrap"),"square");
  assert.equal(await angle.inputValue(),"27.5");
  assert.deepEqual(errors,[]);
}

(async()=>{
  const browser = await chromium.launch({executablePath:process.env.CHROMIUM_PATH});
  try {
    const page = await browser.newPage({locale:"uk-UA",viewport:{width:1480,height:1040}});
    page.setDefaultTimeout(7500);
    page.setDefaultNavigationTimeout(35000);
    try { await check(page); }
    catch (error) {
      if (process.env.OUTPUT) await page.screenshot({path:join(process.env.OUTPUT,"error.png")});
      throw error;
    }
    console.log("OK");
  } finally { await browser.close(); }
})().catch(error=>{console.error(error);process.exitCode=1;});
