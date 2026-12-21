// Run with Node.js and Playwright. Set TEST_URL for the deployed editor and OUTPUT for screenshots.
const {chromium}=require("playwright");
const assert=require("node:assert/strict");
const {join}=require("node:path");
const {pathToFileURL}=require("node:url");
const {mkdtemp,rm}=require("node:fs/promises");
const {tmpdir}=require("node:os");
const {createHash}=require("node:crypto");

async function check(page,dir) {
  const errors=[];
  page.on("pageerror",error=>errors.push(String(error)));
  const find=s=>page.locator(s);
  const cell=address=>find('td[data-address="'+address+'"]');
  const tool=id=>find(".lo-bar [data-lo="+id+"]");
  const row=find("main > .lo-context");
  const field=label=>row.getByLabel(label,{exact:true});
  const address=find(".cell-address"),formula=find(".formula-input");
  const key=k=>page.keyboard.press(k);
  const go=async ref=>{await address.fill(ref);await address.press("Enter");};
  const write=async(ref,value)=>{await go(ref);await formula.fill(value);await formula.press("Enter");};
  const menu=async(name,item)=>{
    await find(".lo-menu").getByText(name,{exact:true}).click();
    await find(".lo-popup").getByText(item,{exact:true}).click();
  };
  const settle=()=>page.waitForFunction(()=>!document.querySelector("#toolbar").inert);
  const apply=async()=>{
    await row.getByText("Застосувати",{exact:true}).click();
    await row.waitFor({state:"detached"});
    await settle();
  };
  const shot=async label=>{
    if(process.env.OUTPUT)await page.screenshot({path:join(dir,label+".png")});
    console.log(label);
  };
  const drag=async(from,to)=>{
    const start=await cell(from).boundingBox(), end=await cell(to).boundingBox();
    await page.mouse.move(start.x+start.width/2,start.y+start.height/2);
    await page.mouse.down();
    await page.mouse.move(end.x+end.width/2,end.y+end.height/2,{steps:10});
    await page.mouse.up();
  };
  const load=async file=>{
    await find("#file").setInputFiles(file);
    await page.waitForFunction(file=>document.querySelector("#title").value===file.split(/[\\/]/).pop().slice(0,-5),file);
    await settle();
  };
  const color=ref=>cell(ref).evaluate(td=>getComputedStyle(td).backgroundColor);
  const url=process.env.TEST_URL||pathToFileURL(join(__dirname,"index.html")).href;
  const response=await page.goto(url,{waitUntil:"domcontentloaded",timeout:45000});
  assert(response.ok());
  console.log("SHA-256",createHash("sha256").update(await response.body()).digest("hex"));
  await find("#word-editor [data-word-index]").nth(2).waitFor();
  await load(join(__dirname,"samples","excel-accounting.xlsx"));
  await cell("B2").waitFor();
  await page.mouse.move(380,620);
  const visible=ref=>cell(ref).evaluateAll(nodes=>nodes.some(n=>{
    const rect=n.getBoundingClientRect(), grid=n.closest(".grid-scroll").getBoundingClientRect();
    return rect.top>grid.top+16 && rect.bottom<=grid.bottom+1;
  }));
  for (const [ref,delta] of [["B100",470],["B150",470],["B2",-470]]) {
    for(let i=0;i<20 && !await visible(ref);i++){
      await page.mouse.wheel(0,delta);
      await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve()))));
    }
    assert(await visible(ref),ref);
    await shot("01-"+ref);
  }
  await go("B145");
  assert(await visible("B145"));
  for(let i=0;i<20 && !await visible("B2");i++){
    await page.mouse.wheel(0,-500);
    await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve()))));
  }
  assert(await visible("B2"),"Прокручування вгору після переходу за адресою");
  await cell("B2").dblclick();
  await key("Home");
  for(let i=0;i<5;i++)await key("Shift+ArrowRight");
  assert.equal(await page.evaluate(()=>getSelection().toString()),"Папір");
  await shot("02-selection");
  await tool("bold").click();
  const runs=cell("B2").locator(".cell-content span");
  await runs.nth(1).waitFor();
  const bold=()=>runs.evaluateAll(nodes=>nodes.map(n=>[n.textContent,getComputedStyle(n).fontWeight]));
  assert.deepEqual(await bold(),[["Папір","700"],[" для друку","400"]]);
  await shot("02-bold");
  await drag("B2","C4");
  await find(".lo-bar [data-lo=setborderstyle] + .lo-arrow").click();
  await find(".lo-popup").getByText("Усі межі",{exact:true}).click();
  await cell("E2").click();
  for(const ref of ["B2","B3","B4","C2","C3","C4"]) {
    assert.equal(await cell(ref).evaluate(td=>getComputedStyle(td).border),"1px solid rgb(0, 0, 0)");
  }
  await shot("03-borders");

  await cell("A2").click();
  await menu("Формат","Стиль клітинок");
  assert.equal(await field("Шрифт").inputValue(),"Arial");
  await cell("B3").click();
  assert.equal(await field("Діапазон").inputValue(),"B3");
  assert.equal(await field("Шрифт").inputValue(),"Times New Roman");
  assert(await field("Курсив").isChecked());
  await field("Розмір").fill("22");
  await shot("04-panel");
  await apply();
  const size=ref=>cell(ref).locator(".cell-content").evaluate(n=>n.style.fontSize);
  assert.equal(await size("A2"),"16pt");
  assert.equal(await size("B3"),"22pt");
  await shot("04-style");
  await cell("B2").click();
  await menu("Формат","Стиль клітинок");
  await field("Діапазон").fill("C2:D5");
  assert.equal(await address.inputValue(),"C2:D5");
  assert.equal(await find("td.axis-selected").count(),8);
  await shot("05-range");
  await row.locator(".excel-panel-close").click();
  await cell("B10").click();
  assert.equal(await address.inputValue(),"B10:D10");
  await shot("05-merge");
  await drag("C2","C6");
  await menu("Формат","Умовне форматування");
  await field("Значення або формули, кожне з нового рядка").fill("50");
  await apply();
  await cell("E2").click();
  const green="rgb(223, 243, 233)",white="rgb(255, 255, 255)";
  assert.deepEqual(await Promise.all(["C2","C3","C4","C5","C6"].map(color)),[white,green,white,green,white]);
  await shot("06-condition");
  await write("C2","80");assert.equal(await color("C2"),green);
  await write("C2","10");assert.equal(await color("C2"),white);
  await cell("B2").click();
  await menu("Дані","Автофільтр з параметрами…");
  await drag("A1","D6");
  assert.equal(await field("Діапазон фільтра").inputValue(),"A1:D6");
  await shot("07-range");
  await apply();
  const filter=cell("D1").locator("button");
  await filter.click();
  await find(".lo-filter-list").getByText("Ні",{exact:true}).click();
  await find(".lo-filter-list").getByText("Гаразд",{exact:true}).click();
  await cell("D3").waitFor({state:"detached"});
  assert.equal(await cell("D5").count(),0);
  for(const ref of ["D2","D4","D6"]) assert.equal(await cell(ref).innerText(),"Так");
  await shot("07-filter");
  await filter.click();
  await find(".lo-filter-list").getByText("Очистити фільтр").click();
  await cell("D3").waitFor();
  await tool("datafilterautofilter").click();
  await filter.waitFor({state:"detached"});
  await drag("C2","C6");
  await menu("Дані","Іменовані діапазони");
  await field("Назва").fill("QtyTest");
  await apply();
  await cell("A2").click();
  await go("qtytest");
  assert.equal(await address.inputValue(),"C2:C6");
  await shot("08-name");
  await write("E2","=SUM(C2:C6)");
  await write("E3","=SUM(QtyTest)");
  await cell("E3").click();
  assert.equal(await cell("E2").innerText(),"250");
  assert.equal(await cell("E3").innerText(),"250");
  await shot("08-sum");
  const validation=async (range,type,values)=>{
    await go(range);
    await menu("Дані","Перевірка даних");
    await field("Критерій").selectOption(type);
    if(type==="whole")await field("Умова для чисел, дат або довжини").selectOption("between");
    await field("Значення списку або формули, кожне з нового рядка").fill(values);
    await field("Реакція на помилку").selectOption("stop");
    await field("Повідомлення про помилку").fill(type==="whole"?"Введіть число від 1 до 5":"Виберіть Так або Ні");
    await apply();
  };
  await validation("F2:F5","list","Так\nНі");
  await cell("F2").click();
  await cell("F2").locator("select").selectOption("Так");
  await write("F3","Можливо");
  assert.equal(await cell("F3").innerText(),"");
  await shot("09-list");
  await validation("G2:G5","whole","1\n5");
  await write("G2","3");
  await cell("G2").click();
  await page.keyboard.type("99");
  await key("Enter");
  assert.equal(await cell("G2").innerText(),"3");
  await shot("09-number");
  await cell("G2").click();
  await page.evaluate(()=>{
    const clipboardData=new DataTransfer();
    clipboardData.setData("text/plain","2\n99");
    document.activeElement.dispatchEvent(new ClipboardEvent("paste",{clipboardData,bubbles:true,cancelable:true}));
  });
  assert.equal(await cell("G2").innerText(),"3");
  assert.equal(await cell("G3").innerText(),"");
  await cell("B6").click();
  await menu("Вставка","Посилання");
  await row.locator("input").fill("https://example.org/");
  await key("Enter");
  const link=cell("B6").locator("a");
  await link.waitFor();
  assert.equal(await link.innerText(),"Папір");
  await shot("10-link");
  const [file]=await Promise.all([page.waitForEvent("download"),tool("save").click()]);
  const path=join(dir,"verified.xlsx");
  await file.saveAs(path);
  await load(path);
  await link.waitFor();
  assert.equal(await link.getAttribute("href"),"https://example.org/");
  for(const modifiers of [[],["Control"]]){
    const [pop]=await Promise.all([page.context().waitForEvent("page"),link.click({modifiers})]);
    await pop.waitForURL("https://example.org/",{waitUntil:"commit"});
    assert.equal(await pop.evaluate(()=>window.opener),null);
    console.log("10",modifiers,pop.url());
    await pop.close();
  }
  await cell("E3").click();
  assert.equal(await cell("E3").innerText(),"250");
  assert.equal(await cell("F2").innerText(),"Так");
  assert.equal(await cell("G2").innerText(),"3");
  assert.equal(await size("A2"),"16pt");
  assert.equal(await size("B3"),"22pt");
  assert.equal(await color("C3"),green);
  assert.deepEqual(await bold(),[["Папір","700"],[" для друку","400"]]);
  await shot("10-reopen");
  await write("G2","99");
  assert.equal(await cell("G2").innerText(),"3");
  assert.deepEqual(errors,[]);
}
(async()=>{
  const browser=await chromium.launch({executablePath:process.env.CHROMIUM_PATH});
  const dir=process.env.OUTPUT||await mkdtemp(join(tmpdir(),"xlsx-"));
  try{
    const page=await browser.newPage({locale:"uk-UA",viewport:{width:1480,height:1040}});
    page.setDefaultTimeout(9000);
    await check(page,dir);
    console.log("OK");
  } finally{
    await browser.close();
    if(!process.env.OUTPUT)await rm(dir,{recursive:true,force:true});
  }
})().catch(err=>{console.error(err);process.exitCode=1;});
