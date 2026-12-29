// 세트별 A4 인쇄물을 여러 세트씩 묶어 PDF 하나로 만든다 (앱의 printSet과 같은 화면).
// 사용: (cd app && python3 -m http.server 8765 &)  →  node scripts/print_sets.js 1 100 "out/인쇄_세트001-100.pdf"
const {chromium}=require('playwright');
const [from,to,out]=[+process.argv[2],+process.argv[3],process.argv[4]];
(async()=>{
  const b=await chromium.launch();const p=await b.newPage({viewport:{width:1200,height:900}});
  await p.goto(process.env.APP_URL||'http://localhost:8765/');await p.waitForFunction(()=>document.querySelector('#ssel'));
  await p.waitForTimeout(1500);await p.evaluate(()=>document.fonts.ready);
  const n=await p.evaluate(([from,to])=>{
    window.print=()=>{};
    const box=document.createElement('div');box.id='printBook';
    const css=document.createElement('style');
    css.textContent='#printBook{display:none}@media print{body>*:not(#printBook){display:none!important}body>#printBook{display:block!important}#printBook>#printArea{display:block!important;break-after:page}#printBook>#printArea:last-child{break-after:auto}}';
    document.head.appendChild(css);
    const src=document.querySelector('#printArea');let c=0;
    for(let i=from-1;i<to;i++){
      const btn=document.querySelector('#prt');                // printSet is inside a block scope:
      document.querySelector('#seg [data-scope=set]').click();   // drive it through the set picker + button
      const sel=document.querySelector('#ssel');if(!sel.options[i])break;
      sel.value=String(i);sel.dispatchEvent(new Event('change'));btn.click();
      const cl=src.cloneNode(true);cl.removeAttribute('class');box.appendChild(cl);c++;
    }
    src.id='printAreaSrc';document.body.appendChild(box);return c;
  },[from,to]);
  await p.waitForTimeout(300);
  await p.pdf({path:out,format:'A4',preferCSSPageSize:true,printBackground:true});
  console.log(out,'sets',n);await b.close();
})();
