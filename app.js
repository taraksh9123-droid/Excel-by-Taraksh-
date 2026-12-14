const ROWS=2000,COLS=2000,ROW_H=34,COL_W=92;let zoomScale=1;const HEADER_H=24,HEADER_W=46;
const $=id=>document.getElementById(id);
const state={sheets:[{name:"Sheet1",cells:{},columnWidths:{},rowHeights:{},merges:[]}],sheet:0,row:0,col:0,anchor:{row:0,col:0},selection:{r1:0,c1:0,r2:0,c2:0,mode:"cell"},editing:null,resize:null,resizing:false,theme:localStorage.getItem("excel-theme")||"light",undo:[],redo:[],dirty:false};
document.body.classList.toggle("dark",state.theme==="dark");
const key=(r,c)=>`${r}:${c}`, sheet=()=>state.sheets[state.sheet], colName=n=>{let s="";for(n++;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s}, addr=(r,c)=>`${colName(c)}${r+1}`;
function ensureDimensions(s){s.columnWidths=s.columnWidths||{};s.rowHeights=s.rowHeights||{};s.merges=s.merges||[];s.freezeRows=Number.isInteger(s.freezeRows)?Math.max(0,Math.min(ROWS,s.freezeRows)):0;return s}
function createSheet(name,cells={},merges=[]){return {name,cells,columnWidths:{},rowHeights:{},merges,freezeRows:0}}
function mergeAt(row,column,s=sheet()){return ensureDimensions(s).merges.find(m=>row>=m.r1&&row<=m.r2&&column>=m.c1&&column<=m.c2)}
function overlaps(a,b){return a.r1<=b.r2&&a.r2>=b.r1&&a.c1<=b.c2&&a.c2>=b.c1}
function expandBounds(bounds,s=sheet()){const result={...bounds};let changed=true;while(changed){changed=false;for(const merge of ensureDimensions(s).merges){if(overlaps(result,merge)){const next={r1:Math.min(result.r1,merge.r1),r2:Math.max(result.r2,merge.r2),c1:Math.min(result.c1,merge.c1),c2:Math.max(result.c2,merge.c2)};if(next.r1!==result.r1||next.r2!==result.r2||next.c1!==result.c1||next.c2!==result.c2){Object.assign(result,next);changed=true}}}}return result}
function axisOffsets(type){const count=type==="column"?COLS:ROWS,base=type==="column"?COL_W:ROW_H,sizes=type==="column"?ensureDimensions(sheet()).columnWidths:ensureDimensions(sheet()).rowHeights,offsets=new Float64Array(count+1);for(let i=0;i<count;i++)offsets[i+1]=offsets[i]+(Number(sizes[i])||base)*zoomScale;return offsets}
function indexAt(offsets,position){let low=0,high=offsets.length-1;while(low<high){const mid=Math.ceil((low+high)/2);if(offsets[mid]<=position)low=mid;else high=mid-1}return Math.min(offsets.length-2,low)}
function visible(columnOffsets,rowOffsets){const vp=$("viewport"),frozen=ensureDimensions(sheet()).freezeRows,bounds={firstR:frozen?0:Math.max(0,indexAt(rowOffsets,vp.scrollTop)-2),firstC:Math.max(0,indexAt(columnOffsets,vp.scrollLeft)-2),lastR:Math.min(ROWS-1,indexAt(rowOffsets,vp.scrollTop+vp.clientHeight)+5),lastC:Math.min(COLS-1,indexAt(columnOffsets,vp.scrollLeft+vp.clientWidth)+5)};for(const m of ensureDimensions(sheet()).merges)if(m.r1<=bounds.lastR&&m.r2>=bounds.firstR&&m.c1<=bounds.lastC&&m.c2>=bounds.firstC){bounds.firstR=Math.min(bounds.firstR,m.r1);bounds.firstC=Math.min(bounds.firstC,m.c1)}return bounds}
function parseAddr(s){const m=String(s).toUpperCase().match(/^([A-Z]+)(\d+)$/);if(!m)return null;let c=0;for(const ch of m[1])c=c*26+ch.charCodeAt(0)-64;return {row:+m[2]-1,col:c-1}}
function parseRange(value){const parts=String(value||"").trim().toUpperCase().split(":");if(parts.length>2)return null;const start=parseAddr(parts[0]),end=parseAddr(parts[1]||parts[0]);if(!start||!end||start.row<0||end.row<0||start.col<0||end.col<0||start.row>=ROWS||end.row>=ROWS||start.col>=COLS||end.col>=COLS)return null;return {r1:Math.min(start.row,end.row),r2:Math.max(start.row,end.row),c1:Math.min(start.col,end.col),c2:Math.max(start.col,end.col)}}
function valueAt(r,c,seen=new Set()){const cell=sheet().cells[key(r,c)];if(!cell)return "";if(typeof cell.raw!=="string"||!cell.raw.startsWith("="))return cell.raw;const id=key(r,c);if(seen.has(id))return "#REF!";seen.add(id);return calc(cell.raw.slice(1),seen)}
function calc(expr,seen){
  try{
    let e=expr.replace(/\$/g,"").replace(/'[^']+'!/g,"")
      .replace(/([A-Z]{1,3}\d+):([A-Z]{1,3}\d+)/g,(_,a,b)=>{
        const x=parseAddr(a),y=parseAddr(b),values=[];
        for(let r=x.row;r<=y.row;r++)for(let c=x.col;c<=y.col;c++)values.push(valueAt(r,c,seen));
        return JSON.stringify(values)
      })
      .replace(/\b([A-Z]{1,3})(\d+)\b/g,(_,letters,row)=>JSON.stringify(valueAt(parseInt(row)-1,parseAddr(letters+"1").col,seen)));
    const aggregate=(...args)=>flat(args);
    const fn={
      SUM:(...args)=>aggregate(...args).reduce((total,value)=>total+num(value),0),
      AVERAGE:(...args)=>{const values=aggregate(...args).map(num).filter(Number.isFinite);return values.length?values.reduce((total,value)=>total+value,0)/values.length:0},
      MIN:(...args)=>Math.min(...aggregate(...args).map(num)),
      MAX:(...args)=>Math.max(...aggregate(...args).map(num)),
      COUNT:(...args)=>aggregate(...args).filter(value=>value!==""&&!isNaN(value)).length,
      COUNTA:(...args)=>aggregate(...args).filter(value=>value!=="").length,
      PRODUCT:(...args)=>aggregate(...args).reduce((total,value)=>total*num(value),1),
      ABS:Math.abs,ROUND:(n,d=0)=>Number(Number(n).toFixed(d)),SQRT:Math.sqrt,POWER:Math.pow,MOD:(a,b)=>a%b,
      AND:(...args)=>args.every(Boolean),OR:(...args)=>args.some(Boolean),NOT:a=>!a,IF:(a,b,c="")=>a?b:c,
      CONCAT:(...args)=>flat(args).join(""),CONCATENATE:(...args)=>flat(args).join(""),
      LEFT:(a,n=1)=>String(a).slice(0,n),RIGHT:(a,n=1)=>String(a).slice(-n),LEN:a=>String(a).length,
      UPPER:a=>String(a).toUpperCase(),LOWER:a=>String(a).toLowerCase(),TRIM:a=>String(a).trim(),
      RAND:()=>Math.random(),RANDBETWEEN:(a,b)=>Math.floor(Math.random()*(b-a+1))+a
    };
    e=e.replace(/\b([A-Z]+)\s*\(([^()]*)\)/gi,(_,name,args)=>`__fn.${name.toUpperCase()}(${args||""})`);
    e=e.replace(/<>/g,"!=").replace(/(?<![<>=])=(?!=)/g,"==");
    return Function("__fn","return "+e)(fn)
  }catch{return "#VALUE!"}
}
function flat(v){return (Array.isArray(v)?v.flat(Infinity):[v]).map(x=>typeof x==="string"&&x.startsWith('"')?x.slice(1,-1):x)}function num(v){const n=Number(v);return Number.isFinite(n)?n:0}
function snapshotSheet(index=state.sheet){return JSON.stringify(state.sheets[index])}
function recordHistory(){state.undo.push({sheet:state.sheet,snapshot:snapshotSheet()});if(state.undo.length>100)state.undo.shift();state.redo=[]}
function persistWorkbook(){try{const previous=localStorage.getItem("excel-workbook");if(previous!==null)localStorage.setItem("excel-workbook-backup",previous);localStorage.setItem("excel-workbook",JSON.stringify(state.sheets));state.dirty=false;$("saveStatus").textContent="All changes saved";return true}catch(error){state.dirty=true;$("saveStatus").textContent="Save failed";toast(`Could not save workbook: ${error.message}`);return false}}
function rollbackFailedMutation(before,undo,redo){state.sheets=JSON.parse(before);state.undo=undo;state.redo=redo;try{localStorage.setItem("excel-workbook",before)}catch(error){toast(`Could not restore workbook after save failure: ${error.message}`)}state.dirty=true;$("saveStatus").textContent="Save failed";renderSheets();render();throw new Error("Saving failed; the change was rolled back.")}
function setCell(r,c,raw){const merge=mergeAt(r,c);if(merge){r=merge.r1;c=merge.c1}const k=key(r,c);recordHistory();if(raw===""){delete sheet().cells[k]}else sheet().cells[k]={...(sheet().cells[k]||{}),raw:String(raw)};persistWorkbook()}
let resizeFrame=0,resizeEvent=null;
function beginResize(type,index,event){const sizes=type==="column"?ensureDimensions(sheet()).columnWidths:ensureDimensions(sheet()).rowHeights,base=type==="column"?COL_W:ROW_H;state.resize={type,index,start:event[type==="column"?"clientX":"clientY"],size:(Number(sizes[index])||base)*zoomScale};state.resizing=true;document.body.style.cursor=type==="column"?"col-resize":"row-resize"}
function persistDimensions(){persistWorkbook()}
document.addEventListener("mousemove",event=>{if(!state.resize)return;resizeEvent=event;if(resizeFrame)return;resizeFrame=requestAnimationFrame(()=>{const active=state.resize,current=resizeEvent;resizeFrame=0;if(!active||!current)return;const axis=active.type==="column"?"clientX":"clientY",min=(active.type==="column"?50:18)*zoomScale,max=(active.type==="column"?320:80)*zoomScale,next=Math.max(min,Math.min(max,active.size+current[axis]-active.start)),sizes=active.type==="column"?ensureDimensions(sheet()).columnWidths:ensureDimensions(sheet()).rowHeights;sizes[active.index]=next/zoomScale;render()})});
document.addEventListener("mouseup",()=>{if(!state.resize)return;state.resize=null;state.resizing=false;resizeEvent=null;document.body.style.cursor="";persistDimensions()});
function render(){
  const columnOffsets=axisOffsets("column"),rowOffsets=axisOffsets("row"),v=visible(columnOffsets,rowOffsets),gc=$("gridCanvas"),ch=$("columnHeaders"),rh=$("rowHeaders"),scrollLeft=$("viewport").scrollLeft,scrollTop=$("viewport").scrollTop;
  gc.style.width=columnOffsets[COLS]+"px";gc.style.height=rowOffsets[ROWS]+"px";gc.innerHTML="";ch.innerHTML="";rh.innerHTML="";ch.style.transform="none";rh.style.transform="none";
  const s=state.selection,b=selectedBounds();
  for(let c=v.firstC;c<=v.lastC;c++){
    const h=document.createElement("div"),width=columnOffsets[c+1]-columnOffsets[c];h.className="header-cell";h.style.left=columnOffsets[c]-scrollLeft+"px";h.style.width=width+"px";h.textContent=colName(c);
    const handle=document.createElement("span");handle.className="resize-handle column-resize-handle";handle.onmousedown=e=>{e.preventDefault();e.stopPropagation();beginResize("column",c,e)};h.append(handle);
    if((s.mode==="column"&&c>=b.c1&&c<=b.c2)||(s.mode==="cell"&&c>=b.c1&&c<=b.c2)||c===state.col)h.classList.add("active-header");h.onmousedown=e=>{if(e.offsetX>=width-14){e.preventDefault();beginResize("column",c,e)}};h.onclick=e=>{if(!state.resizing)selectColumn(c,e)};ch.append(h)
  }
  for(let r=v.firstR;r<=v.lastR;r++){
    const h=document.createElement("div"),height=rowOffsets[r+1]-rowOffsets[r],frozen=r<ensureDimensions(sheet()).freezeRows;h.className="row-header";h.style.top=(frozen?rowOffsets[r]:rowOffsets[r]-scrollTop)+"px";h.style.height=height+"px";h.textContent=r+1;if(frozen)h.classList.add("frozen-row");
    const handle=document.createElement("span");handle.className="resize-handle row-resize-handle";handle.onmousedown=e=>{e.preventDefault();e.stopPropagation();beginResize("row",r,e)};h.append(handle);
    if((s.mode==="row"&&r>=b.r1&&r<=b.r2)||(s.mode==="cell"&&r>=b.r1&&r<=b.r2)||r===state.row)h.classList.add("active-header");h.onmousedown=e=>{if(e.offsetY>=height-10){e.preventDefault();beginResize("row",r,e)}};h.onclick=e=>{if(!state.resizing)selectRow(r,e)};rh.append(h)
  }
  for(let r=v.firstR;r<=v.lastR;r++)for(let c=v.firstC;c<=v.lastC;c++){
    const merge=mergeAt(r,c);if(merge&&(r!==merge.r1||c!==merge.c1))continue;
    const el=document.createElement("div"),k=key(r,c),cell=sheet().cells[k],lastRow=merge?merge.r2:r,lastColumn=merge?merge.c2:c,frozen=r<ensureDimensions(sheet()).freezeRows;el.className="cell";el.style.left=columnOffsets[c]+"px";el.style.top=(frozen?rowOffsets[r]+scrollTop:rowOffsets[r])+"px";el.style.width=columnOffsets[lastColumn+1]-columnOffsets[c]+"px";el.style.height=rowOffsets[lastRow+1]-rowOffsets[r]+"px";el.dataset.r=r;el.dataset.c=c;if(frozen)el.classList.add("frozen-row");
    if(r>=b.r1&&r<=b.r2&&c>=b.c1&&c<=b.c2)el.classList.add("range");if(r===state.row&&c===state.col)el.classList.add("selected");
    if(cell){const val=valueAt(r,c);el.textContent=document.body.classList.contains("show-formulas")?cell.raw:displayValue(r,c);if(cell.image){el.innerHTML=`<img src="${cell.image}" alt="Inserted image">`}else if(cell.checkbox){const checkbox=document.createElement("input");checkbox.type="checkbox";checkbox.checked=Boolean(cell.checked);checkbox.onclick=e=>{recordHistory();cell.checked=e.target.checked;persistWorkbook()};el.replaceChildren(checkbox)}if(cell.link){el.title=cell.link;el.style.textDecoration="underline"}if(cell.bold)el.style.fontWeight="700";if(cell.italic)el.style.fontStyle="italic";if(cell.underline)el.style.textDecoration="underline";if(cell.fontSize)el.style.fontSize=`${cell.fontSize}px`;if(cell.color)el.style.color=cell.color;if(cell.fill)el.style.background=cell.fill;if(cell.border){el.classList.add("has-border");el.style.setProperty("--cell-border",cell.border)}if(cell.align)el.style.textAlign=cell.align;if(cell.wrap)el.style.whiteSpace="normal";if(String(cell.raw).startsWith("="))el.classList.add("formula");if(String(val).startsWith("#"))el.classList.add("error")}
    el.onclick=e=>{if(state.dragged)return;if(e.shiftKey)extendSelection(r,c);else select(r,c)};el.onmousedown=e=>{const rect=el.getBoundingClientRect();if(e.clientX>=rect.right-10){e.preventDefault();beginResize("column",c,e);return}if(e.clientY>=rect.bottom-8){e.preventDefault();beginResize("row",r,e);return}state.dragStart={r,c,x:e.clientX,y:e.clientY};state.dragging=false;state.dragged=false};el.ondblclick=()=>edit(el);gc.append(el)
  }
  $("nameBox").value=selectionName();$("formulaInput").value=sheet().cells[key(state.row,state.col)]?.raw||"";stats()
}
function select(r,c,whole=false){r=Math.max(0,Math.min(ROWS-1,r));c=Math.max(0,Math.min(COLS-1,c));const merge=mergeAt(r,c);if(merge){r=merge.r1;c=merge.c1}if(!whole&&state.row===r&&state.col===c&&state.selection.mode==="cell"&&state.selection.r1===r&&state.selection.r2===(merge?.r2??r)&&state.selection.c1===c&&state.selection.c2===(merge?.c2??c))return;state.row=r;state.col=c;state.anchor={row:state.row,col:state.col};state.selection=merge?{r1:merge.r1,c1:merge.c1,r2:merge.r2,c2:merge.c2,mode:"cell"}:{r1:r,c1:c,r2:r,c2:c,mode:"cell"};if(whole){$("viewport").scrollTop=axisOffsets("row")[state.row];$("viewport").scrollLeft=axisOffsets("column")[state.col]}render()}
function extendSelection(r,c){state.row=r;state.col=c;state.selection.r2=r;state.selection.c2=c;if(state.dragging){state.pendingSelection={r,c};if(state.selectionFrame)return;state.selectionFrame=requestAnimationFrame(()=>{state.selectionFrame=0;const next=state.pendingSelection;if(next){state.row=next.r;state.col=next.c;state.selection.r2=next.r;state.selection.c2=next.c}render()})}else render()}
function selectRow(r,e){const start=e.shiftKey?state.selection.r1:r;state.row=r;state.selection={r1:Math.min(start,r),r2:Math.max(start,r),c1:0,c2:COLS-1,mode:"row"};render()}
function selectColumn(c,e){const start=e.shiftKey?state.selection.c1:c;state.col=c;state.selection={r1:0,r2:ROWS-1,c1:Math.min(start,c),c2:Math.max(start,c),mode:"column"};render()}
function selectAll(){state.selection={r1:0,c1:0,r2:ROWS-1,c2:COLS-1,mode:"cell"};state.row=0;state.col=0;render()}
function selectionName(){const s=state.selection,{r1,r2,c1,c2}=selectedBounds();return s.mode==="row"?`${r1+1}:${r2+1}`:s.mode==="column"?`${colName(c1)}:${colName(c2)}`:r1===r2&&c1===c2?addr(r1,c1):`${addr(r1,c1)}:${addr(r2,c2)}`}
function selectedDesignRange(){const b=selectedBounds();return `${addr(b.r1,b.c1)}:${addr(b.r2,b.c2)}`}
function edit(el,initialValue){state.editing=el;const input=document.createElement("input");input.value=initialValue??(sheet().cells[key(+el.dataset.r,+el.dataset.c)]?.raw||el.textContent);el.innerHTML="";el.append(input);input.focus();if(initialValue===undefined)input.select();else input.setSelectionRange(input.value.length,input.value.length);input.onblur=()=>commit(input);input.onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();commit(input);select(Math.min(ROWS-1,state.row+1),state.col)}if(e.key==="Escape"){e.preventDefault();state.editing=null;render()}}}
function commit(input){if(!state.editing)return;const r=+state.editing.dataset.r,c=+state.editing.dataset.c;setCell(r,c,input.value);state.editing=null;render()}
function stats(){const vals=Object.values(sheet().cells).map((_,i)=>i);$("statusText").textContent=`${addr(state.row,state.col)} selected`;const cell=sheet().cells[key(state.row,state.col)];$("selectionStats").textContent=cell&&!isNaN(valueAt(state.row,state.col))?`Value: ${valueAt(state.row,state.col)}`:""}
function group(title,buttons){const d=document.createElement("div");d.className=`group group-${title.toLowerCase().replace(/\s+/g,"-")}`;buttons.forEach(b=>{const x=document.createElement("button");x.className=b.wide?"wide":"";x.innerHTML=b.icon+(b.label?`<span>${b.label}</span>`:"");x.title=b.title||b.label||"";x.onclick=b.on;d.append(x)});const t=document.createElement("small");t.className="group-title";t.textContent=title;d.append(t);return d}
function action(label,icon,on,title){return {label,icon:`<b>${icon}</b>`,on,title}}
function buildRibbon(tab){const r=$("ribbon");r.innerHTML="";if(tab==="File"){r.append(group("Workbook",[action("New Workbook","＋",newWorkbook),action("Open","📂",()=>openFile()),action("Open Recent","◷",showRecent),action("Save","💾",exportBook),action("Save As","⇩",exportBook),action("Close Workbook","×",closeWorkbook)]));return}if(tab==="Home"){r.append(group("Clipboard",[action("Paste","📋",()=>toast("Paste from clipboard with Ctrl+V")),action("Cut","✂",()=>document.execCommand("cut")),action("Copy","⧉",()=>document.execCommand("copy"))]));r.append(group("Font",[action("Bold","B",()=>format("bold")),action("Italic","I",()=>format("italic")),action("Underline","U",()=>format("underline")),action("Fill","▰",()=>format("fill")),action("Font Color","A",()=>format("color"))]));r.append(group("Alignment",[action("Left","≡",()=>format("align","left")),action("Center","≡",()=>format("align","center")),action("Right","≡",()=>format("align","right")),action("Wrap","↵",()=>format("wrap"))]));r.append(group("Number",[action("Currency","$",()=>format("format","currency")),action("Percent","%",()=>format("format","percent")),action("General","123",()=>format("format","general"))]));r.append(group("Editing",[action("AutoSum","∑",()=>{setCell(state.row,state.col,"=SUM("+addr(Math.max(0,state.row-4),state.col)+":"+addr(state.row-1,state.col)+")");render()}),action("Clear","⌫",()=>setCell(state.row,state.col,"")),action("Find","⌕",()=>find())]))}else if(tab==="Insert"){r.append(group("Charts",[action("Column chart","▥",()=>chart()),action("Bar chart","▤",()=>chart()),action("Line chart","⌁",()=>chart())]));r.append(group("Tables",[action("Table","▦",()=>toast("Select a range to format as a table")),action("Image","▧",()=>toast("Image insertion is available in the desktop build"))]))}else{r.append(group(tab,[action(tab==="Data"?"Sort & Filter":"Commands","☷",()=>toast(`${tab} commands ready`)),action("Help","?",()=>toast("Use Ctrl+S to export, Ctrl+F to find, and F2 to edit"))]))}}
function format(prop,value){commandFormat(prop,value);toast(`${prop} applied`)}
function find(){const q=prompt("Find text");if(!q)return;for(let r=0;r<ROWS;r++)for(let c=0;c<COLS;c++)if(String(valueAt(r,c)).includes(q)){select(r,c,true);return}toast("No matches found")}
function toast(s){const t=$("toast");t.textContent=s;t.classList.add("show");setTimeout(()=>t.classList.remove("show"),1800)}
function chart(type="Column"){const b=selectedBounds(),values=[];for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const n=Number(valueAt(r,c));if(Number.isFinite(n))values.push(n)}if(!values.length)return toast("Select numeric cells first");const max=Math.max(...values,1),points=values.map((n,i)=>`${i*45+20},${280-n/max*240}`).join(" ");let shape;if(type==="Line"||type==="Area")shape=`<polyline points="${points}" fill="${type==="Area"?"#21734655":"none"}" stroke="#217346" stroke-width="3"/>`;else if(type==="Scatter")shape=values.map((n,i)=>`<circle cx="${i*45+20}" cy="${280-n/max*240}" r="5"/>`).join("");else if(type==="Pie"||type==="Doughnut"){const total=values.reduce((a,n)=>a+n,0),radius=type==="Doughnut"?75:100;let angle=0;shape=values.map((n,i)=>{const next=angle+n/total*Math.PI*2,x1=210+radius*Math.cos(angle),y1=150+radius*Math.sin(angle),x2=210+radius*Math.cos(next),y2=150+radius*Math.sin(next),large=next-angle>Math.PI?1:0;const path=`M210 150 L${x1} ${y1} A${radius} ${radius} 0 ${large} 1 ${x2} ${y2} Z`;angle=next;return `<path d="${path}" fill="hsl(${i*55} 55% 45%)"/>`}).join("")+(type==="Doughnut"?'<circle cx="210" cy="150" r="42" fill="white"/>':"")}else shape=values.map((n,i)=>`<rect x="${i*45}" y="${280-n/max*240}" width="30" height="${n/max*240}"/>`).join("");const win=open("","chart","width=620,height=400");win.document.write(`<title>${type} chart</title><style>body{font:14px Segoe UI;padding:20px}svg{width:570px;height:300px}rect{fill:#217346}circle{fill:#217346}</style><h2>${type} chart</h2><svg viewBox="0 0 570 300">${shape}</svg>`)}
function exportBook(){const blob=new Blob([JSON.stringify(state.sheets,null,2)],{type:"application/json"}),a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=($("workbookTitle").textContent||"Book1")+".json";a.click();URL.revokeObjectURL(a.href);state.dirty=false;$("saveStatus").textContent="Saved";addRecent($("workbookTitle").textContent,"JSON")}
function addRecent(name,type){const recent=JSON.parse(localStorage.getItem("excel-recent")||"[]").filter(x=>x.name!==name);recent.unshift({name,type,date:new Date().toLocaleString()});localStorage.setItem("excel-recent",JSON.stringify(recent.slice(0,10)))}
function showRecent(){const recent=JSON.parse(localStorage.getItem("excel-recent")||"[]");toast(recent.length?recent.map(x=>`${x.name} (${x.type}) — ${x.date}`).join(" | "):"No recent files")}
function newWorkbook(){if(state.dirty&&!confirm("Save changes before creating a new workbook?"))return;state.sheets=[createSheet("Sheet1")];state.sheet=0;state.undo=[];state.redo=[];$("workbookTitle").textContent="Book1";try{localStorage.setItem("excel-workbook-title","Book1")}catch(error){toast(`Could not save workbook title: ${error.message}`)}persistWorkbook();renderSheets();render()}
function addWorksheet(name){state.sheets.push(createSheet(name||`Sheet${state.sheets.length+1}`));state.sheet=state.sheets.length-1;persistWorkbook();renderSheets();render()}
function closeWorkbook(){if(state.dirty&&!confirm("Close without saving?"))return;newWorkbook()}
function openFile(){if(!state.dirty){$("fileInput").click();return}const dialog=$("unsavedDialog");dialog.returnValue="";dialog.showModal();dialog.onclose=()=>{if(dialog.returnValue==="save"){exportBook();$("fileInput").click()}else if(dialog.returnValue==="discard"){$("fileInput").click()}}}
function importFile(file){
  const reader=new FileReader();
  reader.onerror=()=>toast(`Could not read workbook: ${reader.error?.message||"file read failed"}`);
  reader.onload=()=>{
    try{
      let importedSheets;
      if(file.name.toLowerCase().endsWith(".json")){
        const parsed=JSON.parse(reader.result);
        if(!Array.isArray(parsed)||parsed.some(item=>!item||typeof item.name!=="string"||!item.cells||typeof item.cells!=="object"))throw new Error("Invalid workbook JSON structure.");
        importedSheets=parsed
      }else{
        if(!window.XLSX)throw new Error("Spreadsheet importer is unavailable.");
        const wb=XLSX.read(reader.result,{type:"array",cellFormula:true,cellStyles:true});
        importedSheets=wb.SheetNames.map(name=>{const ws=wb.Sheets[name],range=XLSX.utils.decode_range(ws["!ref"]||"A1"),cells={},merges=(ws["!merges"]||[]).map(m=>({r1:m.s.r,c1:m.s.c,r2:m.e.r,c2:m.e.c}));for(let r=range.s.r;r<=Math.min(range.e.r,ROWS-1);r++)for(let c=range.s.c;c<=Math.min(range.e.c,COLS-1);c++){const cell=ws[XLSX.utils.encode_cell({r,c})];if(cell&&(cell.f!==undefined||cell.v!==undefined))cells[key(r,c)]={raw:cell.f?`=${cell.f}`:String(cell.v??"")}}return createSheet(name,cells,merges)})
      }
      if(!importedSheets.length)throw new Error("The selected file contains no worksheets.");
      state.sheets=importedSheets;state.undo=[];state.redo=[];
      state.sheet=0;state.row=0;state.col=0;state.anchor={row:0,col:0};state.selection={r1:0,c1:0,r2:0,c2:0,mode:"cell"};$("viewport").scrollTop=0;$("viewport").scrollLeft=0;state.dirty=true;persistWorkbook();$("workbookTitle").textContent=file.name;addRecent(file.name,file.name.split(".").pop().toUpperCase());renderSheets();render();toast(`Opened ${file.name}`)
    }catch(error){toast(`Could not open workbook: ${error.message}`)}
  };
  reader.readAsArrayBuffer(file)
}
function restoreHistory(from,to){const entry=from.pop();if(!entry)return;to.push({sheet:entry.sheet,snapshot:snapshotSheet(entry.sheet)});state.sheets[entry.sheet]=JSON.parse(entry.snapshot);persistWorkbook();renderSheets();render()}
function undo(){restoreHistory(state.undo,state.redo)}
function redo(){restoreHistory(state.redo,state.undo)}
document.addEventListener("keydown",event=>{if(event.ctrlKey&&event.key.toLowerCase()==="y"){event.preventDefault();redo()}});
const sheetArea=document.querySelector(".sheet-area");let scrollFrame=0;$("viewport").onscroll=()=>{if(scrollFrame)return;scrollFrame=requestAnimationFrame(()=>{scrollFrame=0;render()})};$("viewport").onmousemove=e=>{if(!state.dragging)return;const rect=$("gridCanvas").getBoundingClientRect(),c=Math.floor((e.clientX-rect.left)/COL_W),r=Math.floor((e.clientY-rect.top)/ROW_H);if(r>=0&&c>=0)extendSelection(Math.min(ROWS-1,r),Math.min(COLS-1,c))};document.onmouseup=()=>{state.dragging=false};$("formulaInput").onkeydown=e=>{if(e.key==="Enter"){setCell(state.row,state.col,e.target.value);render()}};$("nameBox").onkeydown=e=>{if(e.key==="Enter"){const p=parseAddr(e.target.value);if(p)select(p.row,p.col,true)}};$("confirmEdit").onclick=()=>{setCell(state.row,state.col,$("formulaInput").value);render()};$("cancelEdit").onclick=render;$("themeBtn").onclick=()=>{state.theme=state.theme==="dark"?"light":"dark";document.body.classList.toggle("dark",state.theme==="dark");localStorage.setItem("excel-theme",state.theme)};$("zoom").oninput=e=>{zoomScale=e.target.value/100;$("zoomValue").textContent=e.target.value+"%";render()};$("addSheet").onclick=()=>{state.sheets.push(createSheet("Sheet"+(state.sheets.length+1)));state.sheet=state.sheets.length-1;renderSheets();render()};$("selectAll").onclick=selectAll;$("fileInput").onchange=e=>{if(e.target.files[0])importFile(e.target.files[0]);e.target.value=""};sheetArea.addEventListener("dragover",e=>e.preventDefault());$("tabs").onclick=e=>{if(e.target.dataset.tab){document.querySelectorAll(".tabs button").forEach(x=>x.classList.toggle("active",x===e.target));buildRibbon(e.target.dataset.tab)}};sheetArea.addEventListener("drop",e=>{e.preventDefault();if(e.dataTransfer.files[0])importFile(e.dataTransfer.files[0])});document.addEventListener("keydown",e=>{if(e.ctrlKey&&e.key.toLowerCase()==="s"){e.preventDefault();exportBook()}if(e.ctrlKey&&e.key.toLowerCase()==="o"){e.preventDefault();openFile()}if(e.ctrlKey&&e.key.toLowerCase()==="z"){e.preventDefault();undo()}if(e.key==="F2"){const el=document.querySelector(".cell.selected");if(el)edit(el)}if(!state.editing&&["ArrowUp","ArrowDown","ArrowLeft","ArrowRight"].includes(e.key)){e.preventDefault();const dr=(e.key==="ArrowDown")-(e.key==="ArrowUp"),dc=(e.key==="ArrowRight")-(e.key==="ArrowLeft");if(e.shiftKey)extendSelection(Math.max(0,Math.min(ROWS-1,state.row+dr)),Math.max(0,Math.min(COLS-1,state.col+dc)));else select(state.row+dr,state.col+dc)}});
document.addEventListener("click",event=>{const button=event.target.closest("#addSheet,#ribbon button");if(button&&(button.id==="addSheet"||button.title==="New Worksheet")){event.preventDefault();event.stopImmediatePropagation();addWorksheet()}},true);
function renderSheets(){state.sheets.forEach(ensureDimensions);const l=$("sheetList");l.innerHTML="";state.sheets.forEach((s,i)=>{const b=document.createElement("button");b.className="sheet-tab"+(i===state.sheet?" active":"");b.textContent=s.name;b.onclick=()=>{state.sheet=i;renderSheets();render()};l.append(b)})}
function validWorkbook(value){return Array.isArray(value)&&value.length>0&&value.every(item=>item&&typeof item.name==="string"&&item.cells&&typeof item.cells==="object")}
function loadWorkbook(){try{const saved=localStorage.getItem("excel-workbook");if(saved){const parsed=JSON.parse(saved);if(!validWorkbook(parsed))throw new Error("Saved workbook has an invalid structure.");state.sheets=parsed}}catch(error){try{const backup=localStorage.getItem("excel-workbook-backup"),parsed=backup&&JSON.parse(backup);if(!validWorkbook(parsed))throw new Error("No usable backup is available.");state.sheets=parsed;toast(`Recovered workbook from backup after a load error: ${error.message}`);try{localStorage.setItem("excel-workbook",backup)}catch(saveError){toast(`Could not restore workbook backup: ${saveError.message}`)}}catch(backupError){toast(`Could not load workbook: ${error.message} ${backupError.message}`)}}}
loadWorkbook();try{const savedTitle=localStorage.getItem("excel-workbook-title");if(savedTitle)$("workbookTitle").textContent=savedTitle}catch(error){toast(`Could not load workbook title: ${error.message}`)}$("workbookTitle").oninput=()=>{state.dirty=true;$("saveStatus").textContent="Unsaved changes";try{localStorage.setItem("excel-workbook-title",$("workbookTitle").textContent.trim()||"Book1")}catch(error){toast(`Could not save workbook title: ${error.message}`)}};$("workbookTitle").onkeydown=e=>{if(e.key==="Enter"){e.preventDefault();e.target.blur()}};$("workbookTitle").onblur=()=>{const title=$("workbookTitle").textContent.trim()||"Book1";$("workbookTitle").textContent=title;try{localStorage.setItem("excel-workbook-title",title)}catch(error){toast(`Could not save workbook title: ${error.message}`)}};renderSheets();

/* Shared command layer for ribbon and shortcuts. */
function rawSelectedBounds(){const s=state.selection||{r1:state.row,c1:state.col,r2:state.row,c2:state.col};return {r1:Math.min(s.r1,s.r2),r2:Math.max(s.r1,s.r2),c1:Math.min(s.c1,s.c2),c2:Math.max(s.c1,s.c2)}}
function selectedBounds(){return expandBounds(rawSelectedBounds())}
function selectRange(start,end){state.row=end.row;state.col=end.col;state.anchor={row:start.row,col:start.col};state.selection={r1:start.row,c1:start.col,r2:end.row,c2:end.col,mode:"cell"};render()}
function eachSelected(fn){const b=selectedBounds();for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const merge=mergeAt(r,c);if(!merge||merge.r1===r&&merge.c1===c)fn(r,c)}}
function commandFormat(prop,value){recordHistory();eachSelected((r,c)=>{const k=key(r,c),cell=sheet().cells[k]||{raw:valueAt(r,c)};cell[prop]=value===undefined?!cell[prop]:value;sheet().cells[k]=cell});persistWorkbook();render()}
function alignmentIcon(alignment){
  const lines={left:"M2 3h14M2 7h9M2 11h14M2 15h9",center:"M2 3h14M4 7h10M2 11h14M4 15h10",right:"M2 3h14M7 7h9M2 11h14M7 15h9"};
  return `<svg aria-hidden="true" viewBox="0 0 18 18" width="17" height="17"><path d="${lines[alignment]}" fill="none" stroke="currentColor" stroke-linecap="round" stroke-width="1.5"/></svg>`
}
function pickColor(kind){
  const input=$(kind==="color"?"fontColorPicker":"fillColorPicker"),current=sheet().cells[key(state.row,state.col)]?.[kind]||input.value;
  input.value=/^#[0-9a-f]{6}$/i.test(current)?current:input.value;
  input.onchange=()=>{commandFormat(kind,input.value);input.blur()};
  input.click();
}
function openColorPalette(kind,anchor){
  const palette=$("colorPalette"),colors=["#242424","#ffffff","#c00000","#ff0000","#f4b183","#ffc000","#ffff00","#92d050","#00b050","#00b0f0","#5b9bd5","#4472c4","#7030a0","#d9e1f2","#d9ebff","#e2f0d9","#fff2cc","#fce4d6"];
  $("paletteTitle").textContent=kind==="color"?"Text color":"Cell color";$("paletteSwatches").innerHTML="";
  colors.forEach(color=>{const swatch=document.createElement("button");swatch.type="button";swatch.className="swatch";swatch.title=color;swatch.style.background=color;swatch.onclick=()=>{commandFormat(kind,color);palette.hidden=true};$("paletteSwatches").append(swatch)});
  $("customColorButton").onclick=()=>{palette.hidden=true;pickColor(kind)};
  palette.hidden=false;const rect=anchor.getBoundingClientRect();palette.style.left=Math.min(window.innerWidth-200,Math.max(4,rect.left))+"px";palette.style.top=Math.min(window.innerHeight-260,rect.bottom+6)+"px";
}
function displayValue(r,c){const value=valueAt(r,c),fmt=sheet().cells[key(r,c)]?.format;if(value===""||!fmt||isNaN(value))return value;const n=Number(value);if(fmt==="percent")return `${(n*100).toFixed(2)}%`;if(fmt==="currency")return `$${n.toFixed(2)}`;if(fmt==="number")return n.toLocaleString(undefined,{minimumFractionDigits:2,maximumFractionDigits:2});return value}
function commandClear(kind){recordHistory();eachSelected((r,c)=>{const k=key(r,c);if(kind==="contents")delete sheet().cells[k];else if(sheet().cells[k]){const raw=sheet().cells[k].raw;sheet().cells[k]={raw}}});persistWorkbook();render()}
function commandMerge(action){
  const b=selectedBounds(),s=ensureDimensions(sheet());
  if(action==="unmerge"){
    const remaining=s.merges.filter(m=>!overlaps(m,b));
    if(remaining.length===s.merges.length){toast("No merged cells in the selection.");return false}
    recordHistory();s.merges=remaining;persistWorkbook();render();return true
  }
  const targets=action==="across"?Array.from({length:b.r2-b.r1+1},(_,i)=>({r1:b.r1+i,r2:b.r1+i,c1:b.c1,c2:b.c2})): [{...b}];
  if(targets.every(m=>m.r1===m.r2&&m.c1===m.c2)){toast("Select at least two cells to merge.");return false}
  for(const merge of s.merges)for(const target of targets)if(overlaps(merge,target)&&!(merge.r1>=target.r1&&merge.r2<=target.r2&&merge.c1>=target.c1&&merge.c2<=target.c2)){toast("This selection partially overlaps an existing merged cell.");return false}
  const occupied=targets.reduce((total,target)=>{let count=0;for(let r=target.r1;r<=target.r2;r++)for(let c=target.c1;c<=target.c2;c++){const raw=sheet().cells[key(r,c)]?.raw;if(raw!==undefined&&raw!=="")count++}return total+Math.max(0,count-1)},0);
  if(occupied&&!confirm("Only the top-left value in each merged area will be kept. Continue?"))return false;
  recordHistory();
  for(const target of targets){
    const topLeft=sheet().cells[key(target.r1,target.c1)]||{raw:""};
    if(!topLeft.raw){for(let r=target.r1;r<=target.r2&&!topLeft.raw;r++)for(let c=target.c1;c<=target.c2;c++){const candidate=sheet().cells[key(r,c)];if(candidate&&candidate.raw!==""){Object.assign(topLeft,candidate);break}}}
    for(let r=target.r1;r<=target.r2;r++)for(let c=target.c1;c<=target.c2;c++)if(r!==target.r1||c!==target.c1)delete sheet().cells[key(r,c)];
    if(action==="center")topLeft.align="center";
    sheet().cells[key(target.r1,target.c1)]=topLeft
  }
  s.merges=s.merges.filter(merge=>!targets.some(target=>merge.r1>=target.r1&&merge.r2<=target.r2&&merge.c1>=target.c1&&merge.c2<=target.c2)).concat(targets);
  state.row=targets[0].r1;state.col=targets[0].c1;state.selection={...(action==="across"?b:targets[0]),mode:"cell"};persistWorkbook();render();return true
}
function transformMerges(merges,axis,start,count,direction,filter){
  const end=start+count-1,result=[];
  for(const merge of merges){
    if(filter){
      const intersectsColumns=merge.c1<=filter.end&&merge.c2>=filter.start;
      if(!intersectsColumns){result.push(merge);continue}
      if(merge.c1<filter.start||merge.c2>filter.end)throw new Error("Cannot shift cells through only part of a merged cell.")
    }
    const first=axis==="row"?merge.r1:merge.c1,last=axis==="row"?merge.r2:merge.c2;
    if(direction==="insert"){
      if(start>first&&start<=last)throw new Error("Cannot insert through a merged cell.");
      result.push(first>=start?{...merge,[axis==="row"?"r1":"c1"]:first+count,[axis==="row"?"r2":"c2"]:last+count}:merge)
    }else if(last<start||first>end)result.push(first>end?{...merge,[axis==="row"?"r1":"c1"]:first-count,[axis==="row"?"r2":"c2"]:last-count}:merge);
    else if(first<start||last>end)throw new Error("Cannot delete only part of a merged cell.");
  }
  return result
}
let workbookClipboard=null;
function copySelection(cut=false){
  const b=selectedBounds(),rows=b.r2-b.r1+1,columns=b.c2-b.c1+1,cells={},merges=ensureDimensions(sheet()).merges.filter(m=>m.r1>=b.r1&&m.r2<=b.r2&&m.c1>=b.c1&&m.c2<=b.c2).map(m=>({r1:m.r1-b.r1,r2:m.r2-b.r1,c1:m.c1-b.c1,c2:m.c2-b.c1}));
  for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const value=sheet().cells[key(r,c)];if(value)cells[key(r-b.r1,c-b.c1)]={...value}}
  workbookClipboard={rows,columns,cells,merges};
  if(navigator.clipboard?.writeText){const text=Array.from({length:rows},(_,r)=>Array.from({length:columns},(_,c)=>cells[key(r,c)]?.raw||"").join("\t")).join("\n");navigator.clipboard.writeText(text).catch(error=>toast(`Copied within Excel Flow; system clipboard unavailable: ${error.message}`))}
  if(cut){recordHistory();for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++)delete sheet().cells[key(r,c)];sheet().merges=sheet().merges.filter(m=>!overlaps(m,b));persistWorkbook();render()}
}
function pasteSelection(){
  if(!workbookClipboard)return toast("Copy a cell range before pasting.");
  const target={r1:state.row,c1:state.col,r2:state.row+workbookClipboard.rows-1,c2:state.col+workbookClipboard.columns-1},s=ensureDimensions(sheet());
  if(target.r2>=ROWS||target.c2>=COLS)return toast("Cannot paste: the copied range exceeds the sheet boundary.");
  if(s.merges.some(m=>overlaps(m,target)))return toast("Cannot paste over an existing merged cell. Unmerge it first.");
  recordHistory();
  for(const [address,value] of Object.entries(workbookClipboard.cells)){const [row,column]=address.split(":").map(Number);sheet().cells[key(target.r1+row,target.c1+column)]={...value}}
  s.merges.push(...workbookClipboard.merges.map(m=>({r1:m.r1+target.r1,r2:m.r2+target.r1,c1:m.c1+target.c1,c2:m.c2+target.c1})));
  persistWorkbook();render()
}
function openMergeMenu(anchor){
  document.querySelector(".merge-menu")?.remove();
  const menu=document.createElement("div");menu.className="merge-menu";
  [["Merge & Center","center"],["Merge Across","across"],["Unmerge","unmerge"]].forEach(([label,mode])=>{const option=document.createElement("button");option.type="button";option.textContent=label;option.onclick=()=>{menu.remove();commandMerge(mode)};menu.append(option)});
  document.body.append(menu);const rect=anchor.getBoundingClientRect();menu.style.left=`${Math.max(4,Math.min(window.innerWidth-180,rect.left))}px`;menu.style.top=`${Math.min(window.innerHeight-130,rect.bottom+4)}px`
}
document.addEventListener("click",event=>{
  const button=event.target.closest("#ribbon button");
  if(!button)return;
  if(button.title==="Merge"){event.preventDefault();event.stopImmediatePropagation();openMergeMenu(button);return}
  if(button.title==="Copy"||button.title==="Cut"||button.title==="Paste"){event.preventDefault();event.stopImmediatePropagation();if(button.title==="Copy")copySelection();else if(button.title==="Cut")copySelection(true);else pasteSelection()}
},true);
document.addEventListener("keydown",event=>{
  if(!event.ctrlKey||event.altKey||event.metaKey)return;
  if(event.target instanceof HTMLInputElement||event.target instanceof HTMLTextAreaElement)return;
  const keyName=event.key.toLowerCase();
  if(keyName==="c"||keyName==="x"||keyName==="v"){event.preventDefault();if(keyName==="c")copySelection();else if(keyName==="x")copySelection(true);else pasteSelection()}
});
function commandAutoSum(){const b=selectedBounds();setCell(b.r1,b.c1,`=SUM(${addr(Math.max(0,b.r1-4),b.c1)}:${addr(b.r1-1,b.c1)})`);render()}
function commandFill(direction){const b=selectedBounds(),source=direction==="down"?sheet().cells[key(b.r1,b.c1)]?.raw:sheet().cells[key(b.r1,b.c1)]?.raw;if(source===undefined)return toast("Select a source cell first");if(direction==="down")for(let r=b.r1+1;r<=b.r2;r++)setCell(r,b.c1,source);else for(let c=b.c1+1;c<=b.c2;c++)setCell(b.r1,c,source);render()}
function commandSort(reverse=false){const b=selectedBounds();if(sheet().merges.some(m=>overlaps(m,b)))return toast("Cannot sort a range containing merged cells. Unmerge them first.");const rows=[];for(let r=b.r1;r<=b.r2;r++){const row=[];for(let c=b.c1;c<=b.c2;c++)row.push(sheet().cells[key(r,c)]);rows.push(row)}rows.sort((a,z)=>String(a[0]?.raw||"").localeCompare(String(z[0]?.raw||""),undefined,{numeric:true})*(reverse?-1:1));recordHistory();for(let i=0;i<rows.length;i++)for(let c=b.c1;c<=b.c2;c++){const k=key(b.r1+i,c);if(rows[i][c-b.c1])sheet().cells[k]=rows[i][c-b.c1];else delete sheet().cells[k]}persistWorkbook();render()}
function commandFind(replace){const q=prompt(replace?"Find text to replace":"Find text");if(!q)return;const replacement=replace?prompt("Replace with",""):"",updates=[];for(const [k,cell] of Object.entries(sheet().cells))if(String(cell.raw).includes(q))updates.push([k,{...cell,raw:String(cell.raw).split(q).join(replacement)}]);if(updates.length){recordHistory();for(const [k,cell] of updates)sheet().cells[k]=cell;persistWorkbook()}render();toast(updates.length?`${updates.length} cell${updates.length===1?"":"s"} updated`:"No matches found")}
function shiftAxis(values,axis,start,count,direction,limit,filter){
  const shifted={};
  for(const [address,value] of Object.entries(values)){
    const [row,column]=address.split(":").map(Number),position=axis==="row"?row:column;
    if(filter&&!(column>=filter.start&&column<=filter.end)){shifted[address]=value;continue}
    if(direction==="insert"){
      if(position>=start&&position+count>=limit)throw new Error(`Cannot insert ${axis === "row" ? "rows" : "columns"}: data at the sheet boundary would be displaced.`);
      const next=position>=start?position+count:position;
      shifted[axis==="row"?key(next,column):key(row,next)]=value;
    }else if(position<start)shifted[address]=value;
    else if(position>=start+count){const next=position-count;shifted[axis==="row"?key(next,column):key(row,next)]=value}
  }
  return shifted
}
function shiftDimensionSizes(sizes,start,count,direction,limit){const shifted={};for(const [positionText,size] of Object.entries(sizes)){const position=Number(positionText);if(direction==="insert"){if(position>=start&&position+count>=limit)throw new Error("Cannot insert: custom dimensions at the sheet boundary would be displaced.");shifted[position>=start?position+count:position]=size}else if(position<start)shifted[position]=size;else if(position>=start+count)shifted[position-count]=size}return shifted}
function commandInsert(kind){
  const b=rawSelectedBounds(),s=ensureDimensions(sheet()),axis=kind==="column"?"column":"row",start=axis==="row"?b.r1:b.c1,count=kind==="row"?b.r2-b.r1+1:kind==="column"?b.c2-b.c1+1:1,filter=kind==="cell"?{start:b.c1,end:b.c2}:null;
  if(kind!=="row"&&kind!=="column"&&kind!=="cell")throw new Error(`Unknown insert operation: ${kind}`);
  try{
    const cells=shiftAxis(s.cells,axis,start,count,"insert",axis==="row"?ROWS:COLS,filter),sizes=kind==="cell"?null:shiftDimensionSizes(axis==="row"?s.rowHeights:s.columnWidths,start,count,"insert",axis==="row"?ROWS:COLS),merges=transformMerges(s.merges,axis,start,count,"insert",filter);
    recordHistory();s.cells=cells;s.merges=merges;if(kind!=="cell"){if(axis==="row")s.rowHeights=sizes;else s.columnWidths=sizes}persistWorkbook();render()
  }catch(error){toast(error.message)}
}
function commandDelete(kind){
  const b=rawSelectedBounds(),s=ensureDimensions(sheet());
  if(kind==="cell"){commandClear("contents");return}
  if(kind!=="row"&&kind!=="column")throw new Error(`Unknown delete operation: ${kind}`);
  const axis=kind,start=axis==="row"?b.r1:b.c1,count=axis==="row"?b.r2-b.r1+1:b.c2-b.c1+1;
  try{
    const cells=shiftAxis(s.cells,axis,start,count,"delete",axis==="row"?ROWS:COLS),sizes=shiftDimensionSizes(axis==="row"?s.rowHeights:s.columnWidths,start,count,"delete",axis==="row"?ROWS:COLS),merges=transformMerges(s.merges,axis,start,count,"delete");
    recordHistory();s.cells=cells;s.merges=merges;if(axis==="row")s.rowHeights=sizes;else s.columnWidths=sizes;persistWorkbook();render()
  }catch(error){toast(error.message)}
}
function commandView(name){if(name==="gridlines")document.body.classList.toggle("no-gridlines");if(name==="formulaBar")document.querySelector(".formula-bar").hidden=!document.querySelector(".formula-bar").hidden;if(name==="headings")document.querySelectorAll(".column-headers,.row-headers,.grid-corner").forEach(x=>x.hidden=!x.hidden);if(name==="fullscreen")document.documentElement.requestFullscreen?.();if(name==="zoomIn")$("zoom").value=Math.min(140,+$("zoom").value+10);if(name==="zoomOut")$("zoom").value=Math.max(70,+$("zoom").value-10);$("zoom").dispatchEvent(new Event("input"));render()}
function exportXlsx(){
  try{
    if(!window.XLSX)throw new Error("Spreadsheet exporter is unavailable.");
    const wb=XLSX.utils.book_new();
    state.sheets.forEach(s=>{
      ensureDimensions(s);let maxRow=-1,maxColumn=-1;
      for(const address of Object.keys(s.cells)){const [row,column]=address.split(":").map(Number);maxRow=Math.max(maxRow,row);maxColumn=Math.max(maxColumn,column)}
      for(const merge of s.merges){maxRow=Math.max(maxRow,merge.r2);maxColumn=Math.max(maxColumn,merge.c2)}
      const rows=Array.from({length:maxRow+1},()=>Array(maxColumn+1).fill(""));
      for(const [address,cell] of Object.entries(s.cells)){const [row,column]=address.split(":").map(Number);rows[row][column]=cell.raw??""}
      const ws=XLSX.utils.aoa_to_sheet(rows.length?rows:[[]]);
      if(s.merges.length)ws["!merges"]=s.merges.map(m=>({s:{r:m.r1,c:m.c1},e:{r:m.r2,c:m.c2}}));
      if(maxRow>=0&&maxColumn>=0)ws["!ref"]=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:maxRow,c:maxColumn}});
      if(Object.keys(s.columnWidths).length)ws["!cols"]=Array.from({length:maxColumn+1},(_,i)=>({wch:(Number(s.columnWidths[i])||COL_W)/7}));
      XLSX.utils.book_append_sheet(wb,ws,s.name.slice(0,31)||"Sheet")
    });
    XLSX.writeFile(wb,($("workbookTitle").textContent||"Book1").replace(/\.[^.]+$/,"")+".xlsx");state.dirty=false;$("saveStatus").textContent="All changes saved"
  }catch(error){state.dirty=true;$("saveStatus").textContent="Save failed";toast(`Could not export XLSX: ${error.message}`)}
}
function exportCsv(){const b=selectedBounds(),rows=[];for(let r=b.r1;r<=b.r2;r++){const row=[];for(let c=b.c1;c<=b.c2;c++)row.push(String(valueAt(r,c)).replace(/"/g,'""'));rows.push(row.map(v=>`"${v}"`).join(","))}const blob=new Blob([rows.join("\r\n")],{type:"text/csv"}),a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download="selection.csv";a.click();URL.revokeObjectURL(a.href)}
function ribbonButton(label,icon,on){return action(label,icon,on)}
function buildRibbon(tab){const r=$("ribbon");r.innerHTML="";if(tab==="File"){r.append(group("Workbook",[ribbonButton("New","＋",newWorkbook),ribbonButton("Open","📂",openFile),ribbonButton("Recent","◷",showRecent),ribbonButton("Save","💾",exportXlsx),ribbonButton("CSV","⇩",exportCsv),ribbonButton("Print","⎙",()=>window.print()),ribbonButton("Close","×",closeWorkbook)]));return}if(tab==="Home"){r.append(group("Clipboard",[ribbonButton("Copy","⧉",()=>document.execCommand("copy")),ribbonButton("Cut","✂",()=>document.execCommand("cut")),ribbonButton("Paste","📋",()=>toast("Use Ctrl+V to paste from the clipboard")),ribbonButton("Format Painter","🖌",()=>toast("Select a formatted cell, then select a target range"))]));r.append(group("Font",[ribbonButton("Bold","B",()=>commandFormat("bold")),ribbonButton("Italic","I",()=>commandFormat("italic")),ribbonButton("Underline","U",()=>commandFormat("underline")),ribbonButton("Font Color","A",()=>commandFormat("color",prompt("Font color","#242424"))),ribbonButton("Fill","▰",()=>commandFormat("fill",prompt("Fill color","#d9ebff")))]));r.append(group("Alignment",[ribbonButton("Left","≡",()=>commandFormat("align","left")),ribbonButton("Center","≡",()=>commandFormat("align","center")),ribbonButton("Right","≡",()=>commandFormat("align","right")),ribbonButton("Wrap","↵",()=>commandFormat("wrap",true)),ribbonButton("Merge","▣",()=>toast("Merge requires a range and is not enabled for sparse cells"))]));r.append(group("Number",[ribbonButton("General","123",()=>commandFormat("format","general")),ribbonButton("Number","0.0",()=>commandFormat("format","number")),ribbonButton("Currency","$",()=>commandFormat("format","currency")),ribbonButton("Percent","%",()=>commandFormat("format","percent"))]));r.append(group("Editing",[ribbonButton("AutoSum","∑",commandAutoSum),ribbonButton("Fill Down","↓",()=>commandFill("down")),ribbonButton("Fill Right","→",()=>commandFill("right")),ribbonButton("Clear","⌫",()=>commandClear("contents")),ribbonButton("Find","⌕",()=>commandFind(false)),ribbonButton("Replace","↔",()=>commandFind(true)),ribbonButton("Sort A-Z","A→Z",()=>commandSort(false)),ribbonButton("Sort Z-A","Z→A",()=>commandSort(true))]));return}if(tab==="Insert"){r.append(group("Tables",[ribbonButton("Table","▦",()=>toast("Table formatting uses the selected range"))]));r.append(group("Charts",[ribbonButton("Column","▥",()=>chart()),ribbonButton("Bar","▤",()=>chart()),ribbonButton("Line","⌁",()=>chart())]));r.append(group("Objects",[ribbonButton("Hyperlink","🔗",()=>{const url=prompt("URL");if(url)commandFormat("link",url)}),ribbonButton("Checkbox","☑",()=>commandFormat("checkbox",true)),ribbonButton("Image","▧",()=>toast("Choose an image file through the browser file picker"))]));return}if(tab==="Formulas"){r.append(group("Functions",[ribbonButton("Insert Function","fx",()=>{$("formulaInput").focus();$("formulaInput").value="="}),ribbonButton("AutoSum","∑",commandAutoSum),ribbonButton("Math","√",()=>{$("formulaInput").focus();$("formulaInput").value="=SUM("}),ribbonButton("Logical","IF",()=>{$("formulaInput").focus();$("formulaInput").value="=IF("}),ribbonButton("Text","T",()=>{$("formulaInput").focus();$("formulaInput").value="=CONCAT("}),ribbonButton("Date","◷",()=>{$("formulaInput").focus();$("formulaInput").value="=TODAY()"}),ribbonButton("Lookup","⌕",()=>toast("Lookup functions are not enabled in the current engine"))]));r.append(group("Calculation",[ribbonButton("Calculate Now","↻",render),ribbonButton("Show Formulas","ƒx",()=>document.body.classList.toggle("show-formulas"))]));return}if(tab==="Data"){r.append(group("Sort & Filter",[ribbonButton("A-Z","A→Z",()=>commandSort(false)),ribbonButton("Z-A","Z→A",()=>commandSort(true)),ribbonButton("Filter","▽",()=>toast("Select a range before filtering"))]));r.append(group("Data Tools",[ribbonButton("Remove Duplicates","≠",()=>toast("Select a range before removing duplicates")),ribbonButton("Text to Columns","⇥",()=>toast("Select a text column before splitting"))]));return}if(tab==="View"){r.append(group("View",[ribbonButton("Zoom In","＋",()=>commandView("zoomIn")),ribbonButton("Zoom Out","−",()=>commandView("zoomOut")),ribbonButton("Gridlines","▦",()=>commandView("gridlines")),ribbonButton("Formula Bar","ƒx",()=>commandView("formulaBar")),ribbonButton("Headings","AB",()=>commandView("headings")),ribbonButton("Full Screen","⛶",()=>commandView("fullscreen"))]));return}r.append(group(tab,[ribbonButton("Help","?",()=>toast("Use the Home, Insert, Formulas, Data, View, and File commands"))]))}
function format(prop,value){commandFormat(prop,value)}
function exportBook(){exportXlsx()}
document.addEventListener("keydown",e=>{if(e.ctrlKey&&e.key.toLowerCase()==="b"){e.preventDefault();commandFormat("bold")}if(e.ctrlKey&&e.key.toLowerCase()==="i"){e.preventDefault();commandFormat("italic")}if(e.ctrlKey&&e.key.toLowerCase()==="u"){e.preventDefault();commandFormat("underline")}if(e.ctrlKey&&e.key.toLowerCase()==="f"){e.preventDefault();commandFind(false)}});
function setAxisSize(type,start,end,pixels,record=true){if(!Number.isFinite(pixels)||pixels<=0)throw new Error(`${type==="column"?"Column width":"Row height"} must be a positive number.`);const before=JSON.stringify(state.sheets),undo=state.undo.slice(),redo=state.redo.slice();if(record)recordHistory();const sizes=type==="column"?ensureDimensions(sheet()).columnWidths:ensureDimensions(sheet()).rowHeights,base=type==="column"?COL_W:ROW_H,min=type==="column"?50:18,max=type==="column"?320:80,size=Math.max(min,Math.min(max,pixels))/zoomScale;for(let i=start;i<=end;i++){if(size===base)delete sizes[i];else sizes[i]=size}if(!persistWorkbook())rollbackFailedMutation(before,undo,redo);render()}
function normalizeRangeStyles(input){
  if(!input||typeof input!=="object"||Array.isArray(input))throw new Error("Provide style properties for the selected range.");
  const styles={};
  for(const [key,value] of Object.entries(input)){
    const prop=({fillColor:"fill",textColor:"color",fontSize:"fontSize",numberFormat:"format",alignment:"align",borders:"border"})[key]||key;
    if(!["fill","color","fontSize","bold","align","border","format","wrap"].includes(prop))throw new Error(`Unsupported range style: ${key}.`);
    if(prop==="fill"||prop==="color"||prop==="border"){
      if((prop==="border"&&(value===null||value==="none"||value==="clear"))){styles[prop]=null;continue}
      if(typeof value!=="string"||!/^#[0-9a-f]{6}$/i.test(value))throw new Error(`${key} must be a six-digit hex color.`);
      styles[prop]=value
    }else if(prop==="fontSize"){
      const size=Number(value);if(!Number.isFinite(size)||size<8||size>48)throw new Error("Font size must be between 8 and 48 pixels.");styles[prop]=size
    }else if(prop==="bold"||prop==="wrap"){
      if(typeof value!=="boolean")throw new Error(`${key} must be true or false.`);styles[prop]=value
    }else if(prop==="align"){
      if(!["left","center","right"].includes(value))throw new Error("Alignment must be left, center, or right.");styles[prop]=value
    }else{
      if(!["general","number","currency","percent"].includes(value))throw new Error("Number format must be general, number, currency, or percent.");styles[prop]=value==="general"?null:value
    }
  }
  if(!Object.keys(styles).length)throw new Error("Provide at least one style property.");return styles
}
function applyRangeFormat(range,properties){
  const parsed=parseRange(range);if(!parsed)throw new Error(`Invalid cell range: ${range||"(empty)"}.`);
  const bounds=expandBounds(parsed),count=(bounds.r2-bounds.r1+1)*(bounds.c2-bounds.c1+1);if(count>100000)throw new Error("Formatting more than 100,000 cells at once is not supported.");
  const styles=normalizeRangeStyles(properties),before=JSON.stringify(state.sheets),undo=state.undo.slice(),redo=state.redo.slice();recordHistory();
  for(let r=bounds.r1;r<=bounds.r2;r++)for(let c=bounds.c1;c<=bounds.c2;c++){
    const merge=mergeAt(r,c);if(merge&&(merge.r1!==r||merge.c1!==c))continue;
    const k=key(r,c),cell=sheet().cells[k]||{raw:""};
    for(const [prop,value] of Object.entries(styles)){if(value===null)delete cell[prop];else cell[prop]=value}
    sheet().cells[k]=cell
  }
  if(!persistWorkbook())rollbackFailedMutation(before,undo,redo);render();return true
}
function setRangeAxisSize(type,range,pixels){
  const parsed=parseRange(range);if(!parsed)throw new Error(`Invalid cell range: ${range||"(empty)"}.`);
  setAxisSize(type,type==="column"?parsed.c1:parsed.r1,type==="column"?parsed.c2:parsed.r2,Number(pixels));return true
}
function pageCommand(name){if(name==="margins"){document.body.style.setProperty("--page-margin",prompt("Page margin in mm","15")+"mm")}if(name==="orientation"){document.body.classList.toggle("page-landscape");document.body.classList.toggle("page-portrait")}if(name==="rowHeight"||name==="columnWidth"){const type=name==="columnWidth"?"column":"row",b=selectedBounds(),sizes=type==="column"?ensureDimensions(sheet()).columnWidths:ensureDimensions(sheet()).rowHeights,base=type==="column"?COL_W:ROW_H,start=type==="column"?b.c1:b.r1,end=type==="column"?b.c2:b.r2,n=Number(prompt(type==="column"?"Column width in pixels":"Row height in pixels",String((Number(sizes[start])||base)*zoomScale)));if(Number.isFinite(n))setAxisSize(type,start,end,n)}if(name==="autofit"){const b=selectedBounds();setAxisSize("column",b.c1,b.c2,COL_W);setAxisSize("row",b.r1,b.r2,ROW_H)}if(name==="gridlines")commandView("gridlines");if(name==="printArea")toast(`Print area set to ${selectionName()}`);if(name==="printPreview")window.print()}
function insertImage(){const input=$("imageInput");input.onchange=()=>{const file=input.files[0];if(!file)return;const reader=new FileReader();reader.onload=()=>{const cell=sheet().cells[key(state.row,state.col)]||{raw:""};recordHistory();cell.image=reader.result;sheet().cells[key(state.row,state.col)]=cell;persistWorkbook();render()};reader.onerror=()=>toast(`Could not read image: ${reader.error?.message||"file read failed"}`);reader.readAsDataURL(file);input.value=""};input.click()}
function insertCheckbox(){const cell=sheet().cells[key(state.row,state.col)]||{raw:""};recordHistory();cell.checkbox=true;sheet().cells[key(state.row,state.col)]=cell;persistWorkbook();render()}
$("viewport").onmousemove=e=>{if(!state.dragStart)return;const d=state.dragStart;if(!state.dragging&&Math.hypot(e.clientX-d.x,e.clientY-d.y)>3){state.dragging=true;state.dragged=true;select(d.r,d.c)}if(state.dragging){const rect=$("gridCanvas").getBoundingClientRect(),c=Math.floor((e.clientX-rect.left)/COL_W),r=Math.floor((e.clientY-rect.top)/ROW_H);if(r>=0&&c>=0)extendSelection(Math.min(ROWS-1,r),Math.min(COLS-1,c))}};document.onmouseup=()=>{state.dragStart=null;state.dragging=false};
$("viewport").onmousemove=e=>{if(!state.dragStart)return;const d=state.dragStart;if(!state.dragging&&Math.hypot(e.clientX-d.x,e.clientY-d.y)>3){state.dragging=true;state.dragged=true;select(d.r,d.c)}if(state.dragging){const rect=$("gridCanvas").getBoundingClientRect(),columns=axisOffsets("column"),rows=axisOffsets("row"),c=indexAt(columns,e.clientX-rect.left),r=indexAt(rows,e.clientY-rect.top);if(r>=0&&c>=0)extendSelection(r,c)}};document.onmouseup=()=>{state.dragStart=null;state.dragging=false};
document.querySelector("#tabs").onclick=e=>{if(e.target.dataset.tab){document.querySelectorAll("#tabs button").forEach(x=>x.classList.toggle("active",x===e.target));buildRibbon(e.target.dataset.tab)}};
function buildRibbon(tab){
  const r=$("ribbon");r.innerHTML="";
  if(tab==="Home"){
    r.append(group("History",[ribbonButton("Undo","↶",undo),ribbonButton("Redo","↷",redo)]));
    r.append(group("Clipboard",[ribbonButton("Copy","⧉",()=>document.execCommand("copy")),ribbonButton("Cut","✂",()=>document.execCommand("cut")),ribbonButton("Paste","▤",()=>toast("Use Ctrl+V to paste from the clipboard"))]));
    r.append(group("Font",[ribbonButton("Bold","B",()=>commandFormat("bold")),ribbonButton("Italic","I",()=>commandFormat("italic")),ribbonButton("Text colour","A",()=>pickColor("color")),ribbonButton("Fill colour","▰",()=>pickColor("fill"))]));
    r.append(group("Align",[ribbonButton("Left",alignmentIcon("left"),()=>commandFormat("align","left")),ribbonButton("Center",alignmentIcon("center"),()=>commandFormat("align","center")),ribbonButton("Right",alignmentIcon("right"),()=>commandFormat("align","right"))]));
    r.append(group("Merge cells",[ribbonButton("Merge","▣",()=>toast("Select a range to merge"))]));
    r.append(group("Number format",[ribbonButton("Number","0.0",()=>commandFormat("format","number")),ribbonButton("Currency","$",()=>commandFormat("format","currency")),ribbonButton("Percent","%",()=>commandFormat("format","percent"))]));
    r.append(group("Editing",[ribbonButton("AutoSum","∑",commandAutoSum),ribbonButton("Sort A-Z","A→Z",()=>commandSort(false)),ribbonButton("Sort Z-A","Z→A",()=>commandSort(true)),ribbonButton("Filter","▽",()=>toast("Select a range before filtering")),ribbonButton("Clear","⌫",()=>commandClear("contents"))]));
    const designGroup=group("Design",[ribbonButton("Make it look good","✦",()=>{try{previewDesign(selectedDesignRange(),"professional")}catch(error){toast(`Could not prepare design preview: ${error.message}`)}})]);
    designGroup.classList.add("design-cta-group");r.append(designGroup);return
  }
  if(tab==="File"){r.append(group("Workbook",[ribbonButton("New Workbook","＋",newWorkbook),ribbonButton("Open File","📂",openFile),ribbonButton("Open Recent","◷",showRecent),ribbonButton("Save","💾",exportXlsx),ribbonButton("Save As","⇩",exportXlsx),ribbonButton("Export XLSX","▣",exportXlsx),ribbonButton("Export CSV","⇩",exportCsv),ribbonButton("Print Preview","▤",()=>pageCommand("printPreview")),ribbonButton("Print","⎙",()=>window.print()),ribbonButton("Properties","ⓘ",()=>alert(`${$("workbookTitle").textContent}\nSheets: ${state.sheets.length}`)),ribbonButton("Close","×",closeWorkbook)]));return}
  if(tab==="Insert"){r.append(group("Cells",[ribbonButton("Insert Rows","＋",()=>commandInsert("row")),ribbonButton("Insert Columns","＋",()=>commandInsert("column")),ribbonButton("Insert Cells","＋",()=>commandInsert("cell")),ribbonButton("Delete Rows","−",()=>commandDelete("row")),ribbonButton("Delete Columns","−",()=>commandDelete("column")),ribbonButton("New Worksheet","▤",()=>{state.sheets.push({name:`Sheet${state.sheets.length+1}`,cells:{}});state.sheet=state.sheets.length-1;renderSheets();render()})]));r.append(group("Charts",[ribbonButton("Column","▥",()=>chart("Column")),ribbonButton("Bar","▤",()=>chart("Bar")),ribbonButton("Line","⌁",()=>chart("Line")),ribbonButton("Pie","◔",()=>chart("Pie")),ribbonButton("Doughnut","◉",()=>chart("Doughnut")),ribbonButton("Area","▰",()=>chart("Area")),ribbonButton("Scatter","⁙",()=>chart("Scatter"))]));r.append(group("Objects",[ribbonButton("Image","▧",insertImage),ribbonButton("Hyperlink","🔗",()=>{const url=prompt("URL");if(url)commandFormat("link",url)}),ribbonButton("Checkbox","☑",insertCheckbox)]));return}
  if(tab==="Page Layout"){r.append(group("Page Setup",[ribbonButton("Margins","↔",()=>pageCommand("margins")),ribbonButton("Orientation","↕",()=>pageCommand("orientation")),ribbonButton("Print Area","▧",()=>pageCommand("printArea")),ribbonButton("Print Preview","▤",()=>pageCommand("printPreview"))]));r.append(group("Sheet Options",[ribbonButton("Gridlines","▦",()=>pageCommand("gridlines")),ribbonButton("Row Height","↕",()=>pageCommand("rowHeight")),ribbonButton("Column Width","↔",()=>pageCommand("columnWidth")),ribbonButton("AutoFit","⤢",()=>pageCommand("autofit"))]));return}
  if(tab==="Formulas"){r.append(group("Function Library",[ribbonButton("Insert Function","fx",()=>{$("formulaInput").focus();$("formulaInput").value="="}),ribbonButton("AutoSum","∑",commandAutoSum),ribbonButton("Math","√",()=>{$("formulaInput").focus();$("formulaInput").value="=SUM("}),ribbonButton("Logical","IF",()=>{$("formulaInput").focus();$("formulaInput").value="=IF("}),ribbonButton("Text","T",()=>{$("formulaInput").focus();$("formulaInput").value="=CONCAT("}),ribbonButton("Date & Time","◷",()=>{$("formulaInput").focus();$("formulaInput").value="=TODAY()"}),ribbonButton("Statistical","σ",()=>{$("formulaInput").focus();$("formulaInput").value="=AVERAGE("}),ribbonButton("Lookup","⌕",()=>toast("Use A1 references and ranges with the current formula engine"))]));r.append(group("Calculation",[ribbonButton("Recalculate","↻",render),ribbonButton("Show Formulas","ƒx",()=>{document.body.classList.toggle("show-formulas");render()})]));return}
  if(tab==="Data"){r.append(group("Sort & Filter",[ribbonButton("Sort A-Z","A→Z",()=>commandSort(false)),ribbonButton("Sort Z-A","Z→A",()=>commandSort(true)),ribbonButton("Filter","▽",()=>toast("Select a range before filtering"))]));r.append(group("Data Tools",[ribbonButton("Remove Duplicates","≠",()=>toast("Select a range before removing duplicates")),ribbonButton("Text to Columns","⇥",()=>toast("Select a text column before splitting")),ribbonButton("AutoSum","∑",commandAutoSum)]));return}
  if(tab==="View"){r.append(group("Workbook View",[ribbonButton("Zoom In","＋",()=>commandView("zoomIn")),ribbonButton("Zoom Out","−",()=>commandView("zoomOut")),ribbonButton("Gridlines","▦",()=>commandView("gridlines")),ribbonButton("Formula Bar","ƒx",()=>commandView("formulaBar")),ribbonButton("Headings","AB",()=>commandView("headings")),ribbonButton("Full Screen","⛶",()=>commandView("fullscreen"))]));return}
}
buildRibbon("Home");render();

let aiWorkerUrl=window.EXCEL_AI_WORKER_URL||"";
let aiConnected=Boolean(aiWorkerUrl);
const aiHistory=[];
const AI_IMAGE_LIMIT=3;
const AI_IMAGE_MAX_BYTES=4*1024*1024;
const AI_IMAGE_TYPES=["image/jpeg","image/png","image/webp"];
const pendingAiImages=[];
function workbookContext(){
  const sheets=state.sheets.map(s=>({name:s.name,cells:Object.entries(s.cells).slice(0,500).map(([address,cell])=>({address,raw:cell.raw||"",value:valueAt(...address.split(":").map(Number))}))}));
  return {workbook:$("workbookTitle").textContent,activeSheet:sheet().name,selection:selectionName(),sheets,availableActions:["selectCell","setCell","format","clear","find","sort","autoSum","insertRow","insertColumn","addSheet","zoom","showFormulas"]};
}
function aiMessage(text,kind="assistant",images=[]){
  const el=document.createElement("div");el.className=`ai-message ${kind}`;
  if(text){const message=document.createElement("div");message.textContent=text;el.append(message)}
  if(images.length){const gallery=document.createElement("div");gallery.className="ai-message-images";images.forEach(image=>{const img=document.createElement("img");img.src=image.dataUrl;img.alt=image.name;img.title=image.name;gallery.append(img)});el.append(gallery)}
  $("aiMessages").append(el);$("aiMessages").scrollTop=$("aiMessages").scrollHeight
}
function renderAiAttachments(){
  const container=$("aiAttachments");container.replaceChildren();container.hidden=!pendingAiImages.length;
  pendingAiImages.forEach((image,index)=>{
    const item=document.createElement("div");item.className="ai-attachment";item.title=image.name;
    const img=document.createElement("img");img.src=image.dataUrl;img.alt=image.name;
    const remove=document.createElement("button");remove.type="button";remove.textContent="×";remove.setAttribute("aria-label",`Remove ${image.name}`);
    remove.onclick=()=>{pendingAiImages.splice(index,1);renderAiAttachments()};
    item.append(img,remove);container.append(item)
  })
}
function readAiImage(file){
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>typeof reader.result==="string"?resolve({name:file.name,dataUrl:reader.result}):reject(new Error(`Could not read ${file.name}.`));
    reader.onerror=()=>reject(new Error(`Could not read ${file.name}.`));
    reader.readAsDataURL(file)
  })
}
function aiProgress(text,visible=true){$("aiProgressText").textContent=text;$("aiProgress").hidden=!visible}
const DESIGN_STYLES={
  simple:{main:"#0f766e",header:"#0f766e",text:"#153b3a",stripe:"#f0fdfa",total:"#ccfbf1",border:"#99c7c1"},
  colourful:{main:"#5b21b6",header:"#4c1d95",text:"#2d1b4e",stripe:"#f5f3ff",total:"#ede9fe",border:"#b9a5df"},
  professional:{main:"#1f4e78",header:"#1f4e78",text:"#20303c",stripe:"#eef4f8",total:"#dce8f1",border:"#9bb1c1"}
};
function buildDesignPlan(range,style,freezeRows){
  const parsed=parseRange(range);if(!parsed)throw new Error(`Invalid design range: ${range||"(empty)"}.`);
  const bounds=expandBounds(parsed),theme=DESIGN_STYLES[style];if(!theme)throw new Error("Choose Simple, Colourful, or Professional.");
  const rows=bounds.r2-bounds.r1+1,columns=bounds.c2-bounds.c1+1;if(rows*columns>100000)throw new Error("Designing more than 100,000 cells at once is not supported.");
  const updates={},columnWidths={},rowHeights={},sheetData=sheet();
  const rowValues=r=>Array.from({length:columns},(_,i)=>sheetData.cells[key(r,bounds.c1+i)]?.raw||"");
  const firstRow=rowValues(bounds.r1),titleColumn=firstRow.findIndex(value=>String(value).trim()!=="");
  const isTitle=titleColumn===0&&firstRow.filter(value=>String(value).trim()!=="").length===1;
  const headerRow=bounds.r1+(isTitle&&rows>1?1:0),hasHeader=!(isTitle&&rows===1),totalsRow=[];
  for(let r=headerRow+1;r<=bounds.r2;r++)if(rowValues(r).some(value=>/\b(total|grand total|subtotal)\b/i.test(String(value))))totalsRow.push(r);
  const totals=totalsRow.length?totalsRow[totalsRow.length-1]:-1;
  const setStyle=(r,c,properties)=>{const k=key(r,c);updates[k]={...(updates[k]||{}),...properties}};
  const border={border:theme.border};
  if(isTitle){
    for(let c=bounds.c1;c<=bounds.c2;c++)setStyle(bounds.r1,c,{fill:theme.main,color:"#ffffff",bold:true,fontSize:20,align:"center",...border});
  }
  if(hasHeader&&headerRow<=bounds.r2){
    for(let c=bounds.c1;c<=bounds.c2;c++)setStyle(headerRow,c,{fill:theme.header,color:"#ffffff",bold:true,fontSize:12,align:"left",...border})
  }
  for(let r=hasHeader?headerRow+1:bounds.r2+1;r<=bounds.r2;r++){
    const isTotal=r===totals;
    for(let c=bounds.c1;c<=bounds.c2;c++){
      const raw=sheetData.cells[key(r,c)]?.raw??"",numeric=raw!==""&&Number.isFinite(Number(valueAt(r,c)));
      setStyle(r,c,{fill:isTotal?theme.total:(r%2===0?theme.stripe:"#ffffff"),color:theme.text,bold:isTotal,fontSize:11,align:numeric?"right":"left",...border});
      if(numeric){const heading=String(sheetData.cells[key(headerRow,c)]?.raw||"").toLowerCase();const format=/%|percent|rate/.test(heading)?"percent":/amount|price|cost|sales|revenue|currency/.test(heading)?"currency":"number";setStyle(r,c,{format})}
    }
  }
  for(let c=bounds.c1;c<=bounds.c2;c++){
    let longest=String(sheetData.cells[key(headerRow,c)]?.raw||"").length;
    for(let r=bounds.r1;r<=bounds.r2;r++)longest=Math.max(longest,String(valueAt(r,c)).length);
    columnWidths[c]=Math.max(72,Math.min(280,longest*8+24))
  }
  for(let r=bounds.r1;r<=bounds.r2;r++)rowHeights[r]=r===bounds.r1&&isTitle?38:(hasHeader&&r===headerRow?30:(r===totals?30:26));
  const existing=ensureDimensions(sheetData).merges,merge=isTitle&&columns>1?{r1:bounds.r1,c1:bounds.c1,r2:bounds.r1,c2:bounds.c2}:null;
  const canMerge=merge&&!existing.some(item=>overlaps(item,merge)&&!(item.r1===merge.r1&&item.c1===merge.c1&&item.r2===merge.r2&&item.c2===merge.c2));
  return {bounds,updates,columnWidths,rowHeights,merge:canMerge?merge:null,freezeRows:Number.isInteger(Number(freezeRows))?Math.max(0,Math.min(ROWS,Number(freezeRows))):(hasHeader?headerRow+1:bounds.r1+1),theme,headerRow,isTitle}
}
function previewDesign(range,style,freezeRows){
  const plan=buildDesignPlan(range,style,freezeRows),{r1,r2,c1,c2}=plan.bounds;
  state.pendingDesign={range,style,freezeRows};
  $("designPreviewStyle").value=style;
  $("designPreviewSummary").textContent=`${range}: title, heading, alternating rows, borders, fitted columns, totals and ${plan.freezeRows} frozen row(s). Values and formulas are unchanged.`;
  const table=document.createElement("table");table.className="design-preview-table";
  for(let r=r1;r<=Math.min(r2,r1+5);r++){
    const tr=document.createElement("tr");
    for(let c=c1;c<=Math.min(c2,c1+5);c++){
      const td=document.createElement("td"),cell=sheet().cells[key(r,c)],props=plan.updates[key(r,c)]||{};
      td.textContent=cell?displayValue(r,c):"";td.style.backgroundColor=props.fill||"#ffffff";td.style.color=props.color||plan.theme.text;td.style.border=`1px solid ${props.border||plan.theme.border}`;td.style.fontWeight=props.bold?"700":"400";td.style.fontSize=`${props.fontSize||11}px`;td.style.textAlign=props.align||"left";tr.append(td)
    }
    table.append(tr)
  }
  $("designPreviewContent").replaceChildren(table);
  const dialog=$("designPreviewDialog");if(!dialog.open)dialog.showModal();return "preview"
}
function applyDesignPreview(){
  const pending=state.pendingDesign;if(!pending)throw new Error("There is no design preview to apply.");
  const plan=buildDesignPlan(pending.range,$("designPreviewStyle").value,pending.freezeRows),s=ensureDimensions(sheet()),before=JSON.stringify(state.sheets),undo=state.undo.slice(),redo=state.redo.slice();
  recordHistory();
  for(const [k,properties] of Object.entries(plan.updates)){
    const cell=s.cells[k]||{raw:""};Object.assign(cell,properties);s.cells[k]=cell
  }
  Object.assign(s.columnWidths,plan.columnWidths);Object.assign(s.rowHeights,plan.rowHeights);s.freezeRows=plan.freezeRows;
  if(plan.merge&&!s.merges.some(m=>m.r1===plan.merge.r1&&m.c1===plan.merge.c1&&m.r2===plan.merge.r2&&m.c2===plan.merge.c2))s.merges.push(plan.merge);
  if(!persistWorkbook())rollbackFailedMutation(before,undo,redo);render();$("designPreviewDialog").close();state.pendingDesign=null;return true
}
function aiAction(action){
  if(!action)return;
  if(Array.isArray(action)){for(const item of action){const result=aiAction(item);if(result===false||result==="preview")return result}return true}
  if(action.actions){for(const item of action.actions){const result=aiAction(item);if(result===false||result==="preview")return result}return true}
  if(!action.name)return;
  const args=action.args||action.parameters||action;
  if(action.name==="designPreview"){
    try{return previewDesign(String(args.range||""),String(args.style||"professional").toLowerCase(),args.freezeRows)}
    catch(error){toast(`Could not prepare design preview: ${error.message}`);return false}
  }
  const rangeStyleActions={setFillColor:"fill",setTextColor:"color",setFontSize:"fontSize",setBold:"bold",setAlignment:"align",setBorders:"border",setNumberFormat:"format"};
  if(action.name==="formatRange"||rangeStyleActions[action.name]){
    try{
      let properties=args.styles||args.properties;
      if(!properties){
        const prop=rangeStyleActions[action.name]||args.property;
        const value=args.value??args.color??args.size??args.enabled;
        if(!prop)throw new Error("Specify a style property.");
        properties={[prop]:value}
      }
      return applyRangeFormat(args.range,properties)
    }catch(error){toast(`Could not format range: ${error.message}`);return false}
  }
  if(action.name==="freezeRows"){
    const count=Number(args.count??args.rows??args.value);
    if(!Number.isInteger(count)||count<0||count>ROWS){toast(`Could not freeze rows: use a whole number from 0 to ${ROWS}.`);return false}
    const before=JSON.stringify(state.sheets),undo=state.undo.slice(),redo=state.redo.slice();recordHistory();ensureDimensions(sheet()).freezeRows=count;if(!persistWorkbook())rollbackFailedMutation(before,undo,redo);render();return true
  }
  if(action.name==="setColumnWidth"||action.name==="setRowHeight"){
    try{
      const type=action.name==="setColumnWidth"?"column":"row",size=args.width??args.height??args.value;
      if(args.range)return setRangeAxisSize(type,args.range,Number(size));
      const b=selectedBounds();setAxisSize(type,type==="column"?b.c1:b.r1,type==="column"?b.c2:b.r2,Number(size));return true
    }catch(error){toast(`Could not set ${action.name==="setColumnWidth"?"column width":"row height"}: ${error.message}`);return false}
  }
  if(action.name==="selectCell"){const p=parseAddr(args.address||"A1");if(p)select(p.row,p.col,true)}
  else if(action.name==="setCell"){const p=parseAddr(args.address||"A1");if(p)setCell(p.row,p.col,args.value??"");render()}
  else if(action.name==="setFormula"){const p=parseAddr(args.address||"A1"),formula=String(args.formula||"");if(p&&formula){setCell(p.row,p.col,formula.startsWith("=")?formula:`=${formula}`);render()}}
  else if(action.name==="fillFormula"){
    const start=parseAddr(args.start||"A1"),end=parseAddr(args.end||args.start||"A1"),formula=String(args.formula||"");
    if(start&&end&&formula){for(let r=Math.min(start.row,end.row);r<=Math.max(start.row,end.row);r++)for(let c=Math.min(start.col,end.col);c<=Math.max(start.col,end.col);c++){const offsetR=r-start.row,offsetC=c-start.col;const shifted=formula.replace(/([A-Z]+)(\d+)/g,(_,letters,row)=>{const cell=parseAddr(`${letters}${row}`);return cell?addr(cell.row+offsetR,cell.col+offsetC):`${letters}${row}`});setCell(r,c,shifted.startsWith("=")?shifted:`=${shifted}`)}render()}
  }
  else if(action.name==="calculate"){render();aiMessage("Workbook formulas recalculated.")}
  else if(action.name==="setRange"){
    const start=parseAddr(args.start||args.address||"A1"),values=Array.isArray(args.values)?args.values:[];
    if(start)values.forEach((row,r)=>Array.isArray(row)&&row.forEach((value,c)=>setCell(start.row+r,start.col+c,value??"")));render();
  }
  else if(action.name==="createTable"){
    const start=parseAddr(args.start||"A1"),values=Array.isArray(args.values)?args.values:[];
    if(start)values.forEach((row,r)=>Array.isArray(row)&&row.forEach((value,c)=>setCell(start.row+r,start.col+c,value??"")));
    if(start&&values.length){const endRow=start.row+values.length-1,endCol=start.col+Math.max(...values.map(row=>row.length))-1;select(start.row,start.col);state.selection={r1:start.row,c1:start.col,r2:endRow,c2:endCol,mode:"cell"};commandFormat("bold",true);commandFormat("fill","#d9ebff");select(start.row,start.col)}
    render();
  }
  else if(action.name==="format"){const p=parseAddr(args.address||selectionName());if(p)select(p.row,p.col);commandFormat(args.property,args.value)}
  else if(action.name==="clear")commandClear(args.kind==="format"?"format":"contents");
  else if(action.name==="find")commandFind(Boolean(args.replace));
  else if(action.name==="sort")commandSort(Boolean(args.reverse));
  else if(action.name==="mergeCells"){const range=String(args.range||""),parts=range.split(":"),start=parseAddr(args.start||parts[0]||""),end=parseAddr(args.end||parts[1]||args.start||parts[0]||"");if(!start||!end){toast("AI merge needs a valid cell range.");return false}selectRange(start,end);return commandMerge(args.mode==="across"?"across":"center")}
  else if(action.name==="unmergeCells"){const range=String(args.range||""),parts=range.split(":"),start=parseAddr(args.start||parts[0]||""),end=parseAddr(args.end||parts[1]||args.start||parts[0]||"");if(!start||!end){toast("AI unmerge needs a valid cell range.");return false}selectRange(start,end);return commandMerge("unmerge")}
  else if(action.name==="autoSum")commandAutoSum();
  else if(action.name==="insertRow")commandInsert("row");
  else if(action.name==="insertColumn")commandInsert("column");
  else if(action.name==="addSheet")addWorksheet(args.name)
  else if(action.name==="zoom"){$("zoom").value=Math.max(70,Math.min(140,Number(args.value)||100));$("zoom").dispatchEvent(new Event("input"))}
  else if(action.name==="showFormulas"){document.body.classList.toggle("show-formulas",args.enabled===undefined?!document.body.classList.contains("show-formulas"):Boolean(args.enabled));render()}
}
function parseAiReply(text){
  const cleaned=text.replace(/```(?:json)?/gi,"").replace(/```/g,"").trim();
  const match=cleaned.match(/\{[\s\S]*\}|\[[\s\S]*\]/);if(!match)return null;
  try{return JSON.parse(match[0])}catch{return null}
}
function localFormulaFallback(prompt){
  const formulaMatch=prompt.match(/(?:put|write|set|add|enter|calculate|insert)[^=\n]*?(?:in|at|to)\s*([A-Z]{1,3}\d+)[^=\n]*?(=\s*[A-Z]+\s*\([^)]*\)|=\s*[^,\n]+)/i);
  if(formulaMatch)return {message:`Added the formula ${formulaMatch[2].trim()} to ${formulaMatch[1].toUpperCase()}.`,action:{name:"setFormula",args:{address:formulaMatch[1],formula:formulaMatch[2].trim()}}};
  const direct=prompt.match(/\b([A-Z]{1,3}\d+)\b\s*(?:formula|=)\s*(=\s*.+)$/i);
  if(direct)return {message:`Added the formula to ${direct[1].toUpperCase()}.`,action:{name:"setFormula",args:{address:direct[1],formula:direct[2].trim()}}};
  const cellAndFunction=prompt.match(/\b([A-Z]{1,3}\d+)\b[^\n]*(SUM|AVERAGE|MIN|MAX|COUNT|COUNTA|PRODUCT|ROUND|IF|ABS|SQRT)\s*\(([^)]+)\)/i);
  if(cellAndFunction){const formula=`=${cellAndFunction[2].toUpperCase()}(${cellAndFunction[3]})`;return {message:`Added the formula ${formula} to ${cellAndFunction[1].toUpperCase()}.`,action:{name:"setFormula",args:{address:cellAndFunction[1],formula}}}}
  const setCell=prompt.match(/(?:set|put|write|enter)\s+(?:cell\s+)?([A-Z]{1,3}\d+)\s+(?:to|as)\s+(.+)$/i);
  if(setCell&&!String(setCell[2]).trim().startsWith("="))return {message:`Set ${setCell[1].toUpperCase()} to ${setCell[2].trim()}.`,action:{name:"setCell",args:{address:setCell[1],value:setCell[2].trim()}}};
  return null;
}
function localRequestFallback(prompt){
  return localFormulaFallback(prompt);
}
async function askAi(prompt,images=[]){
  if(!aiConnected){
    aiMessage(prompt,"user",images);
    if(images.length){aiMessage("Image questions need the configured AI Worker. Try again after it is connected.","error");$("aiContextStatus").textContent="AI Worker not connected";return}
    const local=localRequestFallback(prompt);
    if(local?.action){aiProgress("Applying workbook changes...");const result=aiAction(local.action);if(result==="preview"){aiMessage("Design preview is ready. Apply it or cancel from the preview dialog.");$("aiContextStatus").textContent="Preview ready"}else if(result===false){aiMessage("The requested action failed. See the error message above; no success is reported.","error");$("aiContextStatus").textContent="Action failed"}else{aiMessage(local.message||"Workbook updated.");$("aiContextStatus").textContent="Workbook updated"}aiProgress("",false)}
    else{aiMessage("Configure the Cloudflare Worker URL in index.html to use workbook-wide AI actions. Basic formula requests are available locally.","error");$("aiContextStatus").textContent="AI Worker not connected"}
    return;
  }
  aiProgress("Thinking through your workbook...");$("aiContextStatus").textContent="Working";
  const designInstructions=`For spreadsheet design requests, create a preview first with {"name":"designPreview","args":{"range":"A1:F20","style":"professional"}}. Supported styles: simple, colourful, professional. The preview has Apply and Cancel; do not claim changes were applied until the user applies it. It changes formatting only and preserves every value and formula. For direct range formatting use formatRange(range,styles), where styles may include fill, color, fontSize (8-48), bold (boolean), align (left/center/right), border (hex color), format (general/number/currency/percent), and wrap (boolean); or use setFillColor, setTextColor, setFontSize, setBold, setAlignment, setBorders, or setNumberFormat with args.range and args.value. Use setColumnWidth(range,width), setRowHeight(range,height), and freezeRows(count); width/height are pixel values and freezeRows(0) unfreezes. Design guidance: use a large merged title when safe, a single coloured heading row, soft alternating row colours, thin borders, text left and numbers right, fit columns to their content, and distinguish totals. Use one main colour with readable contrast in light and dark mode.`;
  const system=`You are Excel Flow's workbook agent. You must perform the user's spreadsheet request by returning an executable action, not just advice. Return ONLY one valid JSON object with no markdown: {"message":"short result","action":{"name":"setCell","args":{"address":"A1","value":"Example"}}}. For multiple edits use {"message":"short result","action":{"actions":[{"name":"setCell","args":{"address":"A1","value":"Example"}},{"name":"setFormula","args":{"address":"B1","formula":"=SUM(A1:A5)"}}]}}. If the request is conversational and needs no workbook change, use action:null. Never claim an edit was made unless you return the action that makes it. Never invent existing cell values. For requests to create a table, use createTable with start and a 2D values array. For bulk pasted data use setRange. For formulas, always use setFormula(address,formula) for one formula or fillFormula(start,end,formula) for a repeated relative formula; formulas must start with =. Use cell references and ranges such as =SUM(B2:D2). Supported functions include SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, PRODUCT, ABS, ROUND, SQRT, POWER, MOD, AND, OR, NOT, IF, CONCAT, CONCATENATE, LEFT, RIGHT, LEN, UPPER, LOWER, TRIM, RAND, and RANDBETWEEN. Use calculate() after a group of formula edits when useful. Available actions: selectCell(address), setCell(address,value), setFormula(address,formula), fillFormula(start,end,formula), setRange(start,values), createTable(start,values), format(address,property,value), clear(kind), find(replace), sort(reverse), autoSum(), calculate(), insertRow(), insertColumn(), addSheet(name), zoom(value), showFormulas(enabled), setColumnWidth(value), setRowHeight(value), designPreview(range,style), formatRange(range,styles), setFillColor(range,value), setTextColor(range,value), setFontSize(range,value), setBold(range,value), setAlignment(range,value), setBorders(range,value), setNumberFormat(range,value), freezeRows(count). Use format properties bold, italic, underline, color, fill, align, wrap, format. Workbook context: ${JSON.stringify(workbookContext())}`;
  if(images.length)aiHistory.forEach(message=>{if(Array.isArray(message.content))message.content=message.content.filter(part=>part.type==="text")});
  const userContent=images.length?[{type:"text",text:prompt},...images.map(image=>({type:"image_url",image_url:{url:image.dataUrl}}))]:prompt;
  aiMessage(prompt,"user",images);
  aiHistory.push({role:"user",content:userContent});
  if(aiHistory.length>30)aiHistory.splice(0,aiHistory.length-30);
  try{
    const controller=new AbortController(),timer=setTimeout(()=>controller.abort(),30000);
    let response,data;
    try{
      response=await fetch(aiWorkerUrl,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({messages:[{role:"system",content:system+"\n"+designInstructions+"\nFor merge requests, use mergeCells with args.range set to the A1-style range and args.mode set to center or across; use unmergeCells for the selected range. Only report an edit after executing its action."},...aiHistory]}),signal:controller.signal});
      const body=await response.text();try{data=JSON.parse(body)}catch{data={error:{message:body||"Cloudflare Worker returned an unreadable response"}}}
    }catch(err){if(err.name==="AbortError")throw new Error("Groq request timed out after 30 seconds");throw err}
    finally{clearTimeout(timer)}
    if(!response.ok)throw new Error(data.error?.message||`Cloudflare Worker HTTP ${response.status}`);
    const text=data.choices?.[0]?.message?.content||"";
    if(!text.trim())throw new Error("Groq returned an empty response.");
    aiHistory.push({role:"assistant",content:text});
    const parsed=parseAiReply(text),fallback=localRequestFallback(prompt),hasExplicitAction=parsed&&Object.prototype.hasOwnProperty.call(parsed,"action"),chosen=hasExplicitAction?parsed:fallback;
    if(chosen?.action){aiProgress("Applying workbook changes...");const result=aiAction(chosen.action);if(result==="preview"){aiMessage("Design preview is ready. Apply it or cancel from the preview dialog.");$("aiContextStatus").textContent="Preview ready"}else if(result===false){aiMessage("The requested action failed. See the error message above; no success is reported.","error");$("aiContextStatus").textContent="Action failed"}else{aiMessage(chosen.message||"Workbook updated.");$("aiContextStatus").textContent="Workbook updated"}}
    else if(chosen?.action===null){aiMessage(chosen.message||"No workbook changes were needed.");$("aiContextStatus").textContent="Ready"}
    else if(parsed?.message){aiMessage(`${parsed.message}\n\nNo workbook change was executed. Please specify a cell or range and the exact operation.`,"error");$("aiContextStatus").textContent="No change made"}
    else{aiMessage(text||"I could not understand that request. Please specify a cell or range.","error");$("aiContextStatus").textContent="No change made"}
  }catch(err){$("aiContextStatus").textContent="Connection failed";aiMessage(err.message,"error")}finally{aiProgress("",false)}
}
function setupAi(){
  $("aiBtn").onclick=()=>{$("aiPanel").hidden=false;$("workspace").classList.remove("ai-collapsed");$("aiInput").focus()};
  $("aiClose").onclick=()=>{$("aiPanel").hidden=true;$("workspace").classList.add("ai-collapsed")};
  $("aiDisconnect").onclick=()=>{aiConnected=false;aiHistory.length=0;$("aiConnectionLabel").textContent="Not connected";$("aiContextStatus").textContent="AI Worker not connected";$("aiDisconnect").hidden=true};
  if(aiConnected){$("aiConnectionLabel").textContent="Groq via Cloudflare connected";$("aiContextStatus").textContent="Ready to send requests";$("aiDisconnect").hidden=false}
  $("aiAttach").onclick=()=> $("aiImageInput").click();
  $("aiImageInput").onchange=async e=>{
    const input=e.currentTarget;
    for(const file of Array.from(input.files||[])){
      if(pendingAiImages.length>=AI_IMAGE_LIMIT){aiMessage(`You can attach up to ${AI_IMAGE_LIMIT} images per message.`,"error");break}
      if(!AI_IMAGE_TYPES.includes(file.type)){aiMessage(`${file.name}: use a JPEG, PNG, or WebP image.`,"error");continue}
      if(file.size>AI_IMAGE_MAX_BYTES){aiMessage(`${file.name}: image must be 4 MB or smaller.`,"error");continue}
      try{pendingAiImages.push(await readAiImage(file))}
      catch(err){aiMessage(err.message,"error")}
    }
    renderAiAttachments();input.value=""
  };
  $("aiForm").onsubmit=e=>{
    e.preventDefault();const input=$("aiInput"),text=input.value.trim(),images=pendingAiImages.splice(0);
    if(!text&&!images.length)return;
    input.value="";renderAiAttachments();askAi(text||(images.length?"Please analyze the attached image(s).":""),images)
  };
  $("aiInput").onkeydown=e=>{if(e.key==="Enter"&&!e.shiftKey){e.preventDefault();$("aiForm").requestSubmit()}};
  let drag=null;
  $("aiDragHandle").onpointerdown=e=>{if(e.target.closest("button"))return;const rect=$("aiPanel").getBoundingClientRect();drag={x:e.clientX,y:e.clientY,left:rect.left,top:rect.top};$("aiDragHandle").setPointerCapture(e.pointerId)};
  $("aiDragHandle").onpointermove=e=>{if(!drag)return;$("aiPanel").style.left=Math.max(0,drag.left+e.clientX-drag.x)+"px";$("aiPanel").style.top=Math.max(42,drag.top+e.clientY-drag.y)+"px";$("aiPanel").style.right="auto"};
  $("aiDragHandle").onpointerup=()=>{drag=null};
}
setupAi();
function setupDesignPanel(){
  $("designClose").onclick=()=>{$("designPanel").hidden=true};
  $("designTextColor").onclick=e=>openColorPalette("color",e.currentTarget);
  $("designFillColor").onclick=e=>openColorPalette("fill",e.currentTarget);
  $("designBorder").onclick=()=>commandFormat("border","#4b5563");
  $("designClearBorder").onclick=()=>{recordHistory();eachSelected((r,c)=>{const cell=sheet().cells[key(r,c)];if(cell)delete cell.border});persistWorkbook();render()};
  document.querySelectorAll(".design-presets button").forEach(button=>button.onclick=()=>{commandFormat("color",button.dataset.color);commandFormat("fill",button.dataset.fill)});
  $("designBold").onclick=()=>commandFormat("bold");
  $("designItalic").onclick=()=>commandFormat("italic");
  $("designUnderline").onclick=()=>commandFormat("underline");
  let drag=null;
  $("designDragHandle").onpointerdown=e=>{if(e.target.closest("button"))return;const rect=$("designPanel").getBoundingClientRect();drag={x:e.clientX,y:e.clientY,left:rect.left,top:rect.top};$("designDragHandle").setPointerCapture(e.pointerId)};
  $("designDragHandle").onpointermove=e=>{if(!drag)return;$("designPanel").style.left=Math.max(0,drag.left+e.clientX-drag.x)+"px";$("designPanel").style.top=Math.max(42,drag.top+e.clientY-drag.y)+"px";$("designPanel").style.right="auto"};
  $("designDragHandle").onpointerup=()=>{drag=null};
}
setupDesignPanel();
function setupDesignPreview(){
  $("designPreviewStyle").onchange=()=>{
    if(!state.pendingDesign)return;
    try{previewDesign(state.pendingDesign.range,$("designPreviewStyle").value,state.pendingDesign.freezeRows)}
    catch(error){toast(`Could not update design preview: ${error.message}`)}
  };
  $("designPreviewCancel").onclick=()=>{$("designPreviewDialog").close();state.pendingDesign=null};
  $("designPreviewApply").onclick=()=>{
    try{applyDesignPreview();aiMessage("The spreadsheet design was applied. One Undo reverses the complete design.","assistant");$("aiContextStatus").textContent="Design applied"}
    catch(error){toast(`Could not apply design: ${error.message}`);aiMessage(`Design was not applied: ${error.message}`,"error");$("aiContextStatus").textContent="Design failed"}
  };
  $("designPreviewDialog").addEventListener("close",()=>{state.pendingDesign=null})
}
setupDesignPreview();

document.addEventListener("keydown",e=>{
  if(state.editing&&document.body.contains(state.editing))return;
  state.editing=null;
  const target=e.target;
  if(target instanceof HTMLInputElement||target instanceof HTMLTextAreaElement||target.isContentEditable)return;
  if(e.key==="Backspace"||e.key==="Delete"){
    e.preventDefault();
    commandClear("contents");
    return;
  }
  if(e.ctrlKey||e.metaKey||e.altKey||e.key.length!==1)return;
  const cell=document.querySelector(".cell.selected");
  if(!cell)return;
  e.preventDefault();
  edit(cell,e.key);
});
