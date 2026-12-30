// Bee Spark Labels | MIT
const $=id=>document.getElementById(id);
const ctx=$('cv').getContext('2d');
const names='Barcode|Product|MRP|Copies|Brand|Tagline|Style Code|Fit|Size|Measurement|Net Qty|Manufacturer|Address|Customer Care|Email'.split('|')
const aliases=['ean,ean13,barcode number,barcode no,code,sku','item,item name,product name,description','price,rate,maximum retail price','qty,quantity,labels,print qty,no of labels','brand name','slogan','style,model,article,item code','fit type','','neck,neck size','net quantity','company,manufacturer name','company address','phone,mobile,contact','email id']
let book,rows=[],items=[],index=0,layout,issue='',demo=true
const clean=x=>String(x??'').toLowerCase().replace(/[^a-z0-9]/g,'')
function load(data,title,csv=false){
 book=XLSX.read(data,{type:'array',raw:true,cellNF:true,codepage:csv?65001:undefined})
 $('fileName').textContent=title
 $('sheet').replaceChildren(...book.SheetNames.map((n,i)=>new Option(n,i)))
 $('sheet').hidden=book.SheetNames.length<2
 read()
}
function read(){
 let s=book.Sheets[book.SheetNames[+$('sheet').value]]
 if(!s||!s['!ref'])throw Error('Empty worksheet')
 let r=XLSX.utils.decode_range(s['!ref']);r.s={r:0,c:0}
 if(r.e.r>50000||r.e.c>500)throw Error('Save the data range in a smaller worksheet.')
 let data=XLSX.utils.sheet_to_json(s,{header:1,range:r,defval:'',raw:true,blankrows:true})
 let headers=data.shift()
 rows=data.map((a,i)=>({a,n:i+2})).filter(x=>x.a.some(v=>String(v).trim()))
 $('fields').replaceChildren(...names.map((n,i)=>{
 let label=document.createElement('label'),sel=document.createElement('select')
 label.textContent=n;label.append(sel);sel.add(new Option('— Unused —',-1))
 headers.forEach((h,j)=>{if(h)sel.add(new Option(h,j))})
 for(let key of [n,...aliases[i].split(',')]){
 let j=headers.findIndex(h=>key&&clean(h)==clean(key));if(j>=0){sel.value=j;break}}
 return label}))
 index=0;issue='';refresh()
}
function fail(e){issue=String(e.message||e);rows=[];items=[];refresh()}
$('sheet').onchange=()=>{try{read()}catch(e){fail(e)}}
async function openFile(f){if(!f)return;demo=false;try{load(new Uint8Array(await f.arrayBuffer()),f.name,/\.csv$/i.test(f.name))}catch(e){fail(e)}}
$('upload').onclick=()=>$('file').click()
$('file').onchange=e=>{openFile(e.target.files[0]);e.target.value=''}
window.ondragover=e=>e.preventDefault();window.ondrop=e=>{e.preventDefault();openFile(e.dataTransfer.files[0])}
function parse({a,n},map){
 let d=map.map(j=>String(a[j]??'').trim().replace(/\s+/g,' '))
 let value=a[map[0]]
 if(typeof value==='number'){
 if(!Number.isSafeInteger(value)||value<0||value>=1e15)throw Error('Store barcode as text to prevent rounding.')
 let cell=book.Sheets[$('sheet').selectedOptions[0].text][XLSX.utils.encode_cell({r:n-1,c:map[0]})]
 if(/^0+$/.test(cell?.z))d[0]=String(value).padStart(cell.z.length,'0')
 }
 let code=d[0],copies=Number(d[3]||1)
 if(!code||!/^[ -~]+$/.test(code)||String(value).trim()!==code||/^\d+(\.\d+)?e[+-]\d+$/i.test(code))throw Error('Check barcode text and spacing.')
 if(d.some(v=>/[^ -~\u00a0-\u00ff₹\u2010-\u201d]/.test(v)))throw Error('Use English label text.')
 if(!Number.isInteger(copies)||copies<1)throw Error('Copies must be a positive whole number.')
 if(d[2]){let p=Number(d[2].replace(/[₹, ]/g,''));if(!Number.isFinite(p)||p<0)throw Error('Check MRP.');d[2]=p.toFixed(2)}
 let fmt=$('format').value
 if(fmt==='auto')fmt=/^\d{13}$/.test(code)?'EAN13':'CODE128'
 let out={}
 if(fmt==='EAN13'&&!/^\d{13}$/.test(code))throw Error('EAN-13 needs 13 digits.')
 try{JsBarcode(out,code,{format:fmt})}catch{throw Error('Check '+fmt+' digits or use Code 128 for internal codes.')}
 let bits=out.encodings.map(e=>e.data).join('').replace(/^0+/,'').replace(/0+$/,'')
 let width=Math.min(layout.w*(d[4]||d[5]?.length?0.63:0.94),60)
 if(width/(bits.length+24)<(fmt==='EAN13'?.264:.25))throw Error('Increase width for this barcode or shorten the internal code.')
 return {d,n,fmt,bits,width,copies}
}
function draw(item,pdf=null,X=0,Y=0,check=false){
 let {d,bits,width}=item,{w,h}=layout,S=Math.min(w/90,h/60),k=12
 if(!pdf&&!check){$('cv').width=w*k;$('cv').height=h*k;ctx.scale(k,k)}
 function rect(x,y,a,b,color='#000000'){
 if(check)return
 if(pdf)pdf.setFillColor(color).rect(X+x,Y+y,a,b,'F')
 else{ctx.fillStyle=color;ctx.fillRect(x,y,a,b)}
 }
 function txt(str,x,y,max,size,bold=false,center=false,color='#000000'){
 if(!str)return
 str=String(str);let face=bold?'F1':'F0'
 ctx.font='100px '+face
 let unit=ctx.measureText(str).width/100
 let f=Math.min(size*S,max*.97/unit)
 if(f<Math.min(1.45,1.95*S))throw Error('Text too long near “'+str.slice(0,18)+'…”')
 if(check)return
 if(pdf){pdf.setFont(face,'normal').setFontSize(f*72/25.4).setTextColor(color).text(str,X+x,Y+y,{align:center?'center':'left'})}
 else{ctx.font=(100)+'px '+face;ctx.fillStyle=color;ctx.textAlign=center?'center':'left';ctx.save();ctx.translate(x,y);ctx.scale(f/100,f/100);ctx.fillText(str,0,0);ctx.restore()}
 }
 let step=width/(bits.length+24),mid=(d[4]||d[5])?w*.34:w*.5
 for(let m of bits.matchAll(/1+/g))rect(mid+(m.index-bits.length/2)*step,2,step*m[0].length,h*.156)
 txt(d[0],mid,h*.252,width,3.45,false,true)
 txt(d[4],w*.807,h*.146,w*.32,5.15,true,true)
 txt(d[5],w*.807,h*.218,w*.32,1.95,false,true)
 let x=w*.037,R=w*.63
 txt(d[1],x,h*.322,d[7]?w*.56:w*.92,3.28,true)
 txt(d[7],R,h*.322,w*.335,3.1,true,false)
 txt(d[6],x,h*.405,w*.92,3.08)
 txt(d[10]?'Net Qty: '+d[10]:'',x,h*.49,w*.54,2.93,true)
 txt(d[9],x,h*.575,w*.54,3.15,true)
 txt(d[8]?'SIZE : '+d[8]:'',R,h*.49,w*.34,3.22)
 if(d[2]){
 txt('MRP: ₹'+d[2],R,h*.578,w*.34,3.9,true)
 txt('Inclusive of All Taxes',R,h*.639,w*.34,1.92)
 }
 let c=$('mono').checked?'#000000':'#b85934'
 let lines=[d[11]?'Manufactured & marketed by':'',d[11],d[12],d[13]||d[14]?'For consumer complaints, contact customer care':'',[d[13],d[14]].filter(Boolean).join('  /  ')].filter(Boolean)
 if(lines.length)rect(x,h*.683,w-2*x,.23,c)
 lines.forEach((line,i)=>txt(line,w/2,h*(.835+(i-(lines.length-1)/2)*.051),w*.93,2.16,line===d[11],true,c))
}
function refresh(){
 let errors=[],count=0
 items=[]
 try{
 if(issue)throw Error(issue)
 let [w,h,left,top,gx,gy,skip]=['w','h','left','top','gx','gy','skip'].map(id=>$(id).valueAsNumber)
 let roll=$('paper').selectedIndex===1
 $('sheetOpts').hidden=roll
 if(!(w>=50&&w<=210&&h>=35&&h<=160))throw Error('Use width 50–210 mm and height 35–160 mm.')
 if(roll)left=top=gx=gy=skip=0
 if(![left,top,gx,gy,skip].every(v=>v>=0))throw Error('Complete the margin and spacing fields.')
 let cols=roll?1:Math.floor((210-left+gx+.00001)/(w+gx)),nr=roll?1:Math.floor((297-top+gy+.00001)/(h+gy)),cap=cols*nr
 if(cols<1||nr<1||!Number.isInteger(skip)||skip>=cap)throw Error('Check sheet margins, size or skipped labels.')
 layout={w,h,left,top,gx,gy,skip,cols,nr,cap,roll}
 let map=Array.from(document.querySelectorAll('#fields select'),s=>+s.value)
 if(!(map[0]>=0))throw Error('Select the barcode column under Column mapping.')
 if(!rows.length)throw Error('No product rows.')
 for(let r of rows){try{let item=parse(r,map);draw(item,null,0,0,true);items.push(item);count+=item.copies}catch(e){errors.push('Row '+r.n+' • '+e.message);if(errors.length>=6)break}}
 if(count>5000)throw Error('Split this batch into files of up to 5,000 labels.')
 layout.pages=Math.ceil((count+skip)/cap)
 }catch(e){errors.push(e.message)}
 let bad=errors.length>0
 $('save').disabled=bad
 $('save').textContent=bad?'Check print setup or data':'↓  Download '+(demo?'sample ':'')+'PDF  ·  '+count+' labels'
 $('status').style.color=bad?'#a63217':'#235c51'
 $('status').textContent=bad?errors.join('\n'):layout.w+' × '+layout.h+' mm   •   '+(layout.roll?'Roll':layout.cols+' across × '+layout.nr+' down')+'   •   '+layout.pages+' page(s)'
 $('list').innerHTML='<table><thead><tr><th>Row</th><th>Barcode</th><th>Product</th><th>Size</th><th>MRP ₹</th><th>Copies</th></tr></thead><tbody></tbody></table>'
 items.forEach(({n,d,copies},i)=>{let tr=$('list').querySelector('tbody').insertRow();for(let v of [n,d[0],d[1],d[8],d[2],copies])tr.insertCell().textContent=v;tr.onclick=()=>show(i)})
 show(Math.min(index,items.length-1))
}
function show(i){
 index=Math.max(0,i)
 let it=items[index]
 $('stage').hidden=!it
 $('badge').textContent=it?(index+1)+' / '+items.length+' • '+it.fmt:'Check input'
 $('prev').disabled=index===0;$('next').disabled=index>=items.length-1
 document.querySelector('#list .active')?.classList.remove('active')
 if(it){draw(it);$('list').querySelector('tbody').rows[index].className='active'}
}
$('prev').onclick=()=>show(index-1);$('next').onclick=()=>show(index+1)
document.querySelector('aside').addEventListener('input',e=>{if(!['file','sheet'].includes(e.target.id))refresh()})
$('save').onclick=async()=>{
 let {w,h,left,top,cols,cap,gx,gy,skip,roll}=layout
 let options={unit:'mm',format:roll?[w,h]:'a4',orientation:roll&&w>h?'l':'p',compress:true,putOnlyUsedFonts:true,floatPrecision:5}
 try{
 let doc=new jspdf.jsPDF(options)
 fonts.forEach((s,i)=>{let f='F'+i;doc.addFileToVFS(f+'.ttf',s);doc.addFont(f+'.ttf',f,'normal')})
 let j=skip
 for(let item of items)for(let t=0;t<item.copies;t++,j++){
 let pos=j%cap
 if(j&&pos===0)doc.addPage(options.format,options.orientation)
 let x=left+(pos%cols)*(w+gx),y=top+Math.floor(pos/cols)*(h+gy)
 if(!roll&&$('lines').checked)doc.setDrawColor(185).setLineWidth(.1).rect(x,y,w,h)
 draw(item,doc,x,y)
 }
 doc.save(demo?'Sample-Labels.pdf':'Barcode-Labels.pdf')
 }catch(e){$('status').textContent='Export failed. '+e.message}
}
$('save').disabled=true
Promise.all(fonts.map(async(s,i)=>{let f=new FontFace('F'+i,'url(data:font/ttf;base64,'+s+')');document.fonts.add(await f.load())})).then(()=>load(Uint8Array.from(atob($('template').href.split(',')[1]),x=>x.charCodeAt(0)),'Sample data • replace both rows in the template')).catch(fail)