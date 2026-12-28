'use strict'
window.DTICommon = {
 bins(rows,today){
 const bins=[0,0,0,0],now=Date.parse(today)
 for(const x of rows)if(x.percent<100){const d=(Date.parse(x.due)-now)/86400000;if(d<=15)bins[d<0?0:d<=3?1:d<=7?2:3]++}
 return ['Quá hạn','Hôm nay đến 3 ngày','4–7 ngày','8–15 ngày'].map((n,i)=>[n,bins[i],'Chỉ số chưa xong'])
 },
 async report(lines,today){
 const safe=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
 const z=new JSZip()
 z.file('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
 z.file('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
 z.file('word/document.xml','<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+lines.map((x,i)=>`<w:p><w:r><w:rPr>${i%3===0?'<w:b/>':''}<w:sz w:val="${i?24:32}"/></w:rPr><w:t>${safe(x.replace(/[\x00-\x1f]/g,' '))}</w:t></w:r></w:p>`).join('')+'</w:body></w:document>')
 const a=document.createElement('a');a.href=URL.createObjectURL(await z.generateAsync({type:'blob'}));a.download='Tien-do-DTI-'+today+'.docx';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
}

}

;
window.DTIRace=(()=>{
 const home='Gia Lai'
 const fmt=(x,d=4)=>Number(x).toLocaleString('vi-VN',{minimumFractionDigits:d,maximumFractionDigits:d})
 const esc=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;').replaceAll("'",'&#39;')
 const bound=x=>Math.min(1,Math.max(0,x))
 const tick=x=>Math.round(bound(x)*10000+1e-9)
 const yrs=p=>Array.from({length:2026-p.year},(_,i)=>p.year+i+1)
 const labels={pct:'%/năm',delta:'DTI/năm'}
 const valid=(g,p)=>{
 if(g===undefined)return true
 if(!g||!['pct','delta'].includes(g.mode)||![2024,2025].includes(g.year)||typeof g.gl!=='boolean'||!Array.isArray(g.rows)||g.rows.length!==34||!['custom','history','flat'].includes(g.method))return false
 const limit=g.mode==='pct'?100:1
 return g.rows.every(r=>Array.isArray(r)&&r.length===2027-g.year&&typeof r[0]==='string'&&r.slice(1).every(v=>Number.isFinite(v)&&Math.abs(v)<=limit))&&p.data.every(x=>g.rows.some(r=>r[0]===x.name))
 }
 const rate=(g,n,y)=>!g||y<=g.year?0:g.rows.find(r=>r[0]===n)?.[y-g.year]??0
 function projected(p,g,shift=0){
 return p.data.map(x=>{
 let v=x.scores[0]
 const rates=[],values=[]
 for(const y of yrs(p)){
 const k=g&&y>g.year?rate(g,x.name,y):0
 rates.push(k)
 v=bound(g?.mode==='pct'?v*(1+k/100):v+k)
 values.push(tick(v)/10000)
 }
 return {name:x.name,raw:x.scores[0],rates,values,score:tick(v+(x.name===home?0:shift))}
 })
 }
 function rivals(p,g,s=0){return projected(p,g,s).filter(x=>x.name!==home).sort((a,b)=>b.score-a.score)}
 function desc(g,shift=0){
 const extra=shift?' '+(shift>0?'+':'')+fmt(shift)+' DTI':''
 if(!g)return 'Giữ nguyên đối thủ · cộng cuối kỳ '+fmt(shift)
 if(g.method==='flat'&&g.rows.every(r=>r[0]===home||r.at(-1)===DTI25.trend))return '2026 tăng '+fmt(DTI25.trend,2)+'%'+extra
 const vals=g.rows.filter(x=>x[0]!==home).flatMap(x=>x.slice(1))
 return (g.method==='history'?'Lịch sử · ':g.method==='custom'?'Tùy chỉnh · ':'')+(Math.min(...vals)===Math.max(...vals)?fmt(vals[0],g.mode==='pct'?2:4):fmt(Math.min(...vals),g.mode==='pct'?2:4)+' đến '+fmt(Math.max(...vals),g.mode==='pct'?2:4))+' '+labels[g.mode]+extra
 }
 function historyRate(packs,n){
 const series=[2022,2023,2024].map(y=>packs.find(p=>p.year===y&&p.data.length===63)?.data.find(x=>x.name===n)?.scores[0])
 if(!series.every(v=>Number.isFinite(v)&&v>0))return null
 return +Math.min(100,Math.max(-100,(Math.sqrt(series[2]/series[0])-1)*100)).toFixed(4)
 }
 function lineup(p,g,shift,anchor,after){
 const a=projected(p,g,shift)
 for(const x of a){
 if(x.name===home)x.score=after
 x.rank=1+a.filter(z=>z.score>x.score||x.name===home&&z.name!==home&&z.score===x.score).length
 }
 return a.sort((x,y)=>x.rank-y.rank)
 }
 function sheet(p,g,shift,anchor,after){
 return [['Phương án',desc(g,shift)],['DTI nền Gia Lai',anchor,'Năm tham chiếu',p.year],['Hạng 2026','Địa phương','DTI '+p.year,...yrs(p).flatMap(y=>['Tăng '+y+' ('+(labels[g?.mode]||'DTI/năm')+')','DTI '+y+' trước điều chỉnh']),'DTI cuối kỳ','Chênh với Gia Lai'],...lineup(p,g,shift,anchor,after).map(x=>[x.rank,x.name,x.raw,...x.rates.flatMap((v,i)=>x.name===home&&!g?.gl?['','']:[v,x.values[i]]),x.score/10000,(x.score-after)/10000])]
 }
 function comparison(ppHistory,p,base,after,target,margin,recognition){
 const variants=[0,1,3,5,7,DTI25.trend,'history'].map(val=>{
 const history=val==='history'
 const g={mode:'pct',year:p.year,gl:false,rows:p.data.map(x=>[x.name,...yrs(p).map(()=>history?historyRate(ppHistory,x.name)??0:val)])}
 const other=rivals(p,g)
 const cutoff=(other[target-1]?other[target-1].score+1:0)+Math.round(margin*10000)
 return '<tr><td>'+(history?'Theo lịch sử':val+'%/năm')+'</td><td>'+(1+other.filter(x=>x.score>=after).length)+'/34</td><td>'+ (cutoff>10000?'Vượt thang':fmt(cutoff/10000))+'</td><td>'+(cutoff>10000?'—':fmt(Math.max(0,Math.ceil((cutoff-tick(base))*1000/recognition-1e-8)/100),2))+'</td></tr>'
 })
 return '<details><summary>So sánh 7 phương án tăng trưởng của 33 địa phương</summary><p>Giữ nguyên DTI Gia Lai sau kế hoạch. Mỗi phép thử thay toàn bộ giả định của 33 địa phương khác, không cộng thêm mức điều chỉnh cuối kỳ. Nhu cầu điểm tính từ điểm nền Gia Lai. Lịch sử là tốc độ tăng bình quân kép 2022–2024 theo tên cũ, chưa phản ánh đủ địa giới mới.</p><div class="raceScroll"><table><thead><tr><th>Phương án</th><th>Hạng Gia Lai</th><th>Ngưỡng Top '+target+'</th><th>Điểm cần tăng</th></tr></thead><tbody>'+variants.join('')+'</tbody></table></div></details>'
 }
 const css=`<style>
 .racebox,.raceDialog{font:14px/1.5 "Segoe UI",Arial,sans-serif;color:#183652;background:white;border:1px solid #d3e0ec;border-radius:16px;padding:18px;margin:16px 0}
 .racebox h3,.raceDialog h2{margin:0 0 4px;color:#113763;font-size:19px}
 .racebox p,.raceDialog p{margin:6px 0;color:#476079}
 .raceTop{display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap}
 .racebox button,.raceDialog button{border:1px solid #ccdaea;background:white;color:#164477;padding:9px 14px;border-radius:9px;cursor:pointer;font-weight:600;min-height:38px}
 .racebox .raceGo,.raceDialog .raceGo{background:#1656bc;color:white;border-color:#1656bc}
 .racebox button:hover,.raceDialog button:hover{box-shadow:0 0 0 2px #82b6f2}
 .raceTiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(125px,1fr));gap:8px;margin:12px 0}
 .raceTiles>div{background:#f1f6fc;padding:10px;border-radius:9px}
 .raceTiles strong{display:block;font-size:18px;color:#0e467e}
 .raceTiles .chosen{background:#e2f6f1;border:1px solid #82c8b8}
 .raceDialog{margin:auto;width:min(1140px,96vw);max-width:96vw;max-height:94vh;padding:18px;overflow:auto}
 .raceDialog::backdrop{background:#0d213d88}
 .raceDialog .raceInputs{display:flex;align-items:center;flex-wrap:wrap;gap:6px;margin:10px 0}
 .raceDialog input,.raceDialog select{border:1px solid #aebfd4;border-radius:7px;background:white;color:#103862;padding:8px;min-height:36px;font-size:14px;width:auto}
 .raceDialog input[type=number]{width:105px}
 .raceDialog input[type=checkbox]{vertical-align:middle;min-height:0}
 .raceDialog input:invalid{border-color:#bd3232}
 .raceScroll{max-height:43vh;overflow:auto;margin-top:10px}
 .raceScroll table{border-collapse:separate;border-spacing:0;min-width:650px;width:100%;font-size:14px}
 .raceScroll th,.raceScroll td{padding:7px 10px;white-space:nowrap;text-align:right;border:0;border-bottom:1px solid #e5edf6}
 .raceScroll th{position:sticky;top:0;background:#e9f1fa;color:#173f6c;z-index:1}
 .raceScroll td:nth-child(2),.raceScroll th:nth-child(2){text-align:left}
 .raceScroll tr.mine td{background:#def6ef;color:#075e51;font-weight:700}
 .raceScroll tr:hover td{background:#f1f7ff}
 .raceDialog footer.raceTop{padding:12px 0 0;background:white;color:#184465;margin:0;text-align:left;position:sticky;bottom:0}
 .raceDialog [role=status]{font-weight:600;color:#0c5262}
 @media(max-width:680px){.raceDialog{padding:11px}.raceScroll{max-height:45vh}.raceDialog .raceTop{gap:6px}.racebox{padding:12px}.raceScroll td:nth-child(2){position:sticky;left:0;background:#f4f8fd}}
 </style>`
 function panel(p,g,shift,base,after,target,margin,rateValue,fn,ppHistory){
 const a=rivals(p,g,shift)
 const targets=[...new Set([5,10,15,20,target])].sort((a,b)=>a-b)
 const rows=lineup(p,g,shift,base,after)
 return css+`<div class="racebox"><div class="raceTop"><div><h3>Cạnh tranh DTI 2026</h3><p>Từ bảng 34 địa phương năm ${p.year} · ${desc(g,shift)}</p></div><button type="button" class="raceGo" onclick="${fn}()">Tùy chỉnh tăng trưởng từng tỉnh</button></div>
 <div class="raceTiles">${targets.map(t=>{
 const min=(a[t-1]?a[t-1].score+1:0)+Math.round(margin*10000)
 const need=Math.max(0,Math.ceil((min-tick(base))*1000/rateValue-1e-8)/100)
 return `<div class="${target===t?'chosen':''}">Top ${t}<strong>${min>10000?'Vượt thang':fmt(min/10000)}</strong>${min>10000?'Không khả thi':'Cần +'+fmt(need,2)+' điểm'}</div>`
 }).join('')}</div>
 ${comparison(ppHistory,p,base,after,target,margin,rateValue)}<details><summary>Thứ hạng mô phỏng 34 địa phương và khoảng cách điểm</summary><p>Ngưỡng trên gồm biên dự phòng. Cột chênh lệch bằng DTI của tỉnh trừ DTI Gia Lai sau phân bổ. Khi bằng điểm, Gia Lai được xếp sau.</p>
 <div class="raceScroll"><table><thead><tr><th>Hạng</th><th>Địa phương</th><th>${p.year}</th>${yrs(p).map(y=>`<th>Tăng ${y}</th>`).join('')}<th>DTI 2026</th><th>Chênh lệch</th></tr></thead><tbody>${rows.map(x=>`<tr class="${x.name===home?'mine':''}"><td>${x.rank}</td><td>${esc(x.name)}</td><td>${fmt(x.raw)}</td>${x.rates.map(v=>`<td>${x.name===home&&!g?.gl?'Theo điểm nền':!g?'—':fmt(v,g.mode==='pct'?2:4)+(g.mode==='pct'?'%':'')}</td>`).join('')}<td>${fmt(x.score/10000)}</td><td>${fmt((x.score-after)/10000)}</td></tr>`).join('')}</tbody></table></div></details></div>`
 }
 function editor(p,packs,old,shift,base,target,apply){
 const dialog=document.createElement('dialog')
 dialog.className='raceDialog'
 const years=yrs(p),cities=p.data.slice().sort((a,b)=>a.name===home?-1:b.name===home?1:a.name.localeCompare(b.name,'vi'))
 dialog.innerHTML=css+`<div class="raceTop"><h2>Tăng trưởng từng địa phương</h2><button type="button" id="rcCancel">Đóng</button></div>
 <p>Điểm gốc ${p.year} theo địa giới 34 tỉnh, thành. Tăng theo % tính lũy kế trên điểm năm trước. Mức DTI là số cộng trực tiếp mỗi năm. Giới hạn kết quả từ 0 đến 1.</p>
 <div class="raceInputs"><select id="rcMode" aria-label="Đơn vị tăng"><option value="pct">Tỷ lệ % mỗi năm</option><option value="delta">Điểm DTI mỗi năm</option></select>
 <input id="rcAll" type="number" step="any" value="0" aria-label="Mức áp dụng chung"><button id="rcFill">Điền đồng loạt</button>${[0,1,3,5,7].map(v=>`<button data-preset="${v}">${v}%</button>`).join('')}<button id="rcHistory">Theo lịch sử</button></div>
 <label><input type="checkbox" id="rcGL" ${old?.gl?'checked':''}> Tính lại điểm nền Gia Lai theo từng năm, trước khi cộng điểm từ kế hoạch</label>
 <p id="rcHint"></p>
 <div class="raceTop"><input type="search" id="rcSearch" placeholder="Tìm tỉnh, thành phố" aria-label="Tìm tỉnh"><span role="status" id="rcPreview"></span></div>
 <div class="raceScroll"><table><thead><tr><th>Hạng nền</th><th>Địa phương</th><th>DTI ${p.year}</th>${years.map(y=>`<th>Mức tăng ${y}</th><th>DTI ${y}</th>`).join('')}</tr></thead><tbody>${cities.map((x,i)=>`<tr class="${i?'':'mine'}"><td></td><td>${esc(x.name)}</td><td>${fmt(x.scores[0])}</td>${years.map(y=>`<td><input type="number" step="any" required aria-label="${esc(x.name)} ${y}" value="${old?rate(old,x.name,y):0}"></td><td></td>`).join('')}</tr>`).join('')}</tbody></table></div>
 <footer class="raceTop"><small>Áp dụng sẽ thay mức cộng cuối kỳ ${fmt(shift)} DTI. Chỉ thay giả định của phương án đang xem.</small><button id="rcApply" class="raceGo">Áp dụng và tính lại</button></footer>`
 document.body.append(dialog)
 const el=k=>dialog.querySelector('#rc'+k),mode=el('Mode'),gl=el('GL'),all=el('All')
 const rows=[...dialog.querySelectorAll('tbody tr')],inputs=rows.map(tr=>[...tr.querySelectorAll('input')])
 let method=old?.method||'flat',historyUsed=method==='history'
 mode.value=old?.mode||'pct'
 function read(){
 return {year:p.year,mode:mode.value,method,gl:gl.checked,rows:cities.map((x,i)=>[x.name,...inputs[i].map(c=>i===0&&!gl.checked?0:c.valueAsNumber)])}
 }
 function preview(){
 const limit=mode.value==='pct'?100:1
 for(const [i,arr] of inputs.entries())for(const c of arr){c.disabled=i===0&&!gl.checked;c.min=-limit;c.max=limit}
 const g=read(),ok=valid(g,p)
 el('Apply').disabled=!ok
 el('Hint').textContent=historyUsed?'Tham khảo tốc độ tăng bình quân kép 2022–2024 của địa phương cùng tên theo địa giới cũ. Không đại diện đầy đủ địa giới mới. Thiếu chuỗi hợp lệ dùng 0%.':`Đơn vị ${labels[g.mode]}. Nhập từ −${limit} đến ${limit}. Điền đồng loạt áp dụng cả các tỉnh đang ẩn bởi bộ lọc.`
 if(!ok){el('Preview').textContent='Cần kiểm tra ô trống hoặc vượt giới hạn.';return}
 const forecast=projected(p,g),anchor=gl.checked?forecast.find(x=>x.name===home).score:tick(base)
 const sorted=lineup(p,g,0,base,anchor)
 for(const [i,tr] of rows.entries()){
 const x=sorted.find(x=>x.name===cities[i].name)
 tr.cells[0].textContent=x.rank
 x.values.forEach((v,j)=>tr.cells[4+j*2].textContent=i===0&&!gl.checked?(j===years.length-1?fmt(base):'—'):fmt(v))
 }
 const r=rivals(p,g)[target-1]
 el('Preview').textContent='Gia Lai chưa cải thiện · '+fmt(anchor/10000)+' · hạng '+sorted.find(x=>x.name===home).rank+'/34'+(r?' · Cần vượt '+r.name:'')
 }
 function fill(type,value,history=false){
 const lim=type==='pct'?100:1
 if(!Number.isFinite(value)||Math.abs(value)>lim)return alert('Kiểm tra mức tăng chung.')
 mode.value=type;method=history?'history':'flat';historyUsed=history
 inputs.forEach((arr,i)=>arr.forEach(c=>c.value=history?historyRate(packs,cities[i].name)??0:value))
 all.value=value;preview()
 }
 mode.onchange=()=>{if(inputs.some(a=>a.some(c=>c.valueAsNumber!==0))&&!confirm('Đổi đơn vị sẽ đưa các mức tăng trong bảng về 0. Tiếp tục?')){mode.value=mode.value==='pct'?'delta':'pct';return}fill(mode.value,0)}
 gl.onchange=preview
 el('Fill').onclick=()=>fill(mode.value,all.valueAsNumber)
 el('History').onclick=()=>fill('pct',0,true)
 dialog.querySelectorAll('[data-preset]').forEach(b=>b.onclick=()=>fill('pct',+b.dataset.preset))
 inputs.flat().forEach(c=>c.oninput=()=>{method='custom';preview()})
 const normalize=s=>s.normalize('NFD').replace(/\p{M}/gu,'').toLowerCase().replaceAll('đ','d')
 el('Search').oninput=e=>rows.forEach((tr,i)=>tr.hidden=!normalize(cities[i].name).includes(normalize(e.target.value.trim())))
 el('Cancel').onclick=()=>dialog.close()
 el('Apply').onclick=()=>{
 const g=read();if(!valid(g,p))return
 const next=gl.checked?projected(p,g).find(x=>x.name===home).score/10000:base
 dialog.close();apply(g,next)
 }
 dialog.onclose=()=>dialog.remove()
 preview();dialog.showModal()
 }
 return {valid,projected,rivals,desc,editor,panel,sheet,historyRate}
})()

const DTI25=(()=>{
 const final={"1.1": 10, "1.2": 10, "1.3": 10, "1.4": 10, "1.5": 10, "2.1": 10, "2.2": 10, "2.3": 10, "2.4": 10, "3.1": 30, "3.2": 30, "3.3": 30, "3.4": 0, "3.5": 30, "3.6": 30, "3.7": 20, "4.1": 10, "4.2": 30, "4.3": 0, "4.4": 20, "4.5": 0, "4.6": 8, "5.1": 20, "5.2": 2.63, "5.3": 10, "5.4": 10, "5.5": 10, "5.6": 10, "5.7": 10, "5.8": 10, "6.1": 0, "6.2": 20, "6.3": 16.25, "6.4": 0, "6.5": 20, "6.6": 13.48, "6.7": 10, "6.8": 9.7, "6.9": 29.4, "7.1": 18.43, "7.2": 12.6, "7.3": 20, "7.4": 20, "7.5": 8.76, "8.1": 44.41, "8.2": 19.17, "8.3": 27.99}
 function legacy(x,key){
  return x?.[key]===.6129&&x.target===20&&x.rate===100&&x.margin===0&&x.shift===0&&x.growth==null
 }
 const total=Object.values(final).reduce((a,v)=>a+Math.round(v*100),0)
 const anchor=Math.round(total/10)/10000
 const trend=Math.round((.7681/.7005-1)*10000)/100
 function growth(p){
  return {mode:'pct',method:'flat',gl:false,year:p.year,rows:p.data.map(x=>[x.name,...(p.year===2024?[trend]:[]),x.name==='Gia Lai'?0:trend])}
 }
 function panel(p){
  const x=p.data.find(x=>x.name==='Gia Lai')
  const ahead=p.data.filter(r=>r.scores[0]>x.scores[0]).sort((a,b)=>a.scores[0]-b.scores[0])[0]
  const n=v=>v.toFixed(4).replace('.',',')
  const avg=p.data.reduce((a,b)=>a+b.scores[0],0)/p.data.length
  return `<section class="card"><h2>DTI 2025 · Gia Lai ${x.rank[0]}/34 theo bảng đối chiếu</h2>
  <p>Điểm chốt 47 mã <b>700,82 / 1.000</b> · DTI <b>${n(x.scores[0])}</b> · Trung bình cấp tỉnh <b>${n(avg)}</b>. ${ahead?'Gia Lai cách '+ahead.name+' '+n(ahead.scores[0]-x.scores[0])+' điểm DTI.':''}</p>
  <p>${p.metrics.map((m,j)=>j&&j>=p.metrics.length-3?m+' <b>'+n(x.scores[j])+'</b> ('+x.rank[j]+'/34)':'').filter(Boolean).join(' · ')}</p>
  <small>Bảng 3 trụ cột tính vị trí theo điểm giảm dần, đồng điểm cùng vị trí. Dự báo 2026 dùng điểm 2025 của đủ 34 địa phương, mức tăng mặc định của 33 đối thủ là ${trend.toFixed(2).replace('.',',')}%. Thứ hạng mô phỏng phụ thuộc vào giả định.</small></section>`
 }
 return {final,anchor,growth,panel,trend,legacy}
})()


// Shared navigation and dashboard controls
const Desk=(()=>{
 const el=id=>document.getElementById(id)
 const paths={
  menu:'M3 5h18M3 12h18M3 19h18',search:'M18 10a8 8 0 1 1-16 0 8 8 0 0 1 16 0M16 16l6 6',
  chart:'M3 3v18h18M8 16V9m5 7V4m5 12v-5',layers:'M2 7l10-5 10 5-10 5zM2 12l10 5 10-5M2 17l10 5 10-5',
  globe:'M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0M2 12h20M12 2q-9 10 0 20 9-10 0-20',
  goal:'M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0M17 12a5 5 0 1 1-10 0 5 5 0 0 1 10 0M12 11v2',
  list:'M9 5h12M9 12h12M9 19h12M2 5l1 1 3-3M2 12l1 1 3-3M2 19l1 1 3-3',
  star:'M10 4q0 8 8 8-8 0-8 9 0-9-8-9 8 0 8-8M19 2v6m-3-3h6M19 16v5m-2.5-2.5h5',
  trend:'M2 18l7-8 4 4 8-10M14 4h7v7',
  screen:'M3 9V3h6m6 0h6v6m0 6v6h-6m-6 0H3v-6',save:'M12 2v13m-5-5 5 5 5-5M3 15v6h18v-6',
  moon:'M20 15A9 9 0 0 1 9 3a9.5 9.5 0 1 0 11 12Z',user:'M17 7a5 5 0 1 1-10 0 5 5 0 0 1 10 0M3 22a9 8 0 0 1 18 0',
  help:'M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0M9 9a3 3 0 1 1 4 3q-1 .5-1 2M12 17v.2',
  warn:'M12 2 1 21h22zM12 9v5m0 3v.2',tick:'M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0M7 12l3 3 7-7',
  down:'M6 9l6 6 6-6',calendar:'M3 5h18v16H3zM3 10h18M8 2v6m8-6v6',exit:'M14 3h7v18h-7M2 12h14m-5-5 5 5-5 5',
  print:'M6 8V2h12v6M6 17H2V8h20v9h-4M6 14h12v8H6z'
 }
 const icon=k=>`<svg aria-hidden="true" viewBox="0 0 24 24"><path d="${paths[k]||paths.chart}"/></svg>`
 const btn=(label,click,k,c='')=>`<button type="button" title="${label}" aria-label="${label}" class="${c}" onclick="${click}">${icon(k)}${c.includes('dxIcon')?'':label}</button>`
 const read=k=>{try{return localStorage.getItem('dti.ui.'+k)}catch{}}
 const save=(k,v)=>{try{localStorage.setItem('dti.ui.'+k,v)}catch{}}
 const mini=()=>matchMedia('(max-width:980px)').matches
 function toggle(){
  if(mini())document.body.classList.toggle('dxOpen')
  else save('fold',document.body.classList.toggle('dxFold')?'1':'0')
 }
 function night(){save('dark',document.body.classList.toggle('dxNight')?'1':'0')}
 function search(){
  document.body.classList.remove('dxFold');document.body.classList.add('dxOpen')
  el('dxFind').focus();el('dxFind').select()
 }
 function filter(v){
  const norm=s=>s.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replaceAll('đ','d')
  const q=norm(v.trim())
  let n=0
  for(const box of document.querySelectorAll('.dxLinks')){
   const head=box.previousElementSibling,all=norm(head.textContent).includes(q)
   let found=false
   for(const link of box.children){
    link.hidden=!all&&!norm(link.textContent).includes(q)
    if(!link.hidden){found=true;n++}
   }
   box.hidden=head.hidden=!found
   box.classList.toggle('dxShut',!q&&!head.classList.contains('active'));head.setAttribute('aria-expanded',String(!box.classList.contains('dxShut')))
  }
  el('dxEmpty').hidden=!!n
 }
 function close(){document.body.classList.remove('dxOpen');if(el('dxFind')){el('dxFind').value='';filter('')}}
 function present(){
  if(!document.fullscreenEnabled)return window.print()
  if(document.fullscreenElement)document.exitFullscreen()
  else document.documentElement.requestFullscreen().catch(()=>window.print())
 }
 function help(){
  el('dxHelp').showModal()
 }
 function reset(){
  for(const k of ['dxBar','dxMask','dxHelp','dxBrand'])el(k)?.remove()
  document.body.classList.remove('dxApp','dxOpen','dxFold','dxNight')
 }
 function mount(nav,groups,who,role,actions,here){
  if(!el('dxBar')){
   document.body.classList.add('dxApp')
   document.body.classList.toggle('dxFold',read('fold')==='1')
   document.body.classList.toggle('dxNight',read('dark')==='1')
   nav.parentElement.classList.add('dxSide')
   nav.insertAdjacentHTML('beforebegin',`<div id="dxBrand"><div class="dxLogo"><i></i><i></i><i></i></div><div>Chỉ số DTI<small>Tỉnh Gia Lai</small></div></div>`)
   el('dxBrand').insertAdjacentHTML('beforeend',`<label>${icon('search')}<input id="dxFind" type="search" placeholder="Tìm chức năng..." aria-label="Tìm chức năng" oninput="Desk.filter(this.value)"></label><small hidden id="dxEmpty">Không có chức năng phù hợp</small>`)
   document.body.insertAdjacentHTML('beforeend',`<div id="dxMask" onclick="Desk.close()"></div><div id="dxBar"></div><dialog id="dxHelp"><button style="float:right" onclick="this.parentNode.close()">Đóng</button><h2>Hướng dẫn nhanh</h2><p><b>Ctrl + K</b> tìm chức năng theo tên, có thể gõ không dấu.</p><p><b>Ctrl + B</b> ẩn hoặc hiện menu. Dùng Esc để thoát trình chiếu.</p><p>Chọn Quản lý chỉ số để mở dữ liệu. Tại Phân tích và dự báo, chọn mục tiêu và kiểm tra giả định trước khi lập kế hoạch.</p><p>Các mục hiển thị tùy quyền của tài khoản. Điểm dự báo chỉ dùng để mô phỏng.</p></dialog>`)
   el('dxFind').onkeydown=e=>{if(e.key==='Enter')nav.querySelector('.dxLinks a:not([hidden])')?.click()}
  }
  const heads=[...nav.querySelectorAll(':scope>button')]
  heads.forEach((h,j)=>{
   h.querySelector('svg')?.remove()
   const group=groups[j]||[]
   const box=document.createElement('div');box.className='dxLinks'
   group.forEach(([label,action,k,active])=>{
    const a=document.createElement('a');a.href='#';a.innerHTML=icon(k);a.append(label)
    if(active)a.setAttribute('aria-current','page')
    a.onclick=e=>{e.preventDefault();close();action()}
    box.append(a)
   })
   h.after(box)
   h.insertAdjacentHTML('beforeend',icon('down'))
   h.querySelector('svg').onclick=e=>{e.stopPropagation();const show=box.classList.contains('dxShut')
    for(const g of nav.querySelectorAll('.dxLinks')){
     const opened=g===box&&show
     g.classList.toggle('dxShut',!opened)
     g.previousElementSibling.setAttribute('aria-expanded',String(opened))
    }
   }
   h.insertAdjacentHTML('afterbegin',icon(['chart','layers','trend','goal','list'][j]))
   h.addEventListener('click',close)
  })
  filter(el('dxFind').value)
  el('dxBar').innerHTML=`${btn('Ẩn hiện menu','Desk.toggle()','menu','dxIcon dxPlain')}<div class="dxTitle">HỆ THỐNG THÔNG TIN DTI <b>GIA LAI</b><small></small></div><span class="dxYear">Năm 2026</span><button class="dxQuick" onclick="Desk.search()">${icon('search')}<span>Tìm nhanh...</span><kbd>Ctrl K</kbd></button>${btn('Sáng / tối','Desk.night()','moon','dxIcon')}${btn('Hướng dẫn','Desk.help()','help','dxIcon')}<button class="dxWho" onclick="${actions[0]}"><i></i><span><strong></strong><small></small></span></button>${actions[1]?btn('Đăng xuất',actions[1],'exit','dxIcon dxPlain'):''}`
  for(const [sel,val] of [['.dxTitle small',here],['.dxWho i',who[0]],['.dxWho strong',who],['.dxWho small',role]])el('dxBar').querySelector(sel).textContent=val
 }
 document.addEventListener('keydown',e=>{
  if(!el('dxBar')||document.querySelector('dialog[open]'))return
  if(e.key==='Escape')close()
  if(e.ctrlKey&&['k','b'].includes(e.key.toLowerCase())){e.preventDefault();e.key.toLowerCase()==='k'?search():toggle()}
 })
 function head(title,period,status,selector,tools){
  return `<div class="dxPaper dxHead"><div><div><h1>${title}</h1><b>${period}</b> <span class="dxBadge">${icon('tick')}${status}</span></div><div class="dxSelector">${icon('calendar')}${selector}</div></div><div class="dxTools">${btn('Trình chiếu','Desk.present()','screen')}${btn('In / PDF','window.print()','print','dxSea')}<span></span>${tools}</div></div>`
 }
 const tasks=(name,a)=>`<div class="dxPaper dxTasks"><b>${icon('warn')}${name}</b>${a.map(([v,l,c,k])=>`<button onclick="${c}">${icon(k)}<strong>${v}</strong>${l}</button>`).join('')}</div>`
 const cards=(a,title='Tổng quan nhanh')=>`<details class="dxPaper dxPanel" open><summary>${icon('star')}${title}${icon('down')}</summary><div class="dxCards">${a.map(([l,v,n,p,c,fn])=>`${fn?`<button onclick="${fn}"`:'<div class="dxMetric"'} style="--accent:${c}"><span>${l}</span><strong>${v}</strong><div><i style="width:${Math.min(100,Math.max(0,p||0))}%"></i></div><small>${n}</small></${fn?"button":"div"}>`).join('')}</div></details>`
 return {mount,reset,close,filter,night,toggle,search,present,help,head,tasks,cards,btn,icon}
})()
