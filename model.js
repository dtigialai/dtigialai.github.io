'use strict'
const DTIData=(()=>{
 const scoreNames=['DTI tổng thể','Nhận thức số','Thể chế số','Hạ tầng số','Nhân lực số','An toàn thông tin','Chính quyền số','Kinh tế số','Xã hội số']
 const fields={national:['Năm','Phạm vi','Địa phương',...scoreNames,...scoreNames.map(n=>'Hạng '+n)],frame:['Phiên bản','Mã','Chỉ số','Tối đa','Trọng số','Công thức'],self:['Năm','Phiên bản','Mã','Điểm','Số minh chứng'],units:['Mã đơn vị','Đơn vị'],periods:['Năm','Kỳ','Phiên bản','Hạn']}
 const keys={national:3,frame:2,self:3,units:1,periods:2}
 const key=(t,x)=>JSON.stringify(x.slice(0,keys[t]))
 const str=x=>typeof x==='string'&&x.trim()===x&&x.length>0&&x.length<=1000&&!/[\x00-\x1f<>]/.test(x)
 const num=(x,m)=>Number.isFinite(x)&&x>=0&&x<=m
 const year=x=>Number.isInteger(x)&&x>=2000&&x<=2100
 const orig=(packs,items,base)=>({format:'dti-1',national:packs.flatMap(p=>p.data.map(v=>[p.year,p.data.length,v.name,...v.scores,...(v.rank??Array(9).fill(null))])),frame:items.map(i=>['DTI-2025',i.id,i.name,i.max,1,'Điểm trực tiếp']),self:Object.entries(base).map(([id,[score,count]])=>[2025,'DTI-2025',id,score,count]),units:[...new Set(items.map(i=>i.lead))].map((n,i)=>['DV'+(i+1),n]),periods:[]})
 function check(d,seed,release=false){
 const must=(x,msg)=>{if(!x)throw Error(msg)}
 must(d?.format==='dti-1'&&Object.keys(d).length===6,'Sai cấu trúc gói dữ liệu.')
 for(const t in fields){
 must(Array.isArray(d[t])&&d[t].length<=5000,'Thiếu bảng '+t)
 const seen=new Set()
 d[t].forEach((x,i)=>{
 if(t==='national'&&Array.isArray(x)&&x[0]>=2025&&x.length===12)x.push(...Array(9).fill(null))
 if(t==='national'&&Array.isArray(x)&&x[0]>=2025&&x.length===7)x.splice(4,0,...Array(5).fill(null)),x.push(...Array(9).fill(null))
 const note=t+' · dòng '+(i+1)
 must(Array.isArray(x)&&x.length===fields[t].length,note+' sai số cột')
 const id=key(t,x);must(!seen.has(id),note+' trùng khóa '+id);seen.add(id)
 const [a,b,c,e,f,g]=x
 if(t==='national')must(year(a)&&(a>=2025?b===34:seed.national.some(y=>y[0]===a&&y[1]===b))&&seed.national.some(y=>y[1]===b&&y[2]===c)&&(x.slice(3,12).every(n=>num(n,1))||a>=2025&&[3,9,10,11].every(i=>num(x[i],1))&&[4,5,6,7,8].every(i=>x[i]===null&&x[i+9]===null))&&x.slice(12).every(n=>a>=2025&&n===null||Number.isInteger(n)&&n>0&&n<=b),note+' kiểm tra năm, tên tỉnh, điểm 0–1 và hạng.')
 if(t==='frame')must(str(a)&&str(b)&&str(c)&&num(e,10000)&&e>0&&num(f,10000)&&f>0&&['Điểm trực tiếp','Tỷ lệ %','Đạt / chưa đạt'].includes(g),note+' kiểm tra tên, điểm, trọng số và công thức.')
 if(t==='self'){const r=d.frame.find(v=>v[0]===b&&v[1]===c);must(year(a)&&r&&num(e,r[5]==='Tỷ lệ %'?100:r[5]==='Đạt / chưa đạt'?1:r[3])&&(r[5]!=='Đạt / chưa đạt'||Number.isInteger(e))&&Number.isInteger(f)&&num(f,100000),note+' sai mã hoặc vượt giới hạn.')}
 if(t==='units')must(str(a)&&str(b),note+' thiếu mã hoặc tên.')
 if(t==='periods')must(year(a)&&str(b)&&d.frame.some(v=>v[0]===c)&&/^\d{4}-\d\d-\d\d$/.test(e)&&Number.isFinite(Date.parse(e))&&new Date(e).toISOString().startsWith(e),note+' kiểm tra kỳ, phiên bản và ngày hạn.')
 })
 }
 for(const x of seed.frame)must(d.frame.some(y=>x.every((v,i)=>v===y[i])),'Khung gốc được bảo vệ. Hãy nhân bản để sửa.')
 must(d.frame.filter(x=>x[0]==='DTI-2025').length===seed.frame.length,'Không thêm mã vào khung gốc.')
 const shapes=new Map()
 for(const x of d.national){
  const k=x[0]+'/'+x[1],short=x[4]===null
  must(!shapes.has(k)||shapes.get(k)===short,'Không trộn bảng 3 trụ cột với bảng 8 nhóm cùng kỳ.')
  shapes.set(k,short)
 }
 if(release){
 for(const pair of new Set([...seed.national,...d.national].map(x=>x[0]+','+x[1]))){const [yr,n]=pair.split(',').map(Number);must(d.national.filter(x=>x[0]===yr&&x[1]===n).length===n,'Chưa đủ '+n+' địa phương năm '+yr)}
 must(seed.self.every(x=>d.self.some(y=>key('self',x)===key('self',y))),'Thiếu điểm gốc năm 2025.')
 }
 return d
 }
 function scores(d){return Object.fromEntries(d.self.filter(x=>x[0]===2025&&x[1]==='DTI-2025').map(x=>[x[2],x.slice(3)]))}
 function series(d,meta){
 const list=[]
 for(const [year,n,name,...v] of d.national){
 let p=list.find(x=>x.year===year&&x.scope===n)
 if(!p){p={year,scope:n,label:year+' · '+n+' tỉnh, thành',metrics:meta[0].metrics,data:[]};list.push(p)}
 const row=p.data.length+4
 if(v[1]===null){
  p.three=true;p.metrics=[scoreNames[0],...scoreNames.slice(6)];p.file='Trung tâm dữ liệu · '+year
  p.data.push({name,scores:[v[0],...v.slice(6,9)],row,rankRow:row})
 }else p.data.push({name,scores:v.slice(0,9),rank:v.slice(9).map(n=>n??"—"),row,rankRow:row})
 }
 for(const p of list)if(p.three)for(const x of p.data)x.rank=x.scores.map((v,j)=>1+p.data.filter(y=>y.scores[j]>v).length)
 return list.sort((a,b)=>a.year-b.year||b.scope-a.scope)
 }
 function shortTable(table,seed,clean){
  const find=(h,...names)=>h.findIndex(v=>names.includes(v))
  const start=table.findIndex(r=>{const h=Array.from(r,clean);return h.includes('chinhquyenso')&&h.includes('kinhteso')&&h.includes('xahoiso')&&find(h,'nhanthucso','thecheso','hatangso','nhanlucso','antoanthongtin')<0})
  if(start<0)return null
  const h=Array.from(table[start],clean),year=h.indexOf('nam'),scope=h.indexOf('phamvi')
  const col=h.findIndex(x=>/^dti(20[0-9]{2}|tongthe)?$/.test(x)),city=find(h,'diaphuong','tinh','tinhthanhpho','tinhthanhphotructhuoctw','tinhthanhphotructhuoctrunguong')
  const ix=[col,...['chinhquyenso','kinhteso','xahoiso'].map(k=>h.indexOf(k))]
  if(city<0||col<0||new Set(h.filter(Boolean)).size!==h.filter(Boolean).length)throw Error('Kiểm tra tiêu đề địa phương, DTI và 3 trụ cột.')
  const y=Number(h[col].slice(3)),norm=n=>clean(n).replace(/^(thanhpho|tp|tinh)/,'')
  const cities=new Map(seed.national.filter(x=>x[1]===34).map(x=>[norm(x[2]),x[2]]))
  const out=table.slice(start+1).filter(r=>r.some(v=>String(v??'').trim())).map((r,i)=>{
   const name=cities.get(norm(r[city])),yr=year<0?y:Number(r[year])
   const vals=ix.map(k=>{const v=String(r[k]??'').trim().replace(',','.');return /^(?:0|1)?[.][0-9]+$|^[01]$/.test(v)?Number(v):NaN})
   if(!name||!Number.isInteger(yr)||yr<2025||y&&yr!==y||scope>=0&&Number(r[scope])!==34||!vals.every(v=>num(v,1)))throw Error('Kiểm tra năm, địa phương và 4 điểm tại dòng '+(start+i+2))
   return [yr,34,name,vals[0],...Array(5).fill(null),...vals.slice(1),...Array(9).fill(null)]
  })
  if(!out.length)throw Error('Thiếu các dòng điểm.')
  return out
 }
 return {fields,key,orig,check,series,scores,shortTable}
})()
if(typeof module!=='undefined')module.exports=DTIData
