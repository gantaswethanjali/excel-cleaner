// Known-answer test: make a correct table, spoil it at random, clean it, compare every cell with the truth.
const {api,XLSX}=require('./load.js');let seed=+process.argv[2]||1;const R=n=>(seed=(seed*48271)%2147483647)%n,P=a=>a[R(a.length)],chance=p=>R(1000)<p*1000;
const first=['Asha','Ravi','Meera','John','Fatima','Omar','Lucy','Chen','Priya','Tom'],last=['Rao','Khan','Smith','Patel','Garcia','Wong','Iyer','Jones'];const D=(a,b)=>a+R(b-a);
const dom={
 hr:{'Employee ID':['code','EMP'],'Full Name':['name'],'Department':['cat',['Human Resources','Finance','Sales','Engineering']],'Join Date':['date'],'Annual Salary':['money',300000,2500000],'Full Time':['flag'],'Work Email':['mail']},
 hospital:{'Patient No':['code','PT'],'Patient Name':['name'],'Ward':['cat',['Cardiology','General Medicine','Maternity','Emergency']],'Admission Date':['date'],'Age':['int',1,95],'Weight':['dec',30,120],'Blood Group':['fixed',['A+','A-','B+','O-','AB+','O+']],'Insured':['flag']},
 school:{'Roll No':['code','ST'],'Student':['name'],'Class':['cat',['Grade Nine','Grade Ten','Grade Eleven']],'Maths Marks':['int',0,100],'Science Marks':['int',0,100],'Exam Date':['date'],'Fees Paid':['money',5000,90000]},
 stock:{'SKU':['code','SKU'],'Item Name':['cat',['Steel Bolt','Copper Wire','Plastic Pipe','Rubber Seal','Glass Panel']],'Warehouse':['cat',['North Store','South Store','Central Depot']],'Stock Qty':['int',1,900],'Unit Cost':['money',5,4000],'Last Checked':['date'],'Size':['fixed',['S','M','L','XL']]},
 bank:{'Txn Ref':['code','TXN'],'Branch':['cat',['Main Street','Harbour Road','Airport']],'Posting Date':['date'],'Debit Amount':['money',10,90000],'Currency':['fixed',['GBP','INR','USD']],'Remarks':['note']}};
const pad=(n,k)=>String(n).padStart(k,'0'),MO='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ');
function make(t,i){switch(t[0]){case'code':return t[1]+'-'+(1001+i);case'name':return P(first)+' '+P(last);case'cat':case'fixed':return P(t[1]);case'date':return D(43900,46300);case'money':return D(t[1]*100,t[2]*100)/100;case'int':return D(t[1],t[2]);case'dec':return D(t[1]*10,t[2]*10)/10;case'flag':return P(['Yes','No']);case'mail':return P(first).toLowerCase()+R(99)+'@firm.com';case'note':return P(['Paid by card at the counter','Refund agreed with manager','Monthly standing order','C# course fee','AT&T bill'])}}
const NUL=[null,'','   ','NULL','N/A','unknown','-'];
function spoil(v,t,p){if(chance(p*.4)&&t[0]!=='code')return[P(NUL),null];const sp=s=>chance(p)?P([' ','  ','\u00a0','\t'])+s+P(['',' ','\u00a0']):s;
 switch(t[0]){case'code':{let s=v;if(chance(p*.4))s=s.toLowerCase();if(chance(p*.3))s=s.replace('-','');return[sp(s),v]}
 case'name':case'cat':{let s=v;if(chance(p*.4))s=P([s.toUpperCase(),s.toLowerCase()]);if(chance(p*.3))s=s.replace(' ','  ');return[sp(s),v]}
 case'date':{const d=new Date((v-25569)*864e5),y=d.getUTCFullYear(),m=d.getUTCMonth()+1,q=d.getUTCDate();return chance(p)?[P([`${pad(q,2)}/${pad(m,2)}/${y}`,`${y}-${pad(m,2)}-${pad(q,2)}`,`${q} ${MO[m-1]} ${y}`,`${pad(q,2)}-${MO[m-1]}-${y}`,`${y}/${pad(m,2)}/${pad(q,2)}`]),v]:[v,v]}
 case'money':return chance(p)?[P([x=>'₹'+x.toLocaleString('en-IN'),x=>x.toLocaleString('en-GB'),x=>' '+x+' ',x=>'INR '+x,x=>x.toFixed(2)+'/-',x=>'Rs. '+x])(v),v]:[v,v];
 case'int':case'dec':return chance(p)?[sp(String(v)),v]:[v,v];
 case'flag':return[chance(p)?P(v==='Yes'?['Y','yes','1','TRUE','YES']:['N','no','0','FALSE','NO']):v,v];
 case'mail':return[sp(chance(p*.3)?v.toUpperCase():v),v];default:return[sp(v),v]}}
let tot=0,wrong=0,types={},ex=[];
for(let run=0;run<60;run++)for(const[dn,d]of Object.entries(dom)){const h=Object.keys(d),p=[.1,.25,.45][run%3],n=40+R(120),T=[],B=[];for(let i=0;i<n;i++){const a=[],b=[];for(const k of h){const v=make(d[k],i),[x,y]=spoil(v,d[k],p);a.push(y);b.push(x)}T.push(a);B.push(b)}
 const ws=XLSX.utils.aoa_to_sheet([h,...B]);h.forEach((k,c)=>{if(d[k][0]==='date')for(let r=1;r<=n;r++){const x=ws[XLSX.utils.encode_cell({r,c})];if(x&&x.t==='n')x.z='dd/mm/yyyy'}});
 const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'S');const s=api.openFile(XLSX,new Uint8Array(XLSX.write(wb,{type:'array',bookType:'xlsx'})),'a.xlsx')[0];const r=api.cleanSheet(s);
 if(r.keep.length!==n){ex.push([dn,'rows',n,r.keep.length,JSON.stringify(r.range),JSON.stringify(r.removed.slice(0,2))])}
 r.keep.forEach(q=>h.forEach((k,c)=>{const cc=r.heads.indexOf(k),x=r.G[q][cc],want=T[q-1][c],got=!x||x.gap?null:x.v;tot++;const ok=want===null?got===null:typeof want==='number'?typeof got==='number'&&Math.abs(got-want)<.001:got===want;if(!ok){wrong++;const z=dn+'.'+k;types[z]=(types[z]||0)+1;if(ex.length<60&&(types[z]<4))ex.push([z,'p'+p,'was',B[q-1][c],'want',want,'got',got])}}))}
console.log('cells',tot,'wrong',wrong,(100-100*wrong/tot).toFixed(3)+'% right',types);ex.slice(0,30).forEach(e=>console.log(JSON.stringify(e)));

if(wrong>tot*.0001||ex.some(e=>e[1]==='rows'))process.exit(1);
