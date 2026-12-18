const $=id=>document.getElementById(id),items=db.items,byId=Object.fromEntries(items.map(a=>[a.id,a])),
esc=s=>String(s??'—').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;'),
fmt=x=>x==null?'—':x.toLocaleString('en-US',{maximumFractionDigits:3}),
month=s=>+s.slice(0,4)*12+Number(s.slice(5,7))-1,
days=(a,b)=>(Date.parse(b)-Date.parse(a))/86400000,
tier={Score:'Score as of',Release:'Dated print',Calendar:'Calendar only',Unverified:'Date unverified',Daily:'Daily observation'};
const special=new Set(['world_sales_ntm','world_eps_ntm','world_ebitda_ntm','CPILFESL']);
function contiguous(a,u,v){
 const gap=days(u,v);
 if(a.freq==='Monthly')return month(v)-month(u)===1;
 if(a.freq==='Quarterly')return month(v)-month(u)===3;
 if(a.freq==='Biweekly')return gap>=12&&gap<=16;
 if(a.freq==='Weekly')return gap>=5&&gap<=9;
 return gap>0&&gap<=(a.id==='TSAT'?1:7)
}
function transform(a,n){
 const base=special.has(a.id)?(a.id==='CPILFESL'?1:21):0;
 let raw=[],sums=[0];
 return a.values.map(([ref,pub,level],i)=>{
  const broken=i>0&&!contiguous(a,a.values[i-1][0],ref);
  if(broken){raw=[];sums=[0]}
  const prev=raw[raw.length-base];raw.push(level);
  const value=base?(prev>0?100*(level/prev-1):null):level;
  if(value!==null)sums.push(sums.at(-1)+value);
  const k=sums.length-1;
  function block(lag){const j=k-lag*n;return j>=n?(sums[j]-sums[j-n])/n:null}
  const mean=block(0),prior=block(1),older=block(2);
  const change=k>n?value-(sums[k-n]-sums[k-n-1]):null;
  const trend=prior===null?null:mean-prior;
  const acc=(a.rate||base)?trend:older===null?null:trend-prior+older;
  return {ref,pub,level,growth:base?value:null,mean,change,trend,acc,broken}
 })
}
// Both HTML pages use the same quarter-end sampling and ranking logic.
const isNum=Number.isFinite;
const names={eps:'S&P 500 forward EPS change',pe:'S&P 500 forward P/E change',gdp:'US real GDP growth · advance',lei:'US LEI growth · first prints',spx:'S&P 500 price return'};
const fixed=name=>name==='lei'||name==='gdp';
const avg=x=>x.length?x.reduce((s,y)=>s+y,0)/x.length:null;
const pct=x=>isNum(x)?x.toFixed(2)+'%':'—';
const show=x=>isNum(x)?x.toFixed(2):'—';
const percentile=(arr,q)=>{
 if(!arr.length)return null;
 const a=[...arr].sort((x,y)=>x-y),p=q*(a.length-1),k=Math.floor(p);
 return a[k]+(p-k)*(a[Math.ceil(p)]-a[k]);
};
function ranks(x){
 const order=x.map((v,i)=>i).sort((i,j)=>x[i]-x[j]),r=[];
 for(let i=0,j;i<x.length;i=j){
  j=i+1;while(j<x.length&&x[order[i]]===x[order[j]])j++;
  for(let m=i;m<j;m++)r[order[m]]=(i+j+1)/2;
 }
 return r;
}
function corr(rows,rank=true,key='x'){
 if(rows.length<12)return null;
 const get=k=>rank?ranks(rows.map(d=>d[k])):rows.map(d=>d[k]);
 const a=get(key),b=get('y'),u=avg(a),v=avg(b);
 let xy=0,xx=0,yy=0;
 for(let i=0;i<rows.length;i++){
  xy+=(a[i]-u)*(b[i]-v);xx+=(a[i]-u)**2;yy+=(b[i]-v)**2;
 }
 return xx&&yy?xy/Math.sqrt(xx*yy):null;
}
// Remove rounding noise before ranking ties in reported economic rates.
const tidy=v=>isNum(v)?Number(v.toFixed(9)):null;
function asOfQuarters(a,history,mode){
 const maxAge=a.cat==='Score'?0:({Monthly:45,Weekly:14,Quarterly:110})[a.freq]||7;
 const points=history.map(r=>({...r,date:r.pub||r.ref})).sort((a,b)=>a.date.localeCompare(b.date)||a.ref.localeCompare(b.ref));
 let i=-1,rows=[];
 for(const [date,targets] of db.outcomes){
  while(i+1<points.length&&points[i+1].date<=date)i++;
  if(i<0||days(points[i].date,date)>maxAge)continue;
  const p=points[i];
  rows.push({date,targets,ref:p.ref,asOf:p.date,x:tidy(p[mode]),level:tidy(p.level),acc:tidy(p.acc)});
 }
 return rows;
}

const signalLabel=idea=>{
 const unit={Monthly:'month',Weekly:'week',Daily:'observation',Quarterly:'quarter'}[byId[idea.id]?.freq]||'observation';
 const mode={level:'Latest reading',growth:'21-observation growth',mean:'mean',acc:'acceleration',change:'change',trend:'trend'}[idea.mode];
 return idea.size?idea.size+'-'+unit+' '+mode:mode;
};
const horizonLabel=(name,h)=>names[name]+(name==='gdp'?' · next quarter, annualized %':' · next '+h+'M %');
const originLabel=d=>d.slice(0,4)+' Q'+(+d.slice(5,7)/3);
const signed=x=>isNum(x)?(x>0?'+':'')+x.toFixed(2):'—';
const gainText=x=>isNum(x)?(x>0?'+':'')+(100*x).toFixed(1)+'%':'—';
const inShock=(date,h)=>month(date)+h>=month('2020-01')&&month(date)+1<=month('2021-12');
function describePairs(rows){
 const r=corr(rows);
 if(!isNum(r))return 'Insufficient variation or fewer than 12 paired quarters.';
 const direction=r>0?'higher':'lower';
 return Math.abs(r)<.15?'There was little consistent rank relationship.':'Higher signal readings tended to precede '+direction+' outcomes.';
}
