function sampleFor(raw,name){
 const h=fixed(name)?3:+$('horizon').value;
 const field=fixed(name)?name:name+h;
 const sample=$('sample').value;
 if((name==='gdp'&&selected.id==='gdp_advance')||(name==='lei'&&selected.id==='LEImom'))return [];
 return raw.filter(r=>{
  if(r.date<$('window').value||!isNum(r.targets[field]))return false;
  if(sample==='test'&&r.date<'2017-01-01')return false;
  if(sample==='fit'&&(r.date<'2006-12-31'||r.date>'2016-12-31'))return false;
  if($('shock').value&&inShock(r.date,h))return false;
  return true;
 }).map(r=>({...r,y:r.targets[field]}));
}
function consecutive(a,b){return month(b.date)-month(a.date)===3}
function episodes(group){
 return group.filter((d,i)=>!i||!consecutive(group[i-1],d)).length;
}
function omitOne(group,middle){
 if(!isNum(middle))return '—';
 const runs=[];
 group.forEach((d,i)=>{
  if(!i||!consecutive(group[i-1],d))runs.push([]);
  runs.at(-1).push(d.y);
 });
 if(runs.length<2)return '—';
 const gaps=runs.map((_,i)=>avg(runs.filter((_,j)=>i!==j).flat())-middle);
 return show(Math.min(...gaps))+' to '+show(Math.max(...gaps))+' pp';
}
const swatches=['#326797','#8c9fab','#bd572d'];
let paired=[];
function updateResearch(){
 const name=$('outcome').value;
 const fixedTerm=fixed(name);
 if(fixedTerm)$('horizon').value='3';
 $('horizon').disabled=fixedTerm;
 const h=+$('horizon').value;
 const outcome=horizonLabel(name,h);
 $('square').textContent='Selected signal at quarter end → '+outcome;
 $('statsStatus').textContent=(h>3?'Overlapping horizons share outcomes and reduce the effective sample. ':'')+'Chart window and transform apply here. The top overlay is historical.'+(name==='spx'?' Price returns exclude dividends.':'');
 const eligible=selected.cat==='Score'||selected.cat==='Daily'||(selected.cat==='Release'&&$('basis').value==='release');
 $('labWarning').hidden=eligible;
 $('labBody').hidden=!eligible;
 $('downloadPairs').disabled=true;
 paired=[];
 if(!eligible){
  $('labWarning').textContent=selected.cat==='Release'?'Choose Actual release to test forward relationships. Period dates can precede publication.':'Chart only. No verified publication history for this series. Forward tests are disabled.';
  return;
 }
 const raw=asOfQuarters(selected,full,view);
 const comparisons={};
 $('cross').innerHTML=Object.keys(names).map(key=>{
  const sample=sampleFor(raw,key);
  const r=sample.filter(d=>isNum(d.x)),both=sample.filter(d=>isNum(d.level)&&isNum(d.acc));
  comparisons[key]=r;
  return '<tr class="'+(key===name?'chosen':'')+'"><td><button class="targetBtn" data-y="'+key+'">'+names[key]+' · '+(fixed(key)?'3':h)+'M</button></td>'+
   [r.length,show(corr(r,false)),show(corr(r)),both.length,show(corr(both,true,'level')),show(corr(both,true,'acc'))].map(v=>'<td>'+v+'</td>').join('')+'</tr>';
 }).join('');
 const rows=comparisons[name];
 paired=rows;
 $('downloadPairs').disabled=!rows.length;
 const x=rows.map(r=>r.x),y=rows.map(r=>r.y);
 const positive=y=>y.length?pct(100*y.filter(v=>v>0).length/y.length):'—';
 const range=rows.length?rows[0].date.slice(0,7)+' – '+rows.at(-1).date.slice(0,7):'No pairs in view';
 const data=[['Quarter ends',rows.length,range],['Pearson r',show(corr(rows,false)),'Linear association'],['Spearman ρ',show(corr(rows)),'Rank association'],['Mean outcome',pct(avg(y)),'Realized after cutoff'],['Positive share',positive(y),'Outcome above zero']];
 $('metrics').innerHTML=data.map(([k,v,f])=>'<div><span class="caps">'+k+'</span><b>'+v+'</b><small>'+f+'</small></div>').join('');
 const idea=db.ideas.find(i=>i.id===selected.id&&i.target===name&&i.mode===view&&(!i.size||i.size===span())&&h===3);
 const ex=corr(rows.filter(r=>!inShock(r.date,h)));
 $('interpret').textContent=describePairs(rows)+' Rank correlation excluding 2020–21 outcomes  '+signed(ex)+'. '+(idea?.note||'');
 const defs={
  eps:'Percentage change in S&P 500 blended forward EPS (BEST_EPS, 1BF). This captures analyst revisions and the rolling estimate horizon. Historical estimates can be backfilled.',
  pe:'Percentage change in S&P 500 price divided by positive blended forward EPS. A higher multiple can reflect a higher price or lower EPS.',
  gdp:'First advance estimate of next-quarter US real GDP growth, quarter over quarter at an annual rate. A positive number means expansion.',
  lei:'Growth compounded from the following three first-reported monthly changes in the Conference Board US Leading Economic Index.',
  spx:'Change in the S&P 500 price index after the cutoff, excluding dividends.'
 };
 $('pairGuide').textContent=selected.cat==='Score'?defs[name]+' Saved quarter-end scores only. Revised inputs can affect historical scores.':defs[name]+' Signal age at cutoff is limited to '+(({Daily:7,Weekly:14,Monthly:45,Quarterly:110})[selected.freq]||7)+' calendar days.';
 const audit=idea?.audit;
 $('auditGuide').textContent=audit?'Fixed workbook study through 16 Dec 2026 • Error reduction vs target momentum '+gainText(audit.gain)+' • Excluding 2020–21 outcomes '+gainText(audit.sensitivity)+' • Adjusted q '+show(audit.q)+'. Negative reductions indicate worse forecasts. These three figures remain fixed when the sample changes.':'This view reports descriptive statistics. The workbook tests a fixed set of transforms and next-quarter outcomes.';
 $('lastPairs').innerHTML=rows.slice(-5).reverse().map(r=>{
  const end=new Date(Date.UTC(+r.date.slice(0,4),+r.date.slice(5,7)+h,0)).toISOString().slice(0,10);
  return '<tr>'+[r.date,r.asOf,r.ref,fmt(r.x),end,pct(r.y)].map(v=>'<td>'+v+'</td>').join('')+'</tr>'
 }).join('');
 const q=+$('bands').value/100;
 const train=raw.filter(r=>isNum(r.x)&&r.date>='2006-12-31'&&r.date<='2016-12-31').map(r=>r.x);
 const lo=percentile(train,q),hi=percentile(train,1-q);
 const bands=train.length>=24&&hi>lo;
 $('threshold').textContent=bands?'Low ≤ '+fmt(lo)+'   /   High ≥ '+fmt(hi):'No reliable training thresholds';
 $('tailNote').textContent='Fixed cutoffs from '+train.length+' eligible quarter ends in 2006 Q4–2016. Adjacent quarters in the same band count as one episode. '+($('sample').value==='test'?'The test period was excluded when setting cutoffs.':'This view may include cutoff calibration dates.');
 const zone=r=>!bands?1:r.x<=lo?0:r.x>=hi?2:1;
 const groups=[0,1,2].map(j=>rows.filter(r=>zone(r)===j));
 const middle=avg(groups[1].map(r=>r.y));
 $('tails').innerHTML=bands?groups.map((g,i)=>{
  const a=g.map(r=>r.y),delta=i!==1&&a.length&&isNum(middle)?show(avg(a)-middle)+' pp':'—';
  return '<tr><td style="color:'+swatches[i]+';font-weight:700">'+['Low','Middle','High'][i]+'</td>'+[g.length,episodes(g),pct(avg(a)),pct(percentile(a,.5)),positive(a),delta,i===1?'—':omitOne(g,middle)].map(v=>'<td>'+v+'</td>').join('')+'</tr>';
 }).join(''):'<tr><td colspan="8">At least 24 historical readings and two distinct cutoffs are required.</td></tr>';
 const weak=groups.some(g=>g.length<8||episodes(g)<4);
 $('thin').textContent=!rows.length?'No eligible pairs. Self-comparisons of GDP and LEI are excluded.':rows.length<12?'Fewer than 12 pairs. Correlations are hidden.':!bands?'No tail comparison available.':weak?'Sparse groups. At least one band has fewer than 8 quarters or 4 separate episodes. Treat differences as descriptive.':'Tail differences are descriptive. Retest them on new dates before setting weights.';
 const axis={automargin:true,zeroline:true,zerolinecolor:'#b2c6d2',gridcolor:'#e9eef2',nticks:5,tickformat:'.3~g'};
 const layout={margin:{t:12,b:38,l:40,r:14},paper_bgcolor:'white',plot_bgcolor:'white',showlegend:false,font:{family:'Segoe UI, Arial',size:11,color:'#506778'}};
 const opts={responsive:true,displayModeBar:false};
 const none=message=>[{xref:'paper',yref:'paper',x:.5,y:.5,showarrow:false,text:message}];
 $('scatterLabel').textContent='X · '+$('views').querySelector('.on').textContent+'    /    Y · '+outcome;
 const shapes=bands?[lo,hi].map((a,i)=>({type:'line',xref:'x',yref:'paper',x0:a,x1:a,y0:0,y1:1,line:{color:swatches[2*i],dash:'dot',width:1.4}})):[];
 const traces=[{x,y,type:'scatter',mode:'markers',marker:{size:8,color:rows.map(r=>swatches[zone(r)]),opacity:.85},
 text:rows.map(r=>r.date+'<br>Known on '+r.asOf),hovertemplate:'%{text}<br>Signal %{x:.4~f}<br>Outcome %{y:.2f}%<extra></extra>'}];
 const pearson=corr(rows,false);
 if(isNum(pearson)){
  const mx=avg(x),my=avg(y);
  const beta=pearson*Math.sqrt(y.reduce((v,t)=>v+(t-my)**2,0)/x.reduce((v,t)=>v+(t-mx)**2,0));
  const ex=[Math.min(...x),Math.max(...x)];
  traces.push({x:ex,y:ex.map(v=>my+beta*(v-mx)),mode:'lines',line:{color:'#00756e',width:1.6},hoverinfo:'skip'});
 }
 Plotly.react('scatter',traces,{...layout,xaxis:axis,yaxis:{...axis,ticksuffix:'%'},shapes,annotations:rows.length?[]:none('No eligible observations')},opts);
 const roll=rows.map((r,i)=>{
  if(i<19||month(r.date)-month(rows[i-19].date)!==57)return null;
  return corr(rows.slice(i-19,i+1));
 });
 Plotly.react('rolling',[{x:rows.map(r=>r.date),y:roll,mode:'lines+markers',marker:{size:4},line:{color:'#00756e',width:2},hovertemplate:'%{x|%b %Y} · ρ %{y:.2f}<extra></extra>'}],
 {...layout,xaxis:{type:'date',tickformat:'%Y',nticks:6,showgrid:false},yaxis:{...axis,range:[-1,1]},annotations:roll.some(isNum)?[]:none('Need 20 consecutive pairs')},opts);
}
$('cross').onclick=e=>{const k=e.target.dataset.y;if(k){$('outcome').value=k;updateResearch()}};
for(const id of ['outcome','horizon','sample','bands','shock'])$(id).onchange=updateResearch;
$('downloadPairs').onclick=()=>{
 const csvCell=v=>'"'+String(v).replaceAll('"','""')+'"';
 const values=[selected.name,selected.symbol,view,view==='level'||view==='growth'?'':span(),selected.freq,horizonLabel($('outcome').value,+$('horizon').value)];
 const text=['indicator,ticker,transform,window_observations,frequency,forward_target,quarter_end,known_date,reference_or_observation_date,signal,outcome_percent',
  ...paired.map(r=>[...values.map(csvCell),r.date,r.asOf,r.ref,r.x,r.y].join(','))].join('\r\n');
 const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([text],{type:'text/csv'}));
 a.download=[selected.id,view,span(),$('outcome').value,$('horizon').value+'M'].join('_')+'.csv';
 a.click();setTimeout(()=>URL.revokeObjectURL(a.href),2000);
};
