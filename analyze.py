"""Six economic conditions baskets. No market target or episode fitting."""
import hashlib
import json
import math

if __name__ == '__main__':
    from dashboard_assets.runtime import ensure_packages
    ensure_packages(offline=True)

import numpy as np
import pandas as pd
from openpyxl import load_workbook

from pull_data import BOOK, BRIDGES, AI_INPUTS, event_rows, pull_coverage, read_run

AI = 'AI Infrastructure'
CAP = .40
PCE_NOTE = 'B segment uses revised values. Mean absolute revision 0.21 pp (141 overlapping first prints, Dec 2026 audit).'
GROUPS = {
    AI: ('Chips Computers DC',
        'B only. Semiconductor and computer output and private data center construction. These include non-AI demand. No pre-publication backfill.'),
    'Other Investment': ('capex_mom ism_orders HOUST',
        'Business orders and residential starts. Core orders may include technology. Housing stays here pending review.'),
    'Consumption': ('ConsumerExp TOTALSA real_pce_mom RetailEx',
        'Expectations, vehicle sales, real spending and retail demand. Retail sales are nominal.'),
    'Income': ('real_income_proxy real_wage_proxy HourlyMoM',
        'Real personal income, real hourly pay and nominal hourly earnings. In 2020 government transfers lifted personal income. Both wage measures share an earnings input.'),
    'Employment': ('ICSA AWHAETP payroll_change UNRATE',
        'Hiring, hours, layoffs and unemployment. Higher claims or unemployment reduce the score.'),
    'Inflation': ('ISMPrices core_cpi_mom core_pce_mom',
        'Price breadth and core consumer inflation. A higher score indicates more pressure.')
}
HOUSING = set('HOUST PERMIT HSN1F USPHTMOM USHBMIDX ETSLTOTL'.split())
BUSINESS = set('capex_mom ism_orders FactoryProd orders_mom durable_mom construction_mom ism_manufacturing_pmi'.split())
LEVELS = set(AI_INPUTS) | set('CPILFESL TOTALSA PERMIT HOUST HSN1F ETSLTOTL'.split())
NEGATIVE = set('UNRATE ICSA CCSA U6RATE'.split())
MAX_AGE = {'Weekly': 14, 'Monthly': 50, 'Quarterly': 115}
VARIANTS = {'combined':'A + B', 'release':'A only'}
TEST_YEARS = (2008, 2020, 2022)
DERIVED = {
    'real_income_proxy': ('Real personal income growth proxy, MoM','PersIncome','pce_mom',
                          'Personal income minus headline PCE inflation, same BEA report.'),
    'real_wage_proxy': ('Real hourly pay growth proxy, MoM','HourlyMoM','cpi_mom',
                        'Hourly earnings minus CPI-U inflation, available on the later publication date.')
}


def candidates(catalog):
    out = {k:dict(a) for k,a in catalog.items() if a['cat']=='Release' or k in AI_INPUTS}
    out['real_pce_mom']['why'] = PCE_NOTE
    for k,(name,x,y,note) in DERIVED.items():
        out[k] = dict(name=name, symbol=out[x]['symbol']+' − '+out[y]['symbol'],
                      freq='Monthly', unit='pp', group='Income', why=note,
                      what=note, publisher='Derived from first prints', decision='Proposed')
    for k,a in out.items():
        group = next((g for g,(ids,_) in GROUPS.items() if k in ids.split()), None)
        a['selected'] = group is not None
        a['group'] = group or ('Other Investment' if a['group']=='Ex-AI Investment' else a['group'])
        a['sign'] = -1 if k in NEGATIVE else 1
        a['block'] = 'Housing' if k in HOUSING else 'Business' if k in BUSINESS else 'Other'
        a['method'] = ('Symmetric growth' if k in LEVELS else 'Change'
                       if k in ('UNRATE','AWHAETP') else 'Average')
        a['window'] = {'Weekly':4,'Monthly':3,'Quarterly':1}[a['freq']]
    return out


def settings(catalog):
    out=candidates(catalog)
    book=load_workbook(BOOK,read_only=True,data_only=True)
    if 'Stage 1 Selection' in book.sheetnames:
        for row in book['Stage 1 Selection'].iter_rows(min_row=5,values_only=True):
            k,g,on,sign = row[:4]
            if not k:
                continue
            if k not in out or on not in ('Yes','No') or sign not in ('+','-') or (on=='Yes' and g not in GROUPS):
                raise ValueError(f'Invalid stage 1 selection: {row[:4]}')
            if (k in AI_INPUTS) != (g == AI):
                raise ValueError('AI Infrastructure is limited to its three reviewed B series.')
            out[k].update(group=g,selected=on=='Yes',sign=1 if sign=='+' else -1)
    book.close()
    return out


def calibration(y):
    """Prior 120 monthly slots only. Winsorize calibration samples, never rewrite the source."""
    v=y.to_numpy()
    z=np.full(len(v),np.nan)
    ratio=np.full(len(v),np.nan)
    for i in np.flatnonzero(np.isfinite(v)):
        history=v[max(0,i-120):i]
        h=history[np.isfinite(history)]
        if len(h)<36:
            continue
        center=np.median(h)
        scale=1.4826*np.median(abs(h-center))
        if scale<1e-10:
            scale=np.diff(np.percentile(h,[25,75]))[0]/1.349
        if scale<1e-10:
            continue
        bounded=np.clip(history,center-4*scale,center+4*scale)
        sd=np.nanstd(bounded,ddof=1)
        if sd<=1e-10:
            continue
        z[i]=np.clip((v[i]-np.nanmean(bounded))/sd,-3,3)
        recent=bounded[-36:]
        if np.isfinite(recent).sum()>=24:
            short=np.nanstd(recent,ddof=1)
            if short>1e-10:
                ratio[i]=sd/short
    z=pd.Series(z,index=y.index)
    changes=z.diff().shift(1).rolling(120,min_periods=1)
    n=changes.count().fillna(0)
    sd=changes.std()
    factor=1/sd.where((n>=36)&(sd>1e-10))
    return z,factor,n,ratio


def monthly(f, a, grid):
    if f.empty:
        return [None]*sum(grid.year>=2006)
    f=f.sort_values('reference').copy()
    ref=pd.to_datetime(f.reference)
    f['day']=pd.to_datetime(f.published)
    if not f.day.is_monotonic_increasing or ref.duplicated().any():
        raise ValueError('Review publication order for '+a['name'])
    freq=a['freq']
    if freq=='Weekly':
        gap=~ref.diff().dt.days.between(5,9)
    else:
        gap=ref.dt.to_period('M' if freq=='Monthly' else 'Q').astype(int).diff().ne(1)
    x=f.value
    n=a['window']
    kind=a['method']
    if kind=='Symmetric growth':
        base=x.shift(n)
        signal=(200*(x-base)/(x+base)).where((x>0)&(base>0))
    elif kind=='Change':
        signal=x.diff(n)
    else:
        signal=x.rolling(n).mean()
    lag=n-1 if kind=='Average' else n
    signal=signal.where(gap.cumsum().diff(lag).eq(0))
    # Compute the native window BEFORE collapsing a same-day batch. No backdating.
    f['signal']=signal
    f['has_b']=f.tier.eq('B').rolling(lag+1,min_periods=1).max()
    obs=f.drop_duplicates('day',keep='last').set_index('day',drop=False).reindex(
        grid,method='ffill',tolerance=pd.Timedelta(days=MAX_AGE[freq]))
    z,w,count,rel=calibration(obs.signal)
    b_hist=obs.has_b.where(obs.signal.notna()).shift(1).rolling(120,min_periods=1).max()
    # A change uses two adjacent z-scores. Either endpoint can have a B input
    # or have been standardized on history containing B.
    affected=(obs.has_b.eq(1) | b_hist.eq(1)) & z.notna()
    b_weight=(affected | affected.shift(1,fill_value=False)).where(z.diff().notna())
    b_weight=b_weight.shift(1).rolling(120,min_periods=1).max()
    def val(x):
        return float(x) if np.isfinite(x) else None
    rows=[]
    for j in np.flatnonzero(grid.year>=2006):
        row=obs.iloc[j]
        if pd.isna(row.day):
            rows.append(None)
            continue
        tier='B' if row.has_b==1 else row.tier
        rows.append([val(row.signal),val(z.iloc[j]),val(w.iloc[j]),row.published,
                     row.reference,val(row.value),tier,int(count.iloc[j]),val(rel[j]),
                     bool(b_hist.iloc[j]==1),bool(b_weight.iloc[j]==1)])
    return rows


def capped(weights,cap):
    """Redistribute proportionally until every remaining share is feasible."""
    remaining=weights.copy()
    fixed={}
    while remaining:
        scale=(1-sum(fixed.values()))/sum(remaining.values())
        over=[k for k,x in remaining.items() if x*scale>cap+1e-12]
        if not over:
            return {**fixed, **{k:x*scale for k,x in remaining.items()}}
        for k in over:
            fixed[k]=cap
            del remaining[k]
    raise ValueError('Infeasible component cap')


def composite(snapshot, signs, method='vol', cap=CAP):
    active={k:r for k,r in snapshot.items() if r and r[1] is not None}
    if len(active)<max(2,math.ceil(.60*len(snapshot))):
        return None,{},'Insufficient coverage'
    pair=len(active)==2 and cap<.5
    if pair:
        cap=.5
    idx=8 if method=='relative' else 2
    label={'vol':'Inverse SD of monthly z changes','equal':'Equal','relative':'Relative volatility'}[method]
    if method!='equal' and any(r[idx] is None for r in active.values()):
        label=('Equal | warm-up' if method=='vol' and any(r[7]<36 for r in active.values())
               else 'Equal | unavailable scale')
        method='equal'
    if pair:
        label='50/50 exception' + (' | warm-up' if 'warm-up' in label else '')
        method='equal'
    weights={k:1 if method=='equal' else r[idx] for k,r in active.items()}
    weights=capped(weights,1 if method=='equal' else cap)
    return sum(weights[k]*signs[k]*r[1] for k,r in active.items()),weights,label


def inputs(spec,events,grid):
    data={}
    for k,a in spec.items():
        e=events[events.id==k]
        item=dict(name=a['name'], ticker=a['symbol'], freq=a['freq'], unit=a['unit'],
                  surveyFamily=a.get('surveyFamily',''), team=a['decision'], what=a['what'], publisher=a['publisher'], note=a['why'],
                  method=a['method'], window=a['window'], sign=a['sign'], group=a['group'],
                  minimum=36, eligible=k not in AI_INPUTS, block=a['block'],release=a['selected'] and k not in AI_INPUTS,combined=a['selected'],
                  bridge=BRIDGES.get(k, AI_INPUTS.get(k, (None,)))[0])
        if k not in AI_INPUTS:
            item['releaseData']=monthly(e[e.tier!='B'],a,grid)
        item['combinedData']=monthly(e,a,grid) if k in BRIDGES or k in AI_INPUTS else item['releaseData']
        data[k]=item
    return data


def calculate(data,dates,cap=CAP):
    results,contributions,series=[],[],{}
    for group in GROUPS:
        for variant,label in VARIANTS.items():
            if group==AI and variant=='release':
                continue
            keys=[k for k,v in data.items() if v['group']==group and v[variant]]
            signs={k:data[k]['sign'] for k in keys}
            scores=[]
            for j,date in enumerate(dates):
                snapshot={k:data[k][variant+'Data'][j] for k in keys}
                score,w,method=composite(snapshot,signs,cap=cap)
                scores.append(score)
                impact={'Housing':0.,'Business':0.,'Other':0.}
                for k,r in snapshot.items():
                    wt=w.get(k,0.)
                    amount=wt*r[1]*signs[k] if wt else 0.
                    impact[data[k]['block']]+=amount
                    contributions.append(dict(Date=date,Group=group,Basket=label,ID=k,
                        Component=data[k]['name'],Tier=r[6] if r else None,Period=r[4] if r else None,
                        Known=r[3] if r else None,Signal=r[0] if r else None,
                        SignedZ=r[1]*signs[k] if r and r[1] is not None else None,
                        PriorChanges=r[7] if r else None,RawFactor=r[2] if r else None,
                        BInZHistory=r[9] if r else False,BInRiskHistory=r[10] if r else False,
                        Weight=wt if w else None,
                        Contribution=amount if w and wt else None,Method=method))
                if w:
                    assert abs(sum(w.values())-1)<1e-9 and max(w.values())<=max(cap,1/len(w))+1e-9
                    assert abs(sum(impact.values())-score)<1e-9
                results.append(dict(Date=date,Group=group,Basket=label,Score=score,Method=method,
                    Equal=composite(snapshot,signs,'equal')[0],Relative=composite(snapshot,signs,'relative',cap)[0],
                    Available=sum(bool(r and r[1] is not None) for r in snapshot.values()),Selected=len(keys),
                    AWeight=sum(w[k] for k in w if snapshot[k][6]!='B') if w else None,
                    BWeight=sum(w[k] for k in w if snapshot[k][6]=='B') if w else None,
                    BInCalibration=any(snapshot[k][9] for k in w),
                    BInRiskWindow=any(snapshot[k][10] for k in w),
                    Housing=impact['Housing'] if w and group=='Other Investment' else None,
                    Business=impact['Business'] if w and group=='Other Investment' else None,
                    Other=impact['Other'] if w and group=='Other Investment' else None))
            series[group+' | '+variant]=scores
    monthly_scores=pd.DataFrame(results)
    for lag in (1,3):
        monthly_scores[f'Change{lag}M']=monthly_scores.groupby(['Group','Basket']).Score.diff(lag)
    return monthly_scores,pd.DataFrame(contributions),series


def summarize(results,end):
    done=results[results.Date<=str((end if end.is_month_end else end-pd.offsets.MonthEnd()).date())]
    coverage,episodes=[],[]
    for (group,label),block in done.groupby(['Group','Basket'],sort=False):
        ok=block.dropna(subset=['Score'])
        last=block.iloc[-1]
        coverage.append(dict(Group=group,Basket=label,AsOf=last.Date,Score=last.Score,
             Change1M=last.Change1M,Change3M=last.Change3M,AWeight=last.AWeight,BWeight=last.BWeight,
             Equal=last.Equal,First=ok.Date.min(),Last=ok.Date.max(),
             Months=len(ok),WarmUp=ok.Method.str.contains('warm-up').sum(),Pairs=ok.Method.str.startswith('50/50').sum(),WithB=(ok.BWeight>0).sum(),
             Possible=len(block)))
        for year in TEST_YEARS:
            f=ok[ok.Date.str.startswith(str(year))]
            q=pd.to_datetime(f.Date).dt.quarter
            episodes.append(dict(Year=year,Group=group,Basket=label,Months=len(f),
                 Note='Government transfers lifted income in spring 2020.' if group=='Income' and year==2020 else '',
                 **{f'Q{i}':f[q==i].Score.mean() for i in range(1,5)},
                 Low=f.Score.min(),LowDate=f.loc[f.Score.idxmin(),'Date'] if len(f) else None,
                 High=f.Score.max(),HighDate=f.loc[f.Score.idxmax(),'Date'] if len(f) else None,
                 WarmUp=f.Method.str.contains('warm-up').sum(),Pairs=f.Method.str.startswith('50/50').sum(),WithB=(f.BWeight>0).sum()))
    return pd.DataFrame(coverage),pd.DataFrame(episodes)


def audit_bridges(values,events):
    summary=[]
    for key,(parent,floor,_) in {**BRIDGES,**AI_INPUTS}.items():
        a={ref:(date,x) for ref,date,x in values.get(key,[]) if date}
        raw={ref:x for ref,_,x in values.get('raw_'+key,[])}
        h={ref:date for ref,date,_ in values.get(parent,[])}
        shared=set(a)&set(raw)&set(h)
        b=events[(events.id==key)&(events.tier=='B')]
        errors=[abs(a[r][1]-raw[r]) for r in shared]
        summary.append(dict(ID=key,Parent=parent,FirstEligiblePeriod=floor,
            Basis='B only' if key in AI_INPUTS else 'B before A',FirstB=b.published.min(),LastB=b.published.max(),
            BPeriods=len(b),FirstA=min((v[0] for v in a.values()),default=None),MatchedPeriods=len(shared) if shared else None,
            DateConflicts=sum(a[r][0]!=h[r] for r in shared) if shared else None,
            DifferentValues=sum(x>1e-6 for x in errors) if errors else None,
            MeanAbsDifference=np.mean(errors) if errors else None,
            Note=PCE_NOTE if key=='real_pce_mom' else ''))
    return pd.DataFrame(summary)


def weight_review(detail,coverage):
    cutoff=coverage.AsOf.iloc[0]
    rows=[]
    for (group,basket,key),f in detail[detail.Date<=cutoff].groupby(['Group','Basket','ID'],sort=False):
        ok=f.dropna(subset=['Weight'])
        last=f.iloc[-1]
        b=ok.Weight.where(ok.Tier.eq('B'),0.)
        rows.append(dict(Group=group,Basket=basket,ID=key,Component=last.Component,
            MeanWeight=ok.Weight.mean(),CurrentWeight=last.Weight,Contribution=last.Contribution,
            MeanExPairs=ok.loc[~ok.Method.str.startswith('50/50'),'Weight'].mean(),
            MeanBShare=b.mean(),CurrentBShare=(last.Weight if last.Tier=='B' else 0.)
            if pd.notna(last.Weight) else None,ScoredMonths=len(ok),MonthsUsingB=int((b>0).sum()),
            Note=PCE_NOTE if key=='real_pce_mom' and basket=='A + B' else ''))
    return pd.DataFrame(rows)


def survey_review(catalog,data,weights):
    """Keep the discussion list broader than the set of score inputs."""
    latest=weights.loc[weights.Basket.eq('A + B')].set_index('ID')
    rows=[]
    for k,a in catalog.items():
        if not a['surveyFamily']:
            continue
        role=data[k]['group'] if k in latest.index else ('Review' if k in data else 'Context')
        rows.append(dict(SurveyFamily=a['surveyFamily'],Indicator=a['name'],Ticker=a['symbol'],
                         Frequency=a['freq'],CoreGroup=role,Timing=a['timing'],
                         CurrentWeight=latest.CurrentWeight.get(k),Contribution=latest.Contribution.get(k),
                         MeanWeight=latest.MeanWeight.get(k),US_ECSU=a['ecs'],SurpriseResearch=a['sur']))
    rows.sort(key=lambda r:(not r['SurveyFamily'].startswith('PMI'),r['SurveyFamily'],r['Indicator']))
    return pd.DataFrame(rows)


def prior_comparison(data,dates,results,detail,coverage):
    """Recompute the fixed previous defaults against the same release ledger."""
    prior={k:{**v,'combined':False,'release':False} for k,v in data.items()}
    for g,(ids,_) in GROUPS.items():
        if g==AI:
            continue
        for k in ids.split()+(['PersIncome'] if g=='Income' else []):
            prior[k].update(group=g,combined=True,sign=-1 if k in NEGATIVE else 1)
    old,components,_=calculate(prior,dates,cap=.6)
    cutoff=coverage.AsOf.iloc[0]
    def main(frame):
        return frame[frame.Basket.eq('A + B') & frame.Date.le(cutoff)]
    def weights(frame):
        return main(frame).pivot(index='Date',columns='ID',values='Weight').dropna(how='all')
    scores,rows=[],[]
    for g in GROUPS:
        before=main(old[old.Group==g]).set_index('Date')
        after=main(results[results.Group==g]).set_index('Date')
        scores.append(dict(Group=g,AsOf=cutoff,Previous=before.at[cutoff,'Score'],
                     Updated=after.at[cutoff,'Score'],Equal=after.at[cutoff,'Equal'],
                     OldMonths=before.Score.count(),NewMonths=after.Score.count()))
        a=weights(components[components.Group==g])
        b=weights(detail[detail.Group==g])
        common=a.index.intersection(b.index)
        for k in a.columns.union(b.columns):
            rows.append(dict(Group=g,Component=data[k]['name'],ID=k,
                PriorMean=a[k].mean() if k in a else None,NewMean=b[k].mean() if k in b else None,
                CommonMonths=len(common),
                OldCommon=a.loc[common,k].mean() if k in a else None,
                NewCommon=b.loc[common,k].mean() if k in b else None))
    return [
        ('Before and after',pd.DataFrame(scores),'Previous uses the 60% cap and four income inputs. Updated uses current workbook selections and the 40% cap with two-input exceptions. Both use identical data vintages. AI is new.'),
        ('Average weights',pd.DataFrame(rows),'Average shares across completed A + B score months. A temporarily missing input carries zero weight. An unselected input stays blank. Common columns restrict both versions to shared score months.')
    ]


def write_report(report,tables):
    with pd.ExcelWriter(report/'Stage_1_Review.xlsx',engine='xlsxwriter') as writer:
        book=writer.book
        title=book.add_format({'bold':True,'bg_color':'#14364B','font_color':'white','font_size':14,'valign':'vcenter'})
        note=book.add_format({'bg_color':'#E0F1EE','font_color':'#125C56','text_wrap':True,'valign':'vcenter'})
        head=book.add_format({'bg_color':'#08736B','font_color':'white','text_wrap':True,'bold':True,'valign':'vcenter'})
        number=book.add_format({'num_format':'+0.00;-0.00;0.00'})
        fraction=book.add_format({'num_format':'0.0%'})
        for sheet,df,desc in tables:
            df.to_excel(writer,sheet_name=sheet,startrow=4,index=False,header=False)
            ws=writer.sheets[sheet]
            ws.freeze_panes(4,2)
            ws.hide_gridlines(2)
            ws.set_zoom(85)
            ws.set_row(0,30)
            ws.merge_range(0,0,0,len(df.columns)-1,'US economic conditions    /    '+sheet,title)
            ws.merge_range(1,0,2,len(df.columns)-1,desc,note)
            ws.set_row(3,32)
            ws.write_row(3,0,list(df.columns),head)
            if 'Note' in df:
                note_col=df.columns.get_loc('Note')
                for row,value in enumerate(df['Note'],4):
                    if value:
                        ws.write(row,note_col,value,note)
                        ws.set_row(row,40)
            ws.autofilter(3,0,3+len(df),len(df.columns)-1)
            for j,col in enumerate(df.columns):
                fmt=fraction if col in ('Weight','AWeight','BWeight','MeanWeight','MeanExPairs','MeanBShare','CurrentBShare','PriorMean','NewMean','CurrentWeight','OldCommon','NewCommon') else number if col in (
                    'Score','Change1M','Change3M','Previous','Updated','Equal','Relative','Housing','Business','Other','Contribution','SignedZ','Signal',
                    'Low','High','Q1','Q2','Q3','Q4','RawFactor','MeanAbsDifference') else None
                width=max(14,min(62,max([len(str(col))+2]+[len(str(v))+2 for v in df[col] if isinstance(v,str)])))
                ws.set_column(j,j,width,fmt)
                if col in ('Score','Q1','Q2','Q3','Q4','Contribution') and len(df):
                    ws.conditional_format(4,j,3+len(df),j,{'type':'3_color_scale',
                        'min_color':'#F6D3BA','mid_color':'#FFFFFF','max_color':'#ADDED3',
                        'min_type':'num','min_value':-2,'mid_type':'num','mid_value':0,
                        'max_type':'num','max_value':2})


def analyze(folder,end,catalog,values):
    end=pd.Timestamp(end)
    run=json.loads((folder/'.cache'/'run.json').read_text(encoding='utf8'))
    path=folder/'release_events.parquet'
    if not path.exists():
        raise SystemExit('Run pull_data.py to write the release event ledger first.')
    events=pd.read_parquet(path)
    if events.published.max()>run['end'] or events.duplicated(['id','reference']).any():
        raise ValueError('Release ledger dates are inconsistent with the current pull.')
    if not events.equals(event_rows(catalog,values,run['end'])):
        raise SystemExit('The release ledger differs from current sources. Run pull_data.py again.')
    grid=pd.date_range('1980-01-31',end,freq=pd.offsets.MonthEnd())
    if not end.is_month_end:
        grid=grid.union(pd.DatetimeIndex([end]))
    dates=[d.date().isoformat() for d in grid if d.year>=2006]
    if not dates:
        raise ValueError('Report end must be in 2006 or later.')
    data=inputs(settings(catalog),events,grid)
    results,detail,series=calculate(data,dates)
    coverage,episodes=summarize(results,end)
    bridges=audit_bridges(values,events)
    report=folder/'analysis'
    report.mkdir(exist_ok=True)
    results.to_parquet(report/'monthly_detail.parquet',index=False)
    detail.to_parquet(report/'component_history.parquet',index=False)
    pd.DataFrame({'Date':pd.to_datetime(dates),**series}).to_parquet(report/'monthly_scores.parquet',index=False)
    weight_table=weight_review(detail,coverage)
    comparisons=prior_comparison(data,dates,results,detail,coverage)
    write_report(report,[
        ('Coverage',coverage,'A + B is primary. AI uses B only. Completed months from January 2006. Equal is a control. Pairs counts two-input 50/50 exceptions to the 40% cap. WarmUp counts months with short weight history. A blank score means inadequate coverage.'),
        ('Survey Data',survey_review(catalog,data,weight_table),
         'PMI and other survey series across all groups. Review means eligible but unselected. Context is outside the scoring pool. A + B weights are shares of each selected group at the latest complete month.'),
        ('Weights',weight_table,'Means cover scored months with zero weight for inactive inputs. MeanExPairs excludes 50/50 months. B shares count windows using any B observation. Real PCE B values are revised, with mean absolute revision 0.21 pp.'),
        *comparisons,
        ('Historical checks',episodes,'Quarterly means of available monthly scores. Missing quarters stay blank. Months counts scored months in each year. Episodes are diagnostics only. Federal transfers lifted 2020 personal income. Higher inflation means greater pressure.'),
        ('B extensions',bridges,'B uses revised PX_LAST with a matched parent date. AI has B only. Other B values precede A. Overlap differences can include rounding. Real PCE mean absolute revision was 0.21 pp.'),
        ('Monthly scores',results,'Score uses inverse SD of prior monthly z changes after equal-weight warm-up. BWeight measures current B inputs. Calibration and risk flags identify earlier B observations. Equal and Relative are controls. Last month may be partial.'),
        ('Investment split',results[results.Group.eq('Other Investment')],'Housing and business contributions in score points with common weights. A missing sleeve has zero contribution when the group is scored. Check the component history for coverage.'),
        ('Components',detail,'Tier identifies the transformation window. BInZHistory flags B in prior standardization. BInRiskHistory flags exposure in prior z changes, even if equal weights apply. Known is the publication date.'),
        ('Pull coverage',pull_coverage(catalog,values,run['start'],run['end']),
         'Full review universe plus three S&P 500 benchmarks. Counts use the export window. First and Last refer to observation dates or reference periods. MatchedReleases uses announcement dates. The external snapshot has no Bloomberg request.'),
        ('Capital goods',events[events.id.eq('capex_mom')],'Early ACTUAL_RELEASE observations without a stage override require the same date as the advance durable goods report. From the October 2015 period onward the preliminary stage is required.'),
        ('B events',events[events.tier=='B'],'Reference period and inherited publication date by B input. Values are revised historical observations, never original prints.'),
        ('Joint releases',events[events.source.str.startswith('Joint')],'Multiple economic periods can become available on one day. The latest period is used only after calculating each native-frequency window.'),
        ('Real measures',events[events.tier=='A-derived'],'Monthly percentage point proxies. Personal income less headline PCE inflation from the same report. Hourly pay less CPI-U inflation as of the later date.')
    ])
    print(coverage[['Group','Basket','Score','First','Months','WarmUp']].to_string(index=False))
    payload=dict(cap=CAP,ai=AI,token=run['token'],book=hashlib.sha256(BOOK.read_bytes()).hexdigest(),
        dates=dates,items=data,groups={g:v[1] for g,v in GROUPS.items()},scores=series,
        end=dates[-1],partial=not end.is_month_end)
    (report/'signals.json').write_text(json.dumps(payload,allow_nan=False,ensure_ascii=False,separators=(',',':')),encoding='utf8')
    return payload


if __name__=='__main__':
    analyze(*read_run()[:4])
