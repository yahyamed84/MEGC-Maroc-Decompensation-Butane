"""MCS 2023: split CD0 into BUT/PPR, then replace territorial correction U99.

Unit: million MAD. This is a conditional accounting reconstruction, not an
estimated general-equilibrium model. Source controls are never RAS-adjusted.
Run from this directory; numpy is the only nonstandard scientific dependency.
"""
from pathlib import Path
import json, csv, copy, hashlib
import numpy as np

ROOT=Path(__file__).resolve().parent
DATA=ROOT/'data'; RESULTS=ROOT/'results'
GROUPS=['HR40','HR60','HU40','HU60']
STAGES=['PRIM','SEC','USE','CAP']

def norm(x):
    x=np.asarray(x,float)
    if not np.isfinite(x).all() or (x<0).any() or x.sum()<=0:
        raise ValueError('Invalid allocation profile')
    return x/x.sum()

def maxabs(a): return float(np.max(np.abs(a))) if np.size(a) else 0.
def plain(x):
    if isinstance(x,np.ndarray):return x.tolist()
    if isinstance(x,np.generic):return x.item()
    raise TypeError(type(x).__name__)

def pack(ids,a):
    return {'ids':ids,'matrix':a.tolist(),'balance':(a.sum(1)-a.sum(0)).tolist(),
            'balance_max':maxabs(a.sum(1)-a.sum(0))}

def getmacro(ids,a):
    ix={x:j for j,x in enumerate(ids)}
    P=[j for j,x in enumerate(ids)if x.startswith('P_')]
    A=[j for j,x in enumerate(ids)if x.startswith('A_')]
    use=[j for j,x in enumerate(ids)if x.startswith('USE_')]
    cap=[j for j,x in enumerate(ids)if x.startswith('CAP_')]
    prod=float(a[np.ix_(A,P)].sum());ci=float(a[np.ix_(P,A)].sum())
    tax=float(a[ix['PRIM_S13'],P].sum());cons=float(a[np.ix_(P,use)].sum())
    inv=float(a[np.ix_(P,cap+[ix['FBCF']])].sum())
    ex=float(a[P,ix['ROW_CUR']].sum());im=float(a[ix['ROW_CUR'],P].sum())
    factor=float(a[np.ix_([ix[x]for x in ['LAB','CAPITAL','PRODTAX']],A)].sum())
    sav=float(a[np.ix_(cap,use)].sum());sf=float(a[ix['ROW_CAP'],ix['ROW_CUR']])
    return {'production':prod,'intermediate_consumption':ci,'value_added':prod-ci,
            'net_product_taxes':tax,'gdp_production':prod-ci+tax,
            'gdp_income':factor+tax,'final_consumption':cons,'investment':inv,
            'exports':ex,'imports':im,'gdp_expenditure':cons+inv+ex-im,
            'national_saving':sav,'foreign_saving':sf,'saving_investment_gap':sav+sf-inv}

def run(ref,en,pars,scenario=None):
    p=copy.deepcopy(pars);p.update(scenario or {})
    ids=ref['row_ids'].copy();base=np.array(ref['canonical'],float)
    assert ref['row_ids']==ref['col_ids'] and base.shape==(98,98)
    # A separate product, not an invented butane producing activity.
    newids=[]
    for x in ids:
        newids.append({'P_CD0':'P_PPR','A_CD0':'A_PPR'}.get(x,x))
        if x=='P_CD0':newids.append('P_BUT')
    ix={x:j for j,x in enumerate(newids)};old={x:j for j,x in enumerate(ids)}
    a=np.zeros((len(newids),len(newids)))
    mapped=[ix[{'P_CD0':'P_PPR','A_CD0':'A_PPR'}.get(x,x)]for x in ids]
    a[np.ix_(mapped,mapped)]=base
    recs={r['id']:r for r in en['records']}
    pop=np.array(ref['population_weights'])
    gas=norm([pop[j]*recs['D04_017']['group_means'][g]for j,g in enumerate(GROUPS)])
    travel=norm([pop[j]*sum(recs[k]['group_means'][g]for k in ['D07_013','D09_009'])for j,g in enumerate(GROUPS)])
    h=p['household_share'];o=p['other_share'];ag=1-h-o
    assert h>0 and ag>=0 and o>=0
    tonnes=p['bottles12_million']*1e6*.012
    demand=p['bottles12_million']*p['price12_dh']
    im=p['trade_import_kusd']*p['fx']/1000
    ex=p['trade_export_kusd']*p['fx']/1000
    sub=p['subsidy_but_mdh'];t=p['vat_rate'];tre=p['tre_cd0']
    # VAT on the unsubsidised wholesale price, rather than on retail payment.
    # Full non-recovery by households; agricultural recovery is a scenario input.
    full_wholesale=demand+sub-tonnes*p['retail_margin_dh_t']/1e6
    vat_full=full_wholesale*t/(1+t)
    nd=h+ag*p['agri_vat_nondeductible']+o*p['other_vat_nondeductible']
    vat_nd=vat_full*nd
    tic=p['trade_import_kg']/1000*p['tic_dh_t']/1e6
    duty=tre['import_duties']*im/base[old['ROW_CUR'],old['P_CD0']]
    positive=vat_nd+tic+duty;nettax=positive-sub
    margin=demand+ex-im-nettax
    share=tre['margin_trade']/(tre['margin_trade']+tre['margin_transport'])
    mg=margin*share;mh=margin-mg
    assert 0<=mg<=tre['margin_trade'] and 0<=mh<=tre['margin_transport']
    assert 0<=vat_nd<=tre['vat_nondeductible'] and tic<=tre['other_taxes']
    # Each replacement is a two-cell split of an existing CD0 cell.
    split=[]
    def rowflow(col,value,method):
        i=ix['P_PPR'];j=ix[col];parent=float(a[i,j])
        if value<0 or value>parent+1e-7:raise ValueError((col,value,parent))
        a[i,j]-=value;a[ix['P_BUT'],j]+=value
        split.append({'axis':'emploi','counterpart':col,'parent':parent,'but':value,'ppr':parent-value,'method':method})
    def colflow(row,value,method):
        i=ix[row];j=ix['P_PPR'];parent=float(a[i,j])
        a[i,j]-=value;a[i,ix['P_BUT']]+=value
        split.append({'axis':'ressource','counterpart':row,'parent':parent,'but':value,'ppr':parent-value,'method':method})
    for j,g in enumerate(GROUPS):rowflow('USE_'+g,demand*h*gas[j],'Gaz ENNVM G452; PPR est le complément cellule par cellule')
    rowflow('A_A00',demand*ag,'Part agricole ancienne; agriculture A00, pas pêche A05')
    others=['A_CA0','A_I00','A_RS0']
    otherweights=norm([a[ix['P_PPR'],ix[x]]for x in others])
    for x,k in zip(others,otherweights):rowflow(x,demand*o*k,'Autres usages; poids CD0 des boulangeries, restaurants et autres services')
    rowflow('ROW_CUR',ex,'HS271113 export déclaré; conversion au change annuel moyen')
    colflow('ROW_CUR',im,'HS271113 import déclaré; conversion au change annuel moyen')
    colflow('PRIM_S13',nettax,'TVA non déductible estimée + TIC + droits estimés - compensation')
    colflow('P_G00',mg,'Résidu de valorisation; ventilation commerce/transport de CD0')
    colflow('P_H00',mh,'Résidu de valorisation; ventilation commerce/transport de CD0')
    # Explicit zero allocation conventions, including all domestic supply sources.
    for x in newids:
        if x.startswith('A_') and a[ix[x],ix['P_PPR']]:
            split.append({'axis':'ressource','counterpart':x,'parent':float(a[ix[x],ix['P_PPR']]),'but':0.,'ppr':float(a[ix[x],ix['P_PPR']]),'method':'Production intérieure CD0 conservée dans PPR; hypothèse de périmètre'})
    split.append({'axis':'emploi','counterpart':'CAP_S11','parent':float(a[ix['P_PPR'],ix['CAP_S11']]),'but':0.,'ppr':float(a[ix['P_PPR'],ix['CAP_S11']]),'method':'Stocks BUT nuls par convention; pas de stocks physiques observés'})
    # Reaggregate to the preceding household SAM, cell by cell.
    B=np.zeros((98,len(newids)))
    for j,x in enumerate(newids):
        back={'P_PPR':'P_CD0','P_BUT':'P_CD0','A_PPR':'A_CD0'}.get(x,x)
        B[old[back],j]=1
    reaggregation=maxabs(B@a@B.T-base)
    assert reaggregation<1e-6 and maxabs(a.sum(1)-a.sum(0))<1e-6
    phase1=pack(newids,a.copy())
    # Remove the empty source U99 activity and retain a pure import travel product.
    empty=ix['A_U99'];assert maxabs(a[empty,:])+maxabs(a[:,empty])==0
    keep=[j for j in range(len(newids))if j!=empty]
    a=a[np.ix_(keep,keep)];newids=[x for x in newids if x!='A_U99']
    before_u99=a.copy();newids[newids.index('P_U99')]='P_TOUR_EXT';ix={x:j for j,x in enumerate(newids)}
    pids=[x for x in newids if x.startswith('P_')and x!='P_TOUR_EXT']
    C={x:float(sum(a[ix[x],ix['USE_'+g]]for g in GROUPS))for x in pids}
    weights={x:(np.array([a[ix[x],ix['USE_'+g]]for g in GROUPS])/C[x] if C[x]>0 else np.zeros(4))for x in pids}
    ti=p['tourism_2014'];tourism={x:0. for x in pids};mapping=[]
    if p.get('tourism_rule','oecd2014')=='proportional':
        z=sum(C.values())
        for x in pids:tourism[x]=p['u99_inbound_mdh']*C[x]/z
        mapping=[{'category':'Variante uniforme','amount_2014':None,'targets':'Tous produits selon consommation territoriale'}]
    else:
        categories=[('accommodation',['P_I00']),('restaurants',['P_I00']),('transport',['P_H00']),
                    ('agencies',['P_MN0']),('culture',['P_RS0']),('recreation',['P_RS0']),
                    ('characteristic_goods',['P_CB0','P_CC0','P_CG0','P_CM0']),
                    ('other_goods',['P_A00','P_A05','P_CA0','P_PPR','P_CF0','P_J00','P_K00','P_PQ8'])]
        adjusted=ti.copy()
        adjusted['transport']*=p.get('tourism_transport_factor',1)
        adjusted['recreation']*=p.get('tourism_recreation_factor',1)
        denom=sum(adjusted.values())
        for cat,targets in categories:
            k=norm([C[x]for x in targets]);v=p['u99_inbound_mdh']*adjusted[cat]/denom
            for x,share_i in zip(targets,k):tourism[x]+=v*share_i
            mapping.append({'category':cat,'amount_2014':ti[cat],'targets':', '.join(targets),'amount_2023':v})
    for x in pids:
        if tourism[x]>C[x]+1e-6:raise ValueError(f'Tourist removal exceeds territorial consumption: {x}')
    assert abs(sum(tourism.values())-p['u99_inbound_mdh'])<1e-6
    changes=[]
    def setcell(r,c,val,reason):
        i=ix[r];j=ix[c];oldval=float(a[i,j]);a[i,j]=val
        if abs(val-oldval)>1e-10:changes.append({'row':r,'col':c,'before':oldval,'after':float(val),'delta':float(val-oldval),'reason':reason})
    travel_rule=p.get('outbound_rule','transport_forfait')
    if travel_rule=='consumption':travel=norm(ref['budget']['gross_consumption'])
    elif travel_rule=='population':travel=pop.copy()
    tourism_rows=[]
    for x in pids:
        v=tourism[x]
        for j,g in enumerate(GROUPS):setcell(x,'USE_'+g,(C[x]-v)*weights[x][j],'Consommation territoriale moins achats des non-résidents, puis clé ENNVM résidente')
        if v:setcell(x,'ROW_CUR',a[ix[x],ix['ROW_CUR']]+v,'Dépense des visiteurs reclassée en exportation du produit')
        tourism_rows.append({'product':x,'territorial':C[x],'nonresident':v,'resident_domestic':C[x]-v,'visitor_share':v/C[x]if C[x]else None,'household_key':weights[x].tolist()})
    setcell('P_TOUR_EXT','ROW_CUR',0.,'Exportations U99 retirées après reclassement par produit')
    for j,g in enumerate(GROUPS):setcell('P_TOUR_EXT','USE_'+g,p['u99_outbound_mdh']*travel[j],'Importation de voyages consommée par les résidents; proxy ENNVM')
    # Saving closes the expenditure account; no artificial transfer is added.
    for g in GROUPS:
        r=ix['USE_'+g];c=ix['USE_'+g]
        saving=float(a[r,:].sum()-(a[:,c].sum()-a[ix['CAP_'+g],c]))
        setcell('CAP_'+g,'USE_'+g,saving,'Solde du compte utilisation du revenu disponible')
        c=ix['CAP_'+g];r=ix['CAP_'+g]
        lending=float(a[r,:].sum()-(a[:,c].sum()-a[ix['FIN'],c]))
        setcell('FIN','CAP_'+g,lending,'Solde du compte de capital')
    assert maxabs(a.sum(1)-a.sum(0))<1e-6
    final=pack(newids,a);macro=getmacro(newids,a)
    assert max(abs(macro[k]-ref['macro'][k])for k in ['gdp_production','gdp_income','gdp_expenditure','production','intermediate_consumption','final_consumption','exports','imports','national_saving'])<1e-6
    assert abs(macro['saving_investment_gap'])<1e-6
    undo=a.copy()
    for change in reversed(changes):undo[ix[change['row']],ix[change['col']]]=change['before']
    reverse_error=maxabs(undo-before_u99)
    assert reverse_error<1e-6
    budget=[]
    for j,g in enumerate(GROUPS):
        cons=float(sum(a[ix[x],ix['USE_'+g]]for x in newids if x.startswith('P_')))
        budget.append({'group':g,'disposable':ref['budget']['disposable'][j],
                       'pension_adjustment':ref['budget']['pension_adjustment'][j],
                       'consumption':cons,'consumption_before_u99':ref['budget']['consumption'][j],
                       'change_consumption':cons-ref['budget']['consumption'][j],
                       'but_consumption':float(a[ix['P_BUT'],ix['USE_'+g]]),
                       'ppr_consumption':float(a[ix['P_PPR'],ix['USE_'+g]]),
                       'outbound_travel':float(a[ix['P_TOUR_EXT'],ix['USE_'+g]]),
                       'saving':float(a[ix['CAP_'+g],ix['USE_'+g]]),
                       'net_lending':float(a[ix['FIN'],ix['CAP_'+g]])})
    but={'quantity_tonnes':tonnes,'domestic_purchaser_demand':demand,'imports':im,'exports':ex,
         'subsidy':sub,'vat_full':vat_full,'vat_nondeductible':vat_nd,'tic':tic,'import_duties':duty,
         'positive_taxes':positive,'net_taxes':nettax,'margin_total':margin,'margin_trade':mg,
         'margin_transport':mh,'household_total':demand*h,'agriculture_total':demand*ag,
         'others_total':demand*o,'gas_key':gas.tolist(),'other_activity_key':otherweights.tolist(),
         'quantity_gap_tonnes':tonnes+p['trade_export_kg']/1000-p['trade_import_kg']/1000,
         'quantity_gap_share':(tonnes+p['trade_export_kg']/1000-p['trade_import_kg']/1000)/tonnes,
         'margin_trade_dh_t':mg*1e6/tonnes,'margin_transport_dh_t':mh*1e6/tonnes,
         'historical_trade_cost_dh_t':333+20+553+437.5+205.83,'split':split}
    return {'parameters':p,'phase1':phase1,'final':final,'but':but,'tourism':tourism_rows,
            'tourism_mapping':mapping,'outbound_key':travel.tolist(),'changes_u99':changes,
            'budget':budget,'macro':macro,'cd0_reaggregation_error':reaggregation,'u99_reverse_error':reverse_error}

AGGMAP={
    'AGR':['A00','A05'],'MIN':['B00'],'IAA':['CA0'],
    'IND':['CB0','CC0','CE0','CF0','CG0','CH0','CI0','CJ0','CK0','CL0','CM0'],
    'PPR':['PPR'],'BUT':['BUT'],'ENE':['DE0'],'BTP':['F00'],
    'CTR':['G00','H00'],'SER':['I00','J00','K00','L68','MN0','RS0'],
    'SNM':['O84','PQ8'],'TOUR_EXT':['TOUR_EXT']}

def aggregate(final,merge_travel=False):
    ids=final['ids'];a=np.array(final['matrix']);mp={code:group for group,codes in AGGMAP.items()for code in codes}
    if merge_travel:mp['TOUR_EXT']='SER'
    def conv(x):return x[:2]+mp[x[2:]] if x[:2]in ['P_','A_'] else x
    newid=list(dict.fromkeys(conv(x)for x in ids));T=np.zeros((len(newid),len(ids)))
    for j,x in enumerate(ids):T[newid.index(conv(x)),j]=1
    z=T@a@T.T;assert maxabs(z.sum(1)-z.sum(0))<1e-6
    d=pack(newid,z);d['mapping']={x:conv(x)for x in ids};return d

def writecsv(p,ids,a):
    with p.open('w',newline='',encoding='utf-8-sig')as f:
        w=csv.writer(f);w.writerow(['Compte']+ids)
        for x,row in zip(ids,a):w.writerow([x]+[format(float(v),'.17g')for v in row])

def main():
    RESULTS.mkdir(exist_ok=True)
    ref=json.loads((DATA/'reference_s14.json').read_text());en=json.loads((DATA/'profils_ennvm.json').read_text());p=json.loads((DATA/'parametres.json').read_text())
    d=run(ref,en,p);d['agg12']=aggregate(d['final']);d['agg11']=aggregate(d['final'],True)
    scenarios=[('Référence',{}),('Ménages 50 %',{'household_share':.50}),('Ménages 70 %',{'household_share':.70}),
               ('Ménages 80 % ancienne illustration',{'household_share':.80}),
               ('TVA agricole récupérable',{'agri_vat_nondeductible':0}),
               ('D31 CD0 intégral BUT borne haute',{'subsidy_but_mdh':19237}),
               ('Change moins 2 %',{'fx':p['fx']*.98}),('Change plus 2 %',{'fx':p['fx']*1.02}),
               ('U99 uniforme',{'tourism_rule':'proportional'}),
               ('Tourisme transport réduit 50 %',{'tourism_transport_factor':.5}),
               ('Voyages répartis selon consommation',{'outbound_rule':'consumption'}),
               ('Voyages répartis selon population',{'outbound_rule':'population'})]
    d['scenarios']=[]
    for label,kw in scenarios:
        try:
            z=run(ref,en,p,kw);d['scenarios'].append({'name':label,'changes':kw,'status':'Calculé',
                'balance_max':z['final']['balance_max'],'reaggregation_error':z['cd0_reaggregation_error'],
                'gdp':z['macro']['gdp_production'],'saving_gap':z['macro']['saving_investment_gap'],
                'but':z['but'],'budget':z['budget']})
        except ValueError as e:d['scenarios'].append({'name':label,'changes':kw,'status':'Incompatible','reason':str(e)})
    d['source_sha256']={x.name:hashlib.sha256(x.read_bytes()).hexdigest()for x in DATA.iterdir()if x.is_file()}
    (RESULTS/'resultats.json').write_text(json.dumps(d,ensure_ascii=False,indent=2,default=plain))
    for name in ['phase1','final','agg12','agg11']:writecsv(RESULTS/('MCS_'+name+'.csv'),d[name]['ids'],d[name]['matrix'])
    with (RESULTS/'journal_U99.csv').open('w',newline='',encoding='utf-8-sig')as f:
        w=csv.DictWriter(f,fieldnames=list(d['changes_u99'][0]));w.writeheader();w.writerows(d['changes_u99'])
    print(json.dumps({'but':{k:v for k,v in d['but'].items()if k not in ['split']},'macro':d['macro'],
        'budget':d['budget'],'cd0_reaggregation':d['cd0_reaggregation_error'],'u99_reverse':d['u99_reverse_error'],
        'scenarios':[(s['name'],s['status'])for s in d['scenarios']]},ensure_ascii=False,indent=2))

if __name__=='__main__':main()
