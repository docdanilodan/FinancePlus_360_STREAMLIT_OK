# -*- coding: utf-8 -*-
"""
FinancePlus - Banca Automatizzata
Installazione:
pip install streamlit pandas openpyxl xlrd reportlab matplotlib
Avvio:
streamlit run FinancePlus_Banca_Automatizzata.py
"""
import io, os, hashlib
import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage

YEARS=["2023","2024","2025","2026 BP","2027 BP"]
st.set_page_config(page_title="FinancePlus - Banca Automatizzata",page_icon="🏦",layout="wide")
st.markdown("""<style>
.stApp{background:#f5f7fb}[data-testid="stSidebar"]{background:linear-gradient(180deg,#17365D,#1F4E78)}
[data-testid="stSidebar"] *{color:white}.title{font-size:2rem;font-weight:800;color:#17365D}
.card{background:white;border:1px solid #dbe3ec;border-radius:14px;padding:16px}
.label{font-size:.82rem;color:#697586;font-weight:700}.value{font-size:1.45rem;color:#17365D;font-weight:800}
</style>""",unsafe_allow_html=True)

def div(a,b):
    try:return float(a)/float(b) if float(b)!=0 else 0.0
    except:return 0.0

def euro(x): return f"€ {float(x):,.0f}".replace(",",".")
def mult(x): return f"{float(x):.2f}x".replace(".",",")
def pct(x): return f"{float(x)*100:.1f}%".replace(".",",")

def demo():
    return pd.DataFrame({
"Voce":["Ricavi","Costi variabili","Costi fissi operativi","Altri ricavi/costi operativi","Ammortamenti e svalutazioni","Oneri finanziari","Imposte","Cassa e disponibilità","Crediti commerciali","Magazzino","Debiti commerciali","Debiti tributari/previdenziali","Immobilizzazioni nette","Patrimonio netto","Debito finanziario breve","Debito finanziario M/L","Quota capitale rimborsata","Nuovo debito richiesto","Tasso medio debito"],
"2023":[820000,-305000,-265000,12000,-52000,-18000,-39000,86000,115000,65000,98000,32000,410000,210000,82000,245000,48000,0,.045],
"2024":[910000,-337000,-286000,8000,-56000,-21000,-47000,96000,128000,70000,107000,35000,435000,245000,76000,260000,52000,0,.052],
"2025":[1030000,-389000,-315000,10000,-61000,-25000,-52000,118000,145000,78000,119000,39000,462000,292000,69000,278000,57000,0,.058],
"2026 BP":[1120000,-414000,-331000,9000,-64000,-27000,-59000,136000,158000,83000,124000,41000,488000,345000,66000,310000,61000,250000,.060],
"2027 BP":[1210000,-448000,-348000,9000,-67000,-26000,-65000,164000,171000,89000,132000,43000,505000,404000,58000,288000,65000,0,.058]})

def read_file(f):
    b=io.BytesIO(f.getvalue()); ext=os.path.splitext(f.name)[1].lower()
    if ext in [".xlsx",".xlsm"]: x=pd.ExcelFile(b,engine="openpyxl")
    elif ext==".xls": x=pd.ExcelFile(b,engine="xlrd")
    elif ext==".csv": return {"CSV":pd.read_csv(b,header=None,sep=None,engine="python")}
    else: raise ValueError("Formato non supportato")
    return {s:pd.read_excel(x,sheet_name=s,header=None) for s in x.sheet_names}

def find_values(sheets,keys):
    for sn,df in sheets.items():
        for i in range(len(df)):
            txt=" ".join(df.iloc[i].astype(str).str.lower().tolist())
            if all(k.lower() in txt for k in keys):
                nums=[]
                for v in df.iloc[i].tolist():
                    try:
                        if not pd.isna(v): nums.append(float(v))
                    except: pass
                if nums:
                    nums=nums[-5:]
                    while len(nums)<5: nums.insert(0,0)
                    return nums,f"{sn} riga {i+1}"
    return None,None

def autofill(sheets,df):
    aliases={"Ricavi":[["ricavi"],["fatturato"],["valore","produzione"]],"Ammortamenti e svalutazioni":[["ammortamenti"]],"Oneri finanziari":[["oneri","finanziari"],["interessi","passivi"]],"Imposte":[["imposte"]],"Cassa e disponibilità":[["disponibilità","liquide"],["cassa"]],"Crediti commerciali":[["crediti","clienti"]],"Magazzino":[["rimanenze"]],"Debiti commerciali":[["debiti","fornitori"]],"Patrimonio netto":[["patrimonio","netto"]]}
    out=df.copy(); log=[]
    for voce,sets in aliases.items():
        vals=src=None
        for ks in sets:
            vals,src=find_values(sheets,ks)
            if vals is not None: break
        if vals is not None:
            idx=out.index[out["Voce"]==voce][0]
            for j,y in enumerate(YEARS): out.loc[idx,y]=vals[j]
            log.append([voce,"Trovata",src])
        else: log.append([voce,"Non trovata",""])
    return out,pd.DataFrame(log,columns=["Voce","Esito","Fonte"])

def row(df,v):
    s=df.loc[df["Voce"]==v,YEARS]
    return [float(x or 0) for x in s.iloc[0].tolist()] if not s.empty else [0]*5

def calculate(df):
    ric=row(df,"Ricavi"); cv=row(df,"Costi variabili"); cf=row(df,"Costi fissi operativi")
    alt=row(df,"Altri ricavi/costi operativi"); amm=row(df,"Ammortamenti e svalutazioni")
    on=row(df,"Oneri finanziari"); imp=row(df,"Imposte"); cash=row(df,"Cassa e disponibilità")
    cred=row(df,"Crediti commerciali"); mag=row(df,"Magazzino"); dc=row(df,"Debiti commerciali")
    dfisc=row(df,"Debiti tributari/previdenziali"); imm=row(df,"Immobilizzazioni nette")
    pn=row(df,"Patrimonio netto"); db=row(df,"Debito finanziario breve")
    dml=row(df,"Debito finanziario M/L"); quota=row(df,"Quota capitale rimborsata")
    mdc=[ric[i]+cv[i] for i in range(5)]
    ebitda=[mdc[i]+cf[i]+alt[i] for i in range(5)]
    ebit=[ebitda[i]+amm[i] for i in range(5)]
    ante=[ebit[i]+on[i] for i in range(5)]
    utile=[ante[i]+imp[i] for i in range(5)]
    ccn=[cred[i]+mag[i]-dc[i]-dfisc[i] for i in range(5)]
    debt=[db[i]+dml[i] for i in range(5)]
    pfn=[debt[i]-cash[i] for i in range(5)]
    fonti=[pn[i]+pfn[i] for i in range(5)]
    varccn=[0]+[ccn[i]-ccn[i-1] for i in range(1,5)]
    capex=[abs(amm[0])]+[max(0,imm[i]-imm[i-1])+abs(amm[i]) for i in range(1,5)]
    cfads=[ebitda[i]-abs(imp[i])-varccn[i]-capex[i] for i in range(5)]
    service=[quota[i]+abs(on[i]) for i in range(5)]
    dscr=[div(cfads[i],service[i]) for i in range(5)]
    ce=pd.DataFrame({"Voce":["Ricavi","Costi variabili","Margine di contribuzione","Costi fissi operativi","Altri ricavi/costi operativi","EBITDA / MOL","Ammortamenti e svalutazioni","EBIT","Oneri finanziari","Risultato ante imposte","Imposte","Utile netto"]})
    for i,y in enumerate(YEARS): ce[y]=[ric[i],cv[i],mdc[i],cf[i],alt[i],ebitda[i],amm[i],ebit[i],on[i],ante[i],imp[i],utile[i]]
    sp=pd.DataFrame({"Voce":["Cassa","Crediti","Magazzino","Debiti commerciali","Debiti fiscali","CCN","Immobilizzazioni","Patrimonio netto","Debito lordo","PFN","Fonti","Equity ratio"]})
    for i,y in enumerate(YEARS): sp[y]=[cash[i],cred[i],mag[i],dc[i],dfisc[i],ccn[i],imm[i],pn[i],debt[i],pfn[i],fonti[i],div(pn[i],fonti[i])]
    kpi=pd.DataFrame({"KPI":["EBITDA margin","PFN/EBITDA","Debt/Equity","Equity ratio","Current ratio","Interest coverage","DSCR","ROE","Crescita ricavi"]})
    for i,y in enumerate(YEARS):
        growth=0 if i==0 else div(ric[i],ric[i-1])-1
        current=div(cash[i]+cred[i]+mag[i],dc[i]+dfisc[i]+db[i])
        kpi[y]=[div(ebitda[i],ric[i]),div(pfn[i],ebitda[i]),div(debt[i],pn[i]),div(pn[i],fonti[i]),current,div(ebit[i],abs(on[i])),dscr[i],div(utile[i],pn[i]),growth]
    scores=[]; ratings=[]; judgments=[]
    for i in range(5):
        s1=100 if dscr[i]>=1.3 else 75 if dscr[i]>=1.15 else 50 if dscr[i]>=1 else 20
        x=div(pfn[i],ebitda[i]); s2=100 if x<=2 else 80 if x<=3 else 55 if x<=4 else 25
        eq=div(pn[i],fonti[i]); s3=100 if eq>=.30 else 80 if eq>=.25 else 55 if eq>=.15 else 25
        ic=div(ebit[i],abs(on[i])); s4=100 if ic>=4 else 80 if ic>=3 else 55 if ic>=1.5 else 25
        em=div(ebitda[i],ric[i]); s5=100 if em>=.15 else 80 if em>=.12 else 55 if em>=.08 else 25
        gr=0 if i==0 else div(ric[i],ric[i-1])-1; s6=100 if gr>=.05 else 75 if gr>=0 else 50 if gr>=-.05 else 20
        sc=s1*.28+s2*.20+s3*.16+s4*.14+s5*.12+s6*.10
        scores.append(sc)
        cl="A - Ottimo" if sc>=85 else "B - Buono" if sc>=70 else "C - Medio" if sc>=55 else "D - Debole" if sc>=40 else "E - Critico"
        ratings.append(cl)
        judgments.append("Finanziabile con profilo ordinario" if sc>=70 else "Finanziabile con mitiganti o garanzie" if sc>=55 else "Richiede rafforzamento patrimoniale" if sc>=40 else "Non raccomandato")
    rating=pd.DataFrame({"Anno":YEARS,"Score":scores,"Classe":ratings,"Giudizio":judgments})
    stress=[]
    for n,se,stx in [("Base",0,0),("Pessimistico",-.12,.01),("Severo",-.22,.02),("Rialzo tassi",-.05,.025)]:
        vals=[]
        for i in [3,4]: vals.append(div(cfads[i]*(1+se),service[i]+debt[i]*stx))
        m=min(vals); es="OK banca" if m>=1.3 else "Attenzione" if m>=1.05 else "Critico"
        stress.append([n,se,stx,vals[0],vals[1],es])
    return {"ce":ce,"sp":sp,"kpi":kpi,"rating":rating,"stress":pd.DataFrame(stress,columns=["Scenario","Shock EBITDA","Shock tasso","DSCR 2026","DSCR 2027","Esito"]),"raw":{"ricavi":ric,"ebitda":ebitda,"dscr":dscr,"pfn":pfn,"scores":scores}}

def add_df(ws,df):
    fill=PatternFill("solid",fgColor="17365D"); thin=Side(style="thin",color="BFBFBF"); border=Border(left=thin,right=thin,top=thin,bottom=thin)
    for c,col in enumerate(df.columns,1):
        x=ws.cell(1,c,col); x.fill=fill; x.font=Font(color="FFFFFF",bold=True); x.border=border
    for r,rowv in enumerate(df.itertuples(index=False),2):
        for c,v in enumerate(rowv,1): ws.cell(r,c,v).border=border
    for c in range(1,len(df.columns)+1): ws.column_dimensions[get_column_letter(c)].width=22
    ws.sheet_view.showGridLines=False

def make_excel(company,sector,amount,input_df,a):
    wb=Workbook(); wb.remove(wb.active)
    ws=wb.create_sheet("00_Sintesi"); ws["A1"]="FINANCEPLUS - REPORT BANCA"; ws["A1"].font=Font(size=18,bold=True,color="FFFFFF"); ws["A1"].fill=PatternFill("solid",fgColor="17365D"); ws.merge_cells("A1:F1")
    vals=[("Azienda",company),("Settore",sector),("Finanziamento richiesto",amount),("Score 2027",a["rating"].iloc[-1]["Score"]),("Rating 2027",a["rating"].iloc[-1]["Classe"]),("Giudizio",a["rating"].iloc[-1]["Giudizio"]),("DSCR 2027",a["raw"]["dscr"][-1])]
    for i,(k,v) in enumerate(vals,3): ws.cell(i,1,k).font=Font(bold=True); ws.cell(i,2,v)
    for name,df in [("01_Input",input_df),("02_CE",a["ce"]),("03_SP",a["sp"]),("04_KPI",a["kpi"]),("05_Rating",a["rating"]),("06_Stress",a["stress"])]: add_df(wb.create_sheet(name),df)
    s=wb.create_sheet("07_Dashboard"); s.append(["Anno","Ricavi","EBITDA","DSCR","Score"])
    for i,y in enumerate(YEARS): s.append([y,a["raw"]["ricavi"][i],a["raw"]["ebitda"][i],a["raw"]["dscr"][i],a["raw"]["scores"][i]])
    ch=BarChart(); ch.title="Ricavi ed EBITDA"; ch.add_data(Reference(s,min_col=2,max_col=3,min_row=1,max_row=6),titles_from_data=True); ch.set_categories(Reference(s,min_col=1,min_row=2,max_row=6)); s.add_chart(ch,"G2")
    ln=LineChart(); ln.title="DSCR e Score"; ln.add_data(Reference(s,min_col=4,max_col=5,min_row=1,max_row=6),titles_from_data=True); ln.set_categories(Reference(s,min_col=1,min_row=2,max_row=6)); s.add_chart(ln,"G18")
    out=io.BytesIO(); wb.save(out); return out.getvalue()

def chart_img(x,y,title):
    fig,ax=plt.subplots(figsize=(8,4)); ax.plot(x,y,marker="o"); ax.set_title(title); ax.grid(alpha=.25); fig.tight_layout(); b=io.BytesIO(); fig.savefig(b,format="png",dpi=140); plt.close(fig); b.seek(0); return b

def make_pdf(company,sector,amount,a):
    out=io.BytesIO(); doc=SimpleDocTemplate(out,pagesize=A4,leftMargin=1.3*cm,rightMargin=1.3*cm,topMargin=1.2*cm,bottomMargin=1.2*cm)
    styles=getSampleStyleSheet(); r=a["rating"].iloc[-1]; pfn_e=div(a["raw"]["pfn"][-1],a["raw"]["ebitda"][-1])
    story=[Paragraph("FinancePlus - Report Bancario Automatizzato",styles["Title"]),Spacer(1,8),Paragraph(f"<b>Azienda:</b> {company}<br/><b>Settore:</b> {sector}<br/><b>Finanziamento richiesto:</b> {euro(amount)}",styles["BodyText"]),Spacer(1,10)]
    data=[["Indicatore","Valore"],["Score",f"{r['Score']:.1f}"],["Rating",r["Classe"]],["Giudizio",r["Giudizio"]],["DSCR 2027",mult(a["raw"]["dscr"][-1])],["PFN/EBITDA",mult(pfn_e)]]
    t=Table(data,colWidths=[6*cm,10*cm]); t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17365D")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.5,colors.grey),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold")]))
    story+=[t,Spacer(1,12),RLImage(chart_img(YEARS,a["raw"]["ricavi"],"Trend ricavi"),width=16*cm,height=8*cm),Spacer(1,10),RLImage(chart_img(YEARS,a["raw"]["dscr"],"Trend DSCR"),width=16*cm,height=8*cm)]
    doc.build(story); return out.getvalue()

if "input_df" not in st.session_state: st.session_state.input_df=demo()
if "log" not in st.session_state: st.session_state.log=pd.DataFrame()
st.sidebar.markdown("## 🏦 FinancePlus")
page=st.sidebar.radio("Navigazione",["Dashboard","Importa allegati","Input e mapping","Analisi","KPI e rating","Stress test","Export","Guida"])
company=st.sidebar.text_input("Ragione sociale","Azienda Demo S.r.l.")
sector=st.sidebar.text_input("Settore","PMI - Servizi")
amount=st.sidebar.number_input("Finanziamento richiesto (€)",0.0,10000000.0,250000.0,10000.0)
a=calculate(st.session_state.input_df)

if page=="Dashboard":
    st.markdown('<div class="title">Dashboard Banca</div>',unsafe_allow_html=True)
    r=a["rating"].iloc[-1]; p=div(a["raw"]["pfn"][-1],a["raw"]["ebitda"][-1])
    cols=st.columns(4)
    for col,lab,val in zip(cols,["Rating 2027","Score","DSCR 2027","PFN/EBITDA"],[r["Classe"],f'{r["Score"]:.1f}/100',mult(a["raw"]["dscr"][-1]),mult(p)]): col.markdown(f'<div class="card"><div class="label">{lab}</div><div class="value">{val}</div></div>',unsafe_allow_html=True)
    st.info(r["Giudizio"])
    c1,c2=st.columns(2)
    with c1:
        fig,ax=plt.subplots(); ax.bar(YEARS,a["raw"]["ricavi"],label="Ricavi"); ax.plot(YEARS,a["raw"]["ebitda"],marker="o",label="EBITDA"); ax.legend(); ax.tick_params(axis="x",rotation=20); st.pyplot(fig,use_container_width=True)
    with c2:
        fig,ax=plt.subplots(); ax.plot(YEARS,a["raw"]["dscr"],marker="o"); ax.axhline(1.3,linestyle="--"); ax.tick_params(axis="x",rotation=20); st.pyplot(fig,use_container_width=True)
elif page=="Importa allegati":
    st.markdown('<div class="title">Importa allegati</div>',unsafe_allow_html=True)
    fs=st.file_uploader("Carica XLSX, XLS, XLSM o CSV",type=["xlsx","xls","xlsm","csv"],accept_multiple_files=True)
    if fs:
        sheets={}; rows=[]
        for f in fs:
            try:
                sh=read_file(f); sheets.update({f"{f.name}::{k}":v for k,v in sh.items()}); rows.append([f.name,len(sh),hashlib.sha256(f.getvalue()).hexdigest()[:16],"Letto"])
            except Exception as e: rows.append([f.name,0,"",str(e)])
        st.dataframe(pd.DataFrame(rows,columns=["File","Fogli","Hash","Esito"]),use_container_width=True,hide_index=True)
        if sheets and st.button("Precompila input",type="primary"):
            st.session_state.input_df,st.session_state.log=autofill(sheets,st.session_state.input_df); st.success("Precompilazione completata"); st.rerun()
    if not st.session_state.log.empty: st.dataframe(st.session_state.log,use_container_width=True,hide_index=True)
elif page=="Input e mapping":
    st.markdown('<div class="title">Input e mapping</div>',unsafe_allow_html=True)
    edited=st.data_editor(st.session_state.input_df,use_container_width=True,hide_index=True)
    if st.button("Salva dati",type="primary"): st.session_state.input_df=edited; st.rerun()
elif page=="Analisi":
    t1,t2=st.tabs(["Conto economico","Stato patrimoniale"])
    with t1: st.dataframe(a["ce"],use_container_width=True,hide_index=True)
    with t2: st.dataframe(a["sp"],use_container_width=True,hide_index=True)
elif page=="KPI e rating":
    st.dataframe(a["kpi"],use_container_width=True,hide_index=True); st.dataframe(a["rating"],use_container_width=True,hide_index=True)
elif page=="Stress test": st.dataframe(a["stress"],use_container_width=True,hide_index=True)
elif page=="Export":
    st.download_button("Scarica Excel banca",make_excel(company,sector,amount,st.session_state.input_df,a),f"{company.replace(' ','_')}_Analisi_Banca.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)
    st.download_button("Scarica PDF banca",make_pdf(company,sector,amount,a),f"{company.replace(' ','_')}_Report_Banca.pdf","application/pdf",use_container_width=True)
else:
    st.markdown("### Procedura")
    st.write("1. Carica allegati. 2. Precompila. 3. Verifica input. 4. Controlla KPI, rating e stress test. 5. Esporta Excel e PDF.")
