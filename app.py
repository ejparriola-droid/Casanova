import io
import re
import hmac
import unicodedata
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo
import pandas as pd
import altair as alt
import html
import requests
import streamlit as st

st.set_page_config(page_title='Casanova | Control de unidades', layout='wide')
API='http://186.96.185.112:4000/api/logUnits/flotaVehicular/download'
BASE=Path('concentrado.xlsx')
GENERAL=['Marca','LINEA','MODELO','SERIE','PLACA','UNIDAD NEGOCIO','NOMBRE DEL CLIENTE','ID / Contrato','Contrato Licitacion','Sucursal','GPS','ALMACÉN','ESTATUS','SUBESTATUS']
COLORS={'Verde':'#198754','Rojo':'#dc3545','Amarillo':'#e5b500','Rosa':'#d64d91','Naranja':'#e47712','Azul':'#247ce0','Negro':'#20252e','Sin información':'#64748b'}
LABELS=dict(zip(COLORS,['Disponible según registros','Taller / mantenimiento','Trámites','Siniestros','Refacciones','Hojalatería y pintura','Seminuevos','Procesos no confirmados']))
st.markdown('''<style>
.stApp {color:var(--text-color)} .stApp [data-testid="stMain"] {color:var(--text-color)} .block-container{max-width:1500px;padding-top:2rem} .hero{background:#203668;color:white;padding:20px;border-radius:14px;margin-bottom:15px}.hero b{color:#ffbf00;font-size:26px}.hero h2{color:white;margin:0;font-size:22px} div[data-testid="stMetric"]{background:white;border:1px solid #dce4ee;border-radius:12px;padding:14px} div[data-testid="stMetric"] *{color:#17365d} .stButton button{min-height:48px;white-space:normal} .stButton button[kind="primary"]{background:#203668;color:white;border:2px solid #ffbf00} @media(max-width:700px){.block-container{padding:1rem}.hero h2{font-size:17px}div[data-testid="stHorizontalBlock"]{flex-wrap:wrap}div[data-testid="stColumn"]{min-width:140px!important;flex:1 1 140px!important}}
 
.stApp, [data-testid="stMain"] {background:#f4f7fb!important;color:#17365d!important} [data-testid="stSidebar"]{background:#e8eef7!important} [data-testid="stHeader"]{background:#f4f7fb!important} .stApp h1,.stApp h2,.stApp h3,.stApp p,.stApp label{color:#17365d} .hero h2{color:white!important} .kpi{background:white;border:1px solid #dbe4ef;border-radius:14px;padding:15px;min-height:112px;display:flex;align-items:center;gap:12px;box-shadow:0 2px 8px #17365d0b}.kpi.active{border:3px solid #e5b500;background:#fff9e6}.kpi .num{font-size:32px;font-weight:800;color:#203668;line-height:1.2}.kpi .lbl{font-size:14px;font-weight:700;color:#203668}.kpi small{color:#53657b}.kpi svg{width:58px;flex-shrink:0}.stButton button[kind="secondary"]{background:white;color:#17365d;border:1px solid #b7c6d9}.stButton button[kind="primary"]{color:white!important}.stButton button[kind="primary"] p{color:white!important}
.base-notice{background:#fff4ce!important;color:#503b00!important;border:1px solid #e5c45a;border-radius:9px;padding:14px 18px;margin:8px 0 16px;font-weight:600;line-height:1.5}
</style>''',unsafe_allow_html=True)

def norm(x):
    return ''.join(c for c in unicodedata.normalize('NFKD',str(x)) if not unicodedata.combining(c)).upper().strip()
def key(x): return re.sub(r'[^A-Z0-9]','',norm(x)) if present(x) else ''
def present(x): return not pd.isna(x) and norm(x) not in ('','NAN','NONE','NULL','NAT','SIN INFORMACION','SIN DATO','NO APLICA','-','0','NO','FALSE')
def clean(df):
    df=df.copy(); df.columns=[' '.join(str(c).split()) for c in df.columns]; return df

def col(df,c):
    matches={norm(x):x for x in df.columns}; actual=matches.get(norm(c)); return df[actual] if actual is not None else pd.Series(pd.NA,index=df.index)
def vals(df,c): return list(dict.fromkeys(str(x).strip() for x in col(df,c) if present(x)))
def anyval(df,cols): return any(vals(df,c) for c in cols)
def first(df,c):
    v=vals(df,c); return v[0] if v else None

def view(df): return df.drop(columns=[c for c in df if c.startswith('_') or norm(c)=='VERSION'],errors='ignore')
def excel(df):
    b=io.BytesIO(); view(df).to_excel(b,index=False,engine='openpyxl'); return b.getvalue()
def table(df,name):
    d=view(df); st.dataframe(d,hide_index=True,use_container_width=True); st.download_button('Descargar Excel',excel(d),name+'.xlsx',key='download_'+name)

user = 'Casanova'
password = 'Casanova.50-'
if not st.session_state.get('auth'):
    st.markdown("""<style>
    .block-container{max-width:460px!important;padding-top:clamp(32px,10vh,110px)!important;padding-left:20px!important;padding-right:20px!important}
    [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"]{display:none!important}
    .login-brand{background:#203668;border-radius:18px 18px 0 0;padding:30px 20px;text-align:center;border-bottom:5px solid #ffbf00}
    .login-brand .wordmark{font-size:34px;font-weight:800;letter-spacing:1px;color:white}
    .login-brand .wordmark span{color:#ffbf00}
    .login-brand .subtitle{color:white;font-size:14px;margin-top:10px}
    [data-testid="stForm"]{background:white!important;border:1px solid #dbe4ef!important;border-radius:14px!important;padding:24px!important;box-shadow:0 8px 28px #17365d12}
    [data-testid="stTextInput"] [data-baseweb="input"], [data-testid="stTextInput"] [data-baseweb="base-input"], [data-testid="stTextInput"] input{background:#f4f7fb!important;color:#17365d!important;caret-color:#17365d!important}
    [data-testid="stTextInput"] button{background:#f4f7fb!important;color:#17365d!important}
    [data-testid="stTextInput"] svg{fill:#17365d!important}
    [data-testid="stFormSubmitButton"] button{background:#203668!important;color:white!important;border:1px solid #203668!important;min-height:48px;border-radius:9px!important}
    [data-testid="stFormSubmitButton"] button p{color:white!important;font-weight:700}
    .login-footer{text-align:center;color:#53657b;font-size:12px;margin-top:12px}
    </style><div class="login-brand"><div class="wordmark">CASANO<span>VA</span></div><div class="subtitle">CONTROL DE UNIDADES EN PISO<br>Centenario · Lala</div></div>""", unsafe_allow_html=True)
    with st.form('login'):
        st.subheader('Iniciar sesión')
        st.caption('Ingresa tus credenciales para continuar.')
        u=st.text_input('Usuario',placeholder='Escribe tu usuario')
        p=st.text_input('Contraseña',type='password',placeholder='Escribe tu contraseña')
        ok=st.form_submit_button('Iniciar sesión',use_container_width=True)
        if ok:
            if hmac.compare_digest(u.strip().encode(),user.encode()) and hmac.compare_digest(p.encode(),password.encode()):
                st.session_state.auth=True
                st.rerun()
            else:
                st.error('Usuario o contraseña incorrectos.')
    st.markdown('<div class="login-footer">Acceso exclusivo para personal autorizado · Casanova 2.0</div>',unsafe_allow_html=True)
    st.stop()

@st.cache_data(show_spinner=False)
def load_local(mtime):
    a=clean(pd.read_excel(BASE,sheet_name='concentrado')); r=clean(pd.read_excel(BASE,sheet_name='Refacciones'))
    if not any(norm(c)=='SERIE' for c in a) or not any(norm(c)=='SERIE' for c in r): raise ValueError('Falta SERIE en una hoja')
    return a,r

def fetch():
    response=requests.get(API,timeout=(10,90)); response.raise_for_status()
    a=clean(pd.read_excel(io.BytesIO(response.content)))
    aliases={'LINEA':['Linea'],'UNIDAD NEGOCIO':['Unidad de Negocio'],'NOMBRE DEL CLIENTE':['Nombre Cliente'],'ALMACÉN':['Almacen']}
    for c in GENERAL:
        for alias in [c]+aliases.get(c,[]):
            if any(norm(x)==norm(alias) for x in a): a[c]=col(a,alias); break
    required=['SERIE','ALMACÉN','ESTATUS','SUBESTATUS']
    if any(c not in a for c in required): raise ValueError('La API no contiene las columnas obligatorias')
    a['_id']=a['SERIE'].map(key); a=a[a['_id']!='']
    if a.empty: raise ValueError('API sin series válidas')
    if a['_id'].duplicated().any():
        for _,g in a[a['_id'].duplicated(False)].groupby('_id'):
            if any(len(vals(g,c))>1 for c in required[1:]): raise ValueError('API con almacén o estatus contradictorios para una serie')
    return a.drop_duplicates('_id')

st.markdown('<div class="hero"><b>CASANOVA</b><h2>CONTROL DE UNIDADES EN PISO</h2>Centenario · Lala | Monitoreo estratégico</div>',unsafe_allow_html=True)
with st.sidebar:
    st.header('Casanova 2.0')
    page=st.radio('Menú',['Dashboard','Control de conos','Consultar unidad','Refacciones','Seminuevos'])
    if st.button('Actualizar base maestra',use_container_width=True):
        try:
            with st.spinner('Descargando y validando API...'): fresh=fetch()
            st.session_state.api=fresh; st.session_state.updated=datetime.now(ZoneInfo('America/Mexico_City')).strftime('%d/%m/%Y %H:%M'); st.success('Base actualizada')
        except Exception as e: st.error(f'No se actualizó: {e}. Se conserva la base anterior de esta sesión.')
    st.caption('API: '+st.session_state.get('updated','Sin actualizar en esta sesión'))
    if st.button('Cerrar sesión'): st.session_state.clear(); st.rerun()
try: raw,refs=load_local(BASE.stat().st_mtime)
except Exception as e: st.error(f'Error al leer concentrado.xlsx: {e}'); st.stop()
if 'api' not in st.session_state: st.markdown('<div class="base-notice">⚠ Usando concentrado local. Actualiza la base maestra para consultar el almacén y estatus actuales.</div>',unsafe_allow_html=True)

M=['Mantenimiento.FOLIO','Mantenimiento.FECHA DE CREACION DEL FOLIO','Mantenimiento.ESTATUS DEL FOLIO','Mantenimiento.PROVEEDOR','Mantenimiento.dias']
G=['Gestoria','Estatus poliza','Piso','Gestorías1.Folio','Gestorías1.Fecha de creación','Gestorías1.Estado de atención','Gestorías1.Conceptos','Gestorías1.Personalizado']
Z=['Ziga_Talleres.Folio','Ziga_Talleres.Estatus','Ziga_Talleres.Área del taller activa','Ziga_Talleres.Ejecutivo responsable','Ziga_Talleres.Fecha de ingreso','Ziga_Talleres.dias']
S=['Siniestro','Siniestros2.CATEGORIA','Siniestros2.dias','Siniestros2.ETAPA','Siniestros2.FECHA APERTURA','Siniestros2.FECHA SINIESTRO']
R=['Taller','Folio WS','Serie','Placa','Tipo de vehículo','Marca','Línea','Modelo','Área','Actividad','Refacción','Cantidad','Comentarios','Estatus Refacción','Persona Alta','Fecha de Alta','Hora Alta','Persona Inicio','Fecha Inicio','Hora Inicio','Persona Eliminación','Fecha Eliminación','Hora Eliminación']
def fields(df,cols): return pd.DataFrame({c:col(df,c) for c in cols},index=df.index)
def hyp(x): return bool(re.search(r'\bH\s*Y\s*P\b',norm(x))) if present(x) else False

def build(raw,refs,api):
    raw=raw.copy(); raw['_id']=col(raw,'SERIE').map(key); raw=raw[raw['_id']!='']
    refs=refs.copy(); refs['_id']=col(refs,'Serie').map(key); refs=refs[(refs['_id']!='') & col(refs,'Estatus Refacción').map(lambda x:norm(x)=='SOLICITADA')]
    groups=dict(tuple(raw.groupby('_id'))); rg=dict(tuple(refs.groupby('_id'))); ag={} if api is None else dict(tuple(api.groupby('_id')))
    rows=[]; details={}
    for i in dict.fromkeys([*groups,*ag]):
        g=groups.get(i,raw.iloc[:0]); a=ag.get(i,pd.DataFrame()); r=rg.get(i,refs.iloc[:0]); row={'_id':i,'_known':not g.empty}
        for c in GENERAL:
            row[c]=first(a,c) if not a.empty and any(norm(x)==norm(c) for x in a) else first(g,c)
        days=pd.to_numeric(col(g,'DÍAS EN PISO'),errors='coerce'); row['DÍAS EN PISO']=days.max() if not days.empty else float('nan')
        d=row['DÍAS EN PISO']; row['Antigüedad']='Sin información' if pd.isna(d) else 'Crítica' if d>=60 else 'Alerta' if d>=30 else 'Normal'
        wh=' '.join(norm(row['ALMACÉN']).split()); row['Patio']={'CENTENARIO':'Centenario','CENTENARIO 2':'Lala','LALA':'Lala'}.get(wh,'Otro')
        blue=col(g,'Mantenimiento.PROVEEDOR').map(hyp); red=g.loc[~blue]; b=g.loc[blue]
        flags={'Rojo':anyval(red,M) or anyval(g,[Z[0]]),'Azul':bool(blue.any()),'Amarillo':anyval(g,['Gestorías1.Folio']),'Rosa':anyval(g,S[1:]),'Naranja':not r.empty,'Negro':'SEMINUEVO' in norm(row['UNIDAD NEGOCIO']),'Sin información':g.empty}
        flags['Verde']=not any(flags.values()); row.update({'_'+c:v for c,v in flags.items()}); row['Conos']=' · '.join(c for c in COLORS if flags[c]); row['Folios mantenimiento']=', '.join(vals(g,M[0])); row['Folios WS']=', '.join(vals(g,Z[0])); row['Folios gestoría']=', '.join(vals(g,'Gestorías1.Folio')); row['Referencia siniestro']=', '.join(vals(g,'Siniestro')); row['Folios refacciones']=', '.join(vals(r,'Folio WS')); details[i]=(g,r,red,b)
        rows.append(row)
    return pd.DataFrame(rows),details,refs

units,details,refs=build(raw,refs,st.session_state.get('api'))
if units.empty: st.warning('No hay series válidas'); st.stop()
# La API es autoridad para unidades encontradas; las ausentes se conservan con advertencia.
if 'api' in st.session_state:
    missing=~units['_id'].isin(st.session_state.api['_id']); units['Fuente']=missing.map({True:'Solo concentrado (no confirmada en API)',False:'API actualizada'})
else: units['Fuente']='Concentrado local'
units['Patio confirmado']=units['Patio']
if 'api' in st.session_state: units.loc[missing,'Patio confirmado']='No confirmado'
pool=units[units['Patio confirmado'].isin(['Centenario','Lala'])].copy()
if 'api' in st.session_state and missing.any(): st.caption(f'{int(missing.sum())} series no encontradas en API: consultables, excluidas de totales actuales.')

def show_unit(i):
    row=units.loc[units['_id']==i].iloc[0]; g,r,red,b=details[i]
    st.subheader(f"{row['PLACA'] or 'Sin placa'} | {row['LINEA'] or ''} {row['MODELO'] or ''}")
    st.metric('Días en piso','Sin información' if pd.isna(row['DÍAS EN PISO']) else int(row['DÍAS EN PISO']))
    st.write('**Conos asignados:** '+row['Conos']); st.caption(row['Fuente'])
    st.dataframe(pd.DataFrame({'Campo':GENERAL,'Valor':[str(row[c]) if present(row[c]) else 'Sin información' for c in GENERAL]}),hide_index=True,use_container_width=True)
    for c in COLORS:
        if not row['_'+c]: continue
        st.markdown(f'<h3 style="color:{COLORS[c]}">● {c} — {LABELS[c]}</h3>',unsafe_allow_html=True)
        sections={'Rojo':[(red,M),(g,Z)],'Azul':[(b,M)],'Amarillo':[(g,G)],'Rosa':[(g,S)],'Naranja':[(r,R)],'Negro':[(g,M+Z+G+S),(r,R)]}.get(c,[])
        for frame,columns in sections:
            d=fields(frame,columns); d=d[d.apply(lambda x:any(present(v) for v in x),axis=1)].drop_duplicates()
            if not d.empty: st.dataframe(d,hide_index=True,use_container_width=True)
        if c=='Rosa': st.caption('Siniestro: referencia disponible en concentrado; no se inventa folio.')
    if not g.empty:
        with st.expander('Información adicional del concentrado'): st.dataframe(view(g),hide_index=True,use_container_width=True)
    st.download_button('Descargar ficha completa',excel(pd.DataFrame([row])),f'{i}.xlsx',key='ficha_'+i)

def choose_unit(df,k):
    if df.empty: return
    options={r['_id']:f"{r['PLACA'] or 'Sin placa'} | {r['SERIE']} | {r['LINEA'] or ''}" for _,r in df.iterrows()}
    selected=st.selectbox('Consultar detalle de unidad',list(options),format_func=options.get,key='unit_'+k,index=None,placeholder='Selecciona una unidad')
    if selected: show_unit(selected)

def filters(df,k):
    c1,c2,c3=st.columns(3)
    with c1: patio=st.selectbox('Patio',['Todos','Centenario','Lala'],key=k+'patio')
    with c2: age=st.selectbox('Antigüedad',['Todas','Normal','Alerta','Crítica','Sin información'],key=k+'age')
    with c3: cone=st.selectbox('Cono',['Todos',*COLORS],key=k+'cone')
    if patio!='Todos': df=df[df['Patio']==patio]
    if age!='Todas': df=df[df['Antigüedad']==age]
    if cone!='Todos': df=df[df['_'+cone]]
    for c in ['ESTATUS','SUBESTATUS']:
        options=sorted(df[c].dropna().astype(str).unique()); sel=st.multiselect(c,options,key=k+c)
        if sel: df=df[df[c].astype(str).isin(sel)]
    return df

def cards(df,k,items):
    state=k+'selected'; selected=st.session_state.get(state,'Todas')
    if selected not in [x[0] for x in items]: selected='Todas'
    for start in range(0,len(items),3):
        cols=st.columns(3)
        for slot,(name,mask) in zip(cols,items[start:start+3]):
            with slot:
                colorname=next((c for c in COLORS if name==c or name.endswith(' '+c)),None)
                color=COLORS.get(colorname,'#203668')
                svg=f'<svg viewBox="0 0 80 80"><path d="M8 54L38 37L74 55L43 76Z" fill="{color}"/><path d="M29 10L47 10L62 54L41 68L17 54Z" fill="{color}"/><path d="M29 10L38 16L41 68L17 54Z" fill="white" opacity=".22"/><ellipse cx="38" cy="10" rx="9" ry="4" fill="{color}"/><ellipse cx="38" cy="10" rx="5" ry="2" fill="black" opacity=".35"/></svg>' if colorname and k.endswith('cones') and colorname!='Sin información' else ''
                label=colorname or ('TOTAL DE UNIDADES' if name=='Todas' and k.endswith('total') else name)
                desc=LABELS.get(colorname,'Series únicas') if k.endswith('cones') else 'Series únicas'
                st.markdown(f'<div class="kpi {"active" if selected==name else ""}">{svg}<div><div class="lbl">{html.escape(label.upper())}</div><div class="num">{int(mask.sum()):,}</div><small>{html.escape(desc)}</small></div></div>',unsafe_allow_html=True)
                if st.button('✓ Seleccionado' if selected==name else 'Consultar unidades',key=k+name,type='primary' if selected==name else 'secondary',use_container_width=True): st.session_state[state]=name; st.rerun()
    st.caption('Indicador seleccionado: '+selected)
    if st.button('Limpiar selección',key=k+'clear'): st.session_state[state]='Todas'; st.rerun()
    return df[next((m for n,m in items if n==selected),pd.Series(True,index=df.index))]

def list_units(df,k):
    cols=['PLACA','SERIE','Marca','LINEA','MODELO','ALMACÉN','ESTATUS','SUBESTATUS','DÍAS EN PISO','Conos','Folios mantenimiento','Folios WS','Folios gestoría','Referencia siniestro','Folios refacciones']
    st.write(f'**{len(df)} unidades únicas**'); table(df[cols].sort_values('DÍAS EN PISO',ascending=False),k); choose_unit(df,k)

if page=='Consultar unidad':
    q=st.text_input('Placa o serie completa o parcial'); q=key(q)
    if q:
        found=units[units['SERIE'].map(key).str.contains(q,regex=False)|units['PLACA'].map(key).str.contains(q,regex=False)]
        if len(found)==1: show_unit(found.iloc[0]['_id'])
        elif found.empty: st.info('No se encontró la unidad')
        else: choose_unit(found,'search')
    else: st.info('Escribe una placa o serie para consultar sus conos y folios.')
elif page=='Refacciones':
    d=filters(pool,'ref'); r=refs[refs['_id'].isin(d['_id'])].copy(); talleres=sorted(col(r,'Taller').dropna().astype(str).unique()); t=st.multiselect('Taller',talleres)
    if t: r=r[col(r,'Taller').astype(str).isin(t)]
    r['Días desde solicitud']=(pd.Timestamp.now(tz='America/Mexico_City').tz_localize(None).normalize()-pd.to_datetime(col(r,'Fecha de Alta'),errors='coerce',dayfirst=True).dt.normalize()).dt.days
    c=st.columns(3); c[0].metric('Unidades',r['_id'].nunique()); c[1].metric('Folios WS',len(vals(r,'Folio WS'))); c[2].metric('Cantidad solicitada',pd.to_numeric(col(r,'Cantidad'),errors='coerce').sum()); table(r,'refacciones'); choose_unit(d[d['_id'].isin(r['_id'])],'ref')
else:
    d=filters(pool,page)
    if page=='Seminuevos': d=d[d['_Negro']]
    st.subheader('Total de unidades en piso' if page!='Seminuevos' else 'Unidades seminuevas')
    allmask=pd.Series(True,index=d.index)
    d=cards(d,page+'total',[('Todas',allmask),('Centenario',d['Patio']=='Centenario'),('Lala',d['Patio']=='Lala')])
    st.subheader('Comparativo Centenario y Lala')
    if not d.empty:
        chart_data=d['Patio'].value_counts().reindex(['Centenario','Lala'],fill_value=0).rename_axis('Patio').reset_index(name='Unidades')
        base=alt.Chart(chart_data).encode(y=alt.Y('Patio:N',sort=['Centenario','Lala'],title=None,axis=alt.Axis(labelFontWeight='bold',labelColor='#203668')))
        bars=base.mark_bar(cornerRadiusEnd=6,size=24).encode(x=alt.X('Unidades:Q',title=None,axis=None),color=alt.Color('Patio:N',legend=None,scale=alt.Scale(domain=['Centenario','Lala'],range=['#174A7E','#E5B500'])),tooltip=['Patio:N','Unidades:Q'])
        labels=base.mark_text(align='left',dx=7,fontWeight='bold',color='#203668').encode(x='Unidades:Q',text='Unidades:Q')
        st.altair_chart((bars+labels).properties(height=110,padding={'right':40}).configure_view(strokeWidth=0).configure(background='transparent'),use_container_width=True,theme=None)
    else:
        st.info('Sin unidades para estos filtros')
    st.subheader('Antigüedad en piso'); d=cards(d,page+'days',[('Todas',pd.Series(True,index=d.index))]+[(n,d['Antigüedad']==n) for n in ['Normal','Alerta','Crítica','Sin información']])
    st.subheader('Conos de identificación'); st.caption('Una unidad puede tener varios conos. Los indicadores cuentan series únicas, no folios.')
    icons=dict(zip(COLORS,['🟢','🔴','🟡','🩷','🟠','🔵','⚫','⚪']))
    d=cards(d,page+'cones',[('Todas',pd.Series(True,index=d.index))]+[(icons[c]+' '+c,d['_'+c]) for c in COLORS])
    if st.session_state.get(page+'cones'+'selected')=='⚫ Negro':
        st.subheader('Zoom de seminuevos'); d=cards(d,page+'zoom',[('Todas',pd.Series(True,index=d.index)),('Sin pendientes conocidos',~d[['_'+c for c in ['Rojo','Azul','Amarillo','Rosa','Naranja','Sin información']]].any(axis=1))]+[(c,d['_'+c]) for c in ['Rojo','Azul','Amarillo','Rosa','Naranja','Sin información']])
    list_units(d,page)
st.caption('Casanova | Clasificación digital basada en registros disponibles; no confirma la colocación física de conos.')
