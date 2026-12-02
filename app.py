import streamlit as st
import pandas as pd
import sqlite3, io, os, hashlib
from datetime import date, datetime
from pathlib import Path

st.set_page_config(page_title='Quản lý sản xuất Plastic', page_icon='🏭', layout='wide')
BASE=Path(__file__).resolve().parent
DB=BASE/'production.db'
SAMPLE=BASE/'Tracking Injection machine 1 - Copy (2).xlsx'
CORE=['MSS','Year','Date','Product Type','Machine ID Mã số Máy','Item','Cavity','Mold','Shift','W.T(hr) (Plan)','Plan (Kit)','W.T(hr) (Act)','Act (Kit)','Act (Pcs)']
NUM=['Year','Cavity','W.T(hr) (Plan)','Plan (Kit)','W.T(hr) (Act)','Act (Kit)','Act (Pcs)']
PERMS={'Hòa':('Nhập liệu',1,1,1,0,1),'Sự':('Nhập liệu',1,1,1,0,1),'Cư':('Nhập liệu',1,1,1,0,1),'Nam':('Nhập liệu',1,1,1,0,1),'Giám đốc':('Duyệt',0,0,0,1,1)}

def conn():
 c=sqlite3.connect(DB,check_same_thread=False); c.row_factory=sqlite3.Row; return c

def init_db():
 c=conn(); c.executescript('''
 CREATE TABLE IF NOT EXISTS production(id INTEGER PRIMARY KEY AUTOINCREMENT, MSS TEXT, Year INTEGER, Date TEXT, product_type TEXT, machine_id TEXT, Item TEXT, Cavity REAL, Mold TEXT, Shift TEXT, wt_plan REAL, plan_kit REAL, wt_act REAL, act_kit REAL, act_pcs REAL, approved INTEGER DEFAULT 0, created_by TEXT, created_at TEXT, updated_at TEXT, row_hash TEXT UNIQUE);
 CREATE TABLE IF NOT EXISTS item_master(Item TEXT PRIMARY KEY, Cavity REAL, Mold TEXT);
 CREATE TABLE IF NOT EXISTS permissions(name TEXT PRIMARY KEY, role TEXT, can_add INTEGER, can_edit INTEGER, can_delete INTEGER, can_approve INTEGER, can_view INTEGER);
 ''')
 for n,p in PERMS.items(): c.execute('INSERT OR IGNORE INTO permissions VALUES(?,?,?,?,?,?,?)',(n,*p))
 c.commit(); c.close()

def norm_col(x): return ' '.join(str(x).replace('\n',' ').split())
def key(s): return str(s or '').strip().lower().replace(' ','').replace('.','')
MAP={key(x):x for x in CORE}
MAP.update({'machineidmãsốmáy':'Machine ID Mã số Máy','producttype':'Product Type'})
def clean_df(df):
 df=df.copy(); df.columns=[norm_col(x) for x in df.columns]
 rename={c:MAP[key(c)] for c in df.columns if key(c) in MAP}; df=df.rename(columns=rename)
 for c in CORE:
  if c not in df: df[c]=None
 df=df[CORE].copy()
 df['Date']=pd.to_datetime(df['Date'],errors='coerce',origin='1899-12-30',unit='D').dt.strftime('%Y-%m-%d') if pd.api.types.is_numeric_dtype(df['Date']) else pd.to_datetime(df['Date'],errors='coerce').dt.strftime('%Y-%m-%d')
 for c in NUM: df[c]=pd.to_numeric(df[c],errors='coerce')
 for c in ['MSS','Product Type','Machine ID Mã số Máy','Item','Mold','Shift']:
  df[c]=df[c].fillna('').astype(str).str.strip()
 df=df[(df['MSS']!='') | (df['Item']!='')]
 return df

def hashrow(r):
 vals=[str(r.get(c,'')) for c in ['MSS','Date','Machine ID Mã số Máy','Item','Shift']]
 return hashlib.sha256('|'.join(vals).encode('utf-8')).hexdigest()
def insert_df(df,user):
 c=conn(); added=dup=0; now=datetime.now().isoformat(timespec='seconds')
 sql='''INSERT OR IGNORE INTO production(MSS,Year,Date,product_type,machine_id,Item,Cavity,Mold,Shift,wt_plan,plan_kit,wt_act,act_kit,act_pcs,created_by,created_at,updated_at,row_hash) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)'''
 for _,r in df.iterrows():
  vals=[r.get(x) for x in CORE]
  vals=[None if pd.isna(x) else x for x in vals]
  cur=c.execute(sql,(vals[0],vals[1],vals[2],vals[3],vals[4],vals[5],vals[6],vals[7],vals[8],vals[9],vals[10],vals[11],vals[12],vals[13],user,now,now,hashrow(r)))
  if cur.rowcount: added+=1
  else: dup+=1
  if vals[5]: c.execute('INSERT OR IGNORE INTO item_master(Item,Cavity,Mold) VALUES(?,?,?)',(vals[5],vals[6],vals[7]))
 c.commit(); c.close(); return added,dup

def bootstrap():
 c=conn(); n=c.execute('select count(*) from production').fetchone()[0]; c.close()
 if n==0 and SAMPLE.exists():
  try:
   x=pd.read_excel(SAMPLE,sheet_name='Total',engine='openpyxl')
   insert_df(clean_df(x),'Khởi tạo')
   try:
    m=pd.read_excel(SAMPLE,sheet_name='Defect Code OBQ',engine='openpyxl',usecols='F:H')
    m.columns=['Item','Cavity','Mold']; m=m.dropna(subset=['Item'])
    c=conn()
    for _,r in m.iterrows(): c.execute('INSERT OR REPLACE INTO item_master VALUES(?,?,?)',(str(r.Item).strip(),pd.to_numeric(r.Cavity,errors='coerce'),str(r.Mold).strip()))
    c.commit(); c.close()
   except: pass
  except Exception as e: st.warning(f'Chưa thể tự nhập file mẫu: {e}')

def permission(user):
 c=conn(); r=c.execute('select * from permissions where name=?',(user,)).fetchone(); c.close(); return dict(r)
def query(filters):
 q='select * from production where 1=1'; p=[]
 if filters['search']:
  q+=' and (MSS like ? or Item like ? or machine_id like ?)'; z='%'+filters['search']+'%'; p += [z,z,z]
 for col,k in [('Shift','shift'),('Year','year'),('Item','item')]:
  if filters[k] not in ('','Tất cả',None): q+=f' and {col}=?'; p.append(filters[k])
 if filters['start']: q+=' and Date>=?'; p.append(str(filters['start']))
 if filters['end']: q+=' and Date<=?'; p.append(str(filters['end']))
 q+=' order by Date desc,id desc'
 c=conn(); df=pd.read_sql_query(q,c,params=p); c.close(); return df

def export_xlsx(df,cols):
 out=io.BytesIO()
 rename={'product_type':'Product Type','machine_id':'Machine ID Mã số Máy','wt_plan':'W.T(hr) (Plan)','plan_kit':'Plan (Kit)','wt_act':'W.T(hr) (Act)','act_kit':'Act (Kit)','act_pcs':'Act (Pcs)'}
 d=df[cols].rename(columns=rename)
 with pd.ExcelWriter(out,engine='openpyxl') as w:
  d.to_excel(w,index=False,sheet_name='Dữ liệu xuất')
  ws=w.book['Dữ liệu xuất']; ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
  from openpyxl.styles import PatternFill,Font,Alignment
  for cell in ws[1]: cell.fill=PatternFill('solid',fgColor='1F4E78'); cell.font=Font(color='FFFFFF',bold=True); cell.alignment=Alignment(horizontal='center')
  for col in ws.columns: ws.column_dimensions[col[0].column_letter].width=min(max(len(str(x.value or '')) for x in col)+2,28)
 out.seek(0); return out

init_db(); bootstrap()
st.markdown('''<style>.block-container{padding-top:1.2rem}.stMetric{background:#f4f8fc;padding:12px;border-radius:12px;border:1px solid #dbe7f3}div[data-testid="stDataFrame"]{border:1px solid #dbe7f3;border-radius:10px}</style>''',unsafe_allow_html=True)
st.title('🏭 QUẢN LÝ DỮ LIỆU SẢN XUẤT')
names=list(PERMS); user=st.sidebar.selectbox('Người đang sử dụng',names); perm=permission(user)
st.sidebar.success(f"Quyền: {perm['role']}")
page=st.sidebar.radio('Chức năng',['Dashboard','Dữ liệu sản xuất','Nhập Excel','Thêm dữ liệu','Phân quyền'])

if page=='Dashboard':
 st.subheader('Dashboard dành cho quản lý')
 period=st.segmented_control('Kỳ báo cáo',['Ngày','Tuần','Tháng','Năm'],default='Tháng')
 c=conn(); d=pd.read_sql_query('select Date,Item,Shift,plan_kit,act_kit,act_pcs from production',c); c.close()
 d['Date']=pd.to_datetime(d.Date,errors='coerce'); d=d.dropna(subset=['Date'])
 today=pd.Timestamp.today().normalize()
 if period=='Ngày': d=d[d.Date==today]
 elif period=='Tuần': d=d[d.Date>=today-pd.Timedelta(days=6)]
 elif period=='Tháng': d=d[(d.Date.dt.year==today.year)&(d.Date.dt.month==today.month)]
 else: d=d[d.Date.dt.year==today.year]
 plan=d.plan_kit.fillna(0).sum(); act=d.act_kit.fillna(0).sum(); pcs=d.act_pcs.fillna(0).sum(); rate=act/plan*100 if plan else 0
 a,b,c1,d1=st.columns(4); a.metric('Tổng dòng',f'{len(d):,}'); b.metric('Plan (Kit)',f'{plan:,.0f}'); c1.metric('Act (Kit)',f'{act:,.0f}'); d1.metric('Tỷ lệ đạt',f'{rate:.1f}%')
 if len(d):
  g=d.groupby(d.Date.dt.date)[['plan_kit','act_kit']].sum(); st.line_chart(g)
  st.subheader('Sản lượng theo Item'); st.bar_chart(d.groupby('Item')['act_pcs'].sum().sort_values(ascending=False).head(15))
 else: st.info('Không có dữ liệu trong kỳ đã chọn.')

elif page=='Dữ liệu sản xuất':
 st.subheader('Tra cứu và quản lý dữ liệu')
 c=conn(); years=[r[0] for r in c.execute('select distinct Year from production where Year is not null order by Year desc')]; items=[r[0] for r in c.execute("select distinct Item from production where Item<>'' order by Item")]; c.close()
 r1,r2,r3,r4=st.columns(4); search=r1.text_input('Tìm MSS / Item / Máy'); shift=r2.selectbox('Ca',['Tất cả','D','N','9']); year=r3.selectbox('Năm',['Tất cả']+years); item=r4.selectbox('Item',['Tất cả']+items)
 r5,r6=st.columns(2); start=r5.date_input('Từ ngày',value=None); end=r6.date_input('Đến ngày',value=None)
 df=query({'search':search,'shift':shift,'year':year,'item':item,'start':start,'end':end})
 st.caption(f'Tổng số dòng sau lọc: {len(df):,}')
 show=['id','MSS','Year','Date','product_type','machine_id','Item','Cavity','Mold','Shift','wt_plan','plan_kit','wt_act','act_kit','act_pcs','approved']
 event=st.dataframe(df[show],use_container_width=True,height=500,hide_index=True,on_select='rerun',selection_mode='single-row')
 selected=event.selection.rows if event else []
 if selected:
  rid=int(df.iloc[selected[0]].id); row=df.iloc[selected[0]]
  st.markdown(f'**Đang chọn ID {rid}: {row.MSS} - {row.Item}**')
  b1,b2,b3=st.columns(3)
  if b1.button('🗑️ Xóa dòng',disabled=not perm['can_delete']):
   c=conn(); c.execute('delete from production where id=?',(rid,)); c.commit(); c.close(); st.success('Đã xóa dữ liệu.'); st.rerun()
  if b2.button('✅ Duyệt',disabled=not perm['can_approve']):
   c=conn(); c.execute('update production set approved=1,updated_at=? where id=?',(datetime.now().isoformat(timespec='seconds'),rid)); c.commit(); c.close(); st.success('Đã duyệt.'); st.rerun()
  with st.expander('Sửa dòng đang chọn'):
   with st.form('edit'):
    e1=st.text_input('MSS',row.MSS); e2=st.date_input('Ngày',pd.to_datetime(row.Date).date() if row.Date else date.today()); e3=st.text_input('Item',row.Item); e4=st.selectbox('Shift',['D','N','9'],index=['D','N','9'].index(row.Shift) if row.Shift in ['D','N','9'] else 0); e5=st.number_input('Act (Kit)',value=float(row.act_kit or 0)); ok=st.form_submit_button('Lưu thay đổi',disabled=not perm['can_edit'])
    if ok:
     c=conn(); c.execute('update production set MSS=?,Date=?,Item=?,Shift=?,act_kit=?,updated_at=? where id=?',(e1,str(e2),e3,e4,e5,datetime.now().isoformat(timespec='seconds'),rid)); c.commit(); c.close(); st.success('Đã lưu thay đổi.'); st.rerun()
 cols=st.multiselect('Chọn cột muốn xuất',show,default=[x for x in show if x not in ['id','approved']])
 if cols: st.download_button('⬇️ Xuất Excel theo dữ liệu đã lọc',export_xlsx(df,cols),file_name=f'du_lieu_san_xuat_{date.today()}.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

elif page=='Nhập Excel':
 st.subheader('Nhập dữ liệu từ Excel')
 st.info('Ứng dụng sẽ thêm dòng mới vào cơ sở dữ liệu, không xóa dữ liệu cũ. Dòng trùng MSS + Ngày + Máy + Item + Ca sẽ được bỏ qua.')
 up=st.file_uploader('Chọn file .xlsx',type=['xlsx'])
 if up:
  xls=pd.ExcelFile(up,engine='openpyxl'); sheet=st.selectbox('Chọn sheet chứa dữ liệu',xls.sheet_names,index=xls.sheet_names.index('Total') if 'Total' in xls.sheet_names else 0)
  raw=pd.read_excel(up,sheet_name=sheet,engine='openpyxl'); cleaned=clean_df(raw); st.write('Xem trước',cleaned.head(20))
  if st.button('Bắt đầu nhập dữ liệu',type='primary',disabled=not perm['can_add']):
   added,dup=insert_df(cleaned,user); st.success(f'Nhập thành công {added:,} dòng. Bỏ qua {dup:,} dòng trùng.')

elif page=='Thêm dữ liệu':
 st.subheader('Thêm một dòng sản xuất')
 c=conn(); masters=pd.read_sql_query('select * from item_master order by Item',c); c.close(); items=masters.Item.tolist()
 with st.form('add'):
  c1,c2,c3=st.columns(3); mss=c1.text_input('MSS*'); dt=c2.date_input('Ngày*'); shift=c3.selectbox('Shift*',['D','N','9'])
  c4,c5,c6=st.columns(3); item=c4.selectbox('Item*',items,accept_new_options=True); machine=c5.text_input('Machine ID / Mã số máy'); ptype=c6.selectbox('Product Type',['Injection','Extruder'])
  match=masters[masters.Item==item]; cavity=float(match.Cavity.iloc[0]) if len(match) and pd.notna(match.Cavity.iloc[0]) else 0.0; mold=str(match.Mold.iloc[0]) if len(match) else ''
  c7,c8=st.columns(2); cavity=c7.number_input('Cavity',value=cavity); mold=c8.text_input('Mold',value=mold)
  c9,c10,c11,c12,c13=st.columns(5); wp=c9.number_input('W.T Plan',min_value=0.0); pk=c10.number_input('Plan Kit',min_value=0.0); wa=c11.number_input('W.T Act',min_value=0.0); ak=c12.number_input('Act Kit',min_value=0.0); ap=c13.number_input('Act Pcs',min_value=0.0)
  ok=st.form_submit_button('💾 Lưu dữ liệu',type='primary',disabled=not perm['can_add'])
  if ok:
   if not mss or not item: st.error('MSS và Item là bắt buộc.')
   else:
    row=pd.DataFrame([[mss,dt.year,str(dt),ptype,machine,item,cavity,mold,shift,wp,pk,wa,ak,ap]],columns=CORE); a,d=insert_df(row,user)
    st.success('Đã thêm dữ liệu.' if a else 'Dòng này đã tồn tại, không thêm trùng.')

else:
 st.subheader('Phân quyền người dùng')
 st.warning('Chế độ không mật khẩu phù hợp dùng nội bộ và không phải bảo mật danh tính. Người dùng chọn tên ở thanh bên.')
 c=conn(); p=pd.read_sql_query('select * from permissions',c); c.close(); st.dataframe(p,use_container_width=True,hide_index=True)
 st.caption('Mặc định: Hòa, Sự, Cư, Nam được xem/thêm/sửa; Giám đốc được xem/duyệt. Quyền có thể chỉnh trực tiếp trong bảng permissions của SQLite khi triển khai chính thức.')
