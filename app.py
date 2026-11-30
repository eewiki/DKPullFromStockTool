import csv,json,os,re,sys,uuid,threading,datetime,tkinter as tk
from copy import deepcopy
from tkinter import ttk,filedialog,messagebox,simpledialog
from urllib.parse import urlparse
import requests
try:
 import truststore; truststore.inject_into_ssl()
except ImportError: truststore=None
from bs4 import BeautifulSoup
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.utils import get_column_letter
APP='Pull From Stock Tool';VER='V1.0_beta10';HEADERS=['Quantity','Part Number','Description','Purpose','Location','Department','Account','Project Code','Cref'];DEFAULT={'id':'7300','name':'7300 Default','location':'101','department':'7300','account':'62014'};DK_RED='#CC0000';INK='#202124';MUTED='#5F6368';CANVAS='#F7F7F8';BORDER='#DADCE0'
def clean(v):return re.sub(r'\s+',' ',str(v or '')).strip()
def norm(v):return re.sub(r'[^a-z0-9]','',clean(v).lower())
def qty(v):
 s=clean(v)
 if not re.fullmatch(r'\d+',s) or not 1<=int(s)<=99999:raise ValueError('Quantity must be a whole number from 1 to 99,999.')
 return int(s)
def store():
 p=os.path.join(os.environ.get('LOCALAPPDATA',os.path.expanduser('~')),'DigiKeyPullFromStockTool');os.makedirs(p,exist_ok=True);return p
def load_json(name,fallback):
 try:return json.load(open(os.path.join(store(),name),encoding='utf8'))
 except:return fallback
def save_json(name,data):
 p=os.path.join(store(),name);t=p+'.tmp';open(t,'w',encoding='utf8').write(json.dumps(data,indent=2));os.replace(t,p)
def center(w,parent,width=None,height=None):
 parent.update_idletasks();w.update_idletasks();ww=width or w.winfo_reqwidth();hh=height or w.winfo_reqheight();x=parent.winfo_rootx()+max(0,(parent.winfo_width()-ww)//2);y=parent.winfo_rooty()+max(0,(parent.winfo_height()-hh)//2);w.geometry(f'{ww}x{hh}+{x}+{y}');w.transient(parent);w.lift();w.focus_force()
def fetch(url):
 p=urlparse(clean(url))
 if p.scheme not in ('http','https') or 'digikey.' not in p.netloc.lower():raise ValueError('Enter a complete DigiKey URL.')
 r=requests.get(url,headers={'User-Agent':'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124 Safari/537.36'},timeout=25,allow_redirects=True);r.raise_for_status();return r
def product(html):
 s=BeautifulSoup(html,'html.parser');pn=de=''
 for t in s.find_all('script',attrs={'type':'application/ld+json'}):
  try:
   o=json.loads(t.string or t.get_text() or '{}');xs=o if isinstance(o,list) else [o]
   for x in xs:
    if isinstance(x,dict):
     for y in (x.get('@graph',[]) if isinstance(x.get('@graph',[]),list) else [])+[x]:
      if isinstance(y,dict) and str(y.get('@type','')).lower()=='product':pn=clean(y.get('sku') or y.get('mpn'));de=clean(y.get('description') or y.get('name'))
  except:pass
 if not pn:
  m=re.search(r'\b[A-Z0-9][A-Z0-9._/+()-]{2,}-ND\b',s.get_text(' '),re.I);pn=m.group(0) if m else ''
 return pn,de
def cart(html):
 s=BeautifulSoup(html,'html.parser');out=[]
 for table in s.find_all('table'):
  rows=table.find_all('tr');
  if not rows:continue
  h=[norm(x.get_text(' ')) for x in rows[0].find_all(['th','td'])]
  if 'quantity' not in h or 'partnumber' not in h:continue
  qi,pi=h.index('quantity'),h.index('partnumber');di=h.index('description') if 'description' in h else -1;ci=h.index('customerreference') if 'customerreference' in h else -1
  for tr in rows[1:]:
   c=tr.find_all(['td','th'])
   if len(c)>max(qi,pi) and clean(c[pi].get_text(' ')):out.append({'Quantity':clean(c[qi].get_text(' ')),'Part Number':clean(c[pi].get_text(' ')),'Description':clean(c[di].get_text(' ')) if di>=0 else '','Customer Reference':clean(c[ci].get_text(' ')) if ci>=0 else ''})
 return out
class App(tk.Tk):
 def __init__(self):
  super().__init__();self.title('DigiKey Pull From Stock Tool');self.geometry('1400x820');self.minsize(1040,650);self._app_icon=None
  try:
   icon_path=os.path.join(getattr(sys,'_MEIPASS',os.path.dirname(__file__)),'pull_from_stock_icon.png');self._app_icon=tk.PhotoImage(file=icon_path);self.iconphoto(True,self._app_icon)
  except Exception:pass
  self.rows=[];self.undo=[];self.profiles=[];self.pid='7300';self.history=load_json('history.json',{'Purpose':['Department Use'],'Project Code':[],'Cref':[]});self._date_applied=False;self._date_base='';self.editor_widget=None;self.sort_col=None;self.sort_reverse=False;self.lookup_busy=False;self._layout_mode=None;self.load_profiles();self.style();self.ui();self.protocol('WM_DELETE_WINDOW',self.destroy);self.bind('<Configure>',self.on_resize);self.bind_all('<Control-a>',self.ctrl_a)
 def style(self):
  self.configure(bg=CANVAS);s=ttk.Style(self);s.theme_use('clam');s.configure('TFrame',background=CANVAS);s.configure('White.TFrame',background='white');s.configure('TLabel',background=CANVAS,foreground=INK,font=('Segoe UI',9));s.configure('White.TLabel',background='white',foreground=INK);s.configure('Section.TLabel',background=CANVAS,foreground=INK,font=('Segoe UI',10,'bold'));s.configure('Title.TLabel',background='white',foreground=INK,font=('Segoe UI',19,'bold'));s.configure('Muted.TLabel',background='white',foreground=MUTED);s.configure('TButton',padding=(10,5));s.configure('Red.TButton',background=DK_RED,foreground='white',padding=(11,6),font=('Segoe UI',9,'bold'));s.map('Red.TButton',background=[('active','#A90000')]);s.configure('Danger.TButton',foreground='#A61B1B');s.configure('Treeview',rowheight=28,background='white',fieldbackground='white',borderwidth=0);s.configure('Treeview.Heading',background='#F0F1F2',foreground=INK,font=('Segoe UI',9,'bold'),padding=(6,7));s.map('Treeview',background=[('selected','#FCE4E4')],foreground=[('selected',INK)])
 def load_profiles(self):
  d=load_json('profiles.json',{'profiles':[DEFAULT],'defaultProfileId':'7300'});self.profiles=d.get('profiles') or [DEFAULT];self.pid=d.get('defaultProfileId',self.profiles[0]['id'])
 def save_profiles(self):save_json('profiles.json',{'profiles':self.profiles,'defaultProfileId':self.pid})
 def p(self):return next((x for x in self.profiles if x['id']==self.pid),self.profiles[0])
 def base(self):
  p=self.p();return {'Quantity':1,'Part Number':'','Description':'','Purpose':self.dv['Purpose'].get(),'Location':p['location'],'Department':p['department'],'Account':p['account'],'Project Code':self.dv['Project Code'].get(),'Cref':self.dv['Cref'].get(),'Customer Reference':'','ProfileId':p['id'],'Source URL':''}
 def ui(self):
  head=ttk.Frame(self,style='White.TFrame',padding=(24,10));head.pack(fill='x')
  try:r=tk.PhotoImage(file=os.path.join(getattr(sys,'_MEIPASS',os.path.dirname(__file__)),'digikey_logo.png'));f=max(1,r.width()//150);self.logo=r.subsample(f,f);ttk.Label(head,image=self.logo,style='White.TLabel').pack(side='left',padx=(0,14))
  except:pass
  t=ttk.Frame(head,style='White.TFrame');t.pack(side='left');ttk.Label(t,text='Pull From Stock Tool',style='Title.TLabel').pack(anchor='w');ttk.Label(t,text='Build • Review • Export',style='Muted.TLabel').pack(anchor='w');ttk.Label(head,text=VER,style='Muted.TLabel').pack(side='right')
  # Export bar is packed first at bottom so it never scrolls away.
  export=ttk.Frame(self,style='White.TFrame',padding=(24,10));export.pack(side='bottom',fill='x');ttk.Separator(self,orient='horizontal').pack(side='bottom',fill='x')
  self.export_status=tk.StringVar(value='');ttk.Label(export,textvariable=self.export_status,style='White.TLabel').pack(side='left');eg=ttk.Frame(export,style='White.TFrame');eg.pack(side='right');ttk.Label(eg,text='File Name',style='White.TLabel').pack(side='left');self.fname=tk.StringVar(value='parts_pulled_from_stock');self.fentry=ttk.Entry(eg,textvariable=self.fname,width=38);self.fentry.pack(side='left',padx=(7,12));self.adddate=tk.BooleanVar(value=False);ttk.Checkbutton(eg,text='Add Date',variable=self.adddate,command=self.toggle_date).pack(side='left',padx=(0,12));self.ftype=tk.StringVar(value='Excel (.xlsx)');ttk.Combobox(eg,textvariable=self.ftype,state='readonly',values=['Excel (.xlsx)','CSV (.csv)'],width=16).pack(side='left');ttk.Button(eg,text='Export',style='Red.TButton',command=self.export).pack(side='left',padx=(10,0))
  body=ttk.Frame(self,padding=(24,12));body.pack(fill='both',expand=True)
  # Compact command row.
  cmd=ttk.Frame(body);cmd.pack(fill='x',pady=(0,8));ttk.Button(cmd,text='Import Cart Excel',command=lambda:self.import_xlsx('cart')).pack(side='left');ttk.Button(cmd,text='Load Previous Export',command=lambda:self.import_xlsx('previous')).pack(side='left',padx=6);self.use_ref=tk.BooleanVar(value=True);ttk.Checkbutton(cmd,text='Customer Reference → Purpose',variable=self.use_ref).pack(side='left',padx=(12,0))
  # Responsive New Part Defaults. Each logical field is a movable group.
  self.defaults_frame=ttk.Frame(body);d=self.defaults_frame;d.pack(fill='x',pady=(2,9));self.dv={};self.history_boxes={};self.default_groups=[]
  title=ttk.Label(d,text='New Part Defaults',style='Section.TLabel');self.default_groups.append(title)
  pg=ttk.Frame(d);ttk.Label(pg,text='Accounting Profile').pack(side='left',padx=(0,4));self.pvar=tk.StringVar();self.pbox=ttk.Combobox(pg,textvariable=self.pvar,state='readonly',width=32);self.pbox.pack(side='left');self.pbox.bind('<<ComboboxSelected>>',self.select_profile);ttk.Button(pg,text='Manage…',command=self.manage).pack(side='left',padx=(5,0));self.default_groups.append(pg)
  for k in ['Purpose','Project Code','Cref']:
   g=ttk.Frame(d);ttk.Label(g,text=k).pack(side='left',padx=(0,4));v=tk.StringVar(value='Department Use' if k=='Purpose' else '');self.dv[k]=v;c=ttk.Combobox(g,textvariable=v,values=self.history.get(k,[])[:5],width=18);c.pack(side='left');self.history_boxes[k]=c;c.bind('<KeyRelease>',lambda e,key=k,box=c:self.autocomplete(key,box));self.default_groups.append(g)
  self.refresh_profiles()
  # Quick add compact row.
  self.quick_frame=ttk.Frame(body);qa=self.quick_frame;qa.pack(fill='x',pady=(2,9));ttk.Label(qa,text='Quick Add',style='Section.TLabel').pack(side='left',padx=(0,10));self.url=tk.StringVar();self.quick_url_entry=ttk.Entry(qa,textvariable=self.url);ue=self.quick_url_entry;ue.pack(side='left',fill='x',expand=True);self.urlqty=tk.StringVar(value='1');ttk.Label(qa,text='Qty').pack(side='left',padx=(10,4));ttk.Spinbox(qa,from_=1,to=99999,textvariable=self.urlqty,width=7).pack(side='left');self.readbtn=ttk.Button(qa,text='Add / Read URL',style='Red.TButton',command=self.read_url);self.readbtn.pack(side='left',padx=(8,0));ue.bind('<Return>',lambda e:self.read_url())
  # Responsive inline Add Part. Field groups wrap to additional rows instead of clipping.
  self.add_frame=ttk.Frame(body);ad=self.add_frame;ad.pack(fill='x',pady=(2,10));self.addv={};self.add_groups=[]
  self.add_title=ttk.Label(ad,text='Add Part',style='Section.TLabel');self.add_groups.append(self.add_title)
  fields=[('Quantity','1',6),('Part Number','',16),('Description','',26),('Purpose','',18),('Project Code','',12),('Cref','',10),('Customer Reference','',17)]
  for k,v,wid in fields:
   g=ttk.Frame(ad);ttk.Label(g,text=k).pack(side='left',padx=(0,3));self.addv[k]=tk.StringVar(value=v);ttk.Entry(g,textvariable=self.addv[k],width=wid).pack(side='left');self.add_groups.append(g)
  actions=ttk.Frame(ad);ttk.Button(actions,text='Add to List',style='Red.TButton',command=self.add_inline).pack(side='left');ttk.Button(actions,text='Clear',command=self.clear_inline).pack(side='left',padx=(4,0));self.add_groups.append(actions)
  # Parts gets all remaining vertical space.
  parts=ttk.Frame(body);parts.pack(fill='both',expand=True,pady=(2,0));ph=ttk.Frame(parts);ph.pack(fill='x',pady=(0,5));ttk.Label(ph,text='Parts',style='Section.TLabel').pack(side='left');ttk.Button(ph,text='Select All',command=self.select_all).pack(side='left',padx=(12,4));self.dupbtn=ttk.Button(ph,text='Duplicate Selected',command=self.duplicate_selected);self.dupbtn.pack(side='left',padx=4);self.editb=ttk.Button(ph,text='Bulk Edit Selected',command=self.edit);self.editb.pack(side='left',padx=(12,4));self.removeb=ttk.Button(ph,text='Remove Selected',style='Danger.TButton',command=self.remove);self.removeb.pack(side='left',padx=4);self.undob=ttk.Button(ph,text='Undo',command=self.do_undo);self.undob.pack(side='left',padx=4);self.status=tk.StringVar();ttk.Label(ph,textvariable=self.status).pack(side='right')
  cols=['Qty','Part Number','Description','Purpose','Profile','Customer Reference'];self.tree=ttk.Treeview(parts,columns=cols,show='headings',selectmode='extended')
  for c,w in zip(cols,[52,145,335,210,195,190]):self.tree.heading(c,text=c,command=lambda col=c:self.sort_by(col));self.tree.column(c,width=w,stretch=c in ('Description','Purpose'))
  ys=ttk.Scrollbar(parts,orient='vertical',command=self.tree.yview);self.tree.configure(yscrollcommand=ys.set);self.tree.pack(side='left',fill='both',expand=True);ys.pack(side='right',fill='y');self.tree.bind('<<TreeviewSelect>>',lambda e:self.button_states());self.tree.bind('<Double-1>',self.inline_edit);self.tree.bind('<Delete>',lambda e:self.remove());self.tree.bind('<Button-3>',self.context_menu);self.update_idletasks();self.layout_groups(self.defaults_frame,self.default_groups,self.winfo_width(),'defaults');self.layout_groups(self.add_frame,self.add_groups,self.winfo_width(),'add');self.refresh()
 def autocomplete(self,key,box):
  typed=box.get().lower();vals=self.history.get(key,[])[:5];box['values']=[x for x in vals if typed in x.lower()] or vals
 def remember(self,key,val):
  val=clean(val)
  if not val:return
  vals=[x for x in self.history.get(key,[]) if x.lower()!=val.lower()];self.history[key]=[val]+vals[:4];save_json('history.json',self.history)
 def refresh_history_boxes(self):
  # Update all editable recent-value combo boxes immediately after a value is committed.
  for child in self.winfo_children():
   pass
  # Defaults combo boxes are discovered by their textvariables through stored references when available.
  for k,box in getattr(self,'history_boxes',{}).items():box['values']=self.history.get(k,[])[:5]
 def toggle_date(self):
  today=datetime.date.today().isoformat();current=re.sub(r'\.(xlsx|csv)$','',self.fname.get(),flags=re.I)
  if self.adddate.get():
   self._date_base=re.sub(r'_\d{4}-\d{2}-\d{2}$','',current);self.fname.set(self._date_base+'_'+today);self._date_applied=True
  else:
   if self._date_applied and re.search(r'_\d{4}-\d{2}-\d{2}$',current):self.fname.set(re.sub(r'_\d{4}-\d{2}-\d{2}$','',current))
   self._date_applied=False
 def refresh_profiles(self):self.pbox['values']=[f"{x['name']} | L{x['location']} D{x['department']} A{x['account']}" for x in self.profiles];self.pbox.current(next((i for i,x in enumerate(self.profiles) if x['id']==self.pid),0))
 def select_profile(self,e=None):self.pid=self.profiles[self.pbox.current()]['id'];self.save_profiles()
 def save_profiles(self):save_json('profiles.json',{'profiles':self.profiles,'defaultProfileId':self.pid})
 def push(self):self.undo.append(deepcopy(self.rows));self.undo=self.undo[-10:]
 def duplicate_key(self,r):return (clean(r.get('Part Number')).upper(),clean(r.get('Purpose')).lower(),clean(r.get('ProfileId')),clean(r.get('Project Code')).lower(),clean(r.get('Cref')).lower())
 def add_with_duplicate_check(self,r,interactive=True):
  match=next((x for x in self.rows if self.duplicate_key(x)==self.duplicate_key(r)),None)
  if not match:self.rows.append(r);return True
  if not interactive:match['Quantity']=int(match.get('Quantity',0))+int(r.get('Quantity',0));return True
  choice=messagebox.askyesnocancel('Duplicate part',f"{r['Part Number']} already exists with the same Purpose/Profile/Project/Cref.\n\nCombine quantities?\nYes = Combine\nNo = Keep separate\nCancel = Do not add",parent=self)
  if choice is None:return False
  if choice:match['Quantity']=int(match.get('Quantity',0))+int(r.get('Quantity',0))
  else:self.rows.append(r)
  return True
 def add_inline(self):
  r=self.base()
  try:r['Quantity']=qty(self.addv['Quantity'].get())
  except Exception as e:return messagebox.showerror('Invalid quantity',str(e),parent=self)
  for k,v in self.addv.items():
   if k!='Quantity' and clean(v.get()):r[k]=clean(v.get())
  if not r['Part Number']:return messagebox.showerror('Part Number required','Enter a Part Number.',parent=self)
  self.push();
  if not self.add_with_duplicate_check(r):return
  [self.remember(k,r.get(k,'')) for k in ['Purpose','Project Code','Cref']];self.refresh_history_boxes();self.clear_inline();self.refresh()
 def clear_inline(self):
  for k,v in self.addv.items():v.set('1' if k=='Quantity' else '')
 def read_url(self):
  if self.lookup_busy:return
  raw=self.url.get().strip()
  if not raw:
   # Behave like an ordinary Paste action into Quick Add, then process the pasted content.
   try:
    target=self.quick_url_entry
    target.focus_set()
    target.event_generate('<<Paste>>')
    self.update_idletasks()
    raw=self.url.get().strip()
   except tk.TclError:
    raw=''
  urls=[x.strip() for x in re.split(r'[\r\n]+',raw) if x.strip()]
  if not urls:return messagebox.showinfo('Quick Add','Quick Add is empty and there is no text available to paste.',parent=self)
  try:n=qty(self.urlqty.get())
  except Exception as e:return messagebox.showerror('Invalid quantity',str(e),parent=self)
  self.lookup_busy=True;self.readbtn.config(state='disabled',text=f'Reading 1 of {len(urls)}…')
  def work():
   results=[]
   for pos,u in enumerate(urls,1):
    self.after(0,lambda pos=pos:self.readbtn.config(text=f'Reading {pos} of {len(urls)}…'))
    try:
     r=fetch(u);items=cart(r.text);pn,de=product(r.text) if not items else ('','');results.append((n,r.url,items,pn,de,None))
    except Exception as e:results.append((n,u,[],'','',str(e)))
   self.after(0,lambda:self.batch_url_done(results))
  threading.Thread(target=work,daemon=True).start()
 def batch_url_done(self,results):
  self.push();added=failed=0
  for n,u,items,pn,de,err in results:
   if items:
    for x in items:
     r=self.base()
     try:r['Quantity']=qty(x['Quantity'])
     except:continue
     r.update(x);r['Source URL']=u
     if self.use_ref.get() and r.get('Customer Reference'):r['Purpose']=r['Customer Reference']
     self.rows.append(r);added+=1
   elif pn:
    r=self.base();r.update({'Quantity':n,'Part Number':pn,'Description':de,'Source URL':u});self.add_with_duplicate_check(r,interactive=False);added+=1
   else:failed+=1
  self.lookup_busy=False;self.readbtn.config(state='normal',text='Add / Read URL');self.url.set('');self.refresh()
  if failed:messagebox.showwarning('Quick Add complete',f'Added {added} part/cart row(s).\n{failed} URL(s) could not be read.',parent=self)
  else:self.readbtn.config(text=f'✓ Added {added}');self.after(1800,lambda:self.readbtn.config(text='Add / Read URL'))
 def url_done(self,n,u,items,pn,de,err):
  if items:
   self.push()
   for x in items:
    r=self.base()
    try:r['Quantity']=qty(x['Quantity'])
    except:continue
    r.update(x);r['Source URL']=u
    if self.use_ref.get() and r.get('Customer Reference'):r['Purpose']=r['Customer Reference']
    self.rows.append(r)
   [self.remember(k,r.get(k,'')) for r in self.rows[-len(items):] for k in ['Purpose','Project Code','Cref']];self.refresh_history_boxes();self.url.set('');self.refresh();messagebox.showinfo('Cart imported',f'Added {len(items)} cart row(s).',parent=self)
  elif pn:
   r=self.base();r.update({'Quantity':n,'Part Number':pn,'Description':de,'Source URL':u});self.push();self.rows.append(r);[self.remember(k,r.get(k,'')) for k in ['Purpose','Project Code','Cref']];self.refresh_history_boxes();self.url.set('');self.refresh()
  else:messagebox.showwarning('URL not readable','Automatic URL reading did not expose usable part/cart data. Use Cart Excel import or inline Add Part.\n\n'+(err or ''),parent=self)
 def import_xlsx(self,kind):
  p=filedialog.askopenfilename(parent=self,filetypes=[('Excel workbooks','*.xlsx')]);
  if not p:return
  wb=load_workbook(p,data_only=True,read_only=True);found=None
  for ws in wb.worksheets:
   rows=list(ws.iter_rows(values_only=True))
   for i,row in enumerate(rows[:30]):
    h=[norm(x) for x in row]
    if 'quantity' in h and 'partnumber' in h:found=(ws.title,rows,i,h);break
   if found:break
  wb.close()
  if not found:return messagebox.showerror('Import failed','No Quantity / Part Number header row found.',parent=self)
  sheet,rows,hi,h=found
  def get(r,k):return r[h.index(norm(k))] if norm(k) in h and h.index(norm(k))<len(r) else ''
  new=[];bad=0
  for row in rows[hi+1:]:
   if not clean(get(row,'Part Number')):continue
   r=self.base();r['Part Number']=clean(get(row,'Part Number'));r['Description']=clean(get(row,'Description'));r['Customer Reference']=clean(get(row,'Customer Reference'))
   try:r['Quantity']=qty(get(row,'Quantity'))
   except:bad+=1;continue
   if kind=='previous':
    for k in HEADERS[3:]:
     if clean(get(row,k)):r[k]=clean(get(row,k))
   elif self.use_ref.get() and r['Customer Reference']:r['Purpose']=r['Customer Reference']
   new.append(r)
  if new and messagebox.askyesno('Import preview',f'Sheet: {sheet}\nValid rows: {len(new)}\nSkipped: {bad}\n\nAdd these rows?',parent=self):self.push();self.rows.extend(new);[self.remember(k,r.get(k,'')) for r in new for k in ['Purpose','Project Code','Cref']];self.refresh_history_boxes();self.refresh()
 def inline_edit(self,event):
  region=self.tree.identify_region(event.x,event.y);rowid=self.tree.identify_row(event.y);colid=self.tree.identify_column(event.x)
  if region!='cell' or not rowid:return
  idx=int(rowid);ci=int(colid[1:])-1;cols=['Quantity','Part Number','Description','Purpose','Profile','Customer Reference'];field=cols[ci]
  bbox=self.tree.bbox(rowid,colid)
  if not bbox:return
  x,y,w,h=bbox;current=self.tree.set(rowid,colid)
  if self.editor_widget:
   try:self.editor_widget.destroy()
   except:pass
  if field=='Profile':
   ed=ttk.Combobox(self.tree,state='readonly',values=[x['name'] for x in self.profiles]);ed.set(current)
  elif field in ('Purpose','Project Code','Cref'):
   ed=ttk.Combobox(self.tree,state='normal',values=self.history.get(field,[])[:5]);ed.set(current)
   def filter_recent(_event=None,key=field,widget=ed):
    typed=widget.get().lower();values=self.history.get(key,[])[:5];widget['values']=[x for x in values if typed in x.lower()] or values
   ed.bind('<KeyRelease>',filter_recent,add='+')
  else:
   ed=ttk.Entry(self.tree);ed.insert(0,current);ed.select_range(0,'end')
  ed.place(x=x,y=y,width=w,height=h);ed.focus_set();self.editor_widget=ed
  def commit(_=None):
   value=clean(ed.get())
   try:
    self.push()
    if field=='Quantity':self.rows[idx]['Quantity']=qty(value)
    elif field=='Profile':
     p=next((x for x in self.profiles if x['name']==value),None)
     if p:self.rows[idx].update({'ProfileId':p['id'],'Location':p['location'],'Department':p['department'],'Account':p['account']})
    else:self.rows[idx][field]=value
    if field in ('Purpose','Project Code','Cref'):self.remember(field,value)
    ed.destroy();self.editor_widget=None;self.refresh()
   except Exception as e:messagebox.showerror('Invalid value',str(e),parent=self);ed.focus_set()
  def cancel(_=None):ed.destroy();self.editor_widget=None
  ed.bind('<Return>',commit);ed.bind('<Escape>',cancel);ed.bind('<FocusOut>',commit)
 def edit(self):
  ids=[int(x) for x in self.tree.selection()]
  if not ids:return
  w=tk.Toplevel(self);w.title(f'Bulk Edit {len(ids)} Selected Part(s)');center(w,self,620,430);w.grab_set()
  ttk.Label(w,text=f'Changes will apply to {len(ids)} selected rows.',font=('Segoe UI',11,'bold')).grid(row=0,column=0,columnspan=2,padx=20,pady=(18,10),sticky='w')
  ttk.Label(w,text='Leave a field blank to keep its existing value.').grid(row=1,column=0,columnspan=2,padx=20,pady=(0,12),sticky='w')
  vars={}
  fields=['Quantity','Purpose','Project Code','Cref','Customer Reference']
  for n,k in enumerate(fields,2):
   ttk.Label(w,text=k).grid(row=n,column=0,padx=(20,10),pady=5,sticky='e');vars[k]=tk.StringVar()
   if k in ('Purpose','Project Code','Cref'):
    ctl=ttk.Combobox(w,textvariable=vars[k],state='normal',values=self.history.get(k,[])[:5],width=34)
    def filter_recent_bulk(_event=None,key=k,widget=ctl):
     typed=widget.get().lower();values=self.history.get(key,[])[:5];widget['values']=[x for x in values if typed in x.lower()] or values
    ctl.bind('<KeyRelease>',filter_recent_bulk)
   else:
    ctl=ttk.Entry(w,textvariable=vars[k],width=36)
   ctl.grid(row=n,column=1,padx=(0,20),pady=5,sticky='ew')
  ttk.Label(w,text='Accounting Profile').grid(row=7,column=0,padx=(20,10),pady=5,sticky='e');pv=tk.StringVar(value='Leave unchanged');pc=ttk.Combobox(w,textvariable=pv,state='readonly',values=['Leave unchanged']+[x['name'] for x in self.profiles],width=33);pc.grid(row=7,column=1,padx=(0,20),pady=5,sticky='ew')
  def apply():
   try:
    changes={k:clean(v.get()) for k,v in vars.items()}
    if changes['Quantity']:changes['Quantity']=qty(changes['Quantity'])
   except Exception as e:return messagebox.showerror('Invalid bulk edit',str(e),parent=w)
   self.push()
   for i in ids:
    for k,v in changes.items():
     if v!='':self.rows[i][k]=v
    if pv.get()!='Leave unchanged':
     p=next((x for x in self.profiles if x['name']==pv.get()),None)
     if p:self.rows[i].update({'ProfileId':p['id'],'Location':p['location'],'Department':p['department'],'Account':p['account']})
   for k in ['Purpose','Project Code','Cref']:
    if changes.get(k):self.remember(k,changes[k])
   self.refresh_history_boxes();w.destroy();self.refresh()
  ttk.Button(w,text='Apply Changes',style='Red.TButton',command=apply).grid(row=8,column=1,padx=20,pady=18,sticky='e')
 def sort_by(self,col):
  mapping={'Qty':'Quantity','Part Number':'Part Number','Description':'Description','Purpose':'Purpose','Profile':'ProfileId','Customer Reference':'Customer Reference'};field=mapping[col]
  reverse=self.sort_reverse if self.sort_col==col else False
  reverse=not reverse if self.sort_col==col else False
  selected={self.rows[int(x)].get('Part Number','')+'|'+str(int(x)) for x in self.tree.selection()}
  def key(r):
   v=r.get(field,'')
   if field=='Quantity':return (v in ('',None),int(v or 0))
   if field=='ProfileId':v=next((p['name'] for p in self.profiles if p['id']==v),'Custom')
   return (clean(v)=='',clean(v).lower())
  self.rows.sort(key=key,reverse=reverse);self.sort_col=col;self.sort_reverse=reverse;self.refresh()
 def remove(self):
  ids=sorted([int(x) for x in self.tree.selection()],reverse=True)
  if ids and messagebox.askyesno('Remove',f'Remove {len(ids)} selected row(s)?',parent=self):self.push();[self.rows.pop(i) for i in ids];self.refresh()
 def do_undo(self):
  if self.undo:self.rows=self.undo.pop();self.refresh()
 def button_states(self):self.editb.config(text=f"Bulk Edit Selected ({len(self.tree.selection())})" if self.tree.selection() else 'Bulk Edit Selected',state='normal' if self.tree.selection() else 'disabled');self.removeb.config(state='normal' if self.tree.selection() else 'disabled');self.dupbtn.config(state='normal' if self.tree.selection() else 'disabled');self.undob.config(state='normal' if self.undo else 'disabled')
 def select_all(self):
  self.tree.selection_set(self.tree.get_children());self.button_states()
 def ctrl_a(self,event):
  if self.focus_get() is self.tree:self.select_all();return 'break'
 def duplicate_selected(self):
  ids=[int(x) for x in self.tree.selection()]
  if not ids:return
  self.push()
  for i in ids:self.rows.append(deepcopy(self.rows[i]))
  self.refresh()
 def context_menu(self,event):
  rid=self.tree.identify_row(event.y)
  if rid and rid not in self.tree.selection():self.tree.selection_set(rid)
  m=tk.Menu(self,tearoff=0);m.add_command(label='Bulk Edit Selected',command=self.edit);m.add_command(label='Duplicate Selected',command=self.duplicate_selected);m.add_command(label='Remove Selected',command=self.remove);m.add_separator();m.add_command(label='Select All',command=self.select_all)
  if rid:
   r=self.rows[int(rid)];m.add_separator();m.add_command(label='Copy Part Number',command=lambda:self.clipboard_set(clean(r.get('Part Number'))));m.add_command(label='Copy Description',command=lambda:self.clipboard_set(clean(r.get('Description'))))
   if clean(r.get('Source URL')):m.add_command(label='Copy DigiKey URL',command=lambda:self.clipboard_set(clean(r.get('Source URL'))))
  m.tk_popup(event.x_root,event.y_root)
 def layout_groups(self,frame,groups,width,kind):
  # grid_remove can leave stale row/column geometry on repeated shrink/grow cycles.
  # Completely clear manager state, row/column weights/minsizes, then re-grid from a canonical map.
  for g in groups:
   try:g.grid_forget()
   except:pass
  for i in range(20):
   frame.grid_columnconfigure(i,weight=0,minsize=0)
   frame.grid_rowconfigure(i,weight=0,minsize=0)
  if kind=='defaults':
   if width>=1220:
    positions=[(0,0),(0,1),(0,2),(0,3),(0,4)]
   elif width>=900:
    positions=[(0,0),(0,1),(0,2),(1,1),(1,2)]
   else:
    positions=[(0,0),(0,1),(1,0),(1,1),(2,0)]
  else:
   if width>=1280:
    positions=[(0,i) for i in range(len(groups))]
   elif width>=980:
    positions=[(0,0),(0,1),(0,2),(0,3),(0,4),(1,1),(1,2),(1,3),(1,4)]
   else:
    positions=[(0,0),(0,1),(0,2),(1,0),(1,1),(1,2),(2,0),(2,1),(2,2)]
  for g,(row,col) in zip(groups,positions):g.grid(row=row,column=col,sticky='w',padx=(0,8),pady=2)
  frame.update_idletasks()
 def on_resize(self,event):
  if event.widget is not self:return
  width=self.winfo_width();mode='wide' if width>=1220 else 'mid' if width>=900 else 'narrow'
  # Reapply canonical layout whenever width changes enough; this fixes controls remaining wrapped after growing again.
  last=getattr(self,'_last_layout_width',None)
  if mode==self._layout_mode and last is not None and abs(width-last)<24:return
  self._layout_mode=mode;self._last_layout_width=width
  if getattr(self,'_layout_job',None):
   try:self.after_cancel(self._layout_job)
   except:pass
  self._layout_job=self.after_idle(lambda w=width:self.apply_responsive_layout(w))
 def apply_responsive_layout(self,width):
  self._layout_job=None
  self.layout_groups(self.defaults_frame,self.default_groups,width,'defaults')
  self.layout_groups(self.add_frame,self.add_groups,width,'add')
 def manage(self):
  w=tk.Toplevel(self);w.title('Manage Profiles');lb=tk.Listbox(w);lb.pack(fill='both',expand=True,padx=18,pady=18)
  def reload():lb.delete(0,'end');[lb.insert('end',('★ ' if x['id']==self.pid else '')+f"{x['name']} | L {x['location']} | D {x['department']} | A {x['account']}") for x in self.profiles]
  def addedit(new=False):
   idx=lb.curselection()[0] if lb.curselection() else -1
   if not new and idx<0:return
   p={'id':str(uuid.uuid4()),'name':'','location':'','department':'','account':''} if new else self.profiles[idx];vals=[]
   for label,key in [('Profile Name','name'),('Location','location'),('Department','department'),('Account','account')]:
    v=simpledialog.askstring(label,label+':',initialvalue=p[key],parent=w)
    if v is None:return
    vals.append(clean(v))
   if not all(vals):return
   x=dict(zip(['name','location','department','account'],vals));x['id']=p['id']
   if new:self.profiles.append(x);self.pid=x['id']
   else:self.profiles[idx]=x
   self.save_profiles();self.refresh_profiles();reload()
  def setd():
   if lb.curselection():self.pid=self.profiles[lb.curselection()[0]]['id'];self.save_profiles();self.refresh_profiles();reload()
  def delete():
   if lb.curselection() and len(self.profiles)>1:self.profiles.pop(lb.curselection()[0]);self.pid=self.profiles[0]['id'];self.save_profiles();self.refresh_profiles();reload()
  bf=ttk.Frame(w);bf.pack(fill='x',padx=18,pady=(0,18));ttk.Button(bf,text='New',command=lambda:addedit(True)).pack(side='left');ttk.Button(bf,text='Edit / Rename',command=addedit).pack(side='left',padx=6);ttk.Button(bf,text='Set Default',command=setd).pack(side='left');ttk.Button(bf,text='Delete',command=delete).pack(side='left',padx=6);reload();center(w,self,700,420);w.grab_set()
 def refresh(self):
  for x in self.tree.get_children():self.tree.delete(x)
  units=0
  for i,r in enumerate(self.rows):
   er=not all(clean(r.get(k)) for k in ['Part Number','Purpose','Location','Department','Account']);prof=next((x['name'] for x in self.profiles if x['id']==r.get('ProfileId')),'Custom');self.tree.insert('','end',iid=str(i),values=(r.get('Quantity'),r.get('Part Number'),r.get('Description'),r.get('Purpose'),prof,r.get('Customer Reference')),tags=('err' if er else ('alt' if i%2 else 'ok')));units+=int(r.get('Quantity',0) or 0)
  self.tree.tag_configure('err',foreground='#A61B1B');self.tree.tag_configure('alt',background='#FAFAFA');self.status.set(f'{len(self.rows)} parts  •  {units} units');self.button_states()
 def available_name(self,folder,stem,ext):
  p=os.path.join(folder,stem+ext)
  if not os.path.exists(p):return p
  n=0
  while True:
   n+=1;x=n;s=''
   while x:x-=1;s=chr(65+x%26)+s;x//=26
   p=os.path.join(folder,stem+s+ext)
   if not os.path.exists(p):return p
 def export(self):
  if not self.rows:return messagebox.showinfo('Nothing to export','Add at least one part.',parent=self)
  if any(not all(clean(r.get(k)) for k in ['Part Number','Purpose','Location','Department','Account']) for r in self.rows):return messagebox.showerror('Cannot export','One or more rows are missing required values. Fix those rows before exporting.',parent=self)
  stem=re.sub(r'[<>:"/\\|?*]','_',clean(self.fname.get()) or 'parts_pulled_from_stock');stem=re.sub(r'\.(xlsx|csv)$','',stem,flags=re.I);ext='.xlsx' if self.ftype.get().startswith('Excel') else '.csv'
  selected=filedialog.asksaveasfilename(parent=self,title='Save export',initialfile=stem+ext,defaultextension=ext,filetypes=[('Excel Workbook','*.xlsx')] if ext=='.xlsx' else [('CSV File','*.csv')])
  if not selected:return
  folder=os.path.dirname(selected);chosen_stem=os.path.splitext(os.path.basename(selected))[0]
  path=self.available_name(folder,chosen_stem,ext)
  if ext=='.xlsx':
   wb=Workbook();ws=wb.active;ws.title='Sheet1';ws.append(HEADERS)
   for r in self.rows:ws.append([r.get(h,'') for h in HEADERS])
   for c in ws[1]:c.fill=PatternFill('solid',fgColor='CC0000');c.font=Font(color='FFFFFF',bold=True);c.alignment=Alignment(horizontal='center')
   for i,w in enumerate([10,22,42,30,14,14,14,16,12],1):ws.column_dimensions[get_column_letter(i)].width=w
   ws.freeze_panes='A2';ws.auto_filter.ref=f'A1:I{ws.max_row}';wb.save(path)
  else:
   with open(path,'w',newline='',encoding='utf-8-sig') as f:w=csv.writer(f);w.writerow(HEADERS);[w.writerow([r.get(h,'') for h in HEADERS]) for r in self.rows]
  self.export_status.set('Saved: '+os.path.basename(path));messagebox.showinfo('Export complete',f'Saved:\n{path}',parent=self)
if __name__=='__main__':App().mainloop()
