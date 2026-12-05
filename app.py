from urllib.parse import urlencode
import os, sqlite3, json, secrets, io, re, hmac, zipfile
from pathlib import Path
from flask import jsonify, Flask, request, session, redirect, url_for, render_template_string, abort, send_file, flash, g as ctx
from openpyxl import load_workbook, Workbook
from PIL import Image
from werkzeug.security import check_password_hash, generate_password_hash
app=Flask(__name__)
app.secret_key=os.environ.get('SECRET_KEY') or secrets.token_hex(32)
app.config.update(MAX_CONTENT_LENGTH=30*1024*1024, SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE='Lax', SESSION_COOKIE_SECURE=os.environ.get('HTTPS','1')=='1')
root=Path(os.environ.get('DATA_DIR','data')); root.mkdir(parents=True,exist_ok=True)
def roomroot(): return root/'rooms'/ctx.room
def db():
 c=sqlite3.connect(roomroot()/'oc.sqlite'); c.row_factory=sqlite3.Row; return c
import unicodedata
from datetime import date as ExcelDate, datetime as ExcelDateTime, time as ExcelTime
from openpyxl.utils import get_column_letter

def norm_header(v):
 return re.sub(r'[\s_]+','',unicodedata.normalize('NFKC',str(v or '')).casefold())
NAME_HEADERS={'名前','氏名','キャラクター名','キャラ名','name','charactername','fullname','フルネーム','姓名','本名'}
ALIASES={'読み':['読み','ふりがな','読み仮名','ヨミガナ','よみがな','reading','kana'],'種族':['種族','種族名','species','race'],'能力':['能力','能力名','特殊能力','権能','能力に該当するもの','ability','abilities'],'職業':['職業','役職','仕事','occupation','job','profession'],'部活':['部活','部活動','所属部活','クラブ','クラブ活動','club'],'性別':['性別','gender','sex'],'誕生日':['誕生日','生年月日','生日','birthday','birthdate'],'誕生月':['誕生月','誕生日(月)','birthmonth'],'身長':['身長','height'],'年齢':['年齢','age'],'体重':['体重','weight'],'クラス':['クラス','学級','所属クラス','組','class'],'所属':['所属','所属組織','組織','group'],'出身地':['出身地','出身','origin'],'瞳色':['瞳色','瞳','目の色'],'髪色':['髪色','髪の色']}
def lookup(f,k):
 for alias in ALIASES.get(k,[k]):
  for h,v in f.items():
   if norm_header(h)==norm_header(alias) and v is not None and str(v).strip(): return str(v).strip()
 return ''
def cell_text(cell, cached):
 v=cell.value
 if cell.data_type=='f': v=cached.value if cached.value is not None else v
 if isinstance(v,ExcelDateTime): return v.date().isoformat() if v.time()==ExcelTime() else v.isoformat(sep=' ')
 if isinstance(v,(ExcelDate,ExcelTime)): return v.isoformat()
 if v is None:return ''
 if isinstance(v,(int,float)) and not isinstance(v,bool) and re.fullmatch(r'0+',cell.number_format or '') and int(v)==v: return str(int(v)).zfill(len(cell.number_format))
 return str(v)
def parse(file):
 raw=file.read()
 if not raw: raise ValueError('ファイルが空です')
 if raw.startswith(b'\xd0\xcf\x11\xe0'): raise ValueError('旧Excel形式または暗号化ファイルです。Excelでxlsx形式に保存してください')
 if not zipfile.is_zipfile(io.BytesIO(raw)):
  raise ValueError('Excelの内部形式を認識できません。xlsxまたはxlsm形式で保存してください')
 with zipfile.ZipFile(io.BytesIO(raw)) as z:
  if sum(x.file_size for x in z.infolist())>150*1024*1024: raise ValueError('展開後のファイルが大きすぎます')
 w=load_workbook(io.BytesIO(raw),data_only=False,keep_links=False); cached=load_workbook(io.BytesIO(raw),data_only=True,keep_links=False); out=[]; skipped=[]
 try:
  for sheet in w:
   if sheet.max_row*sheet.max_column>2000000: raise ValueError('シートが大きすぎます')
   cs=cached[sheet.title]; matrix=[[cell_text(c,cs.cell(c.row,c.column)) for c in row] for row in sheet.iter_rows()]
   if not any(any(x.strip() for x in row) for row in matrix): continue
   # 横方向の表。タイトル行・空行を許容する。
   candidates=[(i,row) for i,row in enumerate(matrix[:100]) if any(norm_header(x) in NAME_HEADERS for x in row)]
   transposed=list(map(list,zip(*matrix)))
   vertical=[(i,row) for i,row in enumerate(transposed[:30]) if any(norm_header(x) in NAME_HEADERS for x in row)]
   def score(item):
    return sum(norm_header(x) in NAME_HEADERS or any(norm_header(x)==norm_header(a) for aliases in ALIASES.values() for a in aliases) for x in item[1])
   if vertical and (not candidates or max(map(score,vertical))>max(map(score,candidates))):
    matrix=transposed; candidates=vertical
   if not candidates: skipped.append(sheet.title); continue
   hi,heads=max(candidates,key=score)
   names=[i for i,h in enumerate(heads) if norm_header(h) in NAME_HEADERS]; surname=[i for i,h in enumerate(heads) if norm_header(h) in ('姓','苗字','名字','surname','lastname')]
   used=set(); keys={}
   for i,h in enumerate(heads):
    if i in names: continue
    base=h.strip() or '無題列 '+get_column_letter(i+1); key=base; n=2
    while key in used: key=base+' '+str(n); n+=1
    used.add(key); keys[i]=key
   for row in matrix[hi+1:]:
    if not any(x.strip() for x in row): continue
    if row==heads: continue
    name=' '.join(row[i].strip() for i in names if row[i].strip())
    if not name:
     skipped.append(sheet.title+'：名前のない行'); continue
    # 既存の氏名照合を維持し、姓は独立項目として保存する。
    fields={k:row[i] for i,k in keys.items() if heads[i].strip() or row[i].strip()}
    out.append((name,fields,'' if re.fullmatch(r'sheet\d+',sheet.title.strip(),re.I) else sheet.title))
  if skipped: raise ValueError('取り込めない行・シートがあります（データ保護のため中止）: '+ '、'.join(dict.fromkeys(skipped)))
  return out
 finally: w.close(); cached.close()
def init():
 with db() as c:
  c.executescript('CREATE TABLE IF NOT EXISTS chars(id INTEGER PRIMARY KEY,name TEXT,fields TEXT,grp TEXT,auto INTEGER DEFAULT 1,weight TEXT DEFAULT "",public INTEGER DEFAULT 1,edited TEXT DEFAULT "[]"); CREATE TABLE IF NOT EXISTS pics(id INTEGER PRIMARY KEY,cid INTEGER,data BLOB); CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY,v TEXT);')
  c.execute("UPDATE chars SET grp='' WHERE lower(trim(grp))='sheet1'")
def admin(): return bool(getattr(ctx,'room',None)) and session.get('owner')==ctx.room
def guard():
 if not admin(): abort(403)
 if request.method=='POST' and not hmac.compare_digest(session.get('csrf','!'),request.form.get('csrf','')): abort(403)
def token():
 if 'csrf' not in session: session['csrf']=secrets.token_hex(24)
 return session['csrf']
def weight(r,f):
 if not r['auto']: return r['weight']
 try:
  h=float(re.sub(r'\s*cm$','',f.get('身長',''),flags=re.I)); return str(round((h/100)**2*22,1)) if 0<h<1e9 else ''
 except (ValueError,TypeError): return ''
BASE='''<!doctype html><html lang="ja"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>OC ROOM</title><style>*{box-sizing:border-box}body{margin:0;background:#f7f5fa;color:#292438;font:16px system-ui,sans-serif}header{background:#fff;border-bottom:1px solid #e5deee;padding:18px 5%;display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}a{color:#66509b;text-decoration:none}header b{font-size:24px;letter-spacing:3px}main{max-width:1100px;margin:auto;padding:24px 16px}h1{font-size:28px}h2{font-size:19px}.muted{color:#756e83;font-size:13px}.panel,.tile{background:white;border:1px solid #e6e0ef;border-radius:18px;padding:18px;margin-bottom:14px}.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(145px,1fr));gap:12px}.tile{padding:0;overflow:hidden;color:inherit;margin:0}.tile div{padding:12px}.portrait{width:100%;height:190px;object-fit:contain;background:#eee9f5;display:block}.placeholder{height:190px;background:#eee9f5;display:grid;place-items:center;color:#9386a9}input,textarea,select,button{font:inherit;border:1px solid #d9d0e6;border-radius:10px;padding:11px;max-width:100%}input:not([type=checkbox]),textarea,select{width:100%;background:white}textarea{min-height:75px}button,.btn{background:#7056a5;color:white;border:0;border-radius:10px;padding:11px 16px;display:inline-block;cursor:pointer}label{display:block;margin:12px 0 5px}dl{display:grid;grid-template-columns: minmax(80px,25%) 1fr;gap:12px}dt{color:#756e83}dd{margin:0;white-space:pre-wrap;overflow-wrap:anywhere}.bar{display:flex;gap:8px;flex-wrap:wrap;align-items:center}.gallery{display:flex;gap:10px;flex-wrap:wrap}.gallery img{max-width:100%;max-height:420px;object-fit:contain}.notice{background:#eee8f8;padding:12px;border-radius:10px}.danger{background:#a03f56} </style><style>body{background:#f5f3f8}header{background:#f5f3f8;border:0;max-width:1100px;margin:auto;padding:22px 24px}header b{letter-spacing:0;font-size:25px;color:#7056a5}main{padding:16px} .community{background:#f0edf5;border-radius:22px;padding:20px;max-width:780px;margin:auto}.community-top{border-bottom:1px solid #dcd5e6;padding-bottom:20px;margin-bottom:24px;display:flex;justify-content:space-between;align-items:center}.community h1{font-size:clamp(27px,5vw,38px);line-height:1.35;margin:14px 0;font-weight:800}.community .intro{line-height:1.7;margin-bottom:22px}.community .panel{border:0;padding:16px;border-radius:17px}.community .grid{grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}.community .tile{border:1px solid #dedbe3;border-radius:12px;min-height:112px;padding:14px;overflow-wrap:anywhere}.community .tile div{padding:0}.bookicon{width:28px;height:28px;display:block;color:#9276bf;margin-bottom:12px}.searchline{display:flex;gap:6px;align-items:center;margin-bottom:14px}.searchline input{min-width:0;flex:1}.searchline button{flex:none}.widebtn{display:block;text-align:center;width:100%;padding:15px;border-radius:12px}.community details{margin-top:12px}.community summary{cursor:pointer;color:#7056a5;padding:12px 0;font-weight:600}.community details .panel{margin-top:10px}.community .empty{grid-column:1/-1;text-align:center;padding:18px}.community .muted{font-size:14px}body:has(.community)>header{display:none}@media(max-width:380px){.community{padding:14px}.community .tile{padding:10px}}</style><style>.image-edit{background:#f5f1fa;border-radius:14px;padding:14px;margin-bottom:22px}.image-edit h2,.image-panel h2{margin-top:0}.image-edit .gallery label{width:110px;overflow-wrap:anywhere}.image-edit .gallery img{display:block;width:110px;height:130px;object-fit:contain;background:white;border-radius:8px}.image-track{display:flex;overflow-x:auto;scroll-snap-type:x mandatory;gap:12px;position:relative;overscroll-behavior-x:contain;scrollbar-width:thin}.image-slide{flex:0 0 100%;min-width:0;margin:0;scroll-snap-align:start;background:#f5f1fa;border-radius:12px;overflow:hidden;display:grid;place-items:center}.image-slide img{display:block;width:100%;height:clamp(260px,65vh,600px);object-fit:contain}.image-nav{display:flex;justify-content:center;align-items:center;gap:24px;margin-top:12px}.image-nav button{min-width:44px;font-size:22px;padding:6px 14px}.image-nav button:disabled{opacity:.35;cursor:default}.image-hint{text-align:center;margin-bottom:0}.toolmenu{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}.toolmenu .btn{aspect-ratio:1;display:grid;place-items:center;text-align:center;max-height:180px}.memberpick{max-height:280px;overflow:auto}.memberpick label{display:inline-block;margin:6px}.graphscroll{overflow:auto;max-height:70vh}.graphscroll svg{touch-action:none}</style><style>.grid,.toolmenu{grid-template-columns:repeat(3,minmax(0,1fr));gap:8px}.tile{min-width:0;overflow-wrap:anywhere}.tile div{padding:7px}.portrait,.placeholder{height:auto;aspect-ratio:3/4}.toolmenu .btn{padding:6px;font-size:14px;overflow-wrap:anywhere}.mapcard{display:flex;flex-direction:column;gap:5px;text-align:center;min-width:0;overflow-wrap:anywhere}.mapcard .btn{aspect-ratio:1;display:grid;place-content:center;padding:6px}.charnav{display:grid;grid-template-columns:1fr auto 1fr;align-items:center;gap:8px;margin:12px 0}.charnav .btn{text-align:center;padding:10px 5px}.charnav .disabled{opacity:.4;background:#ddd;color:#555;border-radius:10px;text-align:center;padding:10px 5px}@media(max-width:500px){.tile b{font-size:13px}.tile small{font-size:11px}.panel{padding:12px}}{% if room %}body{background-color:{{theme_color}};{% if theme_image %}background-image:url('/room/{{room}}/theme-image');background-size:cover;background-position:center;background-attachment:fixed;{% endif %}}header{background:rgba(255,255,255,.92)}main>h1,main>p.muted,main>a:not(.btn){background:rgba(255,255,255,.9);border-radius:8px;padding:5px}{% endif %} .toolmenu{grid-template-columns:repeat(2,minmax(0,1fr));gap:6px;padding:10px}.toolmenu .btn{aspect-ratio:auto;min-height:38px;max-height:none;padding:8px 5px;font-size:13px;line-height:1.25}.mapcard .btn{aspect-ratio:auto;min-height:40px} .group-panel{padding:10px;margin-bottom:9px}.group-panel h2{margin:0 0 6px;font-size:17px}.group-panel>p{margin:4px 0;font-size:13px}.group-panel>p:empty{display:none}.group-grid{grid-template-columns:repeat(4,minmax(0,1fr));gap:5px}.group-grid .tile{border-radius:8px;scroll-margin-top:12px}.group-grid .portrait,.group-grid .placeholder{aspect-ratio:1/1;height:auto;object-fit:contain}.group-grid .tile div{padding:4px}.group-grid .tile b,.group-grid .placeholder{font-size:11px;line-height:1.25}.group-panel details{margin-top:6px}.group-panel>form{margin-top:6px}.group-panel>form button{padding:5px 10px;font-size:12px}.tile:target{outline:2px solid #9872ce;outline-offset:-2px;scroll-margin-top:12px}</style><header><a href="{{site_home}}"><b>OC ROOM</b></a><nav class="bar"><a href="{{site_home}}">ホーム</a>{% if room %}<a href="/">図鑑</a>{% if admin %}<a href="/manage">管理</a><form method="post" action="/logout"><input type="hidden" name="csrf" value="{{csrf}}"><button>ログアウト</button></form>{% else %}<a href="/login">管理者ログイン</a>{% endif %}{% endif %}</nav></header><main>{% for m in get_flashed_messages() %}<p class="notice">{{m}}</p>{% endfor %}'''
def theme():
 if not getattr(ctx,'room',None) or not (roomroot()/'oc.sqlite').exists(): return '#f5f3f8',False
 with db() as c:
  color=c.execute("SELECT v FROM meta WHERE k='theme:color'").fetchone()
  image=c.execute("SELECT 1 FROM meta WHERE k='theme:image'").fetchone()
 return (color[0] if color and re.fullmatch(r'#[0-9a-fA-F]{6}',color[0]) else '#f5f3f8',bool(image))
@app.route('/theme-image')
def theme_image():
 with db() as c: r=c.execute("SELECT v FROM meta WHERE k='theme:image'").fetchone()
 if not r: abort(404)
 return send_file(io.BytesIO(r[0]),mimetype='image/jpeg',max_age=0)
@app.post('/theme')
def save_theme():
 guard(); color=request.form.get('color','')
 if not re.fullmatch(r'#[0-9a-fA-F]{6}',color): abort(400)
 data=None; file=request.files.get('background')
 if file and file.filename:
  try:
   with Image.open(file.stream) as im:
    im.thumbnail((1800,1800)); buf=io.BytesIO(); im.convert('RGB').save(buf,format='JPEG',quality=85); data=buf.getvalue()
  except (OSError,ValueError,Image.DecompressionBombError): abort(400)
 with db() as c:
  c.execute("INSERT OR REPLACE INTO meta VALUES('theme:color',?)",(color,))
  if 'remove_image' in request.form: c.execute("DELETE FROM meta WHERE k='theme:image'")
  if data is not None: c.execute("INSERT OR REPLACE INTO meta VALUES('theme:image',?)",(data,))
 flash('背景を保存しました。'); return redirect('/')
MENU_ITEMS = [('groups', 'グループ'), ('relations', '相関図'), ('world', '世界観'), ('gallery', 'イラスト'), ('height', '身長比較'), ('age', '年齢比較'), ('species', '種族一覧'), ('ability', '能力一覧'), ('gacha', 'ガチャ'), ('notes', '創作メモ'), ('club', '部活一覧'), ('class', 'クラス一覧'), ('birthday','誕生日一覧'), ('gender','性別一覧'), ('prompt','プロンプト作成')]
def menu_enabled():
 if not getattr(ctx,'room',None) or not (roomroot()/'oc.sqlite').exists(): return []
 with db() as c: rec=c.execute("SELECT v FROM meta WHERE k='menu:enabled'").fetchone()
 return json.loads(rec[0]) if rec else [k for k,v in MENU_ITEMS]
@app.post('/menu-settings')
def save_menu_settings():
 guard()
 selected=[k for k,v in MENU_ITEMS if k in request.form.getlist('enabled')]
 with db() as c: c.execute("INSERT OR REPLACE INTO meta VALUES('menu:enabled',?)",(json.dumps(selected),))
 flash('メニュー表示設定を保存しました。')
 return redirect('/')
def page(body,**kw):
 color,bg=theme()
 kw.update(theme_color=color,theme_image=bg,menu_items=MENU_ITEMS,menu_enabled=menu_enabled())
 if request.path.startswith('/c/') and request.args.get('from_group','').isdigit(): body='<p><a class="btn" href="/tools/groups">← グループへ戻る</a></p>'+body
 html=render_template_string(BASE+body+'</main></html>',admin=admin(),csrf=token(),room=getattr(ctx,"room",None),site_home="/__site_home__",**kw)
 prefix='/room/'+ctx.room if getattr(ctx,'room',None) else ''
 if prefix: html=re.sub(r'(href|action|src)="/(?!/)',lambda m:m[1]+'="'+prefix+'/',html)
 return html.replace(prefix+"/__site_home__" if prefix else "/__site_home__", "/")

def search_groups(c,rows):
 rec=c.execute("SELECT v FROM meta WHERE k='tool:groups'").fetchone()
 items=json.loads(rec[0]) if rec else []
 return {str(i):x for i,x in enumerate(items) if admin() or not x.get('private')}
SORTS={}
SORT_OPTIONS=[('','登録順（古い順）')]
for key,field,label in [('age','年齢','年齢'),('height','身長','身長'),('weight','体重','体重'),('name','name','名前'),('species','種族','種族'),('ability','能力','能力'),('job','職業','職業'),('group','所属','所属'),('id','id','登録順')]:
 for desc in (False,True):
  k=key+('_desc' if desc else '_asc'); SORTS[k]=(field,desc)
  if key=='id' and not desc: continue
  SORT_OPTIONS.append((k,label+('（新しい順）' if key=='id' else ('（降順）' if desc else '（昇順）'))))
def field_text(r,k):
 return lookup(json.loads(r['fields']),k) or (r['grp'] if k=='所属' else '')
def field_number(r,k):
 import unicodedata, math
 v=unicodedata.normalize('NFKC',field_text(r,k)).replace(',','').strip().lower()
 m=re.fullmatch(r'(?:約)?\s*(\d+(?:\.\d+)?)\s*(兆|億|万)?\s*(歳|才|年|cm|m|km|kg|g|t|センチ|メートル|キロ)?',v)
 if not m:return None
 unit=m[3]; allowed={'年齢':(None,'歳','才','年'),'身長':(None,'cm','m','km','センチ','メートル'),'体重':(None,'kg','g','t','キロ')}
 if unit not in allowed[k]:return None
 n=float(m[1])*{None:1,'万':1e4,'億':1e8,'兆':1e12}[m[2]]*{'m':100,'km':100000,'メートル':100,'g':.001,'t':1000}.get(unit,1)
 return n if math.isfinite(n) else None
def filtered_rows(c,rows,q,g,sort):
 groups=search_groups(c,rows)
 members={str(x) for x in groups.get(g[6:],{}).get('members',[])} if g.startswith('group:') else None
 rows=[r for r in rows if (not g or (str(r['id']) in members if members is not None else r['grp']==g)) and q.casefold() in (r['name']+' '+r['fields']+' '+r['grp']).casefold()]
 if sort in SORTS:
  field,desc=SORTS[sort]
  def val(r):
   if field=='id': return r['id']
   if field=='name': return field_text(r,'読み') or r['name']
   if field in ('年齢','身長','体重'): return field_number(r,field)
   return field_text(r,field)
  known=[r for r in rows if val(r) is not None and val(r)!='']; unknown=[r for r in rows if val(r) is None or val(r)=='']
  rows=sorted(known,key=lambda r:val(r).casefold() if isinstance(val(r),str) else val(r),reverse=desc)+unknown
 return rows
@app.route('/')
def index():
 q=request.args.get('q','').casefold(); g=request.args.get('g','')
 with db() as c: rows=c.execute('SELECT *, (SELECT min(id) FROM pics WHERE cid=chars.id) pic FROM chars '+('' if admin() else 'WHERE public=1')+' ORDER BY id').fetchall()
 sort=request.args.get('sort',''); groups=sorted(set(r['grp'] for r in rows if r['grp']));
 with db() as c: custom=search_groups(c,rows); rows=filtered_rows(c,rows,q,g,sort)
 return page('''{% if menu_enabled %}<div class="panel toolmenu">{% for key,label in menu_items if key in menu_enabled %}<a class="btn" href="/tools/{{key}}">{{label}}</a>{% endfor %}</div>{% endif %}<p class="muted">CHARACTER ARCHIVE</p><h1>キャラクター図鑑</h1><form class="panel" method="get"><input name="q" placeholder="名前・能力・設定を検索" value="{{q}}"><label>グループ</label><select name="g"><option value="">すべて</option>{% for x in groups %}<option {% if x==g %}selected{% endif %}>{{x}}</option>{% endfor %}{% for i,x in custom.items() %}<option value="group:{{i}}" {% if g=='group:'+i %}selected{% endif %}>{{x.title}}</option>{% endfor %}</select><label>並び順</label><select name="sort">{% for key,label in sort_options %}<option value="{{key}}" {% if sort==key %}selected{% endif %}>{{label}}</option>{% endfor %}</select><p><button>検索</button></p></form><p class="muted">{{rows|length}} 人</p><div class="grid">{% for r in rows %}<a class="tile" id="char-{{r.id}}" href="/c/{{r.id}}?q={{q|urlencode}}&amp;g={{g|urlencode}}&amp;sort={{sort|urlencode}}">{% if r.pic %}<img class="portrait" loading="lazy" src="/pic/{{r.pic}}">{% else %}<div class="placeholder">画像未登録</div>{% endif %}<div><small class="muted">{{r.grp}} {% if not r.public %}・非公開{% endif %}</small><br><b>{{r.name or '名前未設定'}}</b></div></a>{% endfor %}</div>''',rows=rows,q=request.args.get('q',''),groups=groups,g=g,custom=custom,sort=sort,sort_options=SORT_OPTIONS)
def get(c,id):
 r=c.execute('SELECT * FROM chars WHERE id=?',(id,)).fetchone()
 if not r or (not r['public'] and not admin()): abort(404)
 return r
@app.route('/c/<int:id>')
def detail(id):
 with db() as c:
  r=get(c,id); pics=c.execute('SELECT id FROM pics WHERE cid=?',(id,)).fetchall()
  rows=c.execute('SELECT * FROM chars '+('' if admin() else 'WHERE public=1')+' ORDER BY id').fetchall()
  group=request.args.get('from_group',''); q=request.args.get('q',''); g=request.args.get('g','')
  suffix=''; back='/'
  if group.isdigit():
   rec=c.execute("SELECT v FROM meta WHERE k='tool:groups'").fetchone(); groups=json.loads(rec[0]) if rec else []
   if int(group)<len(groups) and (admin() or not groups[int(group)].get('private')):
    allowed={str(x['id']) for x in rows}; ids=[int(k) for k in groups[int(group)].get('members',[]) if str(k) in allowed]; suffix='?'+urlencode({'from_group':group}); back='/tools/groups'
   else: ids=[]
  else:
   sort=request.args.get('sort',''); ids=[x['id'] for x in filtered_rows(c,rows,q,g,sort)]; suffix='?'+urlencode({'q':q,'g':g,'sort':sort}); back='/'+suffix
  i=ids.index(id) if id in ids else -1
  prev=ids[i-1] if i>0 else None; nxt=ids[i+1] if 0<=i<len(ids)-1 else None
 f=json.loads(r['fields']); w=weight(r,f); f={k:v for k,v in f.items() if v and k not in ('体重','誕生月','誕生日') and k.strip().lower() not in ('プロンプト','prompt','画像生成プロンプト')}; raw=json.loads(r['fields']);
 if raw.get('誕生月') and raw.get('誕生日'): f['誕生日']=raw['誕生月']+'月'+raw['誕生日']+'日'
 else:
  for k in ('誕生月','誕生日'):
   if raw.get(k): f[k]=raw[k]
 if raw.get('体重'): f['体重']=raw['体重']
 elif w: f['体重']=w+' kg'
 return page('''<a href="{{back}}">← 一覧</a><div class="charnav">{% if prev %}<a class="btn" href="/c/{{prev}}{{suffix}}">‹ 前のキャラ</a>{% else %}<span class="disabled">‹ 前のキャラ</span>{% endif %}<span>{{position}}</span>{% if nxt %}<a class="btn" href="/c/{{nxt}}{{suffix}}">次のキャラ ›</a>{% else %}<span class="disabled">次のキャラ ›</span>{% endif %}</div><h1>{{r.name or '名前未設定'}}</h1><p class="muted">{{r.grp}}</p>{% if admin %}<a class="btn" href="/edit/{{r.id}}{% if request.args.get('from_group','').isdigit() %}?from_group={{request.args.get('from_group')}}{% endif %}">編集する</a>{% endif %}<section class="panel image-panel"><h2>イラスト</h2>{% if pics %}<div class="image-track" id="image-track" tabindex="0" aria-label="イラスト一覧">{% for p in pics %}<figure class="image-slide"><img src="/pic/{{p.id}}" alt="{{r.name or '名前未設定'}}のイラスト {{loop.index}}" {% if not loop.first %}loading="lazy"{% endif %}></figure>{% endfor %}</div>{% if pics|length > 1 %}<div class="image-nav"><button type="button" id="prev-image" aria-label="前の画像">‹</button><span id="image-count" aria-live="polite">1 / {{pics|length}}</span><button type="button" id="next-image" aria-label="次の画像">›</button></div><p class="muted image-hint">左右にスワイプして切り替え</p>{% endif %}{% else %}<p class="muted">画像未登録</p>{% endif %}</section><script>(()=>{const t=document.querySelector('#image-track'),p=document.querySelector('#prev-image'),n=document.querySelector('#next-image'),c=document.querySelector('#image-count');if(!t||!p)return;const slides=[...t.children];let i=0;function sync(){i=slides.reduce((best,e,j)=>Math.abs(e.offsetLeft-t.offsetLeft-t.scrollLeft)<Math.abs(slides[best].offsetLeft-t.offsetLeft-t.scrollLeft)?j:best,0);c.textContent=(i+1)+' / '+slides.length;p.disabled=i===0;n.disabled=i===slides.length-1}function go(d){const j=Math.max(0,Math.min(slides.length-1,i+d));t.scrollTo({left:slides[j].offsetLeft-t.offsetLeft,behavior:'smooth'})}p.onclick=()=>go(-1);n.onclick=()=>go(1);t.addEventListener('scroll',sync,{passive:true});t.addEventListener('keydown',e=>{if(e.key==='ArrowRight'||e.key==='ArrowLeft'){e.preventDefault();go(e.key==='ArrowRight'?1:-1)}});sync()})();</script><section class="panel"><h2>プロフィール</h2><dl>{% for k,v in f.items() %}<dt>{{k}}</dt><dd>{{v}}</dd>{% endfor %}</dl></section>''',r=r,pics=pics,f=f,prev=prev,nxt=nxt,suffix=suffix,back=back,position=f'{i+1} / {len(ids)}' if i>=0 else '')
@app.route('/pic/<int:id>')
def pic(id):
 with db() as c: p=c.execute('SELECT * FROM pics WHERE id=?',(id,)).fetchone();
 if not p: abort(404)
 with db() as c: get(c,p['cid'])
 return send_file(io.BytesIO(p['data']),mimetype='image/webp',max_age=0)
@app.route('/login',methods=['GET','POST'])
def login():
 if request.method=='POST':
  if not hmac.compare_digest(session.get('csrf','!'),request.form.get('csrf','')): abort(403)
  with accounts() as c: user=c.execute('SELECT password FROM accounts WHERE slug=?',(ctx.room,)).fetchone()
  if user and check_password_hash(user[0],request.form.get('password','')): session.clear(); session['owner']=ctx.room; return redirect('/manage')
  flash('ログインできませんでした。')
 return page('''<div class="panel"><h1>管理者ログイン</h1><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><label>パスワード</label><input type="password" name="password" required><p><button>ログイン</button></p></form></div>''')
@app.post('/logout')
def logout(): guard(); session.clear(); return redirect('/')
@app.route('/manage')
def manage():
 guard()
 with accounts() as c: listed=c.execute('SELECT listed FROM accounts WHERE slug=?',(ctx.room,)).fetchone()[0]
 return page('''<h1>管理メニュー</h1><div class="panel"><h2>メニュー表示設定</h2><form method="post" action="/menu-settings"><input type="hidden" name="csrf" value="{{csrf}}">{% for key,label in menu_items %}<label><input type="checkbox" name="enabled" value="{{key}}" {% if key in menu_enabled %}checked{% endif %}> {{label}}</label>{% endfor %}<p class="muted">非表示にしてもデータは削除されません。</p><button>適用して図鑑へ戻る</button></form></div><div class="panel"><h2>背景カスタマイズ</h2><form method="post" action="/theme" enctype="multipart/form-data"><input type="hidden" name="csrf" value="{{csrf}}"><label>背景色</label><input type="color" name="color" value="{{theme_color}}"><label>背景画像（任意）</label><input type="file" name="background" accept="image/*"><label><input type="checkbox" name="remove_image"> 現在の背景画像を解除</label><p><button>背景を適用</button></p></form></div><div class="panel"><h2>ホームへの掲載設定</h2><form method="post" action="/listing"><input type="hidden" name="csrf" value="{{csrf}}"><label><input type="checkbox" name="listed" {% if listed %}checked{% endif %}> 他の人がホームで検索できるようにする</label><p class="muted">掲載を解除してもURLを知っている人は公開キャラを閲覧できます。</p><button>{{ '適用してグループへ戻る' if request.args.get('from_group','').isdigit() else '適用して図鑑へ戻る' }}</button></form></div><div class="panel"><h2>Excelの再読み込み</h2><form id="excel-import" action="/import" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf" value="{{csrf}}"><input type="file" name="file" required><p id="excel-status" class="muted" role="status" aria-live="polite">.xlsx / .xlsm ファイルを選択してください。</p><label>読み込み方法</label><select name="mode"><option value="merge">既存更新・新規追加</option><option value="new">新規のみ</option><option value="replace">全件入れ替え</option></select><label><input type="checkbox" name="keep" checked> 手動編集した設定を優先</label><label><input type="checkbox" name="images" checked> 既存画像を保持</label><label><input type="checkbox" name="weights" checked> 体重設定を保持</label><label><input type="checkbox" name="confirm"> 全件入れ替えの場合、削除を承認</label><p><button>読み込む</button></p></form><script>
(function(){
 const form=document.getElementById('excel-import'), picker=form.elements.file, status=document.getElementById('excel-status'), button=form.querySelector('button');
 let prepared=null, generation=0, busy=false;
 const read=file=>new Promise((resolve,reject)=>{const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.onerror=()=>reject(reader.error);reader.onabort=()=>reject(new Error('cancelled'));reader.readAsArrayBuffer(file)});
 picker.addEventListener('change',async()=>{
  const current=++generation; prepared=null; button.disabled=true;
  const file=picker.files[0]; if(!file){status.textContent='Excelファイルを選択してください。';return;}
  if(!/\.(xlsx|xlsm)$/i.test(file.name)||!file.size||file.size>29*1024*1024){status.textContent='29MB以下の .xlsx / .xlsm ファイルを選択してください。';return;}
  status.textContent='ファイルを準備しています…';
  try{const bytes=await read(file);if(current!==generation)return;prepared={blob:new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),name:file.name};status.textContent='準備完了：'+file.name;button.disabled=false;}
  catch(e){if(current!==generation)return;status.textContent='ファイルにアクセスできません。端末に保存したExcelを選び直してください。';picker.value='';}
 });
 form.addEventListener('submit',async e=>{
  e.preventDefault();if(busy)return;if(!prepared){status.textContent='Excelファイルを選び直してください。';return;}
  if(form.elements.mode.value==='replace'&&!form.elements.confirm.checked){status.textContent='全件入れ替えには削除の承認が必要です。';return;}
  const data=new FormData();for(const el of form.elements){if(!el.name||el===picker||el.disabled||((el.type==='checkbox'||el.type==='radio')&&!el.checked))continue;data.append(el.name,el.value);}
  data.append('file',prepared.blob,prepared.name);busy=true;button.disabled=true;picker.disabled=true;status.textContent='Excelを送信しています…';
  try{const response=await fetch(form.action,{method:'POST',body:data,credentials:'same-origin',headers:{'X-OC-Excel':'1'}});if(response.status===403)throw new Error('HTTP 403：管理画面を開き直してログインを確認してください');if(!response.ok)throw new Error('HTTP '+response.status);if(!(response.headers.get('content-type')||'').includes('application/json'))throw new Error('サーバーから予期しない応答が返りました');const result=await response.json();if(result.next){location.assign(result.next);return;}throw new Error('invalid response');}
  catch(e){status.textContent='送信結果を確認できませんでした：'+(e.message||String(e))+'。図鑑の更新状況を確認してから再試行してください。';}
  finally{busy=false;button.disabled=false;picker.disabled=false;}
 });
})();
</script><p class="muted">名前・読み・種族で照合します。同名キャラは設定が完全一致する場合のみ照合し、曖昧な場合は保留します。</p></div><div class="panel"><form action="/new" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf" value="{{csrf}}"><h2>キャラクター一括追加</h2><label>名前（任意・1行につき1人）</label><textarea name="name" placeholder="キャラクターA&#10;キャラクターB"></textarea><label>画像（複数選択可）</label><input type="file" name="images" accept="image/*" multiple><p class="muted">画像と名前は選択順・入力順に対応します。名前が足りない場合は名前未設定として追加します。画像だけでも登録できます。合計30MB未満、最大100人。</p><p><button>キャラクターを一括追加</button></p></form><a href="/export">Excel書き出し</a>　<a href="/backup">直前のバックアップ取得</a></div>''',listed=listed)
@app.post('/listing')
def listing():
 guard()
 with accounts() as c: c.execute('UPDATE accounts SET listed=? WHERE slug=?',(int('listed' in request.form),ctx.room))
 flash('掲載設定を保存しました。'); return redirect('/')
DEFAULT_PROFILE_FIELDS = ('読み', '年齢', '性別', '身長', '種族', '職業', 'クラス', '部活', '好き', '嫌い', '血液型', '能力', '特性', '一人称', '二人称', '誕生日')

def default_profile():
 return dict.fromkeys(DEFAULT_PROFILE_FIELDS, '')

@app.post('/new')
def new():
 guard()
 names=request.form.get('name','').splitlines()
 while names and not names[-1].strip(): names.pop()
 uploads=[u for u in request.files.getlist('images') if u.filename]
 count=max(len(names),len(uploads))
 if not count or count>100:
  flash('名前または画像を指定してください（最大100人）。'); return redirect('/manage')
 images=[]
 for upload in uploads:
  try:
   with Image.open(upload) as im:
    im.thumbnail((1800,1800),reducing_gap=3.0); buf=io.BytesIO(); im.convert('RGBA' if im.mode in ('RGBA','LA') or 'transparency' in im.info else 'RGB').save(buf,'WEBP',quality=85,method=1); images.append(buf.getvalue())
  except Exception:
   flash('画像を読み込めませんでした: '+upload.filename+'（登録は行っていません）'); return redirect('/manage')
 ids=[]
 with db() as c:
  for i in range(count):
   name=names[i].strip() if i<len(names) else ''
   if not name and i>=len(images): continue
   cid=c.execute('INSERT INTO chars(name,fields,grp) VALUES(?,?,?)',(name,json.dumps(default_profile(),ensure_ascii=False),'未分類')).lastrowid; ids.append(cid)
   if i<len(images): c.execute('INSERT INTO pics(cid,data) VALUES(?,?)',(cid,images[i]))
 flash(str(len(ids))+'人のキャラクターを追加しました。')
 return redirect('/edit/'+str(ids[0]) if len(ids)==1 else '/#char-'+str(ids[0]) if ids else '/manage')
@app.route('/edit/<int:id>',methods=['GET','POST'])
def edit(id):
 guard()
 with db() as c:
  r=get(c,id); f=json.loads(r['fields']);
  if set(f) in ({'身長','能力','性格'},{'身長','能力','性別'}):
   if '性格' in f and not f['性格']: f.pop('性格')
   f={**default_profile(),**f}
  pics=c.execute('SELECT id FROM pics WHERE cid=?',(id,)).fetchall()
  if request.method=='POST':
   nf={k.strip():v for k,v in zip(request.form.getlist('key'),request.form.getlist('val')) if k.strip()}; edited=set(json.loads(r['edited']))|{k for k in set(f)|set(nf) if f.get(k)!=nf.get(k)}
   c.execute('UPDATE chars SET name=?,fields=?,grp=?,auto=?,weight=?,public=?,edited=? WHERE id=?',(request.form['name'],json.dumps(nf,ensure_ascii=False),('' if request.form['grp'].strip().casefold()=='sheet1' else request.form['grp']),int('auto' in request.form),request.form.get('weight',''),int('public' in request.form),json.dumps(list(edited),ensure_ascii=False),id))
   for p in request.form.getlist('remove'): c.execute('DELETE FROM pics WHERE id=? AND cid=?',(p,id))
   for upload in request.files.getlist('images'):
    if not upload.filename: continue
    try:
     im=Image.open(upload); im.thumbnail((1800,1800), reducing_gap=3.0); buf=io.BytesIO(); im.convert('RGBA' if im.mode in ('RGBA','LA') or 'transparency' in im.info else 'RGB').save(buf,'WEBP',quality=85,method=1); c.execute('INSERT INTO pics(cid,data) VALUES(?,?)',(id,buf.getvalue()))
    except Exception: flash('画像を読み込めませんでした: '+upload.filename)
   flash('設定を保存しました。'); return redirect('/tools/groups#group-'+request.args['from_group']+'-char-'+str(id) if request.args.get('from_group','').isdigit() else '/#char-'+str(id))
 return page('''<h1>キャラクター編集</h1><form class="panel" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf" value="{{csrf}}"><div style="margin-bottom:16px"><button type="submit" style="width:100%">{{ '適用してグループへ戻る' if request.args.get('from_group','').isdigit() else '適用して図鑑へ戻る' }}</button><p id="save-status" class="muted" role="status"></p></div><section class="image-edit"><h2>イラスト</h2><label>画像追加（複数可）</label><input type="file" name="images" accept="image/*" multiple><div class="gallery">{% for p in pics %}<label><img width="110" src="/pic/{{p.id}}"><input type="checkbox" name="remove" value="{{p.id}}">削除</label>{% endfor %}</div><div id="new-previews" class="gallery"></div></section><label>名前</label><input name="name" value="{{r.name}}" placeholder="名前未設定"><label>グループ</label><input name="grp" value="{{r.grp}}"><label><input type="checkbox" name="public" {% if r.public %}checked{% endif %}> 一般公開</label><div id="fields">{% for k,v in f.items() %}{% if k.strip().lower() in ('プロンプト','prompt','画像生成プロンプト') %}<input type="hidden" name="key" value="{{k}}"><input type="hidden" name="val" value="{{v}}">{% else %}<div class="field"><label>項目名</label><input name="key" value="{{k}}"><textarea name="val">{{v}}</textarea><button type="button" onclick="this.parentNode.remove();calc()">項目削除</button></div>{% endif %}{% endfor %}</div><p><button type="button" onclick="add()">＋ 設定項目</button></p><label><input id="auto" type="checkbox" name="auto" {% if r.auto %}checked{% endif %}> 身長から体重を自動算出</label><input id="weight" name="weight" value="{{w}}" placeholder="体重 kg"></form><form method="post" action="/delete/{{r.id}}" onsubmit="return confirm('削除しますか？')"><input type="hidden" name="csrf" value="{{csrf}}"><button class="danger">キャラクター削除</button></form><script>const a=document.querySelector('#auto'),w=document.querySelector('#weight');function calc(){w.readOnly=a.checked;if(a.checked){let h=[...document.querySelectorAll('.field')].find(x=>x.querySelector('input').value==='身長');let n=h?Number(h.querySelector('textarea').value.replace(/cm$/i,'')):0;w.value=n>0?((n/100)**2*22).toFixed(1):''}}function add(){let d=document.createElement('div');d.className='field';d.innerHTML='<label>項目名</label><input name="key"><textarea name="val"></textarea><button type="button" onclick="this.parentNode.remove();calc()">項目削除</button>';document.querySelector('#fields').append(d)}document.querySelector('form.panel').addEventListener('input',calc);calc();const picker=document.querySelector('input[name=images]'),preview=document.querySelector('#new-previews');let urls=[],crops=[];picker.addEventListener('change',()=>{urls.forEach(u=>URL.revokeObjectURL(u));urls=[];crops=[];preview.replaceChildren();for(const file of picker.files){const u=URL.createObjectURL(file);urls.push(u);const box=document.createElement('div');box.style.width='100%';const img=document.createElement('img');img.src=u;img.alt=file.name;img.style.maxWidth='100%';img.style.maxHeight='240px';const canvas=document.createElement('canvas');canvas.style.cssText='max-width:100%;max-height:240px;display:none';const toggle=document.createElement('input');toggle.type='checkbox';const label=document.createElement('label');label.append(toggle,' 切り抜く（正方形）');box.append(img,canvas,label);const controls=[];for(const [name,min,max,val] of [['拡大',1,4,1],['左右',0,100,50],['上下',0,100,50]]){const l=document.createElement('label');l.textContent=name;const input=document.createElement('input');input.type='range';input.min=min;input.max=max;input.step=name==='拡大'?.05:1;input.value=val;l.append(input);box.append(l);controls.push(input)}function draw(){if(!img.naturalWidth)return;const size=Math.min(img.naturalWidth,img.naturalHeight)/Number(controls[0].value);const x=(img.naturalWidth-size)*Number(controls[1].value)/100,y=(img.naturalHeight-size)*Number(controls[2].value)/100;canvas.width=canvas.height=Math.min(1200,Math.max(1,Math.round(size)));canvas.getContext('2d').drawImage(img,x,y,size,size,0,0,canvas.width,canvas.height)}function update(){img.style.display=toggle.checked?'none':'block';canvas.style.display=toggle.checked?'block':'none';controls.forEach(c=>c.disabled=!toggle.checked);if(toggle.checked)draw()}toggle.onchange=update;controls.forEach(c=>c.oninput=draw);img.onload=update;update();crops.push({toggle,canvas,draw,img});preview.append(box)}});const editForm=picker.form,status=document.querySelector('#save-status');editForm.addEventListener('submit',async e=>{if(!picker.files.length||!window.DataTransfer||!window.createImageBitmap)return;e.preventDefault();const button=editForm.querySelector('button[type=submit]');button.disabled=true;status.textContent='画像を準備しています…';const dt=new DataTransfer();let cropIndex=0;for(const file of picker.files){const crop=crops[cropIndex++];let bitmap;try{if(crop&&crop.toggle.checked){if(!crop.img.complete||!crop.img.naturalWidth)throw Error('画像未読込');crop.draw();const blob=await new Promise(resolve=>crop.canvas.toBlob(resolve,'image/png'));if(!blob)throw Error('切り抜き失敗');dt.items.add(new File([blob],file.name.replace(/\.[^.]+$/,'')+'.png',{type:'image/png'}));continue}if(file.size<350000){dt.items.add(file);continue}bitmap=await createImageBitmap(file);const scale=Math.min(1,1800/Math.max(bitmap.width,bitmap.height));const canvas=document.createElement('canvas');canvas.width=Math.max(1,Math.round(bitmap.width*scale));canvas.height=Math.max(1,Math.round(bitmap.height*scale));canvas.getContext('2d').drawImage(bitmap,0,0,canvas.width,canvas.height);const blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/webp',0.88));dt.items.add(blob&&blob.type==='image/webp'&&blob.size<file.size?new File([blob],file.name.replace(/\.[^.]+$/,'')+'.webp',{type:blob.type}):file)}catch(err){dt.items.add(file)}finally{if(bitmap)bitmap.close()}}try{picker.files=dt.files}catch(err){}status.textContent='保存しています…';HTMLFormElement.prototype.submit.call(editForm)})</script>''',r=r,f=f,pics=pics,w=weight(r,f))
@app.post('/delete/<int:id>')
def delete(id):
 guard()
 with db() as c: c.execute('DELETE FROM pics WHERE cid=?',(id,)); c.execute('DELETE FROM chars WHERE id=?',(id,))
 return redirect('/')
@app.post('/import')
def imp():
 guard()
 def done(path):
  if request.headers.get("X-OC-Excel")=="1": return jsonify(next="/room/"+ctx.room+path)
  return redirect(path)
 try: rows=parse(io.BytesIO(request.files['file'].read()))
 except ValueError as e: flash('Excelの取り込みを中止しました: '+str(e)[:500]); return done('/manage')
 except Exception as e:
  app.logger.exception('Excel import failed'); flash('Excel解析エラー（'+type(e).__name__+'）: '+'詳細はサーバーログを確認してください。'); return done('/manage')
 mode=request.form.get('mode') or 'update'
 def key(n,f): return (n,lookup(f,'読み'),lookup(f,'種族'))
 if not rows: flash('キャラクターの行がありません。'); return done('/manage')
 if mode=='replace' and 'confirm' not in request.form: flash('全件入れ替えには削除の承認が必要です。'); return done('/manage')
 from collections import Counter, defaultdict
 counts=Counter(key(n,f) for n,f,g in rows); held=[]; processed=0
 try:
  with db() as c:
   old=c.execute('SELECT * FROM chars ORDER BY id').fetchall(); mapping=defaultdict(list)
   for r in old: mapping[key(r['name'],json.loads(r['fields']))].append(r)
   plan=[]; used=set()
   for n,f,g in rows:
    k=key(n,f); candidates=mapping[k]; r=None
    if candidates:
     if len(candidates)==1 and counts[k]==1: r=candidates[0]
     else:
      exact=[x for x in candidates if json.loads(x['fields'])==f and x['id'] not in used]
      if len(exact)==1: r=exact[0]
      else: held.append(n); continue
     if r['id'] in used: held.append(n); continue
     used.add(r['id'])
    plan.append((n,f,g,r))
   if mode=='replace' and held: flash('同名キャラの照合が曖昧なため全件入れ替えを中止しました: '+ '、'.join(dict.fromkeys(held))[:300]); return done('/manage')
   with sqlite3.connect(roomroot()/'backup.sqlite') as b: c.backup(b)
   for n,f,g,r in plan:
    if not r: c.execute('INSERT INTO chars(name,fields,grp) VALUES(?,?,?)',(n,json.dumps(f,ensure_ascii=False),g)); processed+=1; continue
    if mode=='new': continue
    if mode!='replace': f={**json.loads(r['fields']),**f}
    if 'keep' in request.form:
     prev=json.loads(r['fields']); edited=json.loads(r['edited'])
     for k in edited:
      if k in prev: f[k]=prev[k]
      else: f.pop(k,None)
    c.execute('UPDATE chars SET fields=?,grp=?,edited=? WHERE id=?',(json.dumps(f,ensure_ascii=False),g or (r['grp'] if mode!='replace' else ''),r['edited'] if 'keep' in request.form else '[]',r['id']))
    if 'images' not in request.form: c.execute('DELETE FROM pics WHERE cid=?',(r['id'],))
    if 'weights' not in request.form: c.execute('UPDATE chars SET auto=1,weight="" WHERE id=?',(r['id'],))
    processed+=1
   if mode=='replace':
    for r in old:
     if r['id'] not in used: c.execute('DELETE FROM pics WHERE cid=?',(r['id'],)); c.execute('DELETE FROM chars WHERE id=?',(r['id'],))
 except Exception as e:
  app.logger.exception('Excel database import failed'); flash('保存処理に失敗しました（'+type(e).__name__+'）。変更は取り消されました。'); return done('/manage')
 flash(f'{processed} 件のExcelデータを処理しました。'+(f' 照合保留 {len(held)} 件: '+ '、'.join(dict.fromkeys(held))[:300] if held else '')); return done('/manage' if held else '/')
@app.route('/backup')
def backup():
 guard(); p=roomroot()/'backup.sqlite'
 if not p.exists(): abort(404)
 return send_file(p.resolve(),as_attachment=True,download_name='oc-backup.sqlite')
@app.route('/export')
def export():
 guard(); w=Workbook(); s=w.active; s.title='キャラクター'
 with db() as c: rows=c.execute('SELECT * FROM chars').fetchall()
 keys=list(dict.fromkeys(k for r in rows for k in json.loads(r['fields']) if k!='体重')); s.append(['名前']+keys+['体重'])
 for r in rows:
  f=json.loads(r['fields']); s.append([r['name']]+[f.get(k,'') for k in keys]+[weight(r,f)])
  for cell in s[s.max_row]:
   if cell.data_type=='f': cell.data_type='s'
 b=io.BytesIO(); w.save(b); b.seek(0); return send_file(b,as_attachment=True,download_name='OC_ROOM.xlsx')
def accounts():
 c=sqlite3.connect(root/'accounts.sqlite'); c.execute('CREATE TABLE IF NOT EXISTS accounts(slug TEXT PRIMARY KEY,title TEXT NOT NULL,password TEXT NOT NULL)');
 if 'listed' not in [r[1] for r in c.execute('PRAGMA table_info(accounts)')]:
  try: c.execute('ALTER TABLE accounts ADD COLUMN listed INTEGER NOT NULL DEFAULT 0'); c.commit()
  except sqlite3.OperationalError:
   if 'listed' not in [r[1] for r in c.execute('PRAGMA table_info(accounts)')]: raise
 return c
@app.before_request
def select_room():
 ctx.room=request.environ.get('oc.room')
 if ctx.room:
  with accounts() as c: exists=c.execute('SELECT 1 FROM accounts WHERE slug=?',(ctx.room,)).fetchone()
  if not exists: return page('<div class="panel"><h1>図鑑が見つかりません</h1><p>URL用IDまたは保存データを確認してください。</p><a href="{{site_home}}">ホームへ戻る</a></div>'),404
  roomroot().mkdir(parents=True,exist_ok=True); init()
 elif request.path not in ('/','/register','/enter'): abort(404)
@app.after_request
def prefix_redirect(response):
 if getattr(ctx,'room',None) and response.location and response.location.startswith('/') and not response.location.startswith(('//','/room/')):
  response.location='/room/'+ctx.room+response.location
 return response
original_index=app.view_functions['index']
def home():
 if ctx.room: return original_index()
 q=request.args.get('q','').strip()[:100]
 with accounts() as c: rooms=c.execute('SELECT slug,title FROM accounts WHERE listed=1 ORDER BY rowid DESC').fetchall(); mine=c.execute('SELECT slug,title FROM accounts WHERE slug=?',(session.get('owner',''),)).fetchone()
 rooms=[r for r in rooms if q.casefold() in (r[0]+' '+r[1]).casefold()][:100]
 return page('''<section class="community"><div class="community-top"><a href="/" style="font-size:26px;font-weight:750">OC ROOM</a><a href="#myroom" aria-label="マイ図鑑メニュー" style="font-size:24px">☰</a></div><p class="muted">CREATIVE COMMUNITY</p><h1>あなたの創作世界を、もっと自由に。</h1><p class="intro">みんなのオリキャラや創作世界を見つけよう。</p>{% if mine %}<div class="panel"><h2>マイ図鑑</h2><a class="btn widebtn" href="/room/{{mine[0]}}/">{{mine[1]}}</a></div>{% endif %}<div class="panel"><h2>みんなの図鑑を探す</h2><form class="searchline" method="get" action="/"><input type="search" name="q" value="{{q}}" placeholder="図鑑名・URL用IDで検索" aria-label="図鑑検索"><button>検索</button></form><div class="grid">{% for r in rooms %}<a class="tile" href="/room/{{r[0]}}/"><svg class="bookicon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"><path d="M12 5C9 2 5 2 2 3v16c4-1 7-1 10 2 3-3 6-3 10-2V3c-3-1-7-1-10 2v16"/></svg><div><b>{{r[1]}}</b><p class="muted">@{{r[0]}}</p></div></a>{% else %}<p class="muted empty">掲載中の図鑑が見つかりません。</p>{% endfor %}</div></div><a class="btn widebtn" href="#create" onclick="document.getElementById('create').open=true">＋ 自分の図鑑を作る</a><div id="myroom"><details id="create" {% if get_flashed_messages() %}open{% endif %}><summary>新しい図鑑を作成</summary><div class="panel"><h2>新しい図鑑を作成</h2><form method="post" action="/register"><input type="hidden" name="csrf" value="{{csrf}}"><label>図鑑名</label><input name="title" required maxlength="100"><label>URL用ID（英数字・ハイフン）</label><input name="slug" required autocapitalize="none" autocorrect="off" spellcheck="false" minlength="3" maxlength="40"><label>管理者パスワード（12文字以上）</label><input type="password" name="password" minlength="12" maxlength="256" required><label><input type="checkbox" name="listed"> ホームの検索に掲載する</label><p><button>図鑑を作る</button></p></form></div></details><details><summary>既存の図鑑を開く</summary><div class="panel"><h2>既存の図鑑を開く</h2><form method="get" action="/enter"><input name="slug" placeholder="URL用ID" required><p><button>開く</button></p></form></div></details></div></section>''',rooms=rooms,mine=mine,q=q)
app.view_functions['index']=home
@app.get('/enter')
def enter():
 slug=request.args.get('slug','').strip().lower();
 if not re.fullmatch(r'[a-z0-9-]{3,40}',slug): abort(400)
 return redirect('/room/'+slug+'/')
@app.post('/register')
def register():
 if not hmac.compare_digest(session.get('csrf','!'),request.form.get('csrf','')): flash('認証情報が期限切れです。もう一度入力してください。'); return redirect('/')
 slug=request.form.get('slug','').strip().lower(); title=request.form.get('title','').strip(); pw=request.form.get('password','')
 if not re.fullmatch(r'[a-z0-9-]{3,40}',slug): flash('URL用IDは半角英数字とハイフンで3〜40文字にしてください。'); return redirect('/')
 if not 1<=len(title)<=100: flash('図鑑名を1〜100文字で入力してください。'); return redirect('/')
 if not 12<=len(pw)<=256: flash('パスワードは12〜256文字で入力してください。'); return redirect('/')
 try:
  with accounts() as c: c.execute('INSERT INTO accounts(slug,title,password,listed) VALUES(?,?,?,?)',(slug,title,generate_password_hash(pw),int('listed' in request.form)))
 except sqlite3.IntegrityError: flash('このIDは使用されています。'); return redirect('/')
 session.clear(); session['owner']=slug; return redirect('/room/'+slug+'/')
class RoomMiddleware:
 def __init__(self,inner): self.inner=inner
 def __call__(self,environ,start):
  m=re.match(r'^/room/([a-z0-9-]{3,40})(/.*)?$',environ.get('PATH_INFO',''))
  if m: environ['oc.room']=m[1]; environ['PATH_INFO']=m[2] or '/'
  return self.inner(environ,start)
app.wsgi_app=RoomMiddleware(app.wsgi_app)
def birthday_month(r,value):
 import unicodedata
 f=json.loads(r['fields']); v=unicodedata.normalize('NFKC',value)
 m=re.search(r'(\d{1,2})\s*月',v)
 if not m: m=re.fullmatch(r'(?:\d{4}[-/])?(\d{1,2})[-/]\d{1,2}(?: .*?)?',v)
 raw=m.group(1) if m else str(f.get('誕生月') or f.get('誕生日(月)') or f.get('月') or '')
 raw=unicodedata.normalize('NFKC',raw).strip().removesuffix('月')
 return str(int(raw))+'月' if raw.isdecimal() and 1<=int(raw)<=12 else ''

def prompt_tool():
 with db() as c:
  rows=c.execute('SELECT *, (SELECT min(id) FROM pics WHERE cid=chars.id) pic FROM chars '+('' if admin() else 'WHERE public=1')+' ORDER BY id').fetchall()
  cid=request.args.get('id',''); selected=next((r for r in rows if str(r['id'])==cid),None)
  if cid and selected is None: abort(404)
  pics=c.execute('SELECT id FROM pics WHERE cid=? ORDER BY id',(cid,)).fetchall() if selected else []
  pid=request.args.get('pic',str(pics[0]['id']) if pics else '')
  if pid and not any(str(p['id'])==pid for p in pics): abort(404)
  key='prompt:image:'+cid+':'+pid
  if request.method=='POST':
   guard()
   if selected is None or not pid: abort(404)
   value=request.form.get('prompt','').strip()
   if len(value)>20000 or re.search(r'[\u3040-\u30ff\u3400-\u9fff]',value): abort(400)
   c.execute('INSERT OR REPLACE INTO meta VALUES(?,?)',(key,value))
   return redirect('/tools/prompt?'+urlencode({'id':cid,'pic':pid}))
  saved=c.execute('SELECT v FROM meta WHERE k=?',(key,)).fetchone() if selected else None
 return page(PROMPT_PAGE,rows=rows,selected=selected,pics=pics,pid=pid,prompt=saved[0] if saved else '')
PROMPT_PAGE='''<a href="/">← 図鑑</a><h1>プロンプト作成</h1>{% if selected %}<a href="/tools/prompt">← キャラクター一覧</a><div class="panel"><h2>{{selected.name}}</h2>{% if pics %}<p>解析する画像を選択</p><div class="grid">{% for p in pics %}<a class="tile" href="/tools/prompt?id={{selected.id}}&pic={{p.id}}" style="border:{{'3px solid #7056a5' if p.id|string==pid else '1px solid #ddd'}}"><img class="portrait" src="/pic/{{p.id}}"><div>画像 {{loop.index}}</div></a>{% endfor %}</div><img id="analysisImage" src="/pic/{{pid}}" style="display:block;max-width:100%;max-height:320px;object-fit:contain;margin:16px auto"><form method="post" {% if not admin %}onsubmit="return false"{% endif %}><input type="hidden" name="csrf" value="{{csrf}}"><label>英語プロンプト</label><textarea id="promptText" name="prompt" rows="10">{{prompt}}</textarea><p class="muted">アニメ画像向けWD Tagger v3を端末で実行します。初回は大容量のモデルをダウンロードします。Wi-Fi推奨。細部の認識には誤りがあり得ます。</p><button type="button" id="generatePrompt" onclick="ocGeneratePrompt()">画像から生成・再生成</button> {% if admin %}<button id="savePrompt" type="submit">保存</button>{% endif %} <button type="button" onclick="copyPrompt()">コピー</button><p id="copyStatus" role="status" class="muted"></p></form>{% else %}<p>画像を登録してください。</p>{% endif %}</div><script>async function copyPrompt(){const t=document.getElementById('promptText');try{await navigator.clipboard.writeText(t.value);document.getElementById('copyStatus').textContent='コピーしました';}catch(e){t.focus();t.select();document.getElementById('copyStatus').textContent='選択した文字をコピーしてください';}}</script>{% if pics %}<script>
let wdSession=null, wdTags=null;
async function ocGeneratePrompt(){
 const button=document.getElementById('generatePrompt'),status=document.getElementById('copyStatus'),output=document.getElementById('promptText'),save=document.getElementById('savePrompt');
 button.disabled=true;if(save)save.disabled=true;status.textContent='画像認識AIを準備中…';
 try{
 const ort=await import('https://cdn.jsdelivr.net/npm/onnxruntime-web@1.20.1/dist/ort.min.mjs');
 ort.env.wasm.wasmPaths='https://cdn.jsdelivr.net/npm/onnxruntime-web@1.20.1/dist/';ort.env.wasm.numThreads=1;
 const base='https://huggingface.co/SmilingWolf/wd-vit-tagger-v3/resolve/main/';
 if(!wdTags){status.textContent='タグ一覧を取得中…';const r=await fetch(base+'selected_tags.csv');if(!r.ok)throw Error('タグ取得 HTTP '+r.status);const csv=await r.text();wdTags=csv.trim().split(/\\r?\\n/).slice(1).map(line=>{const m=line.match(/^(?:[^,]*),("(?:[^"]|"")*"|[^,]*),([^,]*)/);if(!m)throw Error('タグ形式が不正です');return {name:m[1].replace(/^"|"$/g,'').replace(/""/g,'"'),category:Number(m[2])};});}
 if(!wdSession){status.textContent='モデル取得中（約379MB、Wi-Fi推奨）…';const r=await fetch(base+'model.onnx');if(!r.ok)throw Error('モデル取得 HTTP '+r.status);const bytes=await r.arrayBuffer();status.textContent='AIを初期化中…';wdSession=await ort.InferenceSession.create(bytes,{executionProviders:['wasm'],graphOptimizationLevel:'all'});}
 status.textContent='画像を解析中…';await new Promise(r=>setTimeout(r,50));
 const img=document.getElementById('analysisImage');await img.decode();const size=448,canvas=document.createElement('canvas');canvas.width=canvas.height=size;const c=canvas.getContext('2d');c.fillStyle='white';c.fillRect(0,0,size,size);const scale=size/Math.max(img.naturalWidth,img.naturalHeight),w=img.naturalWidth*scale,h=img.naturalHeight*scale;c.drawImage(img,(size-w)/2,(size-h)/2,w,h);const rgba=c.getImageData(0,0,size,size).data,arr=new Float32Array(size*size*3);for(let i=0,j=0;i<rgba.length;i+=4){arr[j++]=rgba[i+2];arr[j++]=rgba[i+1];arr[j++]=rgba[i];}
 const result=await wdSession.run({[wdSession.inputNames[0]]:new ort.Tensor('float32',arr,[1,size,size,3])});const scores=result[wdSession.outputNames[0]].data;if(scores.length!==wdTags.length)throw Error('タグ数が一致しません');const tags=wdTags.map((t,i)=>({...t,score:scores[i]})).filter(t=>t.category===0&&t.score>=0.35&&/^[\\x20-\\x7e]+$/.test(t.name)).sort((a,b)=>b.score-a.score).map(t=>t.name.replace(/_/g,' '));if(!tags.length)throw Error('十分な確度のタグが見つかりません');output.value=tags.join(', ');status.textContent=save?'生成完了。内容を確認して保存できます。':'生成完了。コピーできます。図鑑には保存されません。';
 }catch(e){console.error(e);status.textContent='画像解析に失敗しました: '+String(e.message||e)+'。端末のメモリや通信環境をご確認ください。';}finally{button.disabled=false;if(save)save.disabled=false;}
}
</script>{% endif %}{% else %}<div class="grid">{% for r in rows %}<a class="tile" href="/tools/prompt?id={{r.id}}">{% if r.pic %}<img class="portrait" src="/pic/{{r.pic}}" loading="lazy">{% else %}<div class="placeholder">画像未登録</div>{% endif %}<div>{{r.name or '名前未設定'}}</div></a>{% endfor %}</div>{% endif %}'''

def split_memberships(value):
 return list(dict.fromkeys(x.strip() for x in re.split(r"[、,，､;；/／\n\r\t 　]+",str(value or "")) if x.strip()))

def comparison(kind):
 if request.method!='GET': abort(405)
 with db() as c: rows=c.execute('SELECT *, (SELECT min(id) FROM pics WHERE cid=chars.id) pic FROM chars '+('' if admin() else 'WHERE public=1')+' ORDER BY id').fetchall()
 field,label={'age':('年齢','年齢比較'),'height':('身長','身長比較'),'species':('種族','種族一覧'),'ability':('能力','能力一覧'),'club':('部活','部活一覧'),'class':('クラス','クラス一覧'),'gender':('性別','性別一覧'),'birthday':('誕生日','誕生日一覧')}[kind]
 numeric=kind in ('age','height'); groups={}; entries=[]
 if numeric:
  for r in rows: entries.append((r,field_number(r,field),field_text(r,field)))
  entries.sort(key=lambda e:(e[1] is None, (e[1] or 0)*(1 if request.args.get('order')=='asc' else -1)))
 else:
  for r in rows:
   value=field_text(r,field)
   if kind=='birthday': value=birthday_month(r,value)
   parts=split_memberships(value) if kind=='club' else re.split(r'[、\n；;／]',value) if kind=='ability' else [value]
   for part in dict.fromkeys(x.strip() for x in parts if x.strip()): groups.setdefault(part,[]).append(r)
   if not any(x.strip() for x in parts): groups.setdefault('未設定',[]).append(r)
  groups=dict(sorted(groups.items(),key=lambda x:(x[0]=='未設定',(int(x[0][:-1]) if kind=='birthday' and x[0].endswith('月') else 99) if kind=='birthday' else x[0].casefold())))
 return page(COMPARE,label=label,numeric=numeric,entries=entries,groups=groups,maximum=max([e[1] or 0 for e in entries]+[1]),order=request.args.get('order','desc'),field=field)
COMPARE='''<a href="/">← 図鑑</a><h1>{{label}}</h1>{% if numeric %}<form class="panel" method="get"><select name="order"><option value="desc" {% if order!='asc' %}selected{% endif %}>高い順</option><option value="asc" {% if order=='asc' %}selected{% endif %}>低い順</option></select><button>適用</button></form><div class="panel">{% for r,n,raw in entries %}<div style="display:flex;gap:12px;align-items:center;margin:12px 0">{% if r.pic %}<img src="/pic/{{r.pic}}" style="width:48px;height:48px;object-fit:contain">{% endif %}<div style="flex:1;min-width:0"><a href="/c/{{r.id}}">{{r.name or '名前未設定'}}</a>　{{raw or '未設定'}}{% if n is not none %}<div style="height:12px;background:#eee;border-radius:6px"><div style="height:12px;background:#a58bce;border-radius:6px;width:{{100*n/maximum}}%"></div></div>{% endif %}</div></div>{% else %}<p>キャラクターがいません。</p>{% endfor %}</div>{% else %}{% for name,rs in groups.items() %}<div class="panel"><h2>{{name}}（{{rs|length}}人）</h2><div class="grid">{% for r in rs %}<a class="tile" href="/c/{{r.id}}">{% if r.pic %}<img class="portrait" loading="lazy" src="/pic/{{r.pic}}">{% else %}<div class="placeholder">画像未登録</div>{% endif %}<div>{{r.name or '名前未設定'}}</div></a>{% endfor %}</div></div>{% else %}<p>キャラクターがいません。</p>{% endfor %}{% endif %}'''
# Additional creative tools
@app.route('/tools/<kind>',methods=['GET','POST'])
def creative(kind):
 if kind in dict(MENU_ITEMS) and kind not in menu_enabled() and not admin(): abort(404)
 if kind in ('age','species','ability','height','club','class','birthday','gender'): return comparison(kind)
 if kind in ('gacha','quiz','vote','calendar','items','jobs','shuffle'): return extra_tool(kind)
 if kind=='prompt': return prompt_tool()
 if kind=='relations': return relation_maps()
 if kind=='family': return redirect('/tools/relations')
 if kind in ('timeline','rank','favorites'): return redirect('/')
 if kind not in ('groups','relations','family','world','timeline','notes','height','rank','gacha','gallery','favorites'): abort(404)
 with db() as c:
  rows=c.execute('SELECT *, (SELECT min(id) FROM pics WHERE cid=chars.id) pic FROM chars '+('' if admin() else 'WHERE public=1')).fetchall()
  key='tool:'+kind
  record=c.execute('SELECT v FROM meta WHERE k=?',(key,)).fetchone()
  items=json.loads(record[0]) if record else []
  if request.method=='POST':
   guard()
   if request.form.get('remove') is not None:
    i=int(request.form['remove']); items.pop(i) if 0<=i<len(items) else None
   else:
    item={k:request.form.get(k,'') for k in ('title','body','a','b','color','date','parent')}; item['members']=request.form.getlist('members'); item['private']='private' in request.form
    if not item['title'].strip(): abort(400)
    if kind in ('relations','family') and (item['a']==item['b'] or not {item['a'],item['b']}<=set(str(r['id']) for r in rows)): abort(400)
    idx=request.form.get('edit_group','')
    if kind=='groups' and idx.isdigit() and int(idx)<len(items): items[int(idx)]={**items[int(idx)],**item}
    else: items.append(item)
   c.execute('INSERT OR REPLACE INTO meta VALUES(?,?)',(key,json.dumps(items,ensure_ascii=False)))
   flash('設定を適用しました。'); return redirect('/tools/'+kind)
 names={str(r['id']):r['name'] for r in rows}; visible=set(names)
 items=[(i,x) for i,x in enumerate(items) if (admin() or not x.get('private')) and (kind not in ('relations','family') or {x['a'],x['b']}<=visible)]
 labels={'groups':'グループ','relations':'相関図','family':'家系図','world':'世界観図鑑','timeline':'年表','notes':'創作メモ','height':'身長比較','rank':'実力ランキング','gacha':'ガチャ','gallery':'イラスト','favorites':'お気に入り'}
 def num(r,k):
  try:return float(re.sub(r'cm$','',json.loads(r['fields']).get(k,'')))
  except:return 0
 if kind=='height': rows=sorted(rows,key=lambda r:num(r,'身長'),reverse=True)
 if kind=='rank': rows=sorted(rows,key=lambda r:num(r,'実力値'),reverse=True)
 return page(TOOLS,kind=kind,label=labels[kind],rows=rows,items=items,names=names,byid={str(r['id']):r for r in rows},values={str(r['id']):num(r,'身長' if kind=='height' else '実力値') for r in rows},maxheight=max([num(r,'身長') for r in rows]+[1]))
TOOLS='''<a href="/">← 図鑑</a><h1>{{label}}</h1>
{% if kind in ('height','rank') %}<div class="panel">{% for r in rows %}<p><a href="/c/{{r.id}}">{{r.name or '名前未設定'}}</a>　{{values[r.id|string] or '未設定'}}{% if kind=='height' %} cm<div style="height:12px;background:#a58bce;width:{{100*values[r.id|string]/maxheight}}%"></div>{% endif %}</p>{% endfor %}</div>
{% elif kind=='gallery' %}<div class="grid">{% for r in rows if r.pic %}<a class="tile" href="/c/{{r.id}}"><img class="portrait" src="/pic/{{r.pic}}"><div>{{r.name or '名前未設定'}}</div></a>{% endfor %}</div>
{% elif kind=='gacha' %}<div class="panel"><button onclick="draw(1)">1回</button> <button onclick="draw(10)">10連</button><div id="result"></div></div><script>const pool={{names.values()|list|tojson}};function draw(n){let e=document.querySelector('#result');e.replaceChildren();for(let i=0;i<n&&pool.length;i++){let p=document.createElement('p');p.textContent=pool[Math.floor(Math.random()*pool.length)];e.append(p)}}</script>
{% else %}{% if kind in ('relations','family') %}<div class="panel" style="overflow:auto"><svg id="graph" width="640" height="420" viewBox="0 0 640 420"></svg></div><script>const edges={{items|map(attribute=1)|list|tojson}},names={{names|tojson}},svg=document.querySelector('#graph'),ns='http://www.w3.org/2000/svg';let ids=[...new Set(edges.flatMap(e=>[e.a,e.b]))],pos={};ids.forEach((id,i)=>{let a=i*2*Math.PI/ids.length;pos[id]=[320+240*Math.cos(a),210+155*Math.sin(a)]});function el(t,a,txt){let x=document.createElementNS(ns,t);Object.entries(a).forEach(([k,v])=>x.setAttribute(k,v));if(txt)x.textContent=txt;svg.append(x)}edges.forEach(e=>{let a=pos[e.a],b=pos[e.b];el('line',{x1:a[0],y1:a[1],x2:b[0],y2:b[1],stroke:/^#[0-9a-f]{6}$/i.test(e.color)?e.color:'#9075bb','stroke-width':2});el('text',{x:(a[0]+b[0])/2,y:(a[1]+b[1])/2,'text-anchor':'middle',fill:'#493665'},e.title)});ids.forEach(id=>{let p=pos[id];el('circle',{cx:p[0],cy:p[1],r:23,fill:'#e5daf5'});el('text',{x:p[0],y:p[1]+39,'text-anchor':'middle','font-size':12},names[id])})</script>{% endif %}
{% for i,x in items %}<div class="panel{% if kind=='groups' %} group-panel{% endif %}"><h2>{{x.title}} {% if x.private %}（非公開）{% endif %}</h2><p>{{x.date}} {{x.parent}}</p>{% if kind in ('relations','family') %}<p>{{names.get(x.a)}} → {{names.get(x.b)}}</p>{% endif %}<p style="white-space:pre-wrap">{{x.body}}</p>{% if kind=='groups' %}<div class="grid group-grid">{% for id in x.members if id in names %}{% set r=byid[id] %}<a class="tile" id="group-{{i}}-char-{{id}}" href="/c/{{id}}?from_group={{i}}">{% if r.pic %}<img class="portrait" loading="lazy" src="/pic/{{r.pic}}">{% else %}<div class="placeholder">画像未登録</div>{% endif %}<div><b>{{r.name or '名前未設定'}}</b></div></a>{% endfor %}</div>{% else %}{% for id in x.members if id in names %}<a class="btn" href="/c/{{id}}">{{names[id]}}</a> {% endfor %}{% endif %}{% if admin %}{% if kind=='groups' %}<details><summary>グループ編集</summary><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="edit_group" value="{{i}}"><label>名称</label><input name="title" value="{{x.title}}" required><label>親グループ</label><input name="parent" value="{{x.parent}}"><label>説明</label><textarea name="body">{{x.body}}</textarea><div class="memberpick">{% for r in rows %}<label><input type="checkbox" name="members" value="{{r.id}}" {% if r.id|string in x.members %}checked{% endif %}>{{r.name or '名前未設定'}}</label>{% endfor %}</div><label><input type="checkbox" name="private" {% if x.private %}checked{% endif %}>非公開</label><button>適用</button></form></details>{% endif %}<form method="post" onsubmit="return confirm('削除しますか？')"><input type="hidden" name="csrf" value="{{csrf}}"><button class="danger" name="remove" value="{{i}}">削除</button></form>{% endif %}</div>{% endfor %}
{% if admin %}<form class="panel" method="post"><input type="hidden" name="csrf" value="{{csrf}}"><h2>新規追加</h2><label>名称・関係名</label><input name="title" required>{% if kind in ('relations','family') %}<label>キャラ1</label><select name="a">{% for r in rows %}<option value="{{r.id}}">{{r.name or '名前未設定'}}</option>{% endfor %}</select><label>キャラ2</label><select name="b">{% for r in rows %}<option value="{{r.id}}">{{r.name or '名前未設定'}}</option>{% endfor %}</select><label>線の色</label><input type="color" name="color" value="#9075bb">{% elif kind in ('groups','favorites') %}<label>親グループ名（任意）</label><input name="parent"><label>メンバー（複数選択）</label>{% for r in rows %}<label><input type="checkbox" name="members" value="{{r.id}}"> {{r.name or '名前未設定'}}</label>{% endfor %}{% elif kind=='timeline' %}<label>日付・年代</label><input name="date">{% endif %}<label>説明</label><textarea name="body"></textarea><label><input type="checkbox" name="private" {% if kind=='notes' %}checked{% endif %}> 非公開</label><p><button>追加する</button></p></form>{% endif %}{% endif %}'''
def relation_maps():
 with db() as c:
  rows=c.execute('SELECT id,name,public,(SELECT min(id) FROM pics WHERE cid=chars.id) pic FROM chars '+('' if admin() else 'WHERE public=1')).fetchall()
  chars={str(r['id']):dict(r) for r in rows}
  rec=c.execute('SELECT v FROM meta WHERE k=?',('tool:relation_maps',)).fetchone()
  maps=json.loads(rec[0]) if rec else []
  old=c.execute('SELECT v FROM meta WHERE k=?',('tool:relations',)).fetchone()
  if request.method=='POST':
   guard(); action=request.form.get('action'); mid=request.form.get('mid',''); m=next((x for x in maps if x['id']==mid),None)
   if action=='create':
    title=request.form.get('title','').strip(); members=list(dict.fromkeys(request.form.getlist('members')))
    if not title or len(members)<2 or not set(members)<=chars.keys(): abort(400)
    mid=secrets.token_hex(8); maps.append(dict(id=mid,title=title,members=members,edges=[],pos={},private='private' in request.form))
   elif mid=='legacy' and action=='delete':
    c.execute('DELETE FROM meta WHERE k=?',('tool:relations',))
    return redirect('/tools/relations')
   elif m is None: abort(404)
   elif action=='edge':
    a,b=request.form.get('a'),request.form.get('b'); title=request.form.get('title','').strip(); color=request.form.get('color','#9075bb')
    if a==b or not {a,b}<=set(m['members']) or not {a,b}<=chars.keys() or not title: abort(400)
    m['edges'].append(dict(a=a,b=b,title=title,color=color if re.fullmatch(r'#[0-9a-fA-F]{6}',color) else '#9075bb',arrow='arrow' in request.form))
   elif action=='members':
    members=list(dict.fromkeys(request.form.getlist('members')))
    if len(members)<2 or not set(members)<=chars.keys(): abort(400)
    m['members']=members; m['edges']=[e for e in m['edges'] if {e['a'],e['b']}<=set(members)]
   elif action=='positions':
    try:
     pos=json.loads(request.form['pos']); m['pos']={k:[max(35,min(1165,float(v[0]))),max(35,min(865,float(v[1])))] for k,v in pos.items() if k in m['members']}
    except (ValueError,TypeError,KeyError,IndexError,AttributeError): abort(400)
   elif action=='remove_edge':
    i=request.form.get('edge','');
    if i.isdigit() and int(i)<len(m['edges']): m['edges'].pop(int(i))
   elif action=='delete': maps.remove(m); mid=''
   else: abort(400)
   c.execute('INSERT OR REPLACE INTO meta VALUES(?,?)',('tool:relation_maps',json.dumps(maps,ensure_ascii=False)))
   return redirect('/tools/relations'+('?map='+mid if mid else ''))
 visible=[]
 for m in maps:
  if m.get('private') and not admin(): continue
  members=[k for k in m['members'] if k in chars]; visible.append({**m,'members':members,'edges':[e for e in m['edges'] if {e['a'],e['b']}<=set(members)],'pos':{k:v for k,v in m.get('pos',{}).items() if k in members}})
 legacy=[e for e in (json.loads(old[0]) if old else []) if (admin() or not e.get('private')) and {e.get('a'),e.get('b')}<=chars.keys()]
 if legacy or (admin() and old and json.loads(old[0])): visible.append(dict(id='legacy',title='以前の相関図',members=list(dict.fromkeys(k for e in legacy for k in (e['a'],e['b']))),edges=legacy,pos={}))
 mid=request.args.get('map',''); selected=next((m for m in visible if m['id']==mid),None)
 return page(RELATION_MAPS,maps=visible,m=selected,chars=chars)
RELATION_MAPS='''<a href="/">← 図鑑</a><h1>相関図</h1><div class="grid">{% for x in maps %}<div class="mapcard"><b>{{x.title}}</b><a class="btn" href="/tools/relations?map={{x.id}}">相関図<br>{{x.members|length}} 人</a>{% if admin %}<form method="post" action="/tools/relations" onsubmit="return confirm('この相関図を削除しますか？ キャラクター本体は削除されません。')"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="mid" value="{{x.id}}"><input type="hidden" name="action" value="delete"><button class="danger" type="submit">相関図を削除</button></form>{% endif %}</div>{% endfor %}</div>
{% if m %}<div class="panel"><h2>{{m.title}}</h2><div class="bar"><button type="button" onclick="zoom(.8)">縮小</button><button type="button" onclick="zoom(1.25)">拡大</button></div><div class="graphscroll"><svg id="mapgraph" width="720" height="540" viewBox="0 0 1200 900"></svg></div>{% if admin and m.id!='legacy' %}<form method="post" id="posform"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="mid" value="{{m.id}}"><input type="hidden" name="action" value="positions"><input type="hidden" name="pos" id="pos"><button>配置を保存</button></form>{% endif %}</div>
<script>const m={{m|tojson}}, chars={{chars|tojson}}, prefix={{('/room/'+room)|tojson}}, svg=document.querySelector('#mapgraph'), ns='http://www.w3.org/2000/svg', editable={{(admin and m.id!='legacy')|tojson}};let pos=m.pos||{},drag=null; m.members.forEach((id,i)=>{if(!pos[id]){let a=2*Math.PI*i/m.members.length;pos[id]=[600+440*Math.cos(a),450+330*Math.sin(a)]}});function el(t,a,txt,parent=svg){let x=document.createElementNS(ns,t);for(let [k,v] of Object.entries(a))x.setAttribute(k,v);if(txt)x.textContent=txt;parent.append(x);return x}function draw(){svg.replaceChildren();let defs=el('defs',{});m.edges.forEach((e,i)=>{let a=pos[e.a],b=pos[e.b];if(!a||!b)return;let color=/^#[0-9a-f]{6}$/i.test(e.color)?e.color:'#9075bb',dx=b[0]-a[0],dy=b[1]-a[1],d=Math.hypot(dx,dy)||1;let attrs={x1:a[0]+dx/d*38,y1:a[1]+dy/d*38,x2:b[0]-dx/d*38,y2:b[1]-dy/d*38,stroke:color,'stroke-width':3};if(e.arrow){let marker=el('marker',{id:'arrow'+i,markerWidth:8,markerHeight:8,refX:7,refY:4,orient:'auto'},null,defs);el('path',{d:'M0 0 L8 4 L0 8 Z',fill:color},null,marker);attrs['marker-end']='url(#arrow'+i+')'}el('line',attrs);el('text',{x:(a[0]+b[0])/2,y:(a[1]+b[1])/2-8,'text-anchor':'middle',fill:color,'font-size':22,stroke:'white','stroke-width':5,'paint-order':'stroke'},e.title)});m.members.forEach(id=>{let p=pos[id],r=chars[id],g=el('g',{'data-id':id});el('rect',{x:p[0]-38,y:p[1]-38,width:76,height:76,rx:12,fill:'#e5daf5'},null,g);if(r.pic)el('image',{x:p[0]-36,y:p[1]-36,width:72,height:72,href:prefix+'/pic/'+r.pic,preserveAspectRatio:'xMidYMid meet'},null,g);el('text',{x:p[0],y:p[1]+60,'text-anchor':'middle','font-size':22,fill:'#493665'},r.name,g)});if(document.querySelector('#pos'))document.querySelector('#pos').value=JSON.stringify(pos)}function zoom(n){svg.setAttribute('width',Math.max(360,Math.min(3000,Number(svg.getAttribute('width'))*n)));svg.setAttribute('height',Number(svg.getAttribute('width'))*.75)}if(editable){svg.addEventListener('pointerdown',e=>{let g=e.target.closest('[data-id]');if(g){drag=g.dataset.id;svg.setPointerCapture(e.pointerId)}});svg.addEventListener('pointermove',e=>{if(!drag)return;let p=svg.createSVGPoint();p.x=e.clientX;p.y=e.clientY;p=p.matrixTransform(svg.getScreenCTM().inverse());pos[drag]=[Math.max(40,Math.min(1160,p.x)),Math.max(40,Math.min(850,p.y))];draw()});for(let event of ['pointerup','pointercancel'])svg.addEventListener(event,()=>drag=null)}draw();</script>
{% if admin and m.id!='legacy' %}<div class="panel"><h2>関係を追加</h2><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="mid" value="{{m.id}}"><input type="hidden" name="action" value="edge">{% for key in ['a','b'] %}<label>キャラクター {{loop.index}}</label><select name="{{key}}">{% for id in m.members %}<option value="{{id}}">{{chars[id].name}}</option>{% endfor %}</select>{% endfor %}<label>関係名</label><input name="title" required><label>線の色</label><input type="color" name="color" value="#9075bb"><label><input type="checkbox" name="arrow">矢印を表示</label><button>追加</button></form>{% for e in m.edges %}<form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="mid" value="{{m.id}}"><input type="hidden" name="action" value="remove_edge"><p>{{chars[e.a].name}} → {{chars[e.b].name}}：{{e.title}} <button name="edge" value="{{loop.index0}}">削除</button></p></form>{% endfor %}</div><details class="panel"><summary>メンバー変更</summary><form method="post" onsubmit="return confirm('外したメンバーの関係線も削除されます。適用しますか？')"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="mid" value="{{m.id}}"><input type="hidden" name="action" value="members"><div class="memberpick">{% for id,r in chars.items() %}<label><input type="checkbox" name="members" value="{{id}}" {% if id in m.members %}checked{% endif %}>{{r.name or '名前未設定'}}</label>{% endfor %}</div><button>適用</button></form></details><form method="post" onsubmit="return confirm('この相関図を削除しますか？')"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="mid" value="{{m.id}}"><button class="danger" name="action" value="delete">相関図を削除</button></form>{% endif %}{% endif %}
{% if admin %}<form class="panel" method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="action" value="create"><h2>新しい相関図</h2><label>相関図名</label><input name="title" required><label>メンバー（2人以上）</label><div class="memberpick">{% for id,r in chars.items() %}<label><input type="checkbox" name="members" value="{{id}}">{{r.name or '名前未設定'}}</label>{% endfor %}</div><label><input type="checkbox" name="private">非公開</label><button>作成</button></form>{% endif %}'''

@app.errorhandler(404)
def missing(e):
 return page('<div class="panel"><h1>ページが見つかりません</h1><p>キャラクターが削除されたか、非公開になっている可能性があります。管理者の場合はログインを確認してください。</p>{% if room %}<a class="btn" href="/">図鑑へ戻る</a> <a href="/login">管理者ログイン</a>{% endif %} <a href="{{site_home}}">ホーム</a></div>'),404
import random, calendar, datetime
NEW_MENU=[('quiz','クイズ'),('vote','人気投票'),('calendar','誕生日カレンダー'),('items','武器・アイテム'),('jobs','職業・自由分類'),('shuffle','ランダム組み合わせ')]
MENU_ITEMS.extend(NEW_MENU)
OLD_MENU=menu_enabled
def menu_enabled():
 values=OLD_MENU()
 if getattr(ctx,'room',None):
  with db() as c:
   if not c.execute("SELECT 1 FROM meta WHERE k='v55:menu'").fetchone():
    values=list(dict.fromkeys(values+[k for k,v in NEW_MENU])); c.execute("INSERT OR REPLACE INTO meta VALUES('menu:enabled',?)",(json.dumps(values),)); c.execute("INSERT INTO meta VALUES('v55:menu','1')")
 return values

def extra_rows(c):
 return c.execute('SELECT *, (SELECT min(id) FROM pics WHERE cid=chars.id) pic FROM chars WHERE public=1 OR ? ORDER BY id',(int(admin()),)).fetchall()
def extra_meta(c,k,default):
 r=c.execute('SELECT v FROM meta WHERE k=?',(k,)).fetchone(); return json.loads(r[0]) if r else default
def extra_save(c,k,v): c.execute('INSERT OR REPLACE INTO meta VALUES(?,?)',(k,json.dumps(v,ensure_ascii=False)))
def extra_tables(c):
 c.executescript('CREATE TABLE IF NOT EXISTS extra_images(id INTEGER PRIMARY KEY AUTOINCREMENT,kind TEXT,ref TEXT,title TEXT,data BLOB,enabled INTEGER DEFAULT 1); CREATE TABLE IF NOT EXISTS extra_votes(event TEXT,voter TEXT,cid INTEGER, UNIQUE(event,voter,cid));')
def extra_image(file):
 try:
  with Image.open(file.stream) as im:
   im.thumbnail((1600,1600)); b=io.BytesIO(); im.convert('RGB').save(b,'JPEG',quality=88); return b.getvalue()
 except (OSError,ValueError,Image.DecompressionBombError): abort(400)
@app.get('/extra-image/<int:id>')
def extra_image_view(id):
 with db() as c:
  extra_tables(c); r=c.execute('SELECT * FROM extra_images WHERE id=?',(id,)).fetchone()
  if not r: abort(404)
  if r['kind']=='gacha': get(c,int(r['ref']));
  elif not any(x['id']==r['ref'] and (admin() or not x.get('private')) for x in extra_meta(c,'v55:items',[])): abort(404)
  if not r['enabled'] and not admin(): abort(404)
  return send_file(io.BytesIO(r['data']),mimetype='image/jpeg')
EXTRA_HEAD='<a href="/">← 図鑑</a><h1>{{label}}</h1>'
EXTRA_CARDS='''{% macro cards(rows) %}<div class="grid">{% for r in rows %}<a class="tile" href="/c/{{r.id}}">{% if r.pic %}<img class="portrait" src="/pic/{{r.pic}}" loading="lazy">{% else %}<div class="placeholder">画像なし</div>{% endif %}<div>{{r.name or '名前未設定'}}</div></a>{% endfor %}</div>{% endmacro %}'''
EXTRA_GROUP='''<label>グループ（複数選択可・未選択は全体）</label><div class="memberpick">{% for g in groups %}<label><input type="checkbox" class="gf" value="{{g}}">{{g}}</label>{% endfor %}</div>'''
EXTRA_JS='''<script>const pool={{data|tojson}},prefix={{('/room/'+room)|tojson}};const $=s=>document.querySelector(s);function eligible(){let g=[...document.querySelectorAll('.gf:checked')].map(x=>x.value);return pool.filter(x=>!g.length||x.groups.some(y=>g.includes(y)))}function pick(a){return a[Math.floor(Math.random()*a.length)]}function mix(a){a=[...a];for(let i=a.length-1;i>0;i--){let j=Math.floor(Math.random()*(i+1));[a[i],a[j]]=[a[j],a[i]]}return a}function card(r,img,title){let a=document.createElement('a');a.className='tile';a.href=prefix+'/c/'+r.id;if(img||r.pic){let p=document.createElement('img');p.className='portrait';p.src=prefix+(img||'/pic/'+r.pic);a.append(p)}let d=document.createElement('div');d.textContent=r.name+(title?' / '+title:'');a.append(d);return a}</script>'''
def extra_tool(kind):
 with db() as c:
  extra_tables(c); rows=extra_rows(c); byid={str(r['id']):r for r in rows}; custom=search_groups(c,rows)
  data=[dict(id=r['id'],name=r['name'],pic=r['pic'],fields=json.loads(r['fields']),groups=list(dict.fromkeys(([r['grp']] if r['grp'] else [])+[x['title'] for x in custom.values() if str(r['id']) in x.get('members',[])]))) for r in rows]
  groups=sorted({g for r in data for g in r['groups']}); label=dict(MENU_ITEMS)[kind]; key='v55:'+kind
  if kind=='gacha':
   if request.method=='POST':
    guard(); cid=request.form.get('cid',''); action=request.form.get('act');
    if action in ('delete','toggle'):
     c.execute(('DELETE FROM extra_images' if action=='delete' else 'UPDATE extra_images SET enabled=1-enabled')+" WHERE kind='gacha' AND id=?",(request.form.get('image'),))
    elif cid in byid:
     if action=='normal': extra_save(c,'v55:normal:'+cid,'normal' in request.form)
     elif request.files.get('image') and request.files['image'].filename: c.execute("INSERT INTO extra_images(kind,ref,title,data) VALUES('gacha',?,?,?)",(cid,request.form.get('title',''),extra_image(request.files['image'])))
    return redirect('/tools/gacha')
   images=c.execute("SELECT id,ref,title,enabled FROM extra_images WHERE kind='gacha'").fetchall()
   for r in data:
    r['draw']=[{'url':'/extra-image/'+str(x['id']),'title':x['title']} for x in images if x['ref']==str(r['id']) and x['enabled']]
    if r['pic'] and (extra_meta(c,'v55:normal:'+str(r['id']),True) or not r['draw']): r['draw'].append({'url':'/pic/'+str(r['pic']),'title':''})
   return page(EXTRA_HEAD+GACHA55+EXTRA_JS+GACHA_JS,**locals())
  if kind in ('quiz','shuffle'): return page(EXTRA_HEAD+EXTRA_GROUP+(QUIZ55 if kind=='quiz' else SHUFFLE55)+EXTRA_JS+(QUIZ_JS if kind=='quiz' else SHUFFLE_JS),**locals())
  if kind=='calendar':
   import unicodedata
   month=max(1,min(12,request.args.get('month',datetime.date.today().month,type=int))); days={}
   group=request.args.get('group','')
   for r in data:
    if group and group not in r['groups']: continue
    f=r['fields']; v=unicodedata.normalize('NFKC',lookup(f,'誕生日')); m=re.search(r'(\d{1,2})\s*月\s*(\d{1,2})\s*日',v) or re.fullmatch(r'(?:\d{4}[-/])?(\d{1,2})[-/](\d{1,2})(?: .*?)?',v)
    if m: a,b=map(int,m.groups())
    else:
     try: a=int(lookup(f,'誕生月').replace('月','')); b=int(v.replace('日',''))
     except ValueError: continue
    if a==month and 1<=b<=calendar.monthrange(2024,month)[1]: days.setdefault(b,[]).append(byid[str(r['id'])])
   total=calendar.monthrange(2024,month)[1]; return page(EXTRA_HEAD+EXTRA_CARDS+CAL55,**locals())
  if kind=='jobs':
   fields=extra_meta(c,key,['職業','役職','趣味','一人称','髪色','瞳色','出身地']); field=request.args.get('field','職業')
   if request.method=='POST':
    guard(); fields=list(dict.fromkeys(x.strip() for x in request.form.get('fields','').splitlines() if x.strip())); extra_save(c,key,fields); return redirect('/tools/jobs')
   buckets={}
   for r in data:
    for v in (split_memberships(lookup(r['fields'],field)) if field in ('職業','部活','部活動') else [lookup(r['fields'],field)] if field in ('種族','種族名') else re.split(r'[,、／/\n]+',lookup(r['fields'],field))):
     if v.strip(): buckets.setdefault(v.strip(),[]).append(byid[str(r['id'])])
   return page(EXTRA_HEAD+EXTRA_CARDS+JOBS55,**locals())
  if kind=='items':
   items=extra_meta(c,key,[])
   if request.method=='POST':
    guard(); ident=request.form.get('id') or secrets.token_hex(8); old=next((x for x in items if x['id']==ident),None)
    if request.form.get('act')=='delete': items=[x for x in items if x['id']!=ident]; c.execute("DELETE FROM extra_images WHERE kind='items' AND ref=?",(ident,))
    else:
     x={k:request.form.get(k,'') for k in ('title','category','body','maker','world','history','custom')}; x.update(id=ident,owners=[v for v in request.form.getlist('owners') if v in byid],private='private' in request.form)
     if not x['title'].strip(): abort(400)
     if old: items[items.index(old)]=x
     else: items.append(x)
     for file in request.files.getlist('images'):
      if file.filename: c.execute("INSERT INTO extra_images(kind,ref,title,data) VALUES('items',?,'',?)",(ident,extra_image(file)))
    extra_save(c,key,items); return redirect('/tools/items')
   items=[x for x in items if admin() or not x.get('private')]; images=c.execute("SELECT id,ref FROM extra_images WHERE kind='items'").fetchall(); edit=next((x for x in items if x['id']==request.args.get('edit')),{}); return page(EXTRA_HEAD+ITEM55,**locals())
  if kind=='vote':
   events=extra_meta(c,key,[]); eid=request.args.get('event',''); event=next((x for x in events if x['id']==eid),events[-1] if events else None); today=datetime.date.today().isoformat()
   if request.method=='POST':
    if not hmac.compare_digest(session.get('csrf','!'),request.form.get('csrf','')): abort(403)
    if request.form.get('act')=='create':
     guard(); events.append(dict(id=secrets.token_hex(8),title=request.form.get('title',''),start=request.form.get('start',''),end=request.form.get('end',''),group=request.form.get('group',''),limit=max(1,min(20,request.form.get('limit',1,type=int))),live='live' in request.form)); extra_save(c,key,events)
    elif event and (not event['start'] or today>=event['start']) and (not event['end'] or today<=event['end']):
     cid=request.form.get('cid',''); voter=request.cookies.get('oc_voter') or secrets.token_hex(24)
     if not any(str(r['id'])==cid and (not event['group'] or event['group'] in r['groups']) and byid[cid]['public'] for r in data): abort(400)
     c.execute('BEGIN IMMEDIATE'); n=c.execute('SELECT count(*) FROM extra_votes WHERE event=? AND voter=?',(event['id'],voter)).fetchone()[0]
     if n<event['limit']: c.execute('INSERT OR IGNORE INTO extra_votes VALUES(?,?,?)',(event['id'],voter,int(cid)))
     response=redirect('/tools/vote?event='+event['id']); response.set_cookie('oc_voter',voter,max_age=31536000,httponly=True,samesite='Lax',secure=app.config['SESSION_COOKIE_SECURE']); return response
    return redirect('/tools/vote')
   candidates=[byid[str(r['id'])] for r in data if event and byid[str(r['id'])]['public'] and (not event['group'] or event['group'] in r['groups'])]; counts=dict(c.execute('SELECT cid,count(*) FROM extra_votes WHERE event=? GROUP BY cid',(event['id'] if event else '',)).fetchall()); candidates.sort(key=lambda r:-counts.get(r['id'],0)); active=event and (not event['start'] or today>=event['start']) and (not event['end'] or today<=event['end']); return page(EXTRA_HEAD+VOTE55,**locals())
GACHA55='''<div class="panel">'''+EXTRA_GROUP+'''<label>魔法陣の色</label><input id="magiccolor" type="color" value="#b68cff"><label><input id="sound" type="checkbox">効果音</label><button onclick="draw(1)">1回召喚</button> <button onclick="draw(10)">10連召喚</button> <button onclick="skip=true">演出スキップ</button><div id="magic" hidden><div class="circle">✧</div></div><div id="result" class="grid" style="grid-template-columns:repeat(2,minmax(0,1fr))"></div></div><style>#magic{background:#171126;padding:30px;text-align:center;overflow:hidden}.circle{margin:auto;width:160px;height:160px;border:5px double currentColor;outline:2px dashed currentColor;outline-offset:8px;border-radius:50%;display:grid;place-items:center;font-size:100px;animation:spin 1s linear infinite;box-shadow:0 0 35px currentColor}@keyframes spin{to{transform:rotate(360deg)}}@media(prefers-reduced-motion:reduce){.circle{animation:none}}</style>{% if admin %}<form class="panel" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf" value="{{csrf}}"><h2>ガチャ専用画像</h2><select name="cid">{% for r in rows %}<option value="{{r.id}}">{{r.name or '名前未設定'}}</option>{% endfor %}</select><label>衣装名</label><input name="title"><input type="file" name="image" accept="image/*"><button name="act" value="add">画像追加</button><label><input type="checkbox" name="normal" checked>通常画像も抽選対象にする</label><button name="act" value="normal">通常画像設定を保存</button></form>{% for x in images if x.ref in byid %}<form class="panel" method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="image" value="{{x.id}}"><img src="/extra-image/{{x.id}}" width="80">{{byid[x.ref].name}} / {{x.title}} / {{'有効' if x.enabled else '無効'}} <button name="act" value="toggle">切替</button> <button name="act" value="delete">削除</button></form>{% endfor %}{% endif %}'''
GACHA_JS='''<script>let skip=false,busy=false;async function draw(n){if(busy)return;let p=eligible().filter(r=>r.draw.length);if(!p.length){alert('抽選可能な画像がありません');return}busy=true;skip=false;$('#result').replaceChildren();$('#magic').hidden=false;$('#magic').style.color=$('#magiccolor').value;try{if($('#sound').checked){let a=new (window.AudioContext||window.webkitAudioContext)(),o=a.createOscillator(),g=a.createGain();o.connect(g);g.connect(a.destination);g.gain.value=.06;o.frequency.value=660;o.start();o.stop(a.currentTime+.25);o.onended=()=>a.close()}await new Promise(r=>setTimeout(r,skip?0:700));$('#magic').hidden=true;for(let i=0;i<n;i++){let r=pick(p),x=pick(r.draw);$('#result').append(card(r,x.url,x.title));if(!skip)await new Promise(r=>setTimeout(r,180))}}finally{busy=false;$('#magic').hidden=true}}</script>'''
SHUFFLE55='''<div class="panel"><label>人数（2〜20）</label><input id="num" type="number" min="2" max="20" value="2"><label>モード</label><select id="mode"><option>完全ランダム</option><option>ペア</option><option>チーム分け</option><option>クロスオーバー</option><option>対戦</option><option>指名＋ランダム</option></select><label>条件（性別・種族・職業・能力など）</label><input id="filter"><button onclick="roll()">抽選・再抽選</button><p id="msg"></p><div class="grid" id="result"></div></div>'''
SHUFFLE_JS='''<script>let chosen=[],locked=new Set();function roll(){let n=Math.max(2,Math.min(20,Number($('#num').value)||2)),mode=$('#mode').value;if(mode==='対戦')n=2;let f=$('#filter').value.trim(),p=mix(eligible().filter(r=>!f||Object.values(r.fields).some(v=>String(v).includes(f))));let keep=chosen.filter((r,i)=>locked.has(i)&&p.some(x=>x.id===r.id)).slice(0,n);p=p.filter(r=>!keep.some(x=>x.id===r.id));let next=[...keep];for(let r of p){if(next.length>=n)break;if(mode==='クロスオーバー'&&next.some(x=>x.groups.some(g=>r.groups.includes(g))))continue;next.push(r)}if(next.length<n){$('#msg').textContent='条件に合う人数が不足しています';return}chosen=next;locked=new Set(keep.map((_,i)=>i));$('#msg').textContent=mode==='対戦'?'VS':'';$('#result').replaceChildren();chosen.forEach((r,i)=>{let d=document.createElement('div');if(mode==='ペア'||mode==='チーム分け'){let t=document.createElement('p');t.textContent=(mode==='ペア'?'ペア ':'チーム ')+(mode==='ペア'?Math.floor(i/2)+1:i%2+1);d.append(t)}d.append(card(r));let b=document.createElement('button');b.textContent=locked.has(i)?'固定中':'固定';b.onclick=()=>{if(locked.has(i))locked.delete(i);else locked.add(i);b.textContent=locked.has(i)?'固定中':'固定'};d.append(b);$('#result').append(d)})}</script>'''
QUIZ55='''<div class="panel"><label>問題数</label><select id="num"><option>5</option><option>10</option><option>20</option></select><label>問題タイプ</label><select id="type"><option>ランダム</option><option>画像→名前</option><option>名前→画像</option><option>身長</option><option>年齢</option><option>能力</option><option>所属</option></select><button onclick="start()">開始</button><div id="question"></div><div id="answers" class="grid"></div><p id="score"></p><button id="next" hidden onclick="show()">次へ</button><div id="miss" class="grid"></div></div>'''
QUIZ_JS='''<script>let qs=[],i=0,score=0,miss=[];function start(){let p=eligible(),types=['画像→名前','名前→画像','身長','年齢','能力','所属'];qs=[];i=score=0;miss=[];$('#miss').replaceChildren();for(let r of p)for(let t of types){if($('#type').value!=='ランダム'&&$('#type').value!==t)continue;let image=t.includes('画像'),val=x=>t==='画像→名前'?x.name:t==='名前→画像'?x.pic:t==='所属'?x.groups.join(' / '):x.fields[t];let v=val(r);if(!v||(image&&!r.pic)||p.filter(x=>val(x)===v).length!==1&&image)continue;let seen=new Set([v]),wrong=[];for(let x of mix(p)){let a=val(x);if(a&&!seen.has(a)&&(!image||x.pic)){seen.add(a);wrong.push(x)}}if(wrong.length>=3)qs.push({r,t,v,opts:mix([r,...wrong.slice(0,3)]),val})}qs=mix(qs).slice(0,Number($('#num').value));show()}function show(){$('#next').hidden=true;$('#answers').replaceChildren();$('#question').replaceChildren();if(i>=qs.length){$('#score').textContent=qs.length?score+' / '+qs.length+' 正解':'問題を作れるデータが不足しています';miss.forEach(r=>$('#miss').append(card(r)));return}let q=qs[i++],h=document.createElement('h2');h.textContent=q.t==='画像→名前'?'このキャラは誰？':q.r.name+' の'+q.t+'は？';$('#question').append(h);if(q.t==='画像→名前'){let im=document.createElement('img');im.src=prefix+'/pic/'+q.r.pic;im.style.maxHeight='220px';$('#question').append(im)}for(let r of q.opts){let b=document.createElement('button');if(q.t==='名前→画像'){let im=document.createElement('img');im.src=prefix+'/pic/'+r.pic;im.style.width='100%';b.append(im)}else b.textContent=q.val(r);b.onclick=()=>{let ok=r.id===q.r.id;if(ok)score++;else miss.push(q.r);$('#score').textContent=ok?'正解！':'不正解：'+(q.t==='名前→画像'?q.r.name:q.v);[...$('#answers').children].forEach(x=>x.disabled=true);$('#next').hidden=false};$('#answers').append(b)}}</script>'''
CAL55='''<form class="panel"><select name="month" onchange="this.form.submit()">{% for m in range(1,13) %}<option value="{{m}}" {% if m==month %}selected{% endif %}>{{m}}月</option>{% endfor %}</select><select name="group" onchange="this.form.submit()"><option value="">全体</option>{% for g in groups %}<option {% if g==group %}selected{% endif %}>{{g}}</option>{% endfor %}</select></form><div class="grid" style="grid-template-columns:repeat(4,minmax(0,1fr))">{% for d in range(1,total+1) %}<a class="tile" href="#day{{d}}"><div>{{d}}日</div>{% for r in days.get(d,[]) %}{% if r.pic %}<img src="/pic/{{r.pic}}" style="width:35px;height:35px;border-radius:50%;object-fit:cover">{% else %}<small>{{r.name or '名前未設定'}}</small>{% endif %}{% endfor %}</a>{% endfor %}</div>{% for d,rs in days|dictsort %}<section class="panel" id="day{{d}}"><h2>{{month}}月{{d}}日</h2>{{cards(rs)}}</section>{% endfor %}'''
JOBS55='''<form class="panel"><select name="field" onchange="this.form.submit()">{% for f in fields %}<option {% if f==field %}selected{% endif %}>{{f}}</option>{% endfor %}</select></form>{% for v,rs in buckets|dictsort %}<section class="panel"><h2>{{v}}（{{rs|length}}人）</h2>{{cards(rs)}}</section>{% else %}<p>該当するプロフィール項目がありません。</p>{% endfor %}{% if admin %}<form class="panel" method="post"><input type="hidden" name="csrf" value="{{csrf}}"><label>分類するプロフィール項目（1行1項目）</label><textarea name="fields">{{fields|join('\n')}}</textarea><button>保存</button></form>{% endif %}'''
ITEM55='''{% for x in items %}<section class="panel"><h2>{{x.title}}</h2><p>{{x.category}} / {{x.world}}</p><div class="gallery">{% for im in images if im.ref==x.id %}<img src="/extra-image/{{im.id}}" style="max-height:220px">{% endfor %}</div><p style="white-space:pre-wrap">{{x.body}}</p><p>{{x.history}}</p><p>{{x.custom}}</p><p>製作者：{% if x.maker in byid %}<a href="/c/{{x.maker}}">{{byid[x.maker].name}}</a>{% endif %}</p><p>所有者：{% for id in x.owners if id in byid %}<a href="/c/{{id}}">{{byid[id].name}}</a> {% endfor %}</p>{% if admin %}<a href="?edit={{x.id}}#edit">編集</a><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="id" value="{{x.id}}"><button name="act" value="delete" onclick="return confirm('削除しますか？')">削除</button></form>{% endif %}</section>{% endfor %}{% if admin %}<form id="edit" class="panel" method="post" enctype="multipart/form-data"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="id" value="{{edit.get('id','')}}">{% for k,l in [('title','名称'),('category','分類'),('world','所属世界'),('body','能力・説明'),('history','来歴'),('custom','自由項目')] %}<label>{{l}}</label><textarea name="{{k}}">{{edit.get(k,'')}}</textarea>{% endfor %}<label>製作者</label><select name="maker"><option value="">未設定</option>{% for r in rows %}<option value="{{r.id}}" {% if r.id|string==edit.get('maker') %}selected{% endif %}>{{r.name or '名前未設定'}}</option>{% endfor %}</select><label>所有者</label><div class="memberpick">{% for r in rows %}<label><input type="checkbox" name="owners" value="{{r.id}}" {% if r.id|string in edit.get('owners',[]) %}checked{% endif %}>{{r.name or '名前未設定'}}</label>{% endfor %}</div><input type="file" name="images" multiple accept="image/*"><label><input type="checkbox" name="private" {% if edit.get('private') %}checked{% endif %}>非公開</label><button>保存</button></form>{% endif %}'''
VOTE55='''{% for e in events %}<a class="btn" href="?event={{e.id}}">{{e.title}}</a> {% endfor %}{% if event %}<h2>{{event.title}}</h2><p>{{event.start}} 〜 {{event.end}} / 最大{{event.limit}}人に投票</p><div class="grid">{% for r in candidates %}<div class="tile">{% if r.pic %}<img class="portrait" src="/pic/{{r.pic}}">{% endif %}<div><a href="/c/{{r.id}}">{{r.name or '名前未設定'}}</a>{% if event.live or (event.end and today>event.end) or admin %}<p>{{counts.get(r.id,0)}}票</p>{% endif %}{% if active %}<form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><button name="cid" value="{{r.id}}">投票</button></form>{% endif %}</div></div>{% endfor %}</div>{% endif %}{% if admin %}<form class="panel" method="post"><input type="hidden" name="csrf" value="{{csrf}}"><label>イベント名</label><input name="title" required><label>開始日</label><input type="date" name="start"><label>終了日</label><input type="date" name="end"><label>グループ</label><select name="group"><option value="">全体</option>{% for g in groups %}<option>{{g}}</option>{% endfor %}</select><label>投票可能人数</label><input type="number" name="limit" min="1" max="20" value="1"><label><input type="checkbox" name="live" checked>途中結果公開</label><button name="act" value="create">開催</button></form>{% endif %}'''


# v6.7: room-specific website directory
from urllib.parse import urlsplit
MENU_ITEMS.append(('websites','ホームページ一覧'))
_previous_menu67=menu_enabled
def menu_enabled():
 values=_previous_menu67()
 if getattr(ctx,'room',None) and (roomroot()/'oc.sqlite').exists():
  with db() as c:
   if not c.execute("SELECT 1 FROM meta WHERE k='v67:menu'").fetchone():
    values=list(dict.fromkeys(values+['websites']))
    extra_save(c,'menu:enabled',values)
    c.execute("INSERT INTO meta VALUES('v67:menu','1')")
 return values

def valid_website_url(value):
 if not value or len(value)>2048 or any(ch.isspace() or ord(ch)<32 for ch in value) or '\\' in value: return False
 try:
  u=urlsplit(value)
  return u.scheme.lower() in ('http','https') and bool(u.hostname) and u.username is None and u.password is None and (u.port is None or 0<u.port<65536)
 except ValueError: return False

@app.route('/tools/websites',methods=['GET','POST'])
def websites():
 if not admin() and 'websites' not in menu_enabled(): abort(404)
 with db() as c:
  if request.method=='POST':
   guard()
   c.execute('BEGIN IMMEDIATE')
   sites=extra_meta(c,'v67:websites',[])
   sid=request.form.get('id',''); action=request.form.get('act','save')
   existing=next((x for x in sites if x['id']==sid),None)
   if sid and existing is None: abort(404)
   if action=='delete':
    if existing is None: abort(404)
    sites.remove(existing)
   elif action=='save':
    title=request.form.get('title','').strip()[:150]; url=request.form.get('url','').strip(); desc=request.form.get('desc','').strip()[:2000]
    if not valid_website_url(url):
     flash('http:// または https:// から始まる正しいURLを入力してください。'); return redirect('/tools/websites'+('?edit='+sid if sid else ''))
    item=dict(id=sid or secrets.token_hex(12),title=title or urlsplit(url).hostname,url=url,desc=desc,private='private' in request.form)
    if existing is not None: sites[sites.index(existing)]=item
    else: sites.append(item)
   else: abort(400)
   extra_save(c,'v67:websites',sites)
   flash('ホームページ一覧を更新しました。'); return redirect('/tools/websites')
  sites=extra_meta(c,'v67:websites',[])
  edit=next((x for x in sites if x['id']==request.args.get('edit')), {}) if admin() else {}
  sites=[x for x in sites if admin() or not x.get('private')]
 return page(WEBSITES67,sites=sites,edit=edit)

WEBSITES67='''<a href="/">← 図鑑</a><h1>ホームページ一覧</h1>
<style>.sitecard{display:flex;gap:12px;align-items:flex-start}.sitecard .siteicon{flex:none;background:#eee8f8;border-radius:10px;padding:10px;color:#7056a5}.sitecard .siteinfo{min-width:0;flex:1;overflow-wrap:anywhere}.sitecard h2{margin:0 0 5px}.sitecard p{margin:7px 0;white-space:pre-wrap}.sitecard .btn{padding:8px 12px;font-size:14px}</style>
{% for x in sites %}<section class="panel sitecard"><div class="siteicon" aria-hidden="true">↗</div><div class="siteinfo"><h2>{{x.title}}</h2>{% if x.private %}<small>非公開</small>{% endif %}<div class="muted">{{x.url}}</div>{% if x.desc %}<p>{{x.desc}}</p>{% endif %}<div class="bar"><a class="btn" href="{{x.url}}" target="_blank" rel="noopener noreferrer">サイトを開く ↗</a>{% if admin %}<a href="?edit={{x.id}}#siteedit">編集</a><form method="post" onsubmit="return confirm('このリンクを削除しますか？')"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="id" value="{{x.id}}"><button class="danger" name="act" value="delete">削除</button></form>{% endif %}</div></div></section>{% else %}<div class="panel muted">登録されたホームページはありません。</div>{% endfor %}
{% if admin %}<form class="panel" id="siteedit" method="post"><h2>{{'ホームページを編集' if edit else 'ホームページを追加'}}</h2><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="id" value="{{edit.get('id','')}}"><label>サイト名（任意）</label><input name="title" maxlength="150" value="{{edit.get('title','')}}"><label>URL</label><input type="url" name="url" required maxlength="2048" placeholder="https://" value="{{edit.get('url','')}}"><label>紹介文（任意）</label><textarea name="desc" maxlength="2000">{{edit.get('desc','')}}</textarea><label><input type="checkbox" name="private" {% if edit.get('private') %}checked{% endif %}>非公開（管理者のみ）</label><p><button name="act" value="save">保存</button> {% if edit %}<a href="/tools/websites">キャンセル</a>{% endif %}</p></form>{% endif %}'''

if __name__=='__main__': app.run(port=8000)

